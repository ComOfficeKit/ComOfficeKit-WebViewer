// The worker processes, as the service sees them. The engine lays documents out one at a time within a process, so
// the service runs several, each a worker that takes one request at a time: the requests for a document go to the
// worker that has it open, a conversion to the least busy one. A worker that gives no answer within the time limit is
// ended and another started in its place; the documents it had open are opened again, from the service's copies, when
// next asked for. One that crashes is replaced at its next request.
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.Json;

namespace ComOfficeKit.ViewerService;

sealed class WorkerPool : IDisposable
{
    private readonly WorkerSlot[] slots;

    public WorkerPool(ServiceSettings settings, string root, ILogger logger)
    {
        Settings = settings;
        Root = root;
        Logger = logger;
        slots = Enumerable.Range(1, settings.Workers).Select(n => new WorkerSlot(this, n)).ToArray();
    }

    public ServiceSettings Settings { get; }
    public string Root { get; }
    public ILogger Logger { get; }

    public void Start()
    {
        foreach (var slot in slots)
        {
            slot.Start();
        }
    }

    /// <summary>The worker with the fewest requests waiting, and of those the fewest documents open.</summary>
    public WorkerSlot LeastBusy() => slots.MinBy(slot => (slot.Waiting, slot.OpenCount))!;

    public Readiness Readiness()
    {
        var ready = slots.Count(slot => slot.IsReady);
        var problem = ready > 0 ? null : slots.Select(slot => slot.Problem).FirstOrDefault(p => p is not null);
        return new Readiness(ready > 0, slots.Length, ready, problem);
    }

    // The worker is this program, with --worker. Under `dotnet comofficekit-viewer-service.dll` the program is the
    // dotnet host, which is given the assembly first.
    public ProcessStartInfo Command(string folder)
    {
        var program = Environment.ProcessPath ?? throw new InvalidOperationException("the service does not know its own program");
        var start = new ProcessStartInfo(program)
        {
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            StandardInputEncoding = new UTF8Encoding(false),
            StandardOutputEncoding = new UTF8Encoding(false),
            StandardErrorEncoding = new UTF8Encoding(false),
            WorkingDirectory = folder,
        };
        if (string.Equals(Path.GetFileNameWithoutExtension(program), "dotnet", StringComparison.OrdinalIgnoreCase))
        {
            start.ArgumentList.Add(typeof(WorkerPool).Assembly.Location);
        }
        start.ArgumentList.Add("--worker");
        start.ArgumentList.Add(folder);
        start.ArgumentList.Add(((int)Settings.TimeLimit.TotalSeconds).ToString(CultureInfo.InvariantCulture));
        foreach (var fonts in Settings.FontDirectories)
        {
            start.ArgumentList.Add(fonts);
        }
        // A worker does one thing at a time: the workstation collector keeps its memory down.
        start.Environment["DOTNET_gcServer"] = "0";
        return start;
    }

    public void Dispose()
    {
        foreach (var slot in slots)
        {
            slot.End();
        }
    }
}

/// <summary>What /readyz answers.</summary>
sealed record Readiness(bool Ready, int Workers, int Running, string? Problem);

/// <summary>
/// One worker process, and the gate that lets one request at a time through to it. Everything but Waiting, OpenCount,
/// IsReady and Problem is used behind the gate: between Enter and Exit.
/// </summary>
sealed class WorkerSlot
{
    private readonly WorkerPool pool;
    private readonly SemaphoreSlim gate = new(1, 1);
    private readonly LinkedList<string> open = new();   // the documents open in it, the one used last at the end
    private Running? running;
    private long next;
    private int waiting;
    private int openCount;

    public WorkerSlot(WorkerPool pool, int number)
    {
        this.pool = pool;
        Number = number;
    }

    public int Number { get; }

    /// <summary>Counts the processes started: a document opened under another generation is not open now.</summary>
    public int Generation { get; private set; }

    public int Waiting => Volatile.Read(ref waiting);
    public int OpenCount => Volatile.Read(ref openCount);

    public bool IsReady => running is { Ended: false } r && r.Ready.Task is { IsCompletedSuccessfully: true } t
                           && t.Result.Ready;

    public string? Problem => running?.Ready.Task is { IsCompletedSuccessfully: true } t && !t.Result.Ready ? t.Result.Detail : null;

    public void Start()
    {
        var folder = Directory.CreateDirectory(Path.Combine(pool.Root, Guid.NewGuid().ToString("N"))).FullName;
        var process = new Process { StartInfo = pool.Command(folder) };
        process.ErrorDataReceived += (_, e) =>
        {
            if (e.Data is { Length: > 0 } line) pool.Logger.LogError("Worker {Number}: {Line}", Number, line);
        };
        process.Start();
        process.BeginErrorReadLine();
        var started = new Running(process, folder);
        running = started;
        Generation++;
        open.Clear();
        Volatile.Write(ref openCount, 0);
        _ = Task.Run(() => started.Read(pool.Logger, Number));
    }

    /// <summary>Waits for the worker, and for it to be ready, starting another if it has ended.</summary>
    public async Task Enter(CancellationToken aborted)
    {
        Interlocked.Increment(ref waiting);
        try
        {
            await gate.WaitAsync(aborted);
        }
        catch
        {
            Interlocked.Decrement(ref waiting);
            throw;
        }
        try
        {
            if (running is null || running.Ended || running.Process.HasExited)
            {
                End();
                Start();
            }
            WorkerReply said;
            try
            {
                said = await running!.Ready.Task.WaitAsync(TimeSpan.FromSeconds(120), aborted);
            }
            catch (TimeoutException)
            {
                End();
                throw new Refusal(503, "The service's worker did not start.");
            }
            if (!said.Ready)
            {
                throw new Refusal(503, said.Detail ?? "The service's worker did not start.");
            }
        }
        catch
        {
            Exit();
            throw;
        }
    }

    public void Exit()
    {
        Interlocked.Decrement(ref waiting);
        gate.Release();
    }

    /// <summary>
    /// Sends one request and waits for its answer, however long the caller waits: a browser going away cancels the
    /// work, and the worker answers it. A worker silent past the time limit is ended, and another started.
    /// </summary>
    public async Task<WorkerReply> Call(WorkerRequest request, CancellationToken aborted)
    {
        var worker = running!;
        request.Id = ++next;
        var answer = worker.Expect(request.Id);
        if (!worker.Send(request))
        {
            return WorkerReply.Fail(500, "The service's worker stopped.");
        }
        using var cancelling = aborted.Register(() => worker.Send(new WorkerRequest { Id = request.Id, Op = "cancel" }));
        try
        {
            return await answer.WaitAsync(pool.Settings.TimeLimit + TimeSpan.FromSeconds(15));
        }
        catch (TimeoutException)
        {
            pool.Logger.LogWarning("Worker {Number} gave no answer to {Op} in time; it is ended and another started.", Number, request.Op);
            End();
            Start();
            return WorkerReply.Fail(504, $"The document took longer than {pool.Settings.TimeLimit.TotalSeconds:0} seconds.");
        }
    }

    /// <summary>Whether the document is open in this worker as it runs now.</summary>
    public bool Holds(StoredDocument document) => document.Generation == Generation && open.Contains(document.Id);

    /// <summary>The document just used: the last to close when room is needed.</summary>
    public void Used(string id)
    {
        open.Remove(id);
        open.AddLast(id);
        Volatile.Write(ref openCount, open.Count);
    }

    public void Dropped(string id)
    {
        open.Remove(id);
        Volatile.Write(ref openCount, open.Count);
    }

    /// <summary>The document used longest ago, when the worker has as many open as it may.</summary>
    public string? Oldest(int most) => open.Count >= most ? open.First?.Value : null;

    /// <summary>Ends the process: its input closed, then killed if it does not end, and its folder deleted.</summary>
    public void End()
    {
        var ending = running;
        running = null;
        if (ending is null)
        {
            return;
        }
        try
        {
            ending.Process.StandardInput.Close();
        }
        catch (Exception e) when (e is IOException or InvalidOperationException)
        {
        }
        try
        {
            if (!ending.Process.WaitForExit(3000))
            {
                ending.Process.Kill(entireProcessTree: true);
                ending.Process.WaitForExit(5000);
            }
        }
        catch (Exception e) when (e is InvalidOperationException or System.ComponentModel.Win32Exception)
        {
        }
        ending.Process.Dispose();
        try
        {
            Directory.Delete(ending.Folder, recursive: true);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            pool.Logger.LogWarning("The folder of worker {Number}, {Folder}, was not deleted: {Reason}", Number, ending.Folder, e.Message);
        }
    }

    // One process: its input, and the answers its output brings.
    private sealed class Running(Process process, string folder)
    {
        private readonly object writing = new();
        private TaskCompletionSource<WorkerReply>? pending;
        private long pendingId;

        public Process Process { get; } = process;
        public string Folder { get; } = folder;
        public TaskCompletionSource<WorkerReply> Ready { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        /// <summary>True once its output has closed: the process has ended, or is ending.</summary>
        public bool Ended => Volatile.Read(ref ended);
        private bool ended;

        public Task<WorkerReply> Expect(long id)
        {
            var answer = new TaskCompletionSource<WorkerReply>(TaskCreationOptions.RunContinuationsAsynchronously);
            lock (writing)
            {
                pending = answer;
                pendingId = id;
            }
            return answer.Task;
        }

        public bool Send(WorkerRequest request)
        {
            try
            {
                lock (writing)
                {
                    Process.StandardInput.WriteLine(JsonSerializer.Serialize(request, Protocol.Json));
                    Process.StandardInput.Flush();
                }
                return true;
            }
            catch (Exception e) when (e is IOException or InvalidOperationException or ObjectDisposedException)
            {
                return false;
            }
        }

        public async Task Read(ILogger logger, int number)
        {
            try
            {
                while (await Process.StandardOutput.ReadLineAsync() is { } line)
                {
                    WorkerReply? reply = null;
                    try
                    {
                        reply = JsonSerializer.Deserialize<WorkerReply>(line, Protocol.Json);
                    }
                    catch (JsonException)
                    {
                    }
                    if (reply is null)
                    {
                        logger.LogError("Worker {Number} wrote: {Line}", number, line);
                    }
                    else if (reply.Id == 0)
                    {
                        Ready.TrySetResult(reply);
                    }
                    else
                    {
                        TaskCompletionSource<WorkerReply>? answer;
                        lock (writing)
                        {
                            answer = reply.Id == pendingId ? pending : null;
                        }
                        answer?.TrySetResult(reply);
                    }
                }
            }
            catch (Exception e) when (e is IOException or InvalidOperationException or ObjectDisposedException)
            {
            }
            // The process has ended, or closed its output.
            Volatile.Write(ref ended, true);
            Ready.TrySetResult(WorkerReply.Fail(503, "The service's worker ended as it started."));
            lock (writing)
            {
                pending?.TrySetResult(WorkerReply.Fail(500, "The service's worker stopped while it worked on this."));
            }
        }
    }
}
