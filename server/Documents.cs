// The documents the service holds: its copy of each, under an id, and where it is open. A document is open in one
// worker at a time, and kept open there between requests; a worker closes the one it used longest ago to open
// another past MaxOpenDocuments, and opens it again from the copy when it is next asked for, as it does after a
// worker is replaced. The copy is kept until the document is closed, or nobody has asked for it in
// DocumentIdleMinutes, or MaxDocuments others are newer.
namespace ComOfficeKit.ViewerService;

sealed class StoredDocument(string id, string copy)
{
    public string Id { get; } = id;
    public string Copy { get; } = copy;
    /// <summary>Null until it has opened.</summary>
    public DocumentInfo? Info { get; set; }
    /// <summary>The worker it opens in; set once, under the store's lock.</summary>
    public WorkerSlot? Slot { get; set; }
    /// <summary>The worker's generation it was opened in; behind the worker's gate.</summary>
    public int Generation { get; set; }
    public long LastUsed { get; set; }
}

sealed class DocumentStore : IDisposable
{
    private readonly WorkerPool pool;
    private readonly ServiceSettings settings;
    private readonly string outputs;
    private readonly Dictionary<string, StoredDocument> documents = new();
    private readonly Timer sweeping;

    public DocumentStore(WorkerPool pool, ServiceSettings settings, string outputs)
    {
        this.pool = pool;
        this.settings = settings;
        this.outputs = outputs;
        sweeping = new Timer(_ => Sweep(), null, TimeSpan.FromMinutes(1), TimeSpan.FromMinutes(1));
    }

    /// <summary>Opens the service's copy of a document, kept under id; answers what the service says about it.</summary>
    public async Task<IResult> Open(string id, string copy, CancellationToken aborted)
    {
        var document = new StoredDocument(id, copy) { LastUsed = Environment.TickCount64 };
        StoredDocument? oldest = null;
        lock (documents)
        {
            documents[id] = document;
            if (documents.Count > settings.MaxDocuments)
            {
                oldest = documents.Values.MinBy(d => d.LastUsed);
            }
        }
        if (oldest is not null && oldest != document)
        {
            _ = Forget(oldest);
        }
        try
        {
            return await OnDocument(document, aborted,
                _ => Task.FromResult<IResult>(Results.Created($"documents/{id}", document.Info)));
        }
        finally
        {
            if (document.Info is null)
            {
                await Forget(document);
            }
        }
    }

    /// <summary>A document that has opened, as just used; null for an id the service does not hold.</summary>
    public StoredDocument? Find(string id)
    {
        lock (documents)
        {
            if (!documents.TryGetValue(id, out var document) || document.Info is null)
            {
                return null;
            }
            document.LastUsed = Environment.TickCount64;
            return document;
        }
    }

    public Task<IResult> Page(StoredDocument document, int page, double dpi, int width, CancellationToken aborted) =>
        OnDocument(document, aborted, slot => Produce(slot, new WorkerRequest
        {
            Op = "page", Document = document.Id, Page = page, Dpi = dpi, Width = width,
        }, ".png", "image/png", aborted));

    public Task<IResult> Text(StoredDocument document, int page, CancellationToken aborted) =>
        OnDocument(document, aborted, slot => Produce(slot, new WorkerRequest
        {
            Op = page > 0 ? "text" : "text-all", Document = document.Id, Page = page,
        }, ".json", "application/json; charset=utf-8", aborted));

    public Task<IResult> Pdf(StoredDocument document, CancellationToken aborted) =>
        OnDocument(document, aborted, slot => Produce(slot, new WorkerRequest
        {
            Op = "pdf", Document = document.Id,
        }, ".pdf", "application/pdf", aborted));

    /// <summary>Closes the document in its worker and deletes the copy.</summary>
    public async Task Forget(StoredDocument document)
    {
        lock (documents)
        {
            if (documents.TryGetValue(document.Id, out var held) && held == document)
            {
                documents.Remove(document.Id);
            }
        }
        WorkerSlot? slot;
        lock (document)
        {
            slot = document.Slot;
        }
        if (slot is not null)
        {
            try
            {
                await slot.Enter(CancellationToken.None);
                try
                {
                    if (slot.Holds(document))
                    {
                        await slot.Call(new WorkerRequest { Op = "close", Document = document.Id }, CancellationToken.None);
                        slot.Dropped(document.Id);
                    }
                }
                finally
                {
                    slot.Exit();
                }
            }
            catch (Refusal)
            {
                // No worker: nothing is open.
            }
        }
        Files.Delete(document.Copy);
    }

    // Runs work in the document's worker, opening the document there first when it is not open in it.
    private async Task<IResult> OnDocument(StoredDocument document, CancellationToken aborted,
                                           Func<WorkerSlot, Task<IResult>> work)
    {
        WorkerSlot slot;
        lock (document)
        {
            slot = document.Slot ??= pool.LeastBusy();
        }
        await slot.Enter(aborted);
        try
        {
            if (!Held(document))
            {
                return Results.NotFound();
            }
            if (!slot.Holds(document))
            {
                while (slot.Oldest(settings.MaxOpenDocuments) is { } oldest)
                {
                    await slot.Call(new WorkerRequest { Op = "close", Document = oldest }, CancellationToken.None);
                    slot.Dropped(oldest);
                }
                var opened = await slot.Call(new WorkerRequest
                {
                    Op = "open", Document = document.Id, Path = document.Copy,
                    MaxPages = document.Info is null ? settings.MaxPages : 0,
                }, aborted);
                if (!opened.Ok)
                {
                    return Problem(opened);
                }
                document.Generation = slot.Generation;
                document.Info ??= new DocumentInfo(document.Id, opened.Pages, opened.Kind ?? "", opened.Fonts ?? []);
            }
            slot.Used(document.Id);
            return await work(slot);
        }
        finally
        {
            slot.Exit();
        }
    }

    /// <summary>Converts a file the service has just received, in the least busy worker.</summary>
    public async Task<IResult> Convert(string input, string to, int page, double dpi, int width, string name,
                                       CancellationToken aborted)
    {
        var slot = pool.LeastBusy();
        var (extension, type, file) = to == "pdf" ? (".pdf", "application/pdf", $"{name}.pdf")
            : page > 0 ? (".png", "image/png", $"{name}-page-{page}.png")
            : (".zip", "application/zip", $"{name}.zip");
        await slot.Enter(aborted);
        try
        {
            return await Produce(slot, new WorkerRequest
            {
                Op = "convert", Path = input, To = to, Page = page, Dpi = dpi, Width = width, MaxPages = settings.MaxPages,
            }, extension, type, aborted, file);
        }
        finally
        {
            slot.Exit();
        }
    }

    // Asks the worker for a file, and answers it, deleted once sent.
    private async Task<IResult> Produce(WorkerSlot slot, WorkerRequest request, string extension, string type,
                                        CancellationToken aborted, string? download = null)
    {
        var output = Path.Combine(outputs, Guid.NewGuid().ToString("N") + extension);
        request.Output = output;
        var reply = await slot.Call(request, aborted);
        if (!reply.Ok || !File.Exists(output))
        {
            Files.Delete(output);
            return reply.Ok ? Results.Problem("The service wrote nothing.", statusCode: 500) : Problem(reply);
        }
        var stream = new FileStream(output, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete, 1 << 16,
                                    FileOptions.DeleteOnClose | FileOptions.Asynchronous);
        return new Answered(Results.File(stream, type, download), reply.Pages);
    }

    private bool Held(StoredDocument document)
    {
        lock (documents)
        {
            return documents.TryGetValue(document.Id, out var held) && held == document;
        }
    }

    private void Sweep()
    {
        var idle = Environment.TickCount64 - (long)settings.DocumentIdle.TotalMilliseconds;
        List<StoredDocument> expired;
        lock (documents)
        {
            expired = documents.Values.Where(d => d.Info is not null && d.LastUsed < idle).ToList();
        }
        foreach (var document in expired)
        {
            _ = Forget(document);
        }
    }

    public static IResult Problem(WorkerReply reply) =>
        Results.Problem(reply.Detail, statusCode: reply.Status is >= 400 and <= 599 ? reply.Status : 500);

    public void Dispose() => sweeping.Dispose();
}

/// <summary>A file answered with the page count of the document it came from, in ComOfficeKit-Pages.</summary>
sealed class Answered(IResult inner, int pages) : IResult
{
    public Task ExecuteAsync(HttpContext context)
    {
        if (pages > 0)
        {
            context.Response.Headers["ComOfficeKit-Pages"] = pages.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
        return inner.ExecuteAsync(context);
    }
}

static class Files
{
    public static void Delete(string path)
    {
        try
        {
            File.Delete(path);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
        }
    }
}
