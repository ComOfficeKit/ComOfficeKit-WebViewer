// A worker process: the engine, configured once, doing one request at a time. The service starts each worker as
// this same program with --worker, so the worker is the application the licence names.
//
//   comofficekit-viewer-service --worker <folder> <seconds> [<font folder> ...]
//
// It works in <folder>, which the service deletes when the worker ends, and gives each request <seconds>. Its first
// line says whether it is ready: the licence activated and the engine configured. It ends when its standard input
// closes.
using System.Collections.Concurrent;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using ComOfficeKit;

namespace ComOfficeKit.ViewerService;

static class Worker
{
    public static int Run(string[] args)
    {
        var folder = args[0];
        var seconds = int.Parse(args[1], CultureInfo.InvariantCulture);
        var fonts = args[2..];
        using var input = new StreamReader(Console.OpenStandardInput(), new UTF8Encoding(false));
        using var output = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false)) { AutoFlush = true };
        void Say(WorkerReply reply) => output.WriteLine(JsonSerializer.Serialize(reply, Protocol.Json));

        try
        {
            Engine.Configure(new EngineOptions
            {
                WorkingDirectory = Path.Combine(folder, "engine"),
                WorkingDirectoryQuota = 2L << 30,
                FontDirectories = fonts,
            });
            License.Configure(LicenseStorage.Memory);
            if (Environment.GetEnvironmentVariable("COMOFFICEKIT_LICENSE_FILE") is { Length: > 0 } file)
            {
                License.ActivateFromFile(file);
            }
            else
            {
                License.Activate(Environment.GetEnvironmentVariable("COMOFFICEKIT_LICENSE_KEY") ?? "");
            }
        }
        catch (LicenseException e)
        {
            Say(WorkerReply.Fail(503, $"The licence was refused: {e.Message}"));
            return 1;
        }
        catch (ComOfficeKitException e)
        {
            Say(WorkerReply.Fail(503, $"The engine did not start: {e.Message}"));
            return 1;
        }
        Say(new WorkerReply { Ready = true });

        // Requests are read on a thread of their own, so a cancel reaches the one being worked on.
        var requests = new BlockingCollection<WorkerRequest>();
        var state = new object();
        long current = 0, cancelled = 0;
        CancellationTokenSource? working = null;
        var reader = new Thread(() =>
        {
            try
            {
                while (input.ReadLine() is { } line)
                {
                    WorkerRequest? request;
                    try
                    {
                        request = JsonSerializer.Deserialize<WorkerRequest>(line, Protocol.Json);
                    }
                    catch (JsonException)
                    {
                        continue;
                    }
                    if (request is null)
                    {
                        continue;
                    }
                    if (request.Op == "cancel")
                    {
                        lock (state)
                        {
                            if (current == request.Id) working?.Cancel();
                            else cancelled = request.Id;
                        }
                    }
                    else
                    {
                        requests.Add(request);
                    }
                }
            }
            catch (IOException)
            {
                // The service went away.
            }
            requests.CompleteAdding();
        })
        { IsBackground = true, Name = "requests" };
        reader.Start();

        var open = new Dictionary<string, Document>();
        foreach (var request in requests.GetConsumingEnumerable())
        {
            using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(seconds));
            lock (state)
            {
                current = request.Id;
                working = limit;
                if (cancelled == request.Id) limit.Cancel();
            }
            WorkerReply reply;
            try
            {
                reply = Handle(request, open, limit.Token);
            }
            catch (OperationCanceledException)
            {
                reply = WorkerReply.Fail(504, $"The document took longer than {seconds} seconds.");
            }
            catch (Refusal e)
            {
                reply = WorkerReply.Fail(e.Status, e.Message);
            }
            catch (LicenseException e)
            {
                reply = WorkerReply.Fail(503, e.Message);
            }
            catch (ComOfficeKitException e)
            {
                // The engine's own words, which can name this service's files. A service for others logs them and
                // answers in its own.
                reply = WorkerReply.Fail(e.Kind switch
                {
                    ErrorKind.UnsupportedFormat or ErrorKind.Parse or ErrorKind.Unsupported => 422,
                    ErrorKind.LimitExceeded => 413,
                    ErrorKind.License => 503,
                    _ => 500,
                }, e.Message);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                Console.Error.WriteLine($"{request.Op}: {e}".ReplaceLineEndings(" | "));
                reply = WorkerReply.Fail(500, "The service could not do this.");
            }
            finally
            {
                lock (state)
                {
                    current = 0;
                    working = null;
                }
            }
            reply.Id = request.Id;
            Say(reply);
        }
        foreach (var document in open.Values)
        {
            document.Dispose();
        }
        return 0;
    }

    private static WorkerReply Handle(WorkerRequest request, Dictionary<string, Document> open, CancellationToken limit)
    {
        switch (request.Op)
        {
            case "open":
            {
                var document = Document.Open(request.Path!, limit);
                try
                {
                    var described = Describe(document, request.MaxPages, limit);
                    if (described.Ok)
                    {
                        open[request.Document!] = document;
                        return described;
                    }
                    document.Dispose();
                    return described;
                }
                catch
                {
                    document.Dispose();
                    throw;
                }
            }
            case "close":
                if (open.Remove(request.Document!, out var closing)) closing.Dispose();
                return WorkerReply.Done();
            case "page":
            {
                using var file = File.Create(request.Output!);
                Images.WritePage(Find(open, request), request.Page - 1, request.Dpi, request.Width, file, limit);
                return WorkerReply.Done();
            }
            case "text":
                WriteJson(request.Output!, Find(open, request).GetPageText(request.Page - 1, limit));
                return WorkerReply.Done();
            case "text-all":
            {
                var document = Find(open, request);
                var pages = new List<PageText>();
                for (int page = 0, count = document.GetPageCount(limit); page < count; page++)
                {
                    pages.Add(document.GetPageText(page, limit));
                }
                WriteJson(request.Output!, new { pages });
                return WorkerReply.Done();
            }
            case "pdf":
                Find(open, request).ExportPdf(request.Output!, limit);
                return WorkerReply.Done();
            case "convert":
            {
                using var document = Document.Open(request.Path!, limit);
                var described = Describe(document, request.MaxPages, limit);
                if (!described.Ok)
                {
                    return described;
                }
                Convert(document, request, described.Pages, limit);
                return described;
            }
            default:
                return WorkerReply.Fail(500, $"The worker does not know \"{request.Op}\".");
        }
    }

    // Counting the pages lays the document out, which also tells which fonts it was drawn in instead of its own.
    private static WorkerReply Describe(Document document, int maxPages, CancellationToken limit)
    {
        var pages = document.GetPageCount(limit);
        if (maxPages > 0 && pages > maxPages)
        {
            return WorkerReply.Fail(413, string.Create(CultureInfo.InvariantCulture,
                $"The document has {pages:N0} pages; this service takes at most {maxPages:N0}."));
        }
        return new WorkerReply
        {
            Ok = true,
            Pages = pages,
            Kind = document.Kind.ToString(),
            Fonts = document.FontSubstitutions.Select(s => new FontInfo(s.Requested, s.Used)).ToArray(),
        };
    }

    private static void Convert(Document document, WorkerRequest request, int pages, CancellationToken limit)
    {
        if (request.To == "pdf")
        {
            document.ExportPdf(request.Output!, limit);
        }
        else if (request.Page > 0)
        {
            if (request.Page > pages)
            {
                throw new Refusal(404, string.Create(CultureInfo.InvariantCulture,
                    $"The document has {pages:N0} page{(pages == 1 ? "" : "s")}; there is no page {request.Page:N0}."));
            }
            using var file = File.Create(request.Output!);
            Images.WritePage(document, request.Page - 1, request.Dpi, request.Width, file, limit);
        }
        else
        {
            // Every page, in a ZIP: page-0001.png and on. PNG is compressed already, so the entries are stored.
            using var zip = new ZipArchive(File.Create(request.Output!), ZipArchiveMode.Create);
            var digits = Math.Max(4, pages.ToString(CultureInfo.InvariantCulture).Length);
            for (int page = 0; page < pages; page++)
            {
                limit.ThrowIfCancellationRequested();
                var name = $"page-{(page + 1).ToString(CultureInfo.InvariantCulture).PadLeft(digits, '0')}.png";
                using var entry = zip.CreateEntry(name, CompressionLevel.NoCompression).Open();
                Images.WritePage(document, page, request.Dpi, request.Width, entry, limit);
            }
        }
    }

    private static Document Find(Dictionary<string, Document> open, WorkerRequest request) =>
        open.TryGetValue(request.Document ?? "", out var document)
            ? document
            : throw new InvalidOperationException($"document {request.Document} is not open in this worker");

    private static void WriteJson<T>(string path, T value)
    {
        using var file = File.Create(path);
        JsonSerializer.Serialize(file, value, Protocol.Json);
    }
}
