// The viewer service: <comofficekit-viewer> sends it a document, and gets back each page as a PNG image and the whole
// document as PDF, which browsers show themselves; /embed shows a document in an iframe, by a link your server signs;
// /convert turns a file into a PDF or page images and keeps nothing. Its contract is api/openapi.yaml.
//
//   comofficekit-viewer-service --urls http://localhost:5000 [--AllowedOrigins https://app.example.com] [--Workers 4]
//
// The licence comes from COMOFFICEKIT_LICENSE_KEY (the key) or COMOFFICEKIT_LICENSE_FILE (a licence file).
//
//   POST   /documents?name=<file name>      the document as the request body; answers its id, pages, kind and fonts
//   GET    /documents/{id}                  the same, for a document already open
//   GET    /documents/{id}/pages/{n}?dpi=96 page n, counting from 1, as PNG; ?width= for a thumbnail
//   GET    /documents/{id}/pages/{n}/text   page n's text and where it is drawn, to lay over the image
//   GET    /documents/{id}/text             every page's text, for searching the document
//   GET    /documents/{id}/pdf              the document as PDF
//   DELETE /documents/{id}                  closes it and deletes the service's copy
//   POST   /convert?name=<file name>&to=pdf the file as PDF; to=png for its pages, one (&page=n) or all, in a ZIP
//   GET    /embed?document=<id>&token=<t>   a page that shows the document, for an iframe
//   GET    /healthz, /readyz                whether the service runs; whether it can take documents
//   GET    /comofficekit-viewer.js          the web component
//
// Settings, from the command line, the environment or appsettings.json:
//   AllowedOrigins          other origins whose pages may call the service, comma-separated; none by default
//   AllowCredentials        true to let those pages send cookies
//   ApiKeys                 keys your servers call with, comma-separated: with any, nothing is served without one,
//                           but a document's pages to a link signed for it
//   SigningKey              the secret your server signs links with (Access.cs says how); needs ApiKeys
//   EmbedAncestors          the sites that may show /embed in a frame, comma-separated; any by default
//   Workers                 worker processes, each drawing one document at a time; one a processor by default
//   MaxOpenDocuments        documents each worker keeps open, 8 by default; past it, the one used longest ago closes
//                           there, and opens again when asked for
//   MaxDocuments            documents the service holds, 1,000 by default; past it, the one used longest ago goes
//   DocumentIdleMinutes     a document nobody asks for in this long goes, 60 by default
//   TimeLimitSeconds        the longest one request may keep a worker, 60 by default
//   MaxPages                the most pages a document may have, 1,000 by default
//   FontDirectories         on Linux, folders of fonts searched before the system's, comma-separated
//   MaxDocumentBytes        the largest document accepted, 30,000,000 bytes by default
//   WorkingDirectory        where documents are kept while open; the temporary folder by default
//
// There is no sign-in of people: with no ApiKeys, put the service behind your own before it faces the internet.
using System.Globalization;
using ComOfficeKit.ViewerService;
using Microsoft.AspNetCore.Http.Features;

if (args is ["--worker", .. var workerArgs])
{
    return Worker.Run(workerArgs);
}
if (args is ["--health-check", .. var checkArgs])
{
    return await HealthCheck.Run(checkArgs);
}
if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("COMOFFICEKIT_LICENSE_KEY"))
    && string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("COMOFFICEKIT_LICENSE_FILE")))
{
    Console.Error.WriteLine("Set COMOFFICEKIT_LICENSE_KEY to your licence key, or COMOFFICEKIT_LICENSE_FILE to a licence file.");
    return 2;
}

var builder = WebApplication.CreateBuilder(new WebApplicationOptions
{
    Args = args,
    // Published, the page is beside the program; under dotnet run, in the project folder, the current one.
    ContentRootPath = Directory.Exists(Path.Combine(AppContext.BaseDirectory, "wwwroot")) ? AppContext.BaseDirectory : null,
});
ServiceSettings settings;
try
{
    settings = ServiceSettings.Read(builder.Configuration);
}
catch (Exception e) when (e is ArgumentException or InvalidOperationException)
{
    Console.Error.WriteLine(e.Message);
    return 2;
}
builder.WebHost.ConfigureKestrel(kestrel => kestrel.Limits.MaxRequestBodySize = settings.MaxDocumentBytes);
if (settings.AllowedOrigins.Length > 0)
{
    builder.Services.AddCors(cors => cors.AddDefaultPolicy(policy =>
    {
        policy.WithOrigins(settings.AllowedOrigins).WithMethods("GET", "POST", "DELETE")
              .WithHeaders("Content-Type", "Authorization").WithExposedHeaders("ComOfficeKit-Pages");
        if (settings.AllowCredentials)
        {
            policy.AllowCredentials();
        }
    }));
}
var app = builder.Build();

// A folder of the service's own, inside WorkingDirectory or the temporary folder, deleted when it stops: the copies of
// the documents it holds, the files it receives to convert, the answers on their way out, and a folder per worker.
var workRoot = Directory.CreateDirectory(
    Path.Combine(settings.WorkingDirectory ?? Path.GetTempPath(), $"comofficekit-viewer-{Guid.NewGuid():N}")).FullName;
var copies = Directory.CreateDirectory(Path.Combine(workRoot, "documents")).FullName;
var received = Directory.CreateDirectory(Path.Combine(workRoot, "received")).FullName;
var outputs = Directory.CreateDirectory(Path.Combine(workRoot, "outputs")).FullName;
var pool = new WorkerPool(settings, Directory.CreateDirectory(Path.Combine(workRoot, "workers")).FullName, app.Logger);
pool.Start();
var store = new DocumentStore(pool, settings, outputs);
var access = new Access(settings);

if (settings.AllowedOrigins.Length > 0)
{
    app.UseCors();
}
app.Use((context, next) =>
{
    context.Response.Headers.XContentTypeOptions = "nosniff";
    return next(context);
});
app.UseDefaultFiles();
app.UseStaticFiles();

var component = Path.Combine(AppContext.BaseDirectory, "comofficekit-viewer.js");
app.MapGet("/comofficekit-viewer.js", () => Results.File(component, "text/javascript; charset=utf-8"));

// The page for an iframe. Its script reads the document and the token from its own address, so the page is the same
// for every document; it may be framed by EmbedAncestors only, and sends no address on when a link is followed.
var embedPage = Path.Combine(AppContext.BaseDirectory, "embed", "embed.html");
var embedScript = Path.Combine(AppContext.BaseDirectory, "embed", "embed.js");
var embedPolicy = "default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self'; "
                  + $"connect-src 'self'; base-uri 'none'; form-action 'none'; frame-ancestors {settings.EmbedAncestors}";
app.MapGet("/embed", (HttpContext context) =>
{
    context.Response.Headers.ContentSecurityPolicy = embedPolicy;
    context.Response.Headers["Referrer-Policy"] = "no-referrer";
    context.Response.Headers.CacheControl = "no-cache";
    return Results.File(embedPage, "text/html; charset=utf-8");
});
app.MapGet("/embed.js", () => Results.File(embedScript, "text/javascript; charset=utf-8"));

// Liveness: the process answers. Readiness: a worker has the licence active and can take documents.
app.MapGet("/healthz", () => Results.Text("ok"));
app.MapGet("/readyz", () => pool.Readiness() is var readiness && readiness.Ready ? Results.Ok(readiness)
                                                                                : Results.Json(readiness, statusCode: 503));

app.MapPost("/documents", (HttpRequest request, string? name, CancellationToken aborted) => Respond.To(async () =>
{
    if (access.RequireKey(request) is { } refused) return refused;
    if (Formats.Extension(name) is not { } extension) return Formats.Refused;
    // The service names its copy itself: the name the browser sends gives the format, and nothing else.
    var id = Guid.NewGuid().ToString("N");
    var copy = Path.Combine(copies, id + extension);
    if (await Upload.Receive(request, copy, aborted) is { } failed) return failed;
    return await store.Open(id, copy, aborted);
}));

app.MapGet("/documents/{id}", (HttpRequest request, string id) =>
    access.MayRead(request, id) ?? (store.Find(id) is { Info: { } info } ? Results.Ok(info) : Results.NotFound()));

app.MapGet("/documents/{id}/pages/{page:int}", (HttpRequest request, string id, int page, double? dpi, int? width,
                                                CancellationToken aborted) => Respond.To(async () =>
{
    if (access.MayRead(request, id) is { } refused) return refused;
    if (store.Find(id) is not { Info: { } info } document || page < 1 || page > info.Pages) return Results.NotFound();
    return await store.Page(document, page, dpi ?? 96, width is { } w ? Math.Clamp(w, Images.MinWidth, Images.MaxWidth) : 0, aborted);
}));

// The text a page draws and where, in points (a point is dpi / 72 pixels of the page's image): what the component lays
// over the image so it can be selected and found.
app.MapGet("/documents/{id}/pages/{page:int}/text", (HttpRequest request, string id, int page, CancellationToken aborted) =>
    Respond.To(async () =>
    {
        if (access.MayRead(request, id) is { } refused) return refused;
        if (store.Find(id) is not { Info: { } info } document || page < 1 || page > info.Pages) return Results.NotFound();
        return await store.Text(document, page, aborted);
    }));

app.MapGet("/documents/{id}/text", (HttpRequest request, string id, CancellationToken aborted) => Respond.To(async () =>
{
    if (access.MayRead(request, id) is { } refused) return refused;
    return store.Find(id) is { } document ? await store.Text(document, 0, aborted) : Results.NotFound();
}));

app.MapGet("/documents/{id}/pdf", (HttpRequest request, string id, CancellationToken aborted) => Respond.To(async () =>
{
    if (access.MayRead(request, id) is { } refused) return refused;
    // No file name, so the browser shows it instead of saving it.
    return store.Find(id) is { } document ? await store.Pdf(document, aborted) : Results.NotFound();
}));

app.MapDelete("/documents/{id}", (HttpRequest request, string id) => Respond.To(async () =>
{
    if (access.RequireKey(request) is { } refused) return refused;
    if (store.Find(id) is not { } document) return Results.NotFound();
    await store.Forget(document);
    return Results.NoContent();
}));

// A file in, its PDF or its pages out, and nothing kept. The answer says how many pages the document has, in
// ComOfficeKit-Pages.
app.MapPost("/convert", (HttpRequest request, string? name, string? to, int? page, double? dpi, int? width,
                         CancellationToken aborted) => Respond.To(async () =>
{
    if (access.RequireKey(request) is { } refused) return refused;
    if (Formats.Extension(name) is not { } extension) return Formats.Refused;
    var target = (to ?? "pdf").ToLowerInvariant();
    if (target is not ("pdf" or "png"))
    {
        return Results.Problem("Ask for to=pdf, the document as PDF, or to=png, its pages as images.", statusCode: 400);
    }
    if (target == "pdf" && (page is not null || dpi is not null || width is not null))
    {
        return Results.Problem("page, dpi and width go with to=png.", statusCode: 400);
    }
    if (page is < 1)
    {
        return Results.Problem("Pages count from 1.", statusCode: 400);
    }
    var input = Path.Combine(received, Guid.NewGuid().ToString("N") + extension);
    if (await Upload.Receive(request, input, aborted) is { } failed) return failed;
    try
    {
        return await store.Convert(input, target, page ?? 0, dpi ?? 96,
                                   width is { } w ? Math.Clamp(w, Images.MinWidth, Images.MaxWidth) : 0,
                                   Formats.BaseName(name!), aborted);
    }
    finally
    {
        Files.Delete(input);
    }
}));

app.Lifetime.ApplicationStopping.Register(() => store.Dispose());
await app.RunAsync();
pool.Dispose();
try
{
    Directory.Delete(workRoot, recursive: true);
}
catch (Exception e) when (e is IOException or UnauthorizedAccessException)
{
    app.Logger.LogWarning("The service's folder, {Folder}, was not deleted: {Reason}", workRoot, e.Message);
}
return 0;

static class Respond
{
    // A refusal from deep in the service, answered with its status and reason.
    public static async Task<IResult> To(Func<Task<IResult>> work)
    {
        try
        {
            return await work();
        }
        catch (Refusal refusal)
        {
            return Results.Problem(refusal.Message, statusCode: refusal.Status);
        }
    }
}

static class Formats
{
    public static readonly IResult Refused =
        Results.Problem("Send a .docx, .odt, .xlsx, .xlsm, .pptx, .csv or .tsv file, with its name in ?name=.", statusCode: 400);

    /// <summary>The extension of a file name the service takes, in lower case; null for any other.</summary>
    public static string? Extension(string? name) =>
        Path.GetExtension(name ?? "").ToLowerInvariant() is var extension
        && extension is ".docx" or ".odt" or ".xlsx" or ".xlsm" or ".pptx" or ".csv" or ".tsv" ? extension : null;

    /// <summary>The name to give a converted file: the one sent, without its folder or extension.</summary>
    public static string BaseName(string name) =>
        Path.GetFileNameWithoutExtension(name.Replace('\\', '/').Split('/')[^1]) is { Length: > 0 } stem ? stem : "document";
}

static class Upload
{
    /// <summary>Writes the request's body to path: null once it is there, else the refusal to answer.</summary>
    public static async Task<IResult?> Receive(HttpRequest request, string path, CancellationToken aborted)
    {
        try
        {
            await using var file = File.Create(path);
            await request.Body.CopyToAsync(file, aborted);
            return null;
        }
        catch (BadHttpRequestException e) when (e.StatusCode == StatusCodes.Status413PayloadTooLarge)
        {
            // The server stops reading a body past its limit. Answered here, the page can say why, and the service's
            // log keeps no error for what is the sender's mistake.
            Files.Delete(path);
            var most = request.HttpContext.Features.Get<IHttpMaxRequestBodySizeFeature>()?.MaxRequestBodySize;
            return Results.Problem(most is { } bytes
                ? $"The document is larger than this service accepts: at most {bytes.ToString("N0", CultureInfo.InvariantCulture)} bytes."
                : "The document is larger than this service accepts.", statusCode: 413);
        }
        catch
        {
            Files.Delete(path);
            throw;
        }
    }
}

static class HealthCheck
{
    // For a container's health check: asks the service on this machine whether it is ready, and exits 0 if so. The
    // image's runtime has no curl. The address is the argument, or /readyz on the first of ASPNETCORE_HTTP_PORTS.
    public static async Task<int> Run(string[] args)
    {
        var port = (Environment.GetEnvironmentVariable("ASPNETCORE_HTTP_PORTS") ?? "8080").Split(';', ',')[0].Trim();
        var url = args.Length > 0 ? args[0] : $"http://127.0.0.1:{port}/readyz";
        using var client = new HttpClient { Timeout = TimeSpan.FromSeconds(5) };
        try
        {
            using var response = await client.GetAsync(url);
            return response.IsSuccessStatusCode ? 0 : 1;
        }
        catch (Exception e) when (e is HttpRequestException or TaskCanceledException or InvalidOperationException)
        {
            Console.Error.WriteLine($"{url}: {e.Message}");
            return 1;
        }
    }
}
