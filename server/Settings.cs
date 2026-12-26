// The service's settings, from the command line, the environment or appsettings.json, checked once as it starts.
using System.Text.RegularExpressions;

namespace ComOfficeKit.ViewerService;

sealed partial record ServiceSettings
{
    public required string[] AllowedOrigins { get; init; }
    public required bool AllowCredentials { get; init; }
    public required string[] ApiKeys { get; init; }
    public required string? SigningKey { get; init; }
    public required string EmbedAncestors { get; init; }
    public required int Workers { get; init; }
    public required int MaxOpenDocuments { get; init; }
    public required int MaxDocuments { get; init; }
    public required TimeSpan DocumentIdle { get; init; }
    public required TimeSpan TimeLimit { get; init; }
    public required int MaxPages { get; init; }
    public required long MaxDocumentBytes { get; init; }
    public required string[] FontDirectories { get; init; }
    public required string? WorkingDirectory { get; init; }

    /// <summary>The settings, or the reason they cannot be used, as ArgumentException's message.</summary>
    public static ServiceSettings Read(IConfiguration configuration)
    {
        string[] List(string name) => (configuration[name] ?? "")
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        int Count(string name, int otherwise)
        {
            var value = configuration.GetValue(name, otherwise);
            return value >= 1 ? value : throw new ArgumentException($"{name} must be 1 or more (was {value}).");
        }

        var keys = List("ApiKeys");
        if (keys.Any(key => key.Length < 16))
        {
            throw new ArgumentException("Each of ApiKeys must be at least 16 characters.");
        }
        var signing = configuration["SigningKey"] is { Length: > 0 } s ? s : null;
        if (signing is not null && signing.Length < 32)
        {
            throw new ArgumentException("SigningKey must be at least 32 characters.");
        }
        if (signing is not null && keys.Length == 0)
        {
            throw new ArgumentException("SigningKey needs ApiKeys: a signed link guards nothing while anyone may call the service.");
        }
        var ancestors = List("EmbedAncestors");
        if (ancestors.FirstOrDefault(a => !Ancestor().IsMatch(a)) is { } wrong)
        {
            throw new ArgumentException($"EmbedAncestors takes origins such as https://app.example.com, 'self' or *; \"{wrong}\" is not one.");
        }
        var fonts = List("FontDirectories");
        if (fonts.Length > 0 && OperatingSystem.IsWindows())
        {
            throw new ArgumentException("FontDirectories is for Linux: on Windows the engine draws with the system's fonts.");
        }
        return new ServiceSettings
        {
            AllowedOrigins = List("AllowedOrigins"),
            AllowCredentials = configuration.GetValue<bool>("AllowCredentials"),
            ApiKeys = keys,
            SigningKey = signing,
            EmbedAncestors = ancestors.Length == 0 ? "*" : string.Join(' ', ancestors),
            Workers = Count("Workers", Environment.ProcessorCount),
            MaxOpenDocuments = Count("MaxOpenDocuments", 8),
            MaxDocuments = Count("MaxDocuments", 1000),
            DocumentIdle = TimeSpan.FromMinutes(Count("DocumentIdleMinutes", 60)),
            TimeLimit = TimeSpan.FromSeconds(Count("TimeLimitSeconds", 60)),
            MaxPages = Count("MaxPages", 1000),
            // Also under the name the README gave before, which the web server does not apply by itself.
            MaxDocumentBytes = configuration.GetValue("MaxDocumentBytes",
                configuration.GetValue("Kestrel:Limits:MaxRequestBodySize", 30_000_000L)) is var bytes and >= 1
                ? bytes : throw new ArgumentException("MaxDocumentBytes must be 1 or more."),
            FontDirectories = fonts.Select(Path.GetFullPath).ToArray(),
            WorkingDirectory = configuration["WorkingDirectory"] is { Length: > 0 } folder ? folder : null,
        };
    }

    // An origin, a wildcard host, 'self' or *: what may follow frame-ancestors, and nothing that could end the header.
    [GeneratedRegex(@"^(\*|'self'|'none'|https?://(\*\.)?[A-Za-z0-9.-]+(:[0-9]{1,5})?)$")]
    private static partial Regex Ancestor();
}
