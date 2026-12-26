// What the service and its worker processes say to each other: one JSON object a line, the service's requests on the
// worker's standard input and the worker's answers on its standard output. A worker takes one request at a time; a
// "cancel" line may come while it works. Pages, PDFs and text go into files the service names, never down the pipe.
using System.Text.Json;

namespace ComOfficeKit.ViewerService;

sealed class WorkerRequest
{
    public long Id { get; set; }
    /// <summary>open, close, page, text, text-all, pdf, convert, or cancel.</summary>
    public string Op { get; set; } = "";
    /// <summary>The service's id of an open document.</summary>
    public string? Document { get; set; }
    /// <summary>The document's file, to open or convert.</summary>
    public string? Path { get; set; }
    /// <summary>Where to write the answer: a PNG, a PDF, a ZIP of PNGs or JSON.</summary>
    public string? Output { get; set; }
    /// <summary>For convert: pdf or png.</summary>
    public string? To { get; set; }
    /// <summary>From 1; 0 for every page.</summary>
    public int Page { get; set; }
    public double Dpi { get; set; }
    /// <summary>A page's width in pixels, in place of a dpi; 0 for none.</summary>
    public int Width { get; set; }
    /// <summary>The most pages a document may have; 0 for no limit.</summary>
    public int MaxPages { get; set; }
}

sealed class WorkerReply
{
    /// <summary>The request's, or 0 for the line a worker writes once it is ready, or could not be.</summary>
    public long Id { get; set; }
    public bool Ok { get; set; }
    public bool Ready { get; set; }
    /// <summary>The HTTP status to answer with, when not Ok.</summary>
    public int Status { get; set; }
    public string? Detail { get; set; }
    public int Pages { get; set; }
    public string? Kind { get; set; }
    public FontInfo[]? Fonts { get; set; }

    public static WorkerReply Done() => new() { Ok = true };

    public static WorkerReply Fail(int status, string detail) => new() { Status = status, Detail = detail };
}

/// <summary>What the service says about an open document.</summary>
sealed record DocumentInfo(string Id, int Pages, string Kind, IReadOnlyList<FontInfo> Fonts);

/// <summary>A font the document asked for, and the one it was drawn in instead.</summary>
sealed record FontInfo(string Requested, string Used);

/// <summary>A request the service refuses, with the status and the reason to answer with.</summary>
sealed class Refusal(int status, string detail) : Exception(detail)
{
    public int Status { get; } = status;
}

static class Protocol
{
    public static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web);
}
