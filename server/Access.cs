// Who may call the service. With no ApiKeys, anyone who can reach it, as before: put it behind your own sign-in.
// With ApiKeys, your server calls it with a key, as `Authorization: Bearer <key>`, and a browser shows a document
// with a link your server signs:
//
//   token     = <expires>.<signature>
//   expires   = when the link stops working, in seconds since 1970-01-01 UTC
//   signature = base64url, without padding, of HMAC-SHA256(key: SigningKey as UTF-8, message: "<document>.<expires>")
//   the link  = /embed?document=<document>&token=<token>
//
// A token lets its bearer read that one document until it expires: its pages, its text and its PDF. It does not
// open, convert or close anything. The browser never holds a key.
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace ComOfficeKit.ViewerService;

sealed class Access
{
    private readonly byte[][] keys;
    private readonly byte[]? signingKey;

    public Access(ServiceSettings settings)
    {
        keys = settings.ApiKeys.Select(key => SHA256.HashData(Encoding.UTF8.GetBytes(key))).ToArray();
        signingKey = settings.SigningKey is { Length: > 0 } signing ? Encoding.UTF8.GetBytes(signing) : null;
    }

    /// <summary>True when the service takes requests from anyone.</summary>
    public bool Open => keys.Length == 0;

    /// <summary>Null when the request may open, convert or close; otherwise the refusal to answer.</summary>
    public IResult? RequireKey(HttpRequest request) =>
        Open || HasKey(request) ? null : Refuse(401, "This service needs an API key: send it as Authorization: Bearer <key>.");

    /// <summary>Null when the request may read the document: with a key, or a token signed for it.</summary>
    public IResult? MayRead(HttpRequest request, string document)
    {
        if (Open || HasKey(request))
        {
            return null;
        }
        var token = request.Query["token"].ToString();
        if (token.Length == 0)
        {
            return Refuse(401, "This service needs an API key, or a link signed for the document.");
        }
        return Check(document, token);
    }

    private bool HasKey(HttpRequest request)
    {
        var header = request.Headers.Authorization.ToString();
        if (!header.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }
        // Compared as hashes, in fixed time, so neither a key's length nor its first letters show in how long a
        // refusal takes.
        var given = SHA256.HashData(Encoding.UTF8.GetBytes(header["Bearer ".Length..].Trim()));
        var found = false;
        foreach (var key in keys)
        {
            found |= CryptographicOperations.FixedTimeEquals(given, key);
        }
        return found;
    }

    private IResult? Check(string document, string token)
    {
        if (signingKey is null)
        {
            return Refuse(401, "This service signs no links.");
        }
        var dot = token.IndexOf('.');
        if (dot <= 0 || !long.TryParse(token.AsSpan(0, dot), NumberStyles.None, CultureInfo.InvariantCulture, out var expires)
            || FromBase64Url(token[(dot + 1)..]) is not { } signature)
        {
            return Refuse(403, "This link is not one this service signed.");
        }
        var expected = HMACSHA256.HashData(signingKey,
            Encoding.UTF8.GetBytes($"{document}.{expires.ToString(CultureInfo.InvariantCulture)}"));
        if (!CryptographicOperations.FixedTimeEquals(expected, signature))
        {
            return Refuse(403, "This link is not one this service signed, or not for this document.");
        }
        if (DateTimeOffset.UtcNow.ToUnixTimeSeconds() > expires)
        {
            var when = DateTimeOffset.FromUnixTimeSeconds(Math.Min(expires, 253402300799));
            return Refuse(403, $"This link expired at {when.UtcDateTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)} UTC.");
        }
        return null;
    }

    private static byte[]? FromBase64Url(string text)
    {
        if (text.Length is 0 or > 128 || text.Any(c => !(char.IsAsciiLetterOrDigit(c) || c is '-' or '_')))
        {
            return null;
        }
        var padded = text.Replace('-', '+').Replace('_', '/') + new string('=', (4 - text.Length % 4) % 4);
        try
        {
            return Convert.FromBase64String(padded);
        }
        catch (FormatException)
        {
            return null;
        }
    }

    private static IResult Refuse(int status, string detail) => new Refused(Results.Problem(detail, statusCode: status), status);

    // A 401 says how to authenticate.
    private sealed class Refused(IResult inner, int status) : IResult
    {
        public Task ExecuteAsync(HttpContext context)
        {
            if (status == 401)
            {
                context.Response.Headers.WWWAuthenticate = "Bearer";
            }
            return inner.ExecuteAsync(context);
        }
    }
}
