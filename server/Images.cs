// A page as PNG: drawn at a number of dots per inch, or made a number of pixels wide, as a thumbnail is. The engine
// draws from 24 dpi, and a slide 256 pixels wide is about 19, so a page asked for by width is drawn at twice the dpi
// it needs, or more, and made smaller here, each pixel the average of the ones it covers.
using System.Buffers.Binary;
using System.IO.Compression;
using ComOfficeKit;

namespace ComOfficeKit.ViewerService;

static class Images
{
    public const double MinDpi = 24, MaxDpi = 300;
    public const int MinWidth = 16, MaxWidth = 2048;

    public static void WritePage(Document document, int index, double dpi, int width, Stream destination,
                                 CancellationToken limit)
    {
        if (width <= 0)
        {
            document.RenderPage(index, Math.Clamp(dpi, MinDpi, MaxDpi), limit).SavePng(destination);
            return;
        }
        // The page's size in points, from its text, which the engine gives without drawing it.
        var size = document.GetPageText(index, limit);
        var needed = width * 72.0 / Math.Max(size.Width, 1);
        // The engine draws at most 16,384 pixels a side, and at most 600 dpi.
        var most = Math.Min(600, 16384 * 72.0 / Math.Max(Math.Max(size.Width, size.Height), 1));
        var image = document.RenderPage(index, Math.Clamp(needed * 2, MinDpi, Math.Max(MinDpi, most)), limit);
        if (image.Width <= width)
        {
            image.SavePng(destination);
            return;
        }
        var height = Math.Max(1, (int)Math.Round(image.Height * (double)width / image.Width));
        var pixels = Shrink(image.Pixels.Span, image.Width, image.Height, image.Stride, width, height);
        Png.WriteOpaqueBgra(destination, pixels, width, height);
    }

    // Each pixel of the smaller image the average of the source pixels its area covers, a pixel it covers in part
    // weighed by how much: along the rows first, then down the columns. BGRA, opaque, so alpha is 255 throughout.
    private static byte[] Shrink(ReadOnlySpan<byte> source, int width, int height, int stride, int toWidth, int toHeight)
    {
        var columns = Spans(width, toWidth);
        var rows = Spans(height, toHeight);
        var narrowed = new float[height * toWidth * 3];
        for (int y = 0; y < height; y++)
        {
            var row = source.Slice(y * stride, width * 4);
            for (int x = 0; x < toWidth; x++)
            {
                var (first, weights) = columns[x];
                float b = 0, g = 0, r = 0;
                for (int k = 0; k < weights.Length; k++)
                {
                    int at = (first + k) * 4;
                    b += weights[k] * row[at];
                    g += weights[k] * row[at + 1];
                    r += weights[k] * row[at + 2];
                }
                int to = (y * toWidth + x) * 3;
                narrowed[to] = b;
                narrowed[to + 1] = g;
                narrowed[to + 2] = r;
            }
        }
        var result = new byte[toWidth * toHeight * 4];
        for (int y = 0; y < toHeight; y++)
        {
            var (first, weights) = rows[y];
            for (int x = 0; x < toWidth; x++)
            {
                float b = 0, g = 0, r = 0;
                for (int k = 0; k < weights.Length; k++)
                {
                    int at = ((first + k) * toWidth + x) * 3;
                    b += weights[k] * narrowed[at];
                    g += weights[k] * narrowed[at + 1];
                    r += weights[k] * narrowed[at + 2];
                }
                int to = (y * toWidth + x) * 4;
                result[to] = (byte)Math.Clamp((int)MathF.Round(b), 0, 255);
                result[to + 1] = (byte)Math.Clamp((int)MathF.Round(g), 0, 255);
                result[to + 2] = (byte)Math.Clamp((int)MathF.Round(r), 0, 255);
                result[to + 3] = 255;
            }
        }
        return result;
    }

    // For each of `to` pixels along a line of `from`: the first source pixel it covers, and how much each one counts.
    private static (int First, float[] Weights)[] Spans(int from, int to)
    {
        var scale = (double)from / to;
        var spans = new (int, float[])[to];
        for (int i = 0; i < to; i++)
        {
            double start = i * scale, end = Math.Min(from, (i + 1) * scale);
            int first = (int)Math.Floor(start), last = Math.Max(first, (int)Math.Ceiling(end) - 1);
            var weights = new float[last - first + 1];
            for (int s = first; s <= last; s++)
            {
                weights[s - first] = (float)((Math.Min(end, s + 1) - Math.Max(start, s)) / (end - start));
            }
            spans[i] = (first, weights);
        }
        return spans;
    }
}

// A PNG of opaque BGRA pixels, written as 8-bit RGB: the signature, IHDR, one IDAT of zlib data and IEND, each row
// filtered with Paeth (the PNG specification, second edition).
static class Png
{
    private static readonly uint[] Crc = MakeCrcTable();

    public static void WriteOpaqueBgra(Stream destination, ReadOnlySpan<byte> bgra, int width, int height)
    {
        destination.Write([0x89, (byte)'P', (byte)'N', (byte)'G', 0x0D, 0x0A, 0x1A, 0x0A]);
        var header = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(header, width);
        BinaryPrimitives.WriteInt32BigEndian(header.AsSpan(4), height);
        header[8] = 8;  // bits a channel
        header[9] = 2;  // RGB
        Chunk(destination, "IHDR"u8, header);
        Chunk(destination, "IDAT"u8, Deflate(bgra, width, height));
        Chunk(destination, "IEND"u8, []);
        destination.Flush();
    }

    private static byte[] Deflate(ReadOnlySpan<byte> bgra, int width, int height)
    {
        int bytes = width * 3;
        var above = new byte[bytes];
        var row = new byte[bytes];
        var line = new byte[bytes + 1];
        line[0] = 4;  // Paeth
        using var data = new MemoryStream();
        using (var zlib = new ZLibStream(data, CompressionLevel.Optimal, leaveOpen: true))
        {
            for (int y = 0; y < height; y++)
            {
                var pixels = bgra.Slice(y * width * 4, width * 4);
                for (int x = 0; x < width; x++)
                {
                    row[x * 3] = pixels[x * 4 + 2];
                    row[x * 3 + 1] = pixels[x * 4 + 1];
                    row[x * 3 + 2] = pixels[x * 4];
                }
                for (int i = 0; i < bytes; i++)
                {
                    int left = i >= 3 ? row[i - 3] : 0, up = above[i], upLeft = i >= 3 ? above[i - 3] : 0;
                    int guess = left + up - upLeft;
                    int toLeft = Math.Abs(guess - left), toUp = Math.Abs(guess - up), toUpLeft = Math.Abs(guess - upLeft);
                    int predicted = toLeft <= toUp && toLeft <= toUpLeft ? left : toUp <= toUpLeft ? up : upLeft;
                    line[i + 1] = (byte)(row[i] - predicted);
                }
                zlib.Write(line);
                (above, row) = (row, above);
            }
        }
        return data.ToArray();
    }

    private static void Chunk(Stream destination, ReadOnlySpan<byte> type, ReadOnlySpan<byte> data)
    {
        Span<byte> number = stackalloc byte[4];
        BinaryPrimitives.WriteInt32BigEndian(number, data.Length);
        destination.Write(number);
        destination.Write(type);
        destination.Write(data);
        uint crc = 0xFFFFFFFF;
        foreach (var b in type) crc = Crc[(crc ^ b) & 0xFF] ^ (crc >> 8);
        foreach (var b in data) crc = Crc[(crc ^ b) & 0xFF] ^ (crc >> 8);
        BinaryPrimitives.WriteUInt32BigEndian(number, crc ^ 0xFFFFFFFF);
        destination.Write(number);
    }

    private static uint[] MakeCrcTable()
    {
        var table = new uint[256];
        for (uint n = 0; n < 256; n++)
        {
            uint c = n;
            for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320 ^ (c >> 1) : c >> 1;
            table[n] = c;
        }
        return table;
    }
}
