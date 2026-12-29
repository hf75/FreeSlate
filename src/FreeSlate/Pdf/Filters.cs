using System.IO.Compression;

namespace FreeSlate.Pdf;

// ISO 32000-1, 7.4. Filters run in dictionary order, each with its own parameters.
sealed partial class PdfFile
{
    Dictionary<Dict, byte[]> decoded = [];
    Dictionary<Dict, byte[]> compressedImages = [];

    // Keep an encoded terminal image only for the image consumer. A stream
    // requested as bytes must traverse the whole chain, even if a different
    // owner previously used those bytes as a pass-through image.
    public byte[] Decode(Dict stream) => DecodeCore(stream, false);

    internal byte[] DecodeImage(Dict stream)
    {
        var filter = FilterNames(stream);
        string last = Name(filter is object?[] items ? items.LastOrDefault() : filter);
        return DecodeCore(stream, last is "DCTDecode" or "DCT" or "JPXDecode" or "JBIG2Decode");
    }

    // One of many parts of a task that goes over a whole document. It gets the budget of a document for itself, and
    // what was decoded for it is forgotten afterwards.
    internal IDisposable Part()
    {
        var part = new DecodedPart(this, decoded, compressedImages, remaining);
        (decoded, compressedImages, remaining) = ([], [], Budget);
        return part;
    }

    sealed class DecodedPart(PdfFile file, Dictionary<Dict, byte[]> decoded, Dictionary<Dict, byte[]> images, long remaining) : IDisposable
    {
        public void Dispose() => (file.decoded, file.compressedImages, file.remaining) = (decoded, images, remaining);
    }

    byte[] DecodeCore(Dict stream, bool retainCodec, bool bypassCache = false)
    {
        if (stream.OpenEmbedded != null)
            throw new UnauthorizedAccessException("A recipient certificate is required for this embedded file.");
        var cache = retainCodec ? compressedImages : decoded;
        if (!bypassCache && cache.TryGetValue(stream, out var cached)) return cached;
        if (decoding.Count >= 64) throw new InvalidDataException("PDF stream dependency limit.");
        if (!decoding.Add(stream)) throw FilterError("7.3.8.2","StreamDependency","Cyclic stream data dependency.");
        int? saved = diagnostics?.ObjectNumber;
        try
        {
            if (diagnostics != null)
            {
                diagnostics.ObjectNumber = stream.Number ?? saved;
                checkedFilterData.Add(stream);
            }
            // EFOpen grants from private handlers authorize exactly one
            // operation. Never cache their plaintext or bypass the next event.
            if (stream.OpenPrivateEmbedded is { } open)
                return DecodeFilters(stream,open(),retainCodec);
            bool fresh = bypassCache || stream.Get("F") != null && Reacquire(stream);
            var result = DecodeSource(stream, retainCodec, fresh);
            return fresh ? result : cache[stream] = result;
        }
        finally
        {
            decoding.Remove(stream);
            if (diagnostics != null) diagnostics.ObjectNumber = saved;
        }
    }

    internal byte[] OpenAttachment(Dict stream, System.Security.Cryptography.X509Certificates.X509Certificate2 recipient)
    {
        if (stream.OpenEmbedded == null || Resolve(stream.Get("F")) != null) return Decode(stream).ToArray();
        byte[] source = stream.OpenEmbedded(recipient);
        Charge(source.Length);
        return DecodeFilters(stream, source);
    }

    byte[] DecodeFilters(Dict stream, byte[]? opened = null, bool retainCodec = false)
    {
        var bytes = opened ?? stream.Stream ?? throw new InvalidDataException("A PDF stream was expected.");
        var filter = FilterNames(stream);
        var parms = FilterOptions(stream);
        object?[] filters = filter as object?[] ?? (filter == null ? [] : [filter]);
        if (filters.Length > 16) throw new InvalidDataException("PDF filter chain limit exceeded.");
        for (int i = 0; i < filters.Length; i++)
        {
            diagnostics?.Cancellation.ThrowIfCancellationRequested();
            var p = Dictionary(parms is object?[] a ? a.ElementAtOrDefault(i) : parms) ?? new();
            int Param(string key, int fallback = 0) => (int)Num(p.Get(key), fallback);
            var name = Name(filters[i]);
            switch (name)
            {
                case "ASCIIHexDecode" or "AHx":
                    if (Validating)
                    {
                        int marker = bytes.AsSpan().IndexOf((byte)'>');
                        CheckFilterEnd("7.4.2", "ASCIIHex", marker, 1, bytes.Length);
                    }
                    try { bytes = Lexer.Unhex(bytes); }
                    catch (InvalidDataException ex)
                    {
                        Violation("7.4.2", "ASCIIHexDigit", ex.Message);
                        throw;
                    }
                    break;
                case "ASCII85Decode" or "A85": bytes = Base85(bytes); break;
                case "RunLengthDecode" or "RL": bytes = Runs(bytes); break;
                case "FlateDecode" or "Fl" or "LZWDecode" or "LZW":
                    if (Validating) CheckPredictorParameters(name, p);
                    bytes = name is "FlateDecode" or "Fl" ? Inflate(bytes) : Lzw(bytes, Param("EarlyChange", 1));
                    if (Param("Predictor", 1) is > 1 and var predictor)
                        bytes = Predict(bytes, predictor, Param("Colors", 1), Param("Columns", 1), Param("BitsPerComponent", 8));
                    break;
                case "CCITTFaxDecode" or "CCF":
                    bytes = DecodeFax(bytes, p);
                    break;
                case "DCTDecode" or "DCT" or "JPXDecode" or "JBIG2Decode":
                    if (!retainCodec || i != filters.Length - 1)
                        bytes = ExpandImageFilter(bytes, name, p);
                    break;
                case "Crypt" when i == 0 && (stream.CryptProcessed || Name(p.Get("Name"), "Identity") == "Identity"): break;
                default:
                    // Keep the diagnostic report free of arbitrary private
                    // names. A local render error can identify a short,
                    // printable filter name to help locate a damaged page.
                    string details=!Validating && name.Length is > 0 and <= 96 &&
                        name.All(c => c is >= '!' and <= '~') ? $"PDF filter /{name}" :
                        "Unsupported or unauthorized PDF stream filter.";
                    if (!Validating && name is not ("" or "Crypt") && UnknownFeature is { } notify)
                    {
                        notify("Filter");
                        throw new PdfUnknownFilterException(details);
                    }
                    throw new NotSupportedException(details);
            }
            if (!Validating || name is not ("ASCII85Decode" or "A85" or "RunLengthDecode" or "RL" or
                "FlateDecode" or "Fl" or "LZWDecode" or "LZW"))
                Charge(bytes.Length);
        }
        return bytes;
    }

    // The diagnostic pass also visits unused streams. Debit expansions as
    // they happen so a bad trailer cannot discard the work from the budget.
    void Reserve(long length, int count)
    {
        if (diagnostics != null)
        {
            Charge(count);
            if ((length >> 16) != ((length + count) >> 16)) diagnostics.Cancellation.ThrowIfCancellationRequested();
        }
        if (length + count > Limit) throw new InvalidDataException("Decoded PDF stream size limit exceeded.");
    }

    byte[] Inflate(byte[] data)
    {
        using var source = Validating ? new PdfCheckedZlibSource(data) : new MemoryStream(data, writable: false);
        using var input = new ZLibStream(source, CompressionMode.Decompress);
        using var output = new MemoryStream();
        Span<byte> buffer = stackalloc byte[8192];
        int n;
        while (true)
        {
            try { n = input.Read(buffer); }
            catch (InvalidDataException)
            {
                Violation("7.4.4", "FlateData", "Invalid or incomplete zlib stream or incorrect checksum.");
                throw;
            }
            if (n == 0) break;
            Reserve(output.Length, n);
            output.Write(buffer[..n]);
        }
        if (Validating && source.Position < source.Length)
            Violation("7.3.8.2", "FilterTrailingData", "Unexpected data after Flate stream.");
        return output.ToArray();
    }

    byte[] Base85(byte[] bytes)
    {
        if (Validating)
        {
            int marker = bytes.AsSpan().IndexOf((byte)'~');
            if (marker >= 0 && (marker + 1 == bytes.Length || bytes[marker+1] != '>'))
                Violation("7.4.3", "ASCII85EOD", "Expected > immediately after ~.");
            else CheckFilterEnd("7.4.3", "ASCII85", marker, 2, bytes.Length);
        }
        using var output = new MemoryStream();
        long value = 0;
        int n = 0;
        void Write(int count)
        {
            if (value > uint.MaxValue) throw FilterError("7.4.3", "ASCII85Tuple", "Bad ASCII85 tuple.");
            Reserve(output.Length, count);
            for (int j = 0; j < count; j++) output.WriteByte((byte)(value >> (24 - 8 * j)));
            value = n = 0;
        }
        foreach (var b in bytes)
        {
            if (Lexer.Space(b)) continue;
            if (b == '~') break;
            if (b == 'z' && n == 0) { Write(4); continue; }
            if (b is < 33 or > 117) throw FilterError("7.4.3", "ASCII85Digit", "Bad ASCII85 digit.");
            value = value * 85 + b - 33;
            if (++n == 5)
            {
                if (value==0) Violation("7.4.3","ASCII85Zero","A full zero tuple must be encoded as z.");
                Write(4);
            }
        }
        if (n == 1) throw FilterError("7.4.3", "ASCII85Tuple", "Short ASCII85 tuple.");
        if (n > 1)
        {
            for (int i = n; i < 5; i++) value = value * 85 + 84;
            Write(n - 1);
        }
        return output.ToArray();
    }

    byte[] Runs(byte[] data)
    {
        using var output = new MemoryStream();
        int i = 0;
        while (i < data.Length && data[i] != 128)
        {
            int b = data[i++], n = b < 128 ? b + 1 : 257 - b;
            Reserve(output.Length, n);
            if (data.Length - i < (b < 128 ? n : 1)) throw FilterError("7.4.5", "RunLengthData", "Truncated run.");
            if (b < 128) { output.Write(data, i, n); i += n; }
            else { for (int j = 0; j < n; j++) output.WriteByte(data[i]); i++; }
        }
        if (Validating) CheckFilterEnd("7.4.5", "RunLength", i == data.Length ? -1 : i, 1, data.Length);
        return output.ToArray();
    }

    // Locate the packed EOD code, without expanding a second copy of the samples.
    // A byte-aligned " EI " sequence in the payload is not an operator.
    internal static int InlineLzwLength(ReadOnlySpan<byte> input, int early)
    {
        int bits = 9, next = 258;
        bool havePrevious = false;
        long pos = 0;
        while (pos + bits <= input.Length * 8L)
        {
            int code = LzwCode(input, ref pos, bits);
            if (code == 257) return (int)((pos + 7) / 8);
            if (code == 256) { bits = 9; next = 258; havePrevious = false; continue; }
            if (code > next || code == next && !havePrevious) return -1;
            if (havePrevious && next < 4096)
            {
                next++;
                if (bits < 12 && next + early == 1 << bits) bits++;
            }
            havePrevious = true;
        }
        return -1;
    }

    static int LzwCode(ReadOnlySpan<byte> input, ref long pos, int bits)
    {
        int offset = (int)(pos >> 3), shift = (int)(pos & 7);
        int word = (input[offset] << 16) | (input[offset + 1] << 8);
        if (bits + shift > 16) word |= input[offset + 2];
        pos += bits;
        return (word >> (24 - shift - bits)) & ((1 << bits) - 1);
    }

    byte[] Lzw(byte[] input, int early)
    {
        using var output = new MemoryStream();
        var codes = new byte[4096][];
        for (int i = 0; i < 256; i++) codes[i] = [(byte)i];
        int bits = 9, next = 258;
        long pos = 0;
        bool ended = false;
        byte[]? last = null;
        while (pos + bits <= input.Length * 8L)
        {
            int code = LzwCode(input, ref pos, bits);
            if ((pos & 65535) < bits) diagnostics?.Cancellation.ThrowIfCancellationRequested();
            if (Validating && pos == 9 && code != 256)
                Violation("7.4.4.2", "LZWInitialClear", "The first LZW code must be a clear-table code.");
            if (code == 257) { ended = true; break; }
            if (code == 256) { bits = 9; next = 258; last = null; continue; }
            if (Validating && next == 4096)
                Violation("7.4.4.2", "LZWTableFull", "The full LZW table was not cleared.");
            if (code > next || code == next && last == null)
                throw FilterError("7.4.4.2", "LZWCode", "Bad LZW code.");
            byte[] current = code < next ? codes[code] : [.. last!, last![0]];
            Reserve(output.Length, current.Length);
            output.Write(current);
            if (last != null && next < 4096)
            {
                codes[next++] = [.. last, current[0]];
                if (bits < 12 && next + early == 1 << bits) bits++;
            }
            last = current;
        }
        if (Validating)
        {
            int end = (int)((pos + 7) / 8);
            CheckFilterEnd("7.4.4.2", "LZW", ended ? end : -1, 0, input.Length);
            int padding = (int)((-pos) & 7);
            if (ended && padding != 0 && (input[end-1] & ((1 << padding) - 1)) != 0)
                Violation("7.4.4.2", "LZWPadding", "LZW bits following EOD in the last byte must be zero.");
        }
        return output.ToArray();
    }

    byte[] Predict(byte[] data, int predictor, int colors, int columns, int bits)
    {
        if (colors > 32 || columns > 1_000_000)
            throw new InvalidDataException("PDF predictor processing limit exceeded.");
        if (bits is not (1 or 2 or 4 or 8 or 16) || colors < 1 || columns < 1)
            throw new InvalidDataException("Bad predictor parameters.");
        int stride = (colors * columns * bits + 7) / 8, pixel = (bits * colors + 7) / 8;
        if (predictor == 2)
        {
            if (Validating && data.Length % stride != 0)
                Violation("7.4.4.4", "PredictorRows", "Incomplete TIFF predictor row.");
            for (int row = 0; row <= data.Length - stride; row += stride)
                for (int s = colors; s < colors * columns; s++)
                {
                    if ((s & 65535) == 0 || s == colors && (row & 65535) < stride) diagnostics?.Cancellation.ThrowIfCancellationRequested();
                    int sample = Sample(data, row, s, bits) + Sample(data, row, s - colors, bits);
                    int at = row + s * bits / 8;
                    if (bits == 16) { data[at] = (byte)(sample >> 8); data[at + 1] = (byte)sample; }
                    else
                    {
                        int shift = 8 - bits - s * bits % 8, mask = ((1 << bits) - 1) << shift;
                        data[at] = (byte)((data[at] & ~mask) | (sample << shift & mask));
                    }
                }
            return data;
        }
        if (predictor is < 10 or > 15 || data.Length % (stride + 1) != 0)
            throw FilterError("7.4.4.4", "PredictorRows", "Invalid predictor rows.");
        int to = 0;
        for (int row = 0; row < data.Length; row += stride + 1)
            for (int x = 0, filter = data[row]; x < stride; x++, to++)
            {
                if ((to & 65535) == 0) diagnostics?.Cancellation.ThrowIfCancellationRequested();
                int a = x < pixel ? 0 : data[to - pixel], b = row == 0 ? 0 : data[to - stride];
                int c = row == 0 || x < pixel ? 0 : data[to - stride - pixel];
                int pa = Math.Abs(b - c), pb = Math.Abs(a - c), pc = Math.Abs(a + b - 2 * c);
                int prediction = filter switch
                {
                    0 => 0, 1 => a, 2 => b, 3 => (a + b) / 2,
                    4 => pa <= pb && pa <= pc ? a : pb <= pc ? b : c,
                    _ => throw FilterError("7.4.4.4", "PredictorTag", "Bad PNG row filter.")
                };
                data[to] = (byte)(data[row + x + 1] + prediction);
            }
        return data[..to];
    }

    public static int Sample(byte[] data, int row, int i, int bits)
    {
        if (bits == 16) return data[row + i * 2] * 256 + data[row + i * 2 + 1];
        return data[row + i * bits / 8] >> (8 - bits - i * bits % 8) & ((1 << bits) - 1);
    }
}
