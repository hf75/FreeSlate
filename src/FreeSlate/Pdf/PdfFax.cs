using FreeSlate.Pdf;

namespace FreeSlate.Html;

// ISO 32000-1, 7.4.6. PDF shares the T.4 Huffman tables with TIFF, but can
// omit EOLs, combine EOLs with padding, and end a stream without a row count.
static partial class Fax
{
    internal readonly record struct FaxExtent(int Damaged, int Bytes, bool EndMarker, bool FirstTag, bool MixedRtcTags);

    public static byte[] DecodePdf(byte[] bytes, FaxParameters parameters, out FaxExtent extent,
        CancellationToken token = default) => DecodePdf(bytes, parameters, 0, 0, out extent, token);

    // Whitespace-delimited EI can be a sequence of valid run codes. Probe the
    // bit stream in place up to the image height and leave EI to the lexer.
    public static int InlineLength(byte[] bytes, int offset, int height, FaxParameters parameters)
    {
        try
        {
            DecodePdf(bytes, parameters, offset, height, out var extent);
            return extent.Bytes;
        }
        catch (InvalidDataException) { return -1; }
    }

    static byte[] DecodePdf(byte[] bytes, FaxParameters parameters, int offset, int inlineHeight,
        out FaxExtent extent, CancellationToken token = default)
    {
        var (width, rows, k, eol, align, endOfBlock, blackIsOne, tolerance) = parameters;
        if (width > 100000) throw new InvalidDataException("CCITT column limit.");
        if (width <= 0 || rows < 0 || tolerance < 0)
            throw new InvalidDataException("Invalid CCITT fax parameters.");
        if (!eol || k < 0) tolerance = 0;
        var bits = new PdfFaxBits(bytes, width, offset);
        var reference = new List<int>();
        var current = new List<int>();
        var line = inlineHeight == 0 ? new byte[(width + 7) / 8] : [];
        using var output = new MemoryStream();
        bool previousBad = false, expectMarkers = eol;
        bool endMarker = false, firstTag = true, mixedTags = true;
        int damaged = 0;
        for (int row = 0; endOfBlock || rows == 0 || row < rows; row++)
        {
            if ((row & 255) == 0) token.ThrowIfCancellationRequested();
            long start = bits.Position;
            if (inlineHeight != 0 && row >= inlineHeight)
            {
                if (align) bits.Align(expectMarkers);
                if (endOfBlock && bits.Eol() && bits.EndMarker(k, out _)) start = bits.Position;
                extent = new(damaged, (int)((start + 7) >> 3) - offset, false, firstTag, mixedTags);
                return [];
            }
            try
            {
                if (align) bits.Align(expectMarkers);
                if (bits.Exhausted) break;
                bool marker = bits.Eol();
                expectMarkers |= marker;
                start = bits.Position;
                if (marker && endOfBlock && bits.EndMarker(k, out bool tagged))
                {
                    mixedTags = k <= 0 || tagged;
                    endMarker = true;
                    break;
                }
                if (eol && !marker) throw new InvalidDataException("Missing CCITT end-of-line code.");
                bool oneDimensional = k == 0 || k > 0 && bits.ReadBit();
                if (row == 0 && k > 0) firstTag = oneDimensional;
                current.Clear();
                bits.Row(oneDimensional, reference, current);
                (reference, current) = (current, reference);
                previousBad = false;
            }
            catch (InvalidDataException) when (damaged < tolerance)
            {
                if (!bits.FindEol(start)) throw;
                if (previousBad) reference.Clear();
                previousBad = true;
                damaged++;
            }
            if (row >= 100000 || (long)(row + 1) * width > 100_000_000)
                throw new InvalidDataException("CCITT fax dimension limit exceeded.");
            if (inlineHeight != 0) continue;
            Array.Clear(line);
            for (int i = 0; i < reference.Count; i += 2)
            {
                int end = i + 1 < reference.Count ? reference[i + 1] : width;
                for (int x = reference[i]; x < end; x++)
                    line[x >> 3] |= (byte)(0x80 >> (x & 7));
            }
            if (!blackIsOne)
                for (int i = 0; i < line.Length; i++) line[i] ^= 255;
            output.Write(line);
        }
        extent = new(damaged, (int)((bits.Position + 7) >> 3) - offset, endMarker, firstTag, mixedTags);
        return output.ToArray();
    }

    sealed class PdfFaxBits(byte[] data, int width, int offset)
    {
        public long Position { get; private set; } = 8L * offset;
        long Left => data.Length * 8L - Position;
        public bool Exhausted => Left < 8 && Look(8) == 0;

        // Zero-fill the lookup window only. A matching code must be present
        // in full, even at the last byte of a filter chain.
        int Look(int count)
        {
            int i = (int)(Position >> 3);
            int word = i < data.Length ? data[i] << 16 : 0;
            if (i + 1 < data.Length) word |= data[i + 1] << 8;
            if (i + 2 < data.Length) word |= data[i + 2];
            return (word >> (24 - (int)(Position & 7) - count)) & ((1 << count) - 1);
        }

        void Skip(int count)
        {
            if (Left < count) throw new InvalidDataException("Truncated CCITT fax code.");
            Position += count;
        }

        public bool ReadBit()
        {
            bool bit = Look(1) != 0;
            Skip(1);
            return bit;
        }

        public void Align(bool expectMarker)
        {
            int padding = (int)(-Position & 7);
            if (padding == 0) return;
            // T.4 fill is also found before the EOL so its final 1 ends on
            // a byte boundary. In that case preserve all eleven leading 0s.
            if (expectMarker && Look(12) <= 1 && Look(12 + padding) > 1) return;
            if (Look(padding) != 0) throw new InvalidDataException("Invalid CCITT scan line padding.");
            Skip(padding);
        }

        public bool Eol()
        {
            if (Left < 12 || Look(12) > 1) return false;
            long start = Position;
            Position += 11;
            while (Left >= 8 && Look(8) == 0) Position += 8;
            while (Left > 0) if (ReadBit()) return true;
            Position = start;
            return false;
        }

        public bool FindEol(long start)
        {
            Position = start;
            while (Left >= 12 && Look(12) > 1) Position++;
            long marker = Position;
            if (!Eol()) return false;
            Position = marker;
            return true;
        }

        // First EOL already consumed. T.6 EOFB has two EOLs, T.4 RTC has
        // six, each followed by a 1 tag in mixed mode.
        public bool EndMarker(int k, out bool tagged)
        {
            long start = Position;
            tagged = k > 0 && Look(1) == 1;
            for (int i = 1; i < (k < 0 ? 2 : 6); i++)
                if (tagged && !ReadBit() || !Eol()) { Position = start; return false; }
            if (!tagged || ReadBit()) return true;
            Position = start;
            return false;
        }

        int EndOfRun(bool white, int x)
        {
            var table = white ? tables.Value.White : tables.Value.Black;
            int length;
            do
            {
                int entry = table[Look(Peek)];
                if (entry == 0) throw new InvalidDataException("Invalid CCITT run code.");
                Skip(entry & 15);
                length = entry >> 4;
                x += length;
                if (x > width) throw new InvalidDataException("CCITT run beyond end of line.");
            } while (length >= 64);
            return x;
        }

        public void Row(bool oneDimensional, List<int> reference, List<int> current)
        {
            bool white = true;
            int a0 = -1, first = 0, budget = 3 * width + 8;
            while (a0 < width)
            {
                if (--budget < 0) throw new InvalidDataException("Excessive CCITT changes.");
                int x = Math.Max(0, a0);
                int extensionBits = oneDimensional ? 12 : 10;
                if (Look(extensionBits) == 15)
                {
                    Skip(extensionBits);
                    a0 = Uncompressed(x, current, out white);
                    continue;
                }
                if (oneDimensional)
                {
                    a0 = EndOfRun(white, x);
                    Change(current, a0);
                    white = !white;
                    continue;
                }

                // a0 moves monotonically. Keep a cursor at the first possible
                // reference transition so checkerboard scans stay linear.
                while (first < reference.Count && reference[first] <= a0) first++;
                int index = first;
                if ((index % 2 == 0) != white) index++;
                int b1 = index < reference.Count ? reference[index] : width;
                int mode = Look(7);
                int delta;
                if (mode >= 64) { Skip(1); delta = 0; }
                else if (mode >= 32) { Skip(3); delta = (mode & 16) != 0 ? 1 : -1; }
                else if (mode >= 16) // Horizontal
                {
                    Skip(3);
                    int a1 = EndOfRun(white, x);
                    a0 = EndOfRun(!white, a1);
                    Change(current, a1);
                    Change(current, a0);
                    continue;
                }
                else if (mode >= 8) // Pass
                {
                    Skip(4);
                    a0 = index + 1 < reference.Count ? reference[index + 1] : width;
                    continue;
                }
                else if (mode >= 4) { Skip(6); delta = (mode & 2) != 0 ? 2 : -2; }
                else if (mode >= 2) { Skip(7); delta = (mode & 1) != 0 ? 3 : -3; }
                else throw new InvalidDataException("Invalid CCITT two-dimensional mode.");
                int next = b1 + delta;
                if (next <= a0 || next > width) throw new InvalidDataException("Invalid CCITT vertical offset.");
                a0 = next;
                Change(current, a0);
                white = !white;
            }
        }

        // ITU-T T.4 table 5. A group of five whites has no trailing black.
        // The exit code contributes up to four whites and sets the next run.
        int Uncompressed(int x, List<int> current, out bool white)
        {
            void Put(bool light, int count)
            {
                if (count == 0) return;
                if ((current.Count % 2 == 0) != light) Change(current, x);
                x += count;
                if (x > width) throw new InvalidDataException("CCITT literal beyond end of line.");
            }
            while (true)
            {
                int zeros = 0;
                while (!ReadBit())
                    if (++zeros > 10) throw new InvalidDataException("Invalid CCITT literal.");
                if (zeros >= 6)
                {
                    Put(true, zeros - 6);
                    white = !ReadBit();
                    if ((current.Count % 2 == 0) != white) Change(current, x);
                    return x;
                }
                Put(true, zeros);
                if (zeros != 5) Put(false, 1);
            }
        }
    }
}
