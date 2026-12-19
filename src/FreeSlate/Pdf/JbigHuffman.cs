namespace FreeSlate.Pdf;

internal static partial class Jbig2
{
    // Annex B. Extra = -32 denotes the lower range, null denotes out of band.
    readonly record struct Row(int Prefix, int Extra, long? Start);

    sealed class Huffman
    {
        readonly Dictionary<ulong, Row> codes = [];
        readonly int max;
        public bool OutOfBand { get; }

        public Huffman(params Row[] rows)
        {
            ulong prefix = 0;
            foreach (var row in rows.Where(r => r.Prefix > 0).OrderBy(r => r.Prefix))
            {
                if (row.Prefix > 32) throw Invalid();
                OutOfBand |= row.Start == null;
                prefix <<= row.Prefix - max;
                max = row.Prefix;
                ulong marker = 1UL << max;
                if (prefix >= marker) throw Invalid();
                codes.Add(marker | prefix++, row);
            }
        }

        // Use the canonical prefixes for the same Annex B tables in both
        // directions. An out-of-band value has no range bits.
        public void Write(Output output,int? value)
        {
            foreach (var (prefix,row) in codes)
            {
                if (row.Start.HasValue!=value.HasValue) continue;
                long delta=(value??0)-(row.Start??0);
                if (row.Extra<0) delta=-delta;
                int extra=Math.Abs(row.Extra);
                if (delta<0 || delta>=(1L<<extra)) continue;
                output.Put((int)prefix,row.Prefix);
                output.Put((int)delta,extra);
                return;
            }
            throw Invalid();
        }

        public int? Read(Input data)
        {
            ulong code = 1;
            for (int i = 0; i < max; i++)
            {
                code = (code << 1) | (uint)data.Bits(1);
                if (!codes.TryGetValue(code, out var row)) continue;
                if (row.Start is not long start) return null;
                long delta = (uint)data.Bits(Math.Abs(row.Extra));
                return checked((int)(row.Extra < 0 ? start - delta : start + delta));
            }
            throw Invalid();
        }
    }

    sealed partial class Decoder
    {
        Huffman CustomTable(Input input)
        {
            int flags = input.Byte(), p = (flags >> 1 & 7) + 1, r = (flags >> 4 & 7) + 1;
            long low = input.Int(), high = input.Int();
            if (low >= high) throw Invalid();
            var rows = new List<Row>();
            for (long start = low; start < high;)
            {
                if (rows.Count >= 65536) throw Invalid();
                int length = input.Bits(p), bits = input.Bits(r);
                if (bits > 32) throw Invalid();
                rows.Add(new(length, bits, start));
                start += 1L << bits;
            }
            rows.Add(new(input.Bits(p), -32, low - 1));
            rows.Add(new(input.Bits(p), 32, high));
            if ((flags & 1) != 0) rows.Add(new(input.Bits(p), 0, null));
            Charge(192L * rows.Count);
            return new Huffman(rows.ToArray());
        }

        Huffman IdTable(Input input, int count)
        {
            // §7.4.3.1.7. Read the run-code alphabet first, then the symbol alphabet.
            Charge(192L * count + 8192);
            Row[] lengths = new Row[35], ids = new Row[count];
            for (int i = 0; i < lengths.Length; i++) lengths[i] = new(input.Bits(4), 0, i);
            var runs = new Huffman(lengths);
            int previous = 0, pos = 0;
            while (pos < count)
            {
                int code = runs.Read(input) ?? throw Invalid();
                int n = code switch
                {
                    32 => input.Bits(2) + 3,
                    33 => input.Bits(3) + 3,
                    34 => input.Bits(7) + 11,
                    _ => 1
                };
                if (n > count - pos) throw Invalid();
                previous = code switch { 32 => previous, 33 or 34 => 0, _ => code };
                for (int i = 0; i < n; i++, pos++) ids[pos] = new(previous, 0, pos);
            }
            input.Align();
            return new Huffman(ids);
        }
    }

    // Standard tables B.1–B.15 in the order of the specification.
    static readonly Huffman[] standard =
    [
        // A
        new(new(1, 4, 0), new(2, 8, 16), new(3, 16, 272), new(3, 32, 65808)),
        // B
        new(new(1, 0, 0), new(2, 0, 1), new(3, 0, 2), new(4, 3, 3),
            new(5, 6, 11), new(6, 32, 75), new(6, 0, null)),
        // C
        new(new(8, 8, -256), new(1, 0, 0), new(2, 0, 1), new(3, 0, 2),
            new(4, 3, 3), new(5, 6, 11), new(8, -32, -257), new(7, 32, 75),
            new(6, 0, null)),
        // D
        new(new(1, 0, 1), new(2, 0, 2), new(3, 0, 3), new(4, 3, 4),
            new(5, 6, 12), new(5, 32, 76)),
        // E
        new(new(7, 8, -255), new(1, 0, 1), new(2, 0, 2), new(3, 0, 3),
            new(4, 3, 4), new(5, 6, 12), new(7, -32, -256), new(6, 32, 76)),
        // F
        new(new(5, 10, -2048), new(4, 9, -1024), new(4, 8, -512), new(4, 7, -256),
            new(5, 6, -128), new(5, 5, -64), new(4, 5, -32), new(2, 7, 0),
            new(3, 7, 128), new(3, 8, 256), new(4, 9, 512), new(4, 10, 1024),
            new(6, -32, -2049), new(6, 32, 2048)),
        // G
        new(new(4, 9, -1024), new(3, 8, -512), new(4, 7, -256), new(5, 6, -128),
            new(5, 5, -64), new(4, 5, -32), new(4, 5, 0), new(5, 5, 32),
            new(5, 6, 64), new(4, 7, 128), new(3, 8, 256), new(3, 9, 512),
            new(3, 10, 1024), new(5, -32, -1025), new(5, 32, 2048)),
        // H
        new(new(8, 3, -15), new(9, 1, -7), new(8, 1, -5), new(9, 0, -3),
            new(7, 0, -2), new(4, 0, -1), new(2, 1, 0), new(5, 0, 2),
            new(6, 0, 3), new(3, 4, 4), new(6, 1, 20), new(4, 4, 22),
            new(4, 5, 38), new(5, 6, 70), new(5, 7, 134), new(6, 7, 262),
            new(7, 8, 390), new(6, 10, 646), new(9, -32, -16), new(9, 32, 1670),
            new(2, 0, null)),
        // I
        new(new(8, 4, -31), new(9, 2, -15), new(8, 2, -11), new(9, 1, -7),
            new(7, 1, -5), new(4, 1, -3), new(3, 1, -1), new(3, 1, 1),
            new(5, 1, 3), new(6, 1, 5), new(3, 5, 7), new(6, 2, 39),
            new(4, 5, 43), new(4, 6, 75), new(5, 7, 139), new(5, 8, 267),
            new(6, 8, 523), new(7, 9, 779), new(6, 11, 1291), new(9, -32, -32),
            new(9, 32, 3339), new(2, 0, null)),
        // J
        new(new(7, 4, -21), new(8, 0, -5), new(7, 0, -4), new(5, 0, -3),
            new(2, 2, -2), new(5, 0, 2), new(6, 0, 3), new(7, 0, 4),
            new(8, 0, 5), new(2, 6, 6), new(5, 5, 70), new(6, 5, 102),
            new(6, 6, 134), new(6, 7, 198), new(6, 8, 326), new(6, 9, 582),
            new(6, 10, 1094), new(7, 11, 2118), new(8, -32, -22), new(8, 32, 4166),
            new(2, 0, null)),
        // K
        new(new(1, 0, 1), new(2, 1, 2), new(4, 0, 4), new(4, 1, 5),
            new(5, 1, 7), new(5, 2, 9), new(6, 2, 13), new(7, 2, 17),
            new(7, 3, 21), new(7, 4, 29), new(7, 5, 45), new(7, 6, 77),
            new(7, 32, 141)),
        // L
        new(new(1, 0, 1), new(2, 0, 2), new(3, 1, 3), new(5, 0, 5),
            new(5, 1, 6), new(6, 1, 8), new(7, 0, 10), new(7, 1, 11),
            new(7, 2, 13), new(7, 3, 17), new(7, 4, 25), new(8, 5, 41),
            new(8, 32, 73)),
        // M
        new(new(1, 0, 1), new(3, 0, 2), new(4, 0, 3), new(5, 0, 4),
            new(4, 1, 5), new(3, 3, 7), new(6, 1, 15), new(6, 2, 17),
            new(6, 3, 21), new(6, 4, 29), new(6, 5, 45), new(7, 6, 77),
            new(7, 32, 141)),
        // N
        new(new(3, 0, -2), new(3, 0, -1), new(1, 0, 0), new(3, 0, 1),
            new(3, 0, 2)),
        // O
        new(new(7, 4, -24), new(6, 2, -8), new(5, 1, -4), new(4, 0, -2),
            new(3, 0, -1), new(1, 0, 0), new(3, 0, 1), new(4, 0, 2),
            new(5, 1, 3), new(6, 2, 5), new(7, 4, 9), new(7, -32, -25),
            new(7, 32, 25)),
    ];
}
