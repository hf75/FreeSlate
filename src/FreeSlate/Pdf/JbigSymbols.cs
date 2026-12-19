using System.Numerics;

namespace FreeSlate.Pdf;

internal static partial class Jbig2
{
    sealed record Symbols(Bitmap[] Exported, byte[] Generic, byte[] Refine);

    enum Field { DH, DW, Size, AI, EX, FS, DS, DT, IT, RI, RDW, RDH, RDX, RDY, RSize }

    // One segment shares adaptive contexts, including nested aggregate symbols.
    sealed class Codes(Input data, int count, object[] refs)
    {
        readonly int bits = count <= 1 ? 0 : BitOperations.Log2((uint)count - 1) + 1;
        readonly Dictionary<Field, byte[]> numbers = [];
        readonly Dictionary<Field, Huffman> tables = [];
        int custom;
        public Arithmetic? Arith;
        public Huffman? Ids;
        byte[]? idContexts;

        public void Set(Field field, string choices, int index = 0)
        {
            char table = choices[index];
            if (table == '-') throw Invalid();
            if (table == '*')
            {
                while (custom < refs.Length && refs[custom] is not Huffman) custom++;
                if (custom == refs.Length) throw Invalid();
                var selected = (Huffman)refs[custom++];
                if (selected.OutOfBand != (field is Field.DW or Field.DS)) throw Invalid();
                tables[field] = selected;
            }
            else tables[field] = standard[table - 'A'];
        }

        public void CheckTables()
        {
            for (; custom < refs.Length; custom++)
                if (refs[custom] is Huffman) throw Invalid();
        }

        public int? Read(Field field)
        {
            if (Arith == null) return tables[field].Read(data);
            if (!numbers.TryGetValue(field, out byte[]? cx)) numbers[field] = cx = new byte[512];
            return Arith.Integer(cx);
        }

        public int Required(Field field) => Read(field) ?? throw Invalid();
        public int Value(Field field, int length) => Arith == null ? data.Bits(length) : Required(field);

        public Bitmap Symbol(List<Bitmap> symbols)
        {
            int id = Arith != null ? Arith.Id(idContexts ??= new byte[1 << bits])
                : Ids != null ? Ids.Read(data) ?? throw Invalid() : data.Bits(Math.Max(bits, 1));
            return (uint)id < (uint)symbols.Count ? symbols[id] : throw Invalid();
        }

        public Arithmetic Refinement()
        {
            if (Arith != null) return Arith;
            int size = Required(Field.RSize);
            data.Align();
            return new Arithmetic(data.Take(size));
        }
    }

    sealed partial class Decoder
    {
        List<Bitmap> Imports(object[] refs, int added)
        {
            long count = added;
            foreach (var item in refs.OfType<Symbols>()) count += item.Exported.Length;
            if (added < 0 || count > 524288) throw Invalid();
            Charge(16384L + 32 * count);
            var symbols = new List<Bitmap>((int)count);
            foreach (var item in refs.OfType<Symbols>()) symbols.AddRange(item.Exported);
            return symbols;
        }

        Symbols Dictionary(Input data, object[] refs)
        {
            int flags = data.Word(), template = flags >> 10 & 3, rt = flags >> 12 & 1;
            bool huffman = (flags & 1) != 0, aggregate = (flags & 2) != 0;
            var offsets = huffman ? [] : Template(template, Adaptive(data, template == 0 ? 4 : 1));
            var at = Adaptive(data, aggregate && rt == 0 ? 2 : 0);
            int exported = data.Int(), added = data.Int();
            var symbols = Imports(refs, added);
            int total = symbols.Count + added;
            if ((uint)exported > (uint)total) throw Invalid();

            var codes = new Codes(data, total, refs);
            if (huffman)
            {
                codes.Set(Field.DH, "DE-*", flags >> 2 & 3);
                codes.Set(Field.DW, "BC-*", flags >> 4 & 3);
                codes.Set(Field.Size, "A*", flags >> 6 & 1);
                codes.Set(Field.AI, "A*", flags >> 7 & 1);
                codes.Set(Field.EX, "A");
                if (aggregate) TextTables(codes, 0x1540); // Table 17
            }
            else codes.Arith = new Arithmetic(data);

            codes.CheckTables();
            byte[] generic = aggregate || huffman ? [] : Contexts(GenericSize(template));
            byte[] refine = aggregate ? Contexts(RefineSize(rt)) : [];
            if ((flags & 256) != 0)
            {
                var old = refs.OfType<Symbols>().LastOrDefault() ?? throw Invalid();
                if (generic.Length != old.Generic.Length || refine.Length != old.Refine.Length) throw Invalid();
                old.Generic.CopyTo(generic, 0);
                old.Refine.CopyTo(refine, 0);
            }

            // §6.5.5. Width deltas reset at each height class. In the direct
            // Huffman variant, one collective bitmap supplies the whole class.
            var widths = new List<int>();
            int height = 0;
            while (symbols.Count < total)
            {
                height = checked(height + codes.Required(Field.DH));
                int width = 0, sum = 0, first = symbols.Count;
                widths.Clear();
                while (codes.Read(Field.DW) is int dw)
                {
                    if (symbols.Count + widths.Count >= total) throw Invalid();
                    width = checked(width + dw);
                    if (width <= 0) throw Invalid();
                    if (huffman && !aggregate)
                    {
                        sum = checked(sum + width);
                        widths.Add(width);
                        continue;
                    }
                    var bitmap = Allocate(width, height);
                    if (!aggregate) Generic(bitmap, codes.Arith!, generic, template, offsets);
                    else
                    {
                        int n = codes.Required(Field.AI);
                        multipleAggregation |= n != 1;
                        if (n == 1)
                        {
                            var reference = codes.Symbol(symbols);
                            int dx = codes.Required(Field.RDX), dy = codes.Required(Field.RDY);
                            Refine(bitmap, reference, dx, dy, codes.Refinement(), refine, at);
                        }
                        else if (n > 1) DrawText(bitmap, codes, symbols, n, 0x12, refine, at);
                        else throw Invalid();
                    }
                    symbols.Add(bitmap);
                }
                if (widths.Count != 0)
                {
                    int size = codes.Required(Field.Size);
                    data.Align();
                    var collective = Allocate(sum, height);
                    int length = size == 0 ? ((sum + 7) / 8) * height : size;
                    Mmr(data.Take(length), collective, size == 0);
                    int x = 0;
                    foreach (int w in widths)
                    {
                        symbols.Add(Slice(collective, x, w));
                        x += w;
                    }
                }
                if (first == symbols.Count) throw Invalid();
            }

            // §6.5.10. Alternating runs, starting with symbols to omit.
            var output = new Bitmap[exported];
            int pos = 0, written = 0, runs = 0;
            while (pos < total)
            {
                if (++runs > 2 * total + 1) throw Invalid();
                int run = codes.Required(Field.EX);
                if ((uint)run > (uint)(total - pos)) throw Invalid();
                if ((runs & 1) == 0)
                {
                    if (run > exported - written) throw Invalid();
                    symbols.CopyTo(pos, output, written, run);
                    written += run;
                }
                pos += run;
            }
            if (written != exported) throw Invalid();
            return (flags & 512) != 0 ? new(output, generic, refine) : new(output, [], []);
        }

        static void TextTables(Codes codes, int flags)
        {
            codes.Set(Field.FS, "FG-*", flags & 3);
            codes.Set(Field.DS, "HIJ*", flags >> 2 & 3);
            codes.Set(Field.DT, "KLM*", flags >> 4 & 3);
            codes.Set(Field.RDW, "NO-*", flags >> 6 & 3);
            codes.Set(Field.RDH, "NO-*", flags >> 8 & 3);
            codes.Set(Field.RDX, "NO-*", flags >> 10 & 3);
            codes.Set(Field.RDY, "NO-*", flags >> 12 & 3);
            codes.Set(Field.RSize, "A*", flags >> 14 & 1);
        }

        void TextRegion(Input data, object[] refs, Bitmap image)
        {
            int flags = data.Word(), rt = flags >> 15;
            bool huffman = (flags & 1) != 0, refine = (flags & 2) != 0;
            int tables = huffman ? data.Word() : 0;
            var at = Adaptive(data, refine && rt == 0 ? 2 : 0);
            int count = data.Int();
            var symbols = Imports(refs, 0);
            var codes = new Codes(data, symbols.Count, refs);
            if (huffman)
            {
                TextTables(codes, tables);
                codes.Ids = IdTable(data, symbols.Count);
            }
            else codes.Arith = new Arithmetic(data);
            codes.CheckTables();
            DrawText(image, codes, symbols, count, flags, refine ? Contexts(RefineSize(rt)) : [], at);
        }

        void DrawText(Bitmap image, Codes codes, List<Bitmap> symbols, int count, int flags, byte[] contexts, Offset[] at)
        {
            if (count < 0 || count > 5_000_000) throw Invalid();
            Charge(0, 64L * count);
            int log = flags >> 2 & 3, strips = 1 << log, op = flags >> 7 & 3, offset = (flags << 17) >> 27;
            bool transpose = (flags & 64) != 0, right = (flags & 32) != 0, bottom = (flags & 16) == 0;
            if ((flags & 512) != 0) Array.Fill(image.Pixels, (byte)1);
            checked
            {
                int strip = -codes.Required(Field.DT) * strips, first = 0;
                while (count != 0)
                {
                    strip += codes.Required(Field.DT) * strips;
                    first += codes.Required(Field.FS);
                    int s = first;
                    while (true)
                    {
                        if (count-- == 0) throw Invalid();
                        int t = strip + (log == 0 ? 0 : codes.Value(Field.IT, log));
                        var symbol = codes.Symbol(symbols);
                        if ((flags & 2) != 0 && codes.Value(Field.RI, 1) != 0)
                        {
                            int dw = codes.Required(Field.RDW), dh = codes.Required(Field.RDH);
                            int dx = (dw >> 1) + codes.Required(Field.RDX), dy = (dh >> 1) + codes.Required(Field.RDY);
                            var refined = Allocate(symbol.Width + dw, symbol.Height + dh);
                            Refine(refined, symbol, dx, dy, codes.Refinement(), contexts, at);
                            symbol = refined;
                        }
                        // Along S, advancing before placing a far corner is
                        // equivalent to placing the near corner then advancing.
                        int x = transpose ? t - (right ? symbol.Width - 1 : 0) : s;
                        int y = transpose ? s : t - (bottom ? symbol.Height - 1 : 0);
                        Paste(image, symbol, x, y, op);
                        if (codes.Read(Field.DS) is not int delta) break;
                        s += (transpose ? symbol.Height : symbol.Width) - 1 + delta + offset;
                    }
                }
            }
        }
    }
}
