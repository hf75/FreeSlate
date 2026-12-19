namespace FreeSlate.Pdf;

internal static partial class Jbig2
{
    readonly record struct Offset(int X, int Y);

    static Offset[] Adaptive(Input input, int count)
    {
        var offsets = new Offset[count];
        for (int i = 0; i < count; i++) offsets[i] = new(input.Signed(), input.Signed());
        return offsets;
    }

    // §6.2.5. Context bits in reading order, with adaptive pixels in their nominal slots.
    static Offset[] Template(int index, Offset[] at) => index switch
    {
        // T.88 Amendment 2, Fig. 3(b). Twelve of the sixteen slots can move.
        0 when at.Length == 12 => [at[10], at[3], at[1], at[4], at[8],
              at[11], at[2], new(-1,-1), new(0,-1), new(1,-1), at[5], at[9],
              at[7], at[6], at[0], new(-1,0)],
        0 => [at[3], new(-1,-2), new(0,-2), new(1,-2), at[2],
              at[1], new(-2,-1), new(-1,-1), new(0,-1), new(1,-1), new(2,-1), at[0],
              new(-4,0), new(-3,0), new(-2,0), new(-1,0)],
        1 => [new(-1,-2), new(0,-2), new(1,-2), new(2,-2),
              new(-2,-1), new(-1,-1), new(0,-1), new(1,-1), new(2,-1), at[0],
              new(-3,0), new(-2,0), new(-1,0)],
        2 => [new(-1,-2), new(0,-2), new(1,-2),
              new(-2,-1), new(-1,-1), new(0,-1), new(1,-1), at[0], new(-2,0), new(-1,0)],
        _ => [new(-3,-1), new(-2,-1), new(-1,-1), new(0,-1), new(1,-1), at[0],
              new(-4,0), new(-3,0), new(-2,0), new(-1,0)]
    };

    static int AdaptiveCount(int coding)
    {
        if ((coding & 16) != 0) return (coding & 7) == 0 ? 12 : throw Invalid();
        return (coding & 1) != 0 ? 0 : (coding & 6) == 0 ? 4 : 1;
    }

    sealed partial class Decoder
    {
        byte[] Contexts(int size)
        {
            Charge(size);
            return new byte[size];
        }

        static int GenericSize(int template) => template switch { 0 => 65536, 1 => 8192, _ => 1024 };
        static int RefineSize(int template) => template == 0 ? 8192 : 1024;

        void GenericRegion(Input data, Bitmap image)
        {
            int flags = data.Byte(), template = flags >> 1 & 3;
            int count = AdaptiveCount(flags);
            if ((flags & 1) != 0) { Mmr(data, image); return; }
            var offsets = Template(template, Adaptive(data, count));
            Generic(image, new Arithmetic(data), Contexts(GenericSize(template)), template, offsets, (flags & 8) != 0);
        }

        static void Generic(Bitmap image, Arithmetic arith, byte[] contexts, int template, Offset[] offsets,
            bool typical = false, Bitmap? skip = null)
        {
            int ltp = 0, stride = image.Width;
            int sltp = template switch { 0 => 0x9b25, 1 => 0x795, 2 => 0xe5, _ => 0x195 };
            for (int y = 0; y < image.Height; y++)
            {
                if (typical) ltp ^= arith.Bit(contexts, sltp);
                if (ltp != 0)
                {
                    if (y != 0) Array.Copy(image.Pixels, (y - 1) * stride, image.Pixels, y * stride, stride);
                    continue;
                }
                for (int x = 0; x < stride; x++)
                {
                    if (skip != null && skip.Pixels[y * stride + x] != 0) continue;
                    int context = 0;
                    foreach (var p in offsets)
                        context = (context << 1) | image.At(x + p.X, y + p.Y);
                    image.Pixels[y * stride + x] = (byte)arith.Bit(contexts, context);
                }
            }
        }

        void Mmr(Input data, Bitmap image, bool raw = false)
        {
            int stride = (image.Width + 7) / 8;
            if (data.Rest.IsEmpty) throw Invalid();
            Charge((long)stride * image.Height + data.Rest.Length);
            ReadOnlySpan<byte> packed = raw ? data.Rest : Html.Fax.Decode(data.Rest, image.Width, image.Height, 4, 0);
            if (packed.Length < stride * image.Height) throw Invalid();
            for (int row = 0; row < image.Height; row++)
                for (int x = 0; x < image.Width; x++)
                    image.Pixels[row * image.Width + x] = (byte)(packed[row * stride + (x >> 3)] >> (7 - (x & 7)) & 1);
        }

        void RefinementRegion(Input input, object[] refs, Bitmap image, int x, int y)
        {
            int flags = input.Byte(), template = flags & 1;
            var at = Adaptive(input, template == 0 ? 2 : 0);
            Bitmap reference;
            if (refs.Length == 0)
            {
                reference = Allocate(image.Width, image.Height);
                Paste(reference, page, checked(-x), checked(-y), 4);
            }
            else reference = refs is [Bitmap bitmap] ? bitmap : throw Invalid();
            Refine(image, reference, 0, 0, new Arithmetic(input), Contexts(RefineSize(template)), at, (flags & 2) != 0);
        }

        // §6.3. The first adaptive pixel is in the output, the second is in the reference.
        static void Refine(Bitmap image, Bitmap reference, int dx, int dy, Arithmetic arith, byte[] contexts,
            Offset[] at, bool typical = false)
        {
            bool small = at.Length == 0;
            int ltp = 0;
            for (int y = 0; y < image.Height; y++)
            {
                // §6.3.5.6, Figures 14 and 15. Only the reference centre is set.
                if (typical) ltp ^= arith.Bit(contexts, small ? 0x8 : 0x10);
                for (int x = 0; x < image.Width; x++)
                {
                    int u = x - dx, v = y - dy, i = y * image.Width + x;
                    int center = reference.At(u, v);
                    if (ltp != 0)
                    {
                        bool uniform = true;
                        for (int j = -1; j <= 1 && uniform; j++)
                            for (int k = -1; k <= 1; k++)
                                if (center != reference.At(u + k, v + j)) uniform = false;
                        if (uniform) { image.Pixels[i] = (byte)center; continue; }
                    }
                    int context = small ? image.At(x - 1, y - 1) : image.At(x + at[0].X, y + at[0].Y);
                    context = (context << 3) | (image.At(x, y - 1) << 2) | (image.At(x + 1, y - 1) << 1) | image.At(x - 1, y);
                    if (small) context = (context << 1) | reference.At(u, v - 1);
                    else
                    {
                        context = (context << 3) | (reference.At(u + at[1].X, v + at[1].Y) << 2)
                            | (reference.At(u, v - 1) << 1) | reference.At(u + 1, v - 1);
                    }
                    context = (context << 3) | (reference.At(u - 1, v) << 2) | (center << 1) | reference.At(u + 1, v);
                    if (!small) context = (context << 1) | reference.At(u - 1, v + 1);
                    context = (context << 2) | (reference.At(u, v + 1) << 1) | reference.At(u + 1, v + 1);
                    image.Pixels[i] = (byte)arith.Bit(contexts, context);
                }
            }
        }

        Bitmap[] Patterns(Input data)
        {
            int flags = data.Byte(), w = data.Byte(), h = data.Byte(), count = checked(data.Int() + 1);
            if (count is <= 0 or > 65536) throw Invalid();
            var collective = Allocate(checked(w * count), h);
            if ((flags & 1) != 0) Mmr(data, collective);
            else
            {
                int template = flags >> 1 & 3;
                var offsets = Template(template, [new(-w, 0), new(-3,-1), new(2,-2), new(-2,-2)]);
                Generic(collective, new Arithmetic(data), Contexts(GenericSize(template)), template, offsets);
            }
            Bitmap[] patterns = new Bitmap[count];
            for (int i = 0; i < count; i++) patterns[i] = Slice(collective, i * w, w);
            return patterns;
        }

        // §6.6 and Annex C. The grid has 8 fractional bits. Each Gray-coded
        // bit plane is XORed with the next more significant binary bit plane.
        void Halftone(Input data, object[] refs, Bitmap image)
        {
            if (refs is not [Bitmap[] patterns]) throw Invalid();
            int flags = data.Byte(), op = flags >> 4 & 7, template = flags >> 1 & 3;
            bool mmr = (flags & 1) != 0;
            int w = data.Int(), h = data.Int(), gx = data.Int(), gy = data.Int(), rx = data.Word(), ry = data.Word();
            int pw = patterns[0].Width, ph = patterns[0].Height;
            if ((flags & 128) != 0) Array.Fill(image.Pixels, (byte)1);
            if (w <= 0 || h <= 0 || (long)w * h > 16_000_000) throw Invalid();
            (int x, int y) Position(long m, long n) =>
                ((int)((gx + m * ry + n * rx) >> 8), (int)((gy + m * rx - n * ry) >> 8));

            Bitmap? skip = null;
            if ((flags & 8) != 0)
            {
                skip = Allocate(w, h);
                for (int m = 0; m < h; m++)
                    for (int n = 0; n < w; n++)
                    {
                        var (x, y) = Position(m, n);
                        if (x + pw <= 0 || y + ph <= 0 || x >= image.Width || y >= image.Height)
                            skip.Pixels[m * w + n] = 1;
                    }
            }
            Charge(4L * w * h);
            int[] values = new int[w * h];
            var arith = mmr ? null : new Arithmetic(data);
            var contexts = Contexts(GenericSize(template));
            var offsets = Template(template, [new(template <= 1 ? 3 : 2, -1), new(-3,-1), new(2,-2), new(-2,-2)]);
            for (int bit = 1; bit < patterns.Length; bit <<= 1)
            {
                var plane = Allocate(w, h);
                if (arith == null) Mmr(Plane(data), plane);
                else Generic(plane, arith, contexts, template, offsets, false, skip);
                for (int i = 0; i < values.Length; i++)
                    values[i] = (values[i] << 1) | ((values[i] & 1) ^ plane.Pixels[i]);
            }
            for (int m = 0; m < h; m++)
                for (int n = 0; n < w; n++)
                {
                    var (x, y) = Position(m, n);
                    int id = values[m * w + n];
                    if (id >= patterns.Length) throw Invalid();
                    Paste(image, patterns[id], x, y, op);
                }
        }

        static Input Plane(Input data)
        {
            // §6.2.6. MMR planes are delimited by a 24-bit EOFB followed by alignment padding.
            uint bits = 0;
            for (int i = 0; i < data.Rest.Length; i++)
            {
                bits = (bits << 8) | data.Rest[i];
                if (i < 2) continue;
                for (int pad = 0; pad <= 7; pad++)
                    if (((bits >> pad) & 0xffffff) == 0x001001 && (pad == 0 || i > 2))
                        return data.Take(i + 1);
            }
            throw Invalid();
        }
    }
}
