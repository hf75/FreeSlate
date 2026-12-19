namespace FreeSlate.Pdf;

internal static partial class Jpx
{
    // Reader extension for JPX presentations without a baseline fallback.
    // PDF pages are still images. Evaluate all instructions contributing
    // to the first display update. Never start a slideshow or interpret XML.
    sealed partial class Container
    {
        sealed record Layer(int Width, int Height, byte[] Pixels);
        readonly record struct Registration(int Index, int X, int Y, int Left, int Top);
        readonly record struct ImagePart(Registration Grid, int Width, int Height, int Count, byte[] Data);
        readonly Dictionary<int, Layer> decoded = [];
        long work = 128_000_000;

        void Charge(long samples)
        {
            if ((work -= samples) < 0) throw Unsupported("JPX composition work limit");
        }

        ImagePart Part(Registration grid)
        {
            var stream = Stream(grid.Index);
            var dimensions = stream.Copy().Skip(8);
            int w = dimensions.Size(), h = dimensions.Size();
            w -= dimensions.Size();
            h -= dimensions.Size();
            Require(w is > 0 and <= 100000 && h is > 0 and <= 100000 &&
                (long)w * h <= 40_000_000, "compositing layer size");
            var decoder = Start(stream, w, h);
            var header = Fields(headers, grid.Index);
            VerifyImage(header, w, h, decoder.Components, false);
            var map = ReadChannels(decoder.Components, (header.Mapping ?? defaults.Mapping)?.Copy(),
                (header.Palette ?? defaults.Palette)?.Copy(), false);
            Charge((long)w*h*map.Length);
            return new(grid, w, h, map.Length, decoder.Run(stream, map, 1));
        }

        Layer LayerAt(int index, bool modern)
        {
            if (decoded.TryGetValue(index, out var cached)) return cached;
            if (decoded.Count >= 256) throw Unsupported("JPX layer count limit");
            var layer = Fields(layers, index);
            var parts = new List<ImagePart>();
            int xs = 1, ys = 1;
            if (layer.Registration is { } grid)
            {
                xs = grid.Word();
                ys = grid.Word();
                Require(xs > 0 && ys > 0 && grid.Left is > 0 and <= 192 && grid.Left % 6 == 0,
                    "component registration grid");
                while (grid.Left > 0)
                {
                    var item = new Registration(grid.Word(), grid.Byte(), grid.Byte(), grid.Byte(), grid.Byte());
                    Require(item.X > 0 && item.Y > 0 && item.Left < item.X && item.Top < item.Y &&
                        !parts.Any(p => p.Grid.Index == item.Index), "component registration entry");
                    parts.Add(Part(item));
                }
            }
            else parts.Add(Part(new(index, 1, 1, 0, 0)));

            int width = parts.Min(p => Ceil(p.Width*p.Grid.X + p.Grid.Left, xs));
            int height = parts.Min(p => Ceil(p.Height*p.Grid.Y + p.Grid.Top, ys));
            int count = parts.Sum(p => p.Count);
            Require(count is > 0 and <= 32 && width is > 0 and <= 100000 && height is > 0 and <= 100000 &&
                (long)width*height <= 40_000_000, "registered dimensions");
            Charge((long)width*height*(count+4));
            byte[] pixels = new byte[width*height*count];
            int channel = 0;
            foreach (var p in parts)
            {
                var g = p.Grid;
                for (int y = 0; y < height; y++)
                {
                    int sy = (int)Math.Clamp(((long)y*ys-g.Top)/g.Y, 0, p.Height-1);
                    for (int x = 0; x < width; x++)
                    {
                        int sx = (int)Math.Clamp(((long)x*xs-g.Left)/g.X, 0, p.Width-1);
                        p.Data.AsSpan((sy*p.Width+sx)*p.Count, p.Count)
                            .CopyTo(pixels.AsSpan((y*width+x)*count+channel));
                    }
                }
                channel += p.Count;
            }
            var definitions = layer.Definitions ?? defaults.Definitions;
            if (layer.Opacity != null)
            {
                Require(definitions == null, "overlapping opacity declarations");
                definitions = Opacity(layer.Opacity, count);
            }
            bool premultiplied = false;
            if (definitions?.Copy() is { } defs)
            {
                for (int i = defs.Word(); i > 0; i--)
                {
                    defs.Word();
                    premultiplied |= defs.Word() == 2;
                    defs.Word();
                }
            }
            int[] depths = Enumerable.Repeat(8, count).ToArray();
            bool alpha = DefineChannels(ref pixels, ref depths, 1, definitions?.Copy(), true);
            count = depths.Length;
            if (premultiplied && alpha)
                for (int i = 0; i < pixels.Length; i += count)
                {
                    int a = pixels[i+count-1];
                    if (a == 0) continue;
                    for (int c = 0; c < count-1; c++)
                        pixels[i+c] = Round(pixels[i+c]*255.0/a);
                }
            ApplyColor(layer.Colors.Count > 0 ? layer.Colors : defaults.Colors, pixels, depths,
                1, ref alpha, out var profile, modern, definitions == null && layer.Opacity == null);
            int colors = count - (alpha ? 1 : 0);
            var icc = profile == null ? null : IccProfile.Parse(profile, colors);
            if (icc == null && colors is not (1 or 3 or 4)) throw Unsupported("layer colour space");
            var rgb = new byte[width*height*4];
            var inputs = new double[colors];
            for (int i = 0, at = 0; i < pixels.Length; i += count, at += 4)
            {
                if (icc != null)
                {
                    for (int c = 0; c < colors; c++) inputs[c] = pixels[i+c]/255.0;
                    StoreRgb(rgb, at, 1, icc.ToRgb(inputs));
                }
                else for (int c = 0; c < 3; c++)
                    rgb[at+c] = colors switch
                    {
                        1 => pixels[i],
                        4 => Round((255-pixels[i+c])*(255-pixels[i+3])/255.0),
                        _ => pixels[i+c]
                    };
                rgb[at+3] = alpha ? pixels[i+colors] : (byte)255;
            }
            return decoded[index] = new(width, height, rgb);
        }

        Samples Composite(int width, int height, bool alpha, bool modern, bool premultiply)
        {
            if ((long)width*height*4 > 56_000_000) throw Unsupported("composition size limit");
            var canvas = new byte[width*height*4];
            var reuse = new Dictionary<int, int>();
            int current = 0, next = 0;
            bool complete = false;
            var animation = composition?.Copy();
            if (animation == null)
            {
                var layer = LayerAt(0, modern);
                Require(layer.Width == width && layer.Height == height, "composite dimensions");
                canvas = layer.Pixels;
            }
            else
            {
                var options = Next(animation, out uint kind);
                Require(kind == 0x636f7074 && options.Left == 9 && options.Size() == height &&
                    options.Size() == width, "composition options");
                while (animation.Left > 0 && !complete)
                {
                    var sequence = Next(animation, out kind);
                    if (kind != 0x696e7374) continue;
                    int flags = sequence.Word(), repeats = sequence.Word();
                    sequence.Long(); // Timing does not affect a still frame.
                    Require((flags & ~0x17) == 0 && (flags != 0 || sequence.Left == 0), "instruction flags");
                    if (sequence.Left == 0) continue;
                    for (int repeat = 0; repeat <= repeats && !complete; repeat++)
                    {
                        var instructions = sequence.Copy();
                        while (instructions.Left > 0 && !complete)
                        {
                            if (++current > 16384) throw Unsupported("composition instruction count limit");
                            if (!reuse.Remove(current, out int index)) index = next++;
                            var source = LayerAt(index, modern);
                            int left = 0, top = 0, w = source.Width, h = source.Height;
                            int x = 0, y = 0, cw = w, ch = h;
                            if ((flags & 1) != 0) { left = instructions.Size(); top = instructions.Size(); }
                            if ((flags & 2) != 0) { w = instructions.Size(); h = instructions.Size(); }
                            if ((flags & 4) != 0)
                            {
                                uint timing = instructions.Long();
                                complete = (timing & 0x7fffffff) != 0;
                                int skip = instructions.Size();
                                if (skip > 0)
                                    Require(skip <= int.MaxValue-current && reuse.TryAdd(current+skip, index), "layer reuse");
                            }
                            if ((flags & 16) != 0)
                            {
                                x = instructions.Size(); y = instructions.Size();
                                cw = instructions.Size(); ch = instructions.Size();
                            }
                            Require(w > 0 && h > 0 && cw > 0 && ch > 0 && x <= source.Width-cw &&
                                y <= source.Height-ch, "composition crop");
                            int nx = Math.Min(width-left, w), ny = Math.Min(height-top, h);
                            if (nx <= 0 || ny <= 0) continue;
                            Charge((long)nx*ny);
                            for (int row = 0; row < ny; row++)
                            {
                                int sy = y + (int)((2L*row+1)*ch/(2L*h));
                                for (int col = 0; col < nx; col++)
                                {
                                    int sx = x + (int)((2L*col+1)*cw/(2L*w));
                                    int src = 4*(sy*source.Width+sx), dst = 4*((top+row)*width+left+col);
                                    int a = source.Pixels[src+3], b = canvas[dst+3];
                                    int opacity = a*255 + b*(255-a);
                                    if (opacity == 0) continue;
                                    for (int c = 0; c < 3; c++)
                                        canvas[dst+c] = (byte)((source.Pixels[src+c]*a*255 +
                                            canvas[dst+c]*b*(255-a) + opacity/2)/opacity);
                                    canvas[dst+3] = (byte)((opacity+127)/255);
                                }
                            }
                        }
                    }
                }
                if (current == 0)
                {
                    var first = LayerAt(0, modern);
                    Require(first.Width == width && first.Height == height, "default layer dimensions");
                    canvas = first.Pixels;
                }
            }
            if (alpha)
            {
                if (premultiply)
                    for (int i = 0; i < canvas.Length; i += 4)
                        for (int c = 0; c < 3; c++) canvas[i+c] = (byte)((canvas[i+c]*canvas[i+3]+127)/255);
                return new(canvas, 4, true, null, [8,8,8,8], 8);
            }
            var result = new byte[width*height*3];
            for (int i = 0, p = 0; i < canvas.Length; i += 4, p += 3)
                canvas.AsSpan(i, 3).CopyTo(result.AsSpan(p));
            return new(result, 3, false, null, [8,8,8], 8);
        }
    }
}
