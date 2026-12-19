namespace FreeSlate.Pdf;

// T.801 Annex M. Distinguish the PDF still image from the auxiliary
// codestreams that a JPX file may carry for extended presentations.
internal static partial class Jpx
{
    readonly record struct Payload(Reader Bytes, bool Fragmented, int Offset);

    sealed class Boxes
    {
        public Reader? Image, Depth, Definitions, Palette, Mapping, Opacity, Registration;
        public List<ColorSpec> Colors = [];

        public void Read(uint type, Reader data)
        {
            static Reader Once(Reader? previous, Reader value)
            {
                Require(previous == null, "duplicate image header field");
                return value;
            }

            switch (type)
            {
                case 0x69686472: Image = Once(Image, data); break; // ihdr
                case 0x62706363: Depth = Once(Depth, data); break; // bpcc
                case 0x70636c72: Palette = Once(Palette, data); break; // pclr
                case 0x636d6170: Mapping = Once(Mapping, data); break; // cmap
                case 0x63646566: Definitions = Once(Definitions, data); break; // cdef
                case 0x6f706374: Opacity = Once(Opacity, data); break; // opct
                case 0x63726567: Registration = Once(Registration, data); break; // creg
                case 0x636f6c72: AddColor(Colors, data); break; // colr
                case 0x63677270: // cgrp
                    while (data.Left > 0)
                    {
                        var child = Box(data, out uint kind);
                        if (kind == 0x636f6c72) AddColor(Colors, child);
                    }
                    break;
            }
        }
    }

    sealed partial class Container
    {
        readonly byte[] encoded;
        readonly List<Payload> streams = [];
        readonly List<(int Start, int Data, int End)> media = [];
        int referenceLimit = -1;
        readonly List<Reader> headers = [], layers = [];
        readonly Boxes defaults = new();
        readonly PdfDiagnostics? report;
        int boxes, firstData = int.MaxValue;
        long remaining = 128L << 20;
        bool signature, fileType, compatible, baseline, jpx, primary;
        Reader? composition;
        public bool Bare { get; private set; }

        public Container(byte[] bytes, PdfDiagnostics? report = null)
        {
            this.report = report;
            encoded = bytes;
            var input = new Reader(bytes, 0, bytes.Length);
            if (input.At(0x4f))
            {
                Bare = true;
                streams.Add(new(input, false, 0));
                return;
            }
            int top = 0;
            while (input.Left > 0)
            {
                int start = input.Pos;
                var box = Next(input, out uint type);
                switch (type)
                {
                    case 0x6a502020: // jP
                        Require(top == 0 && box.Left == 4 && box.Long() == 0x0d0a870a, "signature");
                        signature = true;
                        break;
                    case 0x66747970: // ftyp
                        Require(!fileType && box.Left >= 12 && box.Left % 4 == 0, "file type");
                        if (top != 1) Issue("BoxOrder", "The JPEG 2000 file type must follow the signature.");
                        fileType = true;
                        uint brand = box.Long();
                        jpx = brand == 0x6a707820;
                        box.Long();
                        while (box.Left > 0)
                        {
                            uint id = box.Long();
                            compatible |= id is 0x6a703220 or 0x6a707862 or 0x6a707820; // jp2, jpxb, jpx
                            baseline |= id is 0x6a703220 or 0x6a707862;
                        }
                        break;
                    case 0x6a703268: // jp2h
                        Require(!primary, "duplicate JP2 header");
                        if (firstData != int.MaxValue || headers.Count != 0 || layers.Count != 0)
                            Issue("BoxOrder", "The baseline image header must precede data and layer headers.");
                        primary = true;
                        Fields(box, defaults, false);
                        break;
                    case 0x6a706368: headers.Add(box); break; // jpch
                    case 0x6a706c68: layers.Add(box); break; // jplh
                    case 0x6a703263: // jp2c
                    case 0x6674626c: // ftbl
                        firstData = Math.Min(firstData, start);
                        streams.Add(new(box, type == 0x6674626c, start));
                        break;
                    case 0x6d646174: // mdat
                        firstData = Math.Min(firstData, start);
                        media.Add((start, box.Pos, input.Pos));
                        break;
                    case 0x636f6d70: // comp
                        Require(composition == null, "duplicate composition");
                        composition = box;
                        break;
                }
                top++;
            }
            Require(streams.Count > 0, "missing codestream");
            if (!signature || !fileType || !compatible || !primary)
                Issue("Container", "Expected a complete JPEG 2000 file with compatible brand and header.");
            if (!baseline) Issue("Baseline", "Missing JP2 or JPX baseline compatibility.");
            if (streams.Count > 1 && !jpx) Issue("Streams", "A JP2 image may contain only one contiguous codestream.");
            if (headers.Count > streams.Count)
                Issue("Headers", "More JPX codestream headers than codestreams.");
        }

        bool Compose => !baseline && jpx && (composition != null || layers.Count != 0);
        void Issue(string code, string message) => report?.Add("7.4.9", "Jpx" + code, message);

        Reader Next(Reader parent, out uint name)
        {
            if (++boxes > 65536) throw Unsupported("box count limit");
            return Box(parent, out name);
        }

        // M.11.3.1. OFF points at the payload, not a box header. Locations
        // refer to the unfiltered file. Never follow a data-reference URL.
        Reader Fragments(Reader table, int limit)
        {
            var list = Next(table, out uint type);
            Require(type == 0x666c7374 && table.Left == 0, "fragment list");
            int count = list.Word(), last = 0, total = 0;
            Require(count > 0 && list.Left == count * 14, "fragment count");
            var ranges = new (int Offset, int Size)[count];
            for (int i = 0; i < count; i++)
            {
                Require(list.Long() == 0, "64-bit fragment offset");
                int at = list.Size(), length = list.Size();
                if (list.Word() != 0) throw Unsupported("external fragment");
                Require(at >= 12 && at >= last && at <= limit && length <= limit - at, "fragment order or extent");
                ranges[i] = (at, length);
                last = at + length;
                total += length; // Ordered non-overlapping ranges within the file.
            }
            Require(total > 0, "empty fragments");
            if (count == 1) return new(encoded, ranges[0].Offset, last);
            remaining -= total;
            if (remaining < 0) throw Unsupported("fragment memory limit");
            var joined = new byte[total];
            int pos = 0;
            foreach (var (offset, size) in ranges)
            {
                encoded.AsSpan(offset, size).CopyTo(joined.AsSpan(pos));
                pos += size;
            }
            return new(joined, 0, joined.Length);
        }

        // M.9.2.6. Metadata in an earlier mdat is permitted. Only the box
        // carrying the first codestream fragment bounds a baseline cref.
        int ReferenceLimit()
        {
            if (referenceLimit >= 0) return referenceLimit;
            if (!baseline) return referenceLimit = encoded.Length;
            var first = streams[0];
            if (!first.Fragmented) return referenceLimit = first.Offset;
            var list = Next(first.Bytes.Copy(), out uint type);
            Require(type == 0x666c7374 && list.Word() > 0 && list.Long() == 0, "first fragment offset");
            int offset = list.Size();
            foreach (var box in media)
                if (offset >= box.Data && offset < box.End) return referenceLimit = box.Start;
            throw new InvalidDataException("JPXDecode first fragment is outside a media data box.");
        }

        void Fields(Reader input, Boxes target, bool references)
        {
            while (input.Left > 0)
            {
                var field = Next(input, out uint type);
                if (type == 0x63726566) // cref
                {
                    Require(references, "cross-reference placement");
                    type = field.Long();
                    Require(type != 0x63726566, "recursive cross-reference");
                    field = Fragments(field, ReferenceLimit());
                }
                target.Read(type, field);
            }
        }

        Boxes Fields(List<Reader> sources, int number)
        {
            var fields = new Boxes();
            if (number < sources.Count) Fields(sources[number].Copy(), fields, true);
            return fields;
        }

        Reader Stream(int index)
        {
            Require((uint)index < (uint)streams.Count, "missing registered codestream");
            var item = streams[index];
            var stream = item.Bytes.Copy();
            return item.Fragmented ? Fragments(stream, encoded.Length) : stream;
        }

        static Decoder Start(Reader data, int width, int height)
        {
            Require(data.Marker() == 0x4f && data.Marker() == 0x51, "SOC/SIZ");
            var decoder = new Decoder(data.Segment(), width, height);
            decoder.ReadMain(data);
            return decoder;
        }

        void VerifyImage(Boxes fields, int width, int height, Component[] components, bool stencil)
        {
            var image = (fields.Image ?? defaults.Image)?.Copy();
            if (image == null)
            {
                if (!Bare) Issue("Header", "Missing JPEG 2000 image header.");
            }
            else
            {
                Require(image.Left == 14 && image.Size() == height && image.Size() == width, "JP2 dimensions");
                int count = image.Word(), bits = image.Byte();
                if (image.Byte() != 7) throw Unsupported("non-JPEG 2000 compression");
                Require(count > 0 && image.Byte() <= 1 && image.Byte() <= 1, "image header");
                var depths = (fields.Depth ?? defaults.Depth)?.Copy();
                if (count != components.Length || (bits == 255 ? depths?.Left != count : depths != null))
                    Issue("Header", "The image header component count or bit-depth box is inconsistent.");
                else
                    foreach (var c in components)
                    {
                        int format = bits == 255 ? depths!.Byte() : bits;
                        if ((format & 127) + 1 != c.Precision || (format >= 128) != c.Signed)
                        {
                            Issue("Precision", "Image and codestream component precision or signedness disagree.");
                            break;
                        }
                    }
            }
            if (stencil && (components.Length != 1 || components[0].Precision != 1))
                Issue("Stencil", "A JPEG 2000 image mask requires one one-bit component.");
        }

        internal (int Width, int Height) ImageGrid(int width,int height) =>
            Compose ? (width,height) : FilterGrid();

        internal void Inspect(int width, int height, bool embedded, bool stencil)
        {
            if (Compose) return; // A missing baseline fallback was already reported by the container.
            var first = Stream(0);
            if (first.Left >= 10 && first.At(0x4f))
            {
                var header = first.Copy().Skip(2);
                if (header.At(0x51))
                {
                    header.Skip(2).Segment();
                    if (header.At(0x50))
                    {
                        var cap = header.Skip(2).Segment();
                        if ((cap.Long() & 0x20000) != 0)
                            Issue("HighThroughput", "HTJ2K Part 15 coding lies outside the PDF JPX baseline.");
                    }
                }
            }
            var decoder = Start(first, width, height);
            var layer = Fields(layers, 0);
            var fields = Fields(headers, 0);
            VerifyImage(fields, width, height, decoder.Components, stencil);
            if (layer.Registration is { } entries && (entries.Left != 10 || entries.Copy().Skip(4).Word() != 0))
                Issue("Registration", "The first baseline layer must consist of the first codestream alone.");
            if (fields.Image != null && defaults.Image != null ||
                fields.Mapping != null && defaults.Mapping != null || fields.Palette != null && defaults.Palette != null ||
                layer.Definitions != null && defaults.Definitions != null || layer.Colors.Count > 0 && defaults.Colors.Count > 0)
                Issue("Default", "A first-layer or first-codestream header repeats a JP2 default.");
            if (embedded && !stencil)
            {
                var specs = layer.Colors.Count == 0 ? defaults.Colors : layer.Colors;
                if (!specs.Any(s => UsableColor(s, report?.Effective == "2.0")))
                    Issue("Color", "Missing a permitted JPEG 2000 colour specification for this PDF edition.");
                else if (specs.All(s => s.Approximation > 3))
                    Issue("Approximation", "A baseline colour specification must be at least a reasonable approximation.");
            }
        }

        // A JPX baseline presentation uses the already composited first
        // layer. Auxiliary instructions or later streams cannot replace it.
        internal Samples Decode(int width, int height, bool indexed, bool embedded, bool useOpacity, bool modern, bool premultiply,
            bool native = false, CancellationToken token = default, double[]? keys = null)
        {
            if (Compose)
            {
                if (indexed) throw Unsupported("indexed extended JPX composition");
                return Composite(width, height, useOpacity, modern, premultiply);
            }
            var first = Stream(0);
            var decoder = Start(first, width, height);
            var fields = Fields(headers, 0);
            var layer = Fields(layers, 0);
            VerifyImage(fields, width, height, decoder.Components, false);
            var mapping = fields.Mapping ?? defaults.Mapping;
            var palette = fields.Palette ?? defaults.Palette;
            var map = ReadChannels(decoder.Components, mapping?.Copy(), palette?.Copy(), indexed);
            int channels = map.Length;
            Require((long)width * height * channels <= 56_000_000, "mapped sample count");
            var depths = map.Select(m => m.Index ? 8 : m.Column != null ? m.PaletteBits :
                decoder.Components[m.Component].Precision).ToArray();
            int size = !indexed && depths.Any(d => d > 8) ? 2 : 1;
            var definitions = layer.Definitions ?? defaults.Definitions;
            KeyCheck? chroma = null;
            if (layer.Opacity != null)
            {
                Require(definitions == null, "opacity and channel definitions");
                if (layer.Opacity.Copy().Byte()==2)
                {
                    var color=ChromaKey(layer.Opacity.Copy(),map,decoder.Components);
                    // PDF 2.0 explicitly ignores the intrinsic JPX key.
                    if (!modern && !native)
                        chroma=new(channels,Enumerable.Range(0,channels).ToArray(),color,width*height);
                }
                else definitions = Opacity(layer.Opacity.Copy(), channels);
            }
            if (native)
            {
                var order = ChannelOrder(channels,definitions?.Copy(),false,out _);
                var actual = order.Select(c=>map[c]).ToArray();
                var bits = order.Select(c=>depths[c]).ToArray();
                var layout = new PackedRows(bits,width,height,token);
                return new(decoder.Run(first,actual,0,layout),actual.Length,false,null,bits,0);
            }
            KeyCheck? checker = null;
            if (keys is { Length: >0 } && !indexed && !useOpacity)
            {
                var order = ChannelOrder(channels,definitions?.Copy(),false,out _);
                if (keys.Length==order.Length*2) checker=new(channels,order,keys,width*height);
            }
            if (checker!=null) checker.Additional=chroma;
            var pixels = decoder.Run(first, map, size, keys:checker ?? chroma);
            byte[]? icc = null;
            bool alpha = (!indexed || mapping == null) &&
                DefineChannels(ref pixels, ref depths, size, definitions?.Copy(), useOpacity);
            if (!indexed && embedded)
                ApplyColor(layer.Colors.Count != 0 ? layer.Colors : defaults.Colors, pixels, depths,
                    size, ref alpha, out icc, modern, definitions == null && layer.Opacity == null);
            return new(pixels, depths.Length, alpha, icc, depths, 8*size,
                !embedded && definitions == null && layer.Opacity == null) {KeyMiss=checker?.Miss,ChromaMiss=chroma?.Miss};
        }

        // T.801 M.11.7.6 stores each CVi right-aligned, using sign
        // extension for signed channels. Compare against the same unsigned
        // representation as the sample converter, before display rounding.
        static double[] ChromaKey(Reader box,Channel[] map,Component[] components)
        {
            Require(box.Byte()==2 && box.Byte()==map.Length,"chroma-key channels");
            double[] limits=new double[2*map.Length];
            for (int c=0;c<map.Length;c++)
            {
                var field=map[c];
                var component=components[field.Component];
                int bits=field.Column==null ? component.Precision : field.PaletteBits;
                bool signed=field.Column==null ? component.Signed : field.PaletteSigned;
                long sample=0;
                for (int i=0;i<bits;i+=8) sample=(sample<<8)|(byte)box.Byte();
                long sign=1L<<(bits-1),mask=(1L<<bits)-1;
                long fill=signed && (sample&sign)!=0 ? (1L<<((-bits)&7))-1 : 0;
                Require((sample>>bits)==fill,"chroma-key padding");
                sample&=mask;
                if (signed) sample^=sign;
                limits[2*c]=limits[2*c+1]=sample;
            }
            Require(box.Left==0,"chroma-key length");
            return limits;
        }

        static Reader? Opacity(Reader opacity, int channels)
        {
            int type = opacity.Byte();
            if (type == 2)
            {
                // Extended compositions have no PDF baseline image.
                Require(opacity.Byte() == channels && opacity.Left >= channels, "chroma-key channels");
                return null;
            }
            Require(type is 0 or 1 && opacity.Left == 0 && channels >= 2, "opacity box");
            byte[] definition = [0, 1, 0, (byte)(channels-1), 0, (byte)(type+1), 0, 0];
            return new Reader(definition, 0, definition.Length);
        }
    }
}
