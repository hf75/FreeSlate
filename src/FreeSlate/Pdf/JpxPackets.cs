using System.Numerics;

namespace FreeSlate.Pdf;

// ITU-T T.800 Annex B. A packet contributes one layer of a single precinct.
// Inclusion tag trees persist across layers; a codeword can span many packets.
internal static partial class Jpx
{
    // PPM and PPT divide a header stream into numbered chunks. A PPM stream
    // additionally prefixes the data for each tile-part with a four-byte size.
    sealed class PackedHeaders
    {
        readonly SortedDictionary<int,Reader> chunks = [];
        public void Add(Reader r) => Require(chunks.TryAdd(r.Byte(),r), "duplicate packed headers");
        public Reader? Join()
        {
            if (chunks.Count == 0) return null;
            var data = new byte[chunks.Values.Sum(r => r.Left)];
            int offset = 0;
            foreach (var r in chunks.Values)
            {
                Array.Copy(r.Bytes, r.Pos, data, offset, r.Left);
                offset += r.Left;
            }
            return new Reader(data,0,data.Length);
        }
    }

    sealed class PacketBits(Reader r)
    {
        int value, left;
        public int Bit()
        {
            if (left == 0)
            {
                left = value == 255 ? 7 : 8;
                value = r.Byte();
                Require(left == 8 || value < 128, "packet stuffing");
            }
            return value >> --left & 1;
        }
        public void Align()
        {
            if (value == 255) Require(r.Byte() < 128, "packet padding");
        }
        public int Number(int bits)
        {
            Require(bits <= 30, "segment length field");
            int n = 0;
            while (bits-- > 0) n = 2*n + Bit();
            return n;
        }
        public int PassCount()
        {
            if (Bit() == 0) return 1;
            if (Bit() == 0) return 2;
            int n = Number(2);
            if (n < 3) return 3+n;
            n = Number(5);
            return n < 31 ? 6+n : 37+Number(7);
        }
    }

    sealed class TagTree
    {
        struct Node { public int Value; public bool Known; }
        readonly List<(int Width, Node[] Nodes)> levels = [];
        public TagTree(int w, int h)
        {
            while (true)
            {
                levels.Add((w, new Node[w*h]));
                if (w == 1 && h == 1) break;
                w = Ceil(w,2);
                h = Ceil(h,2);
            }
        }

        public int Read(PacketBits bits, int index, int limit)
        {
            int x = index%levels[0].Width, y = index/levels[0].Width, lower = 0;
            for (int level = levels.Count-1; level >= 0; level--)
            {
                var (width, nodes) = levels[level];
                ref var node = ref nodes[(y >> level)*width + (x >> level)];
                node.Value = Math.Max(node.Value, lower);
                while (!node.Known && node.Value < limit)
                {
                    if (bits.Bit() == 1) node.Known = true;
                    else node.Value++;
                }
                lower = node.Value;
            }
            return lower;
        }
    }

    sealed class Segment(bool raw, int capacity)
    {
        public readonly bool Raw = raw;
        public readonly int Capacity = capacity;
        public int Count;
        public byte[] Data = [];
        public int Start, End;
        MemoryStream? joined;

        // Most segments are contiguous. Only assemble a copy if a later
        // quality layer continues the same segment after intervening data.
        public void Append(Reader r, int n)
        {
            Require(n <= r.Left, "packet body");
            if (n == 0) return;
            if (End == Start)
            {
                Data = r.Bytes;
                Start = r.Pos;
                End = Start+n;
            }
            else
            {
                if (joined == null)
                {
                    joined = new MemoryStream(End-Start+n);
                    joined.Write(Data,Start,End-Start);
                }
                joined.Write(r.Bytes,r.Pos,n);
                Data = joined.GetBuffer();
                Start = 0;
                End = (int)joined.Length;
            }
            r.Pos += n;
        }
    }

    sealed class Block(int width, int height, int offset, int planes, double step)
    {
        public readonly int Width = width, Height = height, Offset = offset;
        public readonly double Step = step;
        public int Planes = planes, LengthBits = 3, Passes;
        public readonly List<Segment> Segments = [];

        public void Header(PacketBits bits, int style, Budget budget, List<(Segment, int)> parts)
        {
            int passes = bits.PassCount();
            Require(Passes + passes <= Planes*3 - 2, "excess coding passes");
            Require((budget.Passes -= (long)Width*Height*passes) >= 0, "coding work limit");
            while (bits.Bit() == 1) Require(++LengthBits <= 30, "code-block length");
            while (passes > 0)
            {
                if (Segments.Count == 0 || Segments[^1].Count == Segments[^1].Capacity)
                {
                    // With selective bypass the initial ten passes use MQ. Subsequent
                    // propagation/refinement pairs use raw bits and cleanup uses MQ.
                    bool lazy = (style & 1) != 0, raw = lazy && Passes >= 10 && Passes%3 != 0;
                    int n = (style & 4) != 0 ? 1 : !lazy ? 180 : Passes == 0 ? 10 : raw ? 2 : 1;
                    Require(--budget.Segments >= 0, "segment count");
                    Segments.Add(new(raw, n));
                }
                var segment = Segments[^1];
                int contribution = Math.Min(segment.Capacity - segment.Count, passes);
                int length = bits.Number(LengthBits + BitOperations.Log2((uint)contribution));
                parts.Add((segment, length));
                passes -= contribution;
                Passes += contribution;
                segment.Count += contribution;
            }
        }
    }

    sealed class Group(int band, int nx, int ny)
    {
        public readonly int Band = band;
        public readonly List<Block> Blocks = [];
        readonly TagTree inclusion = new(nx,ny), zeros = new(nx,ny);

        public void Read(PacketBits bits, int layer, int style, Budget budget, List<(Segment, int)> parts)
        {
            Require((budget.BlockVisits -= Blocks.Count) >= 0, "packet header work limit");
            for (int i = 0; i < Blocks.Count; i++)
            {
                var block = Blocks[i];
                if (block.Passes == 0)
                {
                    if (inclusion.Read(bits, i, layer+1) > layer) continue;
                    block.Planes -= zeros.Read(bits, i, block.Planes+1);
                    Require(block.Planes > 0, "zero bit-planes");
                    if (block.Planes > 60) throw Unsupported("coefficient precision");
                }
                else if (bits.Bit() == 0) continue;
                block.Header(bits, style, budget, parts);
            }
        }
    }

    sealed record Precinct(int C, int R, long X, long Y)
    {
        public readonly List<Group> Groups = [];
        public int NextLayer;
    }
    readonly record struct Progression(int R0, int C0, int Layers, int R1, int C1, int Order);
    readonly record struct Packet(int Layer, Precinct P)
    {
        public (long, long, long, long, long) Key(int order) => order switch
        {
            0 => (Layer, P.R, P.C, P.Y, P.X),
            1 => (P.R, Layer, P.C, P.Y, P.X),
            2 => (P.R, P.Y, P.X, P.C, Layer),
            3 => (P.Y, P.X, P.C, P.R, Layer),
            _ => (P.C, P.Y, P.X, P.R, Layer)
        };
    }

    sealed partial class Tile(Header header, Component[] components, Budget budget, int x0, int y0, int x1, int y1)
    {
        readonly List<Precinct> precincts = [];
        readonly List<Packet> packets = [];
        int nextPart, nextPacket;

        // Each progression starts at layer zero, omitting packets already
        // scheduled by earlier progressions (A.6.6).
        void Schedule(Progression range)
        {
            Require((budget.ProgressionVisits -= precincts.Count + 1) >= 0, "progression count");
            int first = packets.Count;
            foreach (var p in precincts)
            {
                if (p.R < range.R0 || p.R >= range.R1 || p.C < range.C0 || p.C >= range.C1) continue;
                while (p.NextLayer < Math.Min(header.Layers,range.Layers))
                    packets.Add(new(p.NextLayer++,p));
            }
            packets.Sort(first,packets.Count-first,Comparer<Packet>.Create(
                (a,b) => a.Key(range.Order).CompareTo(b.Key(range.Order))));
        }

        public void Read(Reader r, int part, Reader? ppm)
        {
            Require(nextPart++ == part, "tile-part order");
            var packed = new PackedHeaders();
            while (!r.At(0x93))
            {
                int marker = r.Marker();
                if (marker == 0x61) packed.Add(r.Segment());
                else header.Read(marker, r.Segment(), part == 0);
            }
            r.Marker(); // SOD
            var ppt = packed.Join();
            Require(ppm == null || ppt == null, "mixed packed headers");
            var headers = ppm ?? ppt ?? r;
            if (part == 0)
            {
                for (int c = 0; c < components.Length; c++) Partition(c);
                if (header.Progressions == null)
                    Schedule(new(0,0,header.Layers,33,components.Length,header.Order));
            }
            if (header.Progressions != null)
            {
                foreach (var range in header.Progressions) Schedule(range);
                header.Progressions = null;
            }
            List<(Segment Data, int Length)> contributions = [];
            while (headers.Left != 0)
            {
                Require(nextPacket < packets.Count, "too many packets");
                var (layer, precinct) = packets[nextPacket++];
                if (r.At(0x91))
                {
                    r.Marker();
                    Require(r.Word() == 4, "SOP");
                    r.Word();
                }
                var bits = new PacketBits(headers);
                contributions.Clear();
                if (bits.Bit() != 0)
                {
                    int style = header.Codes[precinct.C]!.Style;
                    foreach (var group in precinct.Groups)
                        group.Read(bits, layer, style, budget, contributions);
                }
                bits.Align();
                if (header.Eph) Require(headers.Marker() == 0x92, "EPH");
                foreach (var (segment, n) in contributions) segment.Append(r,n);
            }
            Require(r.Left == 0, "unused tile-part bytes");
        }

        // All grid intersections use half-open reference coordinates. Subband
        // coefficients are laid out in their quadrants of a tile-component buffer.
        void Partition(int c)
        {
            var code = header.Codes[c] ?? throw new InvalidDataException("Missing JPXDecode coding style.");
            var quant = header.Quants[c] ?? throw new InvalidDataException("Missing JPXDecode quantization.");
            var component = components[c];
            int tx = Ceil(x0,component.X), ty = Ceil(y0,component.Y);
            int right = Ceil(x1,component.X), bottom = Ceil(y1,component.Y);
            int stride = right-tx;
            for (int r = 0; r <= code.Levels; r++)
            {
                int scale = 1 << (code.Levels-r);
                int left = Ceil(tx,scale), top = Ceil(ty,scale);
                int endX = Ceil(right,scale), endY = Ceil(bottom,scale);
                if (left == endX || top == endY) continue;
                int pw = 1 << (code.Precincts[r] & 15), ph = 1 << (code.Precincts[r] >> 4);
                int div = r == 0 ? 1 : 2;
                int bx = Math.Min(1 << code.LogX, pw/div), by = Math.Min(1 << code.LogY, ph/div);
                for (int y = top/ph*ph; y < endY; y += ph)
                for (int x = left/pw*pw; x < endX; x += pw)
                {
                    Require((budget.Packets -= header.Layers) >= 0, "packet count");
                    var p = new Precinct(c, r, Math.Max(x0,(long)x*scale*component.X),
                                               Math.Max(y0,(long)y*scale*component.Y));
                    precincts.Add(p);
                    for (int band = r == 0 ? 0 : 1; band <= (r == 0 ? 0 : 3); band++)
                    {
                        bool highX = (band & 1) != 0, highY = (band & 2) != 0;
                        int sx = highX ? left/2 : Ceil(left,div), sy = highY ? top/2 : Ceil(top,div);
                        int dx = highX ? Ceil(endX,2)-Ceil(left,2) : 0;
                        int dy = highY ? Ceil(endY,2)-Ceil(top,2) : 0;
                        int ax = Math.Max(sx, x/div), ay = Math.Max(sy, y/div);
                        int ex = Math.Min(highX ? endX/2 : Ceil(endX,div), (x+pw)/div);
                        int ey = Math.Min(highY ? endY/2 : Ceil(endY,div), (y+ph)/div);
                        if (ax >= ex || ay >= ey) continue;
                        int nx = Ceil(ex,bx)-ax/bx, ny = Ceil(ey,by)-ay/by;
                        Require((budget.Blocks -= nx*ny) >= 0, "code-block count");
                        var group = new Group(band, nx, ny);
                        p.Groups.Add(group);
                        var (planes, step) = quant.Band(r, band, component.Precision);
                        for (int iy = ay/by*by; iy < ey; iy += by)
                        for (int ix = ax/bx*bx; ix < ex; ix += bx)
                        {
                            int u = Math.Max(ax, ix), v = Math.Max(ay, iy);
                            int offset = (v-sy+dy)*stride + u-sx+dx;
                            group.Blocks.Add(new(Math.Min(ex,ix+bx)-u, Math.Min(ey,iy+by)-v,
                                                 offset, planes + header.Roi[c], step));
                        }
                    }
                }
            }
        }
    }
}
