using System.Buffers.Binary;

namespace FreeSlate.Pdf;

// Some samples of a stored JPEG picture are replaced. A block that has none of them keeps its coefficients, so that the
// rest of the picture stays exactly what it was.
internal sealed partial class Dct
{
    // Whether the coefficients are wanted instead of the samples.
    bool keep;

    /// <param name="blank">What the samples become, in the form in which <see cref="Decode"/> gives them.</param>
    /// <returns>Null for a kind of picture whose coefficients cannot be written again.</returns>
    internal static byte[]? Blank(byte[] bytes,int width,int height,int colorTransform,PixelAreas areas,int[] blank,CancellationToken token)
    {
        if (RequiresSampleDecoding(bytes) || width <= 0 || height <= 0 || (long)width*height > 40_000_000) return null;
        var jpeg = new Dct(bytes,width,height,colorTransform) { keep = true };
        try { jpeg.Read(); }
        catch (Exception ex) when (ex is OverflowException or ArgumentOutOfRangeException or IndexOutOfRangeException) { throw Invalid(); }
        if (blank.Length != jpeg.frame.Length) return null;
        jpeg.Replace(areas,jpeg.Levels(blank),token);
        return jpeg.Written(token);
    }

    // T.871 6.2. What the components hold for a color.
    double[] Levels(int[] color)
    {
        var levels = Array.ConvertAll(color,v => (double)v);
        if (!TransformColors || color.Length is not (3 or 4)) return levels;
        double r = color[0], g = color[1], b = color[2];
        if (color.Length == 4) (r,g,b) = (255-r,255-g,255-b);
        levels[0] = .299*r+.587*g+.114*b;
        levels[1] = 128-.168736*r-.331264*g+.5*b;
        levels[2] = 128+.5*r-.418688*g-.081312*b;
        return levels;
    }

    void Replace(PixelAreas areas,double[] levels,CancellationToken token)
    {
        for (int k = 0; k < frame.Length; k++)
        {
            var c = frame[k];
            var own = c.H == maxH && c.V == maxV ? areas : areas.Shared(c.Width,c.Height,(double)c.H/maxH,(double)c.V/maxV);
            int across = c.Stride/8, down = rows*c.V;
            var changed = new bool[across*8];
            var lines = new int[8];
            for (int y = 0; y < down; y++)
            {
                token.ThrowIfCancellationRequested();
                // What lies beyond the edge repeats it.
                bool any = false;
                Array.Clear(changed);
                for (int j = 0; j < 8; j++)
                {
                    lines[j] = Math.Min(8*y+j,c.Height-1);
                    foreach (var (from,to) in own.Row(lines[j]))
                    {
                        changed.AsSpan(from,(to == c.Width ? c.Stride : to)-from).Fill(true);
                        any = true;
                    }
                }
                if (!any) continue;
                for (int x = 0; x < across; x++)
                {
                    if (!changed.AsSpan(8*x,8).Contains(true)) continue;
                    ulong mask = 0;
                    for (int j = 0; j < 8; j++)
                        for (int i = 0; i < 8; i++)
                            if (own.Has(Math.Min(8*x+i,c.Width-1),lines[j])) mask |= 1UL << (8*j+i);
                    if (mask != 0) Replace(c.Coefficients.AsSpan(y*c.Stride*8+x*64,64),c.Quant!,mask,levels[k]);
                }
            }
        }
    }

    // T.81 A.3.3 and A.3.4.
    static void Replace(Span<short> block,int[] quant,ulong mask,double level)
    {
        if (mask == ulong.MaxValue)
        {
            block.Clear();
            block[0] = (short)Math.Round((level-128)*8/quant[0]);
            return;
        }
        Span<double> samples = stackalloc double[64], other = stackalloc double[64];
        for (int i = 0; i < 64; i++) samples[ZigZag[i]] = block[i]*quant[i];
        Pass(samples,other);
        Pass(other,samples);
        // The middle of what stays makes no edge that would show up around it.
        double sum = 0;
        int count = 0;
        for (int i = 0; i < 64; i++)
            if ((mask >> i & 1) == 0)
            {
                sum += samples[i];
                count++;
            }
        for (int i = 0; i < 64; i++)
            if ((mask >> i & 1) != 0) samples[i] = sum/count;
        Forward(samples,other);
        Forward(other,samples);
        for (int i = 0; i < 64; i++)
            block[i] = (short)Math.Clamp(Math.Round(samples[ZigZag[i]]/quant[i],MidpointRounding.AwayFromZero),i == 0 ? -2047 : -1023,i == 0 ? 2047 : 1023);
    }

    // The way back of one inverse pass, which gives the rows as columns as well.
    static void Forward(ReadOnlySpan<double> source,Span<double> target)
    {
        for (int row = 0; row < 8; row++)
        {
            var v = source.Slice(8*row,8);
            for (int k = 0; k < 8; k++)
            {
                double sum = 0;
                for (int x = 0; x < 4; x++) sum += Basis[8*x+k]*(k%2 == 0 ? v[x]+v[7-x] : v[x]-v[7-x]);
                target[8*k+row] = sum;
            }
        }
    }

    // T.81 B.2. One sequential picture of the coefficients, with tables made for them. Besides the tables only that comes along
    // which says how the colors are meant: a stored preview could show what has been taken away.
    byte[] Written(CancellationToken token)
    {
        var output = new MemoryStream();
        void Byte(int value) => output.WriteByte((byte)value);
        void Word(int value) { Byte(value >> 8); Byte(value); }
        void Marker(int id) { Byte(0xff); Byte(id); }
        Marker(0xd8);
        for (int pos = 2; pos+4 <= data.Length && data[pos] == 0xff;)
        {
            int code = data[pos+1], length = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(pos+2));
            if (code == 0xff) { pos++; continue; }
            if (code == 0xda || pos+2+length > data.Length) break;
            var segment = data.AsSpan(pos,2+length);
            if (code == 0xee && segment[4..].StartsWith("Adobe"u8) || code == 0xe2 && segment[4..].StartsWith("ICC_PROFILE\0"u8)) output.Write(segment);
            pos += 2+length;
        }
        var quants = new List<int[]>();
        var chosen = new int[frame.Length];
        for (int k = 0; k < frame.Length; k++)
        {
            var quant = frame[k].Quant!;
            chosen[k] = quants.FindIndex(q => q.AsSpan().SequenceEqual(quant));
            if (chosen[k] >= 0) continue;
            chosen[k] = quants.Count;
            quants.Add(quant);
            bool wide = quant.Max() > 255;
            Marker(0xdb);
            Word(wide ? 131 : 67);
            Byte((wide ? 16 : 0) | chosen[k]);
            foreach (int q in quant)
                if (wide) Word(q);
                else Byte(q);
        }
        Marker(quants.Any(q => q.Max() > 255) ? 0xc1 : 0xc0);
        Word(8+3*frame.Length);
        Byte(8);
        Word(height);
        Word(width);
        Byte(frame.Length);
        for (int k = 0; k < frame.Length; k++)
        {
            Byte(frame[k].Id);
            Byte(frame[k].H << 4 | frame[k].V);
            Byte(chosen[k]);
        }
        // B.2.3. Not more than ten blocks go together.
        Component[][] scans = frame.Length == 1 || frame.Sum(c => c.H*c.V) > 10 ? [..frame.Select(c => new[] { c })] : [frame];
        // The first component, which mostly is the brightness, has tables of its own.
        var counts = new long[4][];
        for (int i = 0; i < 4; i++) counts[i] = new long[257];
        foreach (var scan in scans) Blocks(scan,(table,symbol,_,_) => counts[table][symbol]++,() => { },token);
        var codes = new (int Code,int Length)[4][];
        for (int i = 0; i < 4; i++)
        {
            if (i >= 2 && frame.Length == 1) break;
            var (sizes,symbols) = Lengths(counts[i]);
            Marker(0xc4);
            Word(19+symbols.Length);
            Byte((i & 1) << 4 | i >> 1);
            foreach (int size in sizes) Byte(size);
            foreach (byte symbol in symbols) Byte(symbol);
            codes[i] = Codes(sizes,symbols);
        }
        foreach (var scan in scans)
        {
            Marker(0xda);
            Word(6+2*scan.Length);
            Byte(scan.Length);
            foreach (var c in scan)
            {
                Byte(c.Id);
                Byte(c == frame[0] ? 0 : 0x11);
            }
            Byte(0);
            Byte(63);
            Byte(0);
            int buffer = 0, bits = 0;
            void Put(int value,int count)
            {
                buffer = buffer << count | value & (1 << count)-1;
                bits += count;
                while (bits >= 8)
                {
                    bits -= 8;
                    int octet = buffer >> bits & 255;
                    Byte(octet);
                    if (octet == 255) Byte(0);
                }
            }
            Blocks(scan,(table,symbol,value,size) =>
            {
                var (code,length) = codes[table][symbol];
                Put(code,length);
                Put(value,size);
            },() => { if (bits != 0) Put(-1,8-bits); },token);
        }
        Marker(0xd9);
        return output.ToArray();
    }

    // F.1.2. What the blocks of a scan become: a symbol of one of the four tables and the bits behind it.
    void Blocks(Component[] scan,Action<int,int,int,int> put,Action end,CancellationToken token)
    {
        int across = scan.Length == 1 ? Divide(scan[0].Width,8) : columns, down = scan.Length == 1 ? Divide(scan[0].Height,8) : rows;
        var before = new int[scan.Length];
        for (int y = 0; y < down; y++)
        {
            token.ThrowIfCancellationRequested();
            for (int x = 0; x < across; x++)
                for (int k = 0; k < scan.Length; k++)
                {
                    var c = scan[k];
                    int tables = c == frame[0] ? 0 : 2, h = scan.Length == 1 ? 1 : c.H, v = scan.Length == 1 ? 1 : c.V;
                    for (int dy = 0; dy < v; dy++)
                        for (int dx = 0; dx < h; dx++)
                        {
                            var block = c.Coefficients.AsSpan((y*v+dy)*c.Stride*8+(x*h+dx)*64,64);
                            Number(tables,0,block[0]-before[k]);
                            before[k] = block[0];
                            int run = 0;
                            for (int i = 1; i < 64; i++)
                            {
                                if (block[i] == 0) { run++; continue; }
                                for (; run >= 16; run -= 16) put(tables+1,0xf0,0,0);
                                Number(tables+1,run << 4,block[i]);
                                run = 0;
                            }
                            if (run != 0) put(tables+1,0,0,0);
                        }
                }
        }
        end();

        void Number(int table,int run,int value)
        {
            int size = 32-System.Numerics.BitOperations.LeadingZeroCount((uint)Math.Abs(value));
            put(table,run | size,value < 0 ? value-1 : value,size);
        }
    }

    // K.2. The lengths of the shortest codes for how often each symbol comes, none longer than 16 bits. The code of only ones
    // must not be used, so one more symbol takes it.
    static (int[] Sizes,byte[] Symbols) Lengths(long[] counts)
    {
        counts[256] = 1;
        var length = new int[257];
        var queue = new PriorityQueue<int[],(long Count,int Order)>();
        int order = 0;
        for (int i = 256; i >= 0; i--)
            if (counts[i] != 0) queue.Enqueue([i],(counts[i],order++));
        while (queue.TryDequeue(out var a,out var rare) && queue.TryDequeue(out var b,out var next))
        {
            int[] both = [..a,..b];
            foreach (int symbol in both) length[symbol]++;
            queue.Enqueue(both,(rare.Count+next.Count,order++));
        }
        var sizes = new int[Math.Max(17,length.Max()+1)];
        foreach (int n in length)
            if (n != 0) sizes[n]++;
        // Figure K.3. Two codes that are too long become one that is shorter, and one of the short ones is divided for the other.
        for (int i = sizes.Length-1; i > 16; i--)
            while (sizes[i] > 0)
            {
                int j = i-2;
                while (sizes[j] == 0) j--;
                sizes[i] -= 2;
                sizes[i-1]++;
                sizes[j+1] += 2;
                sizes[j]--;
            }
        int last = 16;
        while (sizes[last] == 0) last--;
        sizes[last]--;
        var symbols = Enumerable.Range(0,256).Where(i => length[i] != 0).OrderBy(i => length[i]).ThenBy(i => i).Select(i => (byte)i).ToArray();
        return (sizes[1..17],symbols);
    }

    static (int Code,int Length)[] Codes(int[] sizes,byte[] symbols)
    {
        var result = new (int,int)[256];
        int code = 0, at = 0;
        for (int length = 1; length <= 16; length++)
        {
            for (int i = 0; i < sizes[length-1]; i++) result[symbols[at++]] = (code++,length);
            code <<= 1;
        }
        return result;
    }
}
