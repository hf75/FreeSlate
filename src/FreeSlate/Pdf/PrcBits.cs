namespace FreeSlate.Pdf;

// PRC stream uses most significant bit first, with low-order octets first
// for integers. The packed prefix-code payloads have their own bit order.
sealed class PrcBits(byte[] bytes)
{
    internal int Position { get; set; }
    internal int Available => bytes.Length*8-Position;
    internal bool Bit()
    {
        if (Position>=bytes.Length*8) throw new InvalidDataException("Short PRC stream.");
        return (bytes[Position/8] & (128>>(Position++%8)))!=0;
    }
    internal uint Get(int n)
    {
        if ((uint)n>32 || n>Available) throw new InvalidDataException("Invalid PRC field.");
        uint value=0;
        while (n>0)
        {
            int k=Math.Min(n,8-Position%8);
            value=(value<<k) | (uint)(bytes[Position/8]>>(8-Position%8-k) & ((1<<k)-1));
            Position+=k;
            n-=k;
        }
        return value;
    }
    internal uint UInt()
    {
        uint result=0;
        for (int shift=0;Bit();shift+=8)
        {
            if (shift>=32) throw new InvalidDataException("Long PRC integer.");
            result|=Get(8)<<shift;
        }
        return result;
    }
    internal int Count(int max=8_000_000)
    {
        uint value=UInt();
        if (value>max) throw new InvalidDataException("PRC count limit.");
        return (int)value;
    }
    internal void Expect(uint value)
    {
        if (UInt()!=value) throw new InvalidDataException("Unexpected PRC entity.");
    }
    internal string? Text()
    {
        if (!Bit()) return null;
        int n=Count(Math.Min(1_048_576,Available/8));
        byte[] s=new byte[n];
        for (int i=0;i<n;i++) s[i]=(byte)Get(8);
        return new System.Text.UTF8Encoding(false,true).GetString(s);
    }
    internal float Float()
    {
        uint data=Get(8) | Get(8)<<8 | Get(8)<<16 | Get(8)<<24;
        float value=BitConverter.UInt32BitsToSingle(data);
        return float.IsFinite(value) ? value : throw new InvalidDataException("Invalid PRC float.");
    }

    static readonly Dictionary<int,(bool Exact,ulong Bits)> codes=NumberCodes();
    static Dictionary<int,(bool,ulong)> NumberCodes()
    {
        Dictionary<int,(bool,ulong)> result=[];
        var runs=PrcCodes.Exponents;
        for (int i=0;i<runs.Length;i++)
        {
            int end=i+1<runs.Length ? runs[i+1].First : 2048;
            var (start,code)=runs[i];
            for (int j=start;j<end;j++)
                result.Add(code++, (false,(ulong)j<<52));
        }
        foreach (var (prefix,bits) in PrcCodes.Literals) result.Add(prefix,(true,bits));
        return result;
    }
    internal double Number()
    {
        int code=1;
        (bool Exact,ulong Bits) atom;
        do
        {
            if (code>=1<<22) throw new InvalidDataException("Invalid PRC real.");
            code=code*2+(Bit()?1:0);
        } while (!codes.TryGetValue(code,out atom));
        if (atom is (true,0)) return 0;
        ulong raw=atom.Bits;
        if (Bit()) raw|=1ul<<63;
        if (!atom.Exact && Bit())
        {
            raw|=(ulong)Get(4)<<48;
            int shift=40;
            while (shift>=0)
            {
                if (Bit()) raw|=(ulong)Get(8)<<shift;
                else
                {
                    int distance=(int)Get(3);
                    if (distance is 0 or 6)
                    {
                        ulong repeated=raw>>(shift+8) & 255;
                        while (shift>0)
                        {
                            raw|=repeated<<shift;
                            shift-=8;
                        }
                        raw|=distance==6 ? Get(8) : repeated;
                        break;
                    }
                    int from=shift+distance*8;
                    if (from>48) throw new InvalidDataException("Invalid PRC byte reference.");
                    raw|=(raw>>from & 255)<<shift;
                }
                shift-=8;
            }
        }
        var result=BitConverter.UInt64BitsToDouble(raw);
        return double.IsFinite(result) ? result : throw new InvalidDataException("Nonfinite PRC real.");
    }
    internal PdfPoint3 Point() => new(Number(),Number(),Number());

    internal int[] Integers(int max=8_000_000)
    {
        int[] values=new int[Count(Math.Min(max,Available))];
        for (int i=0;i<values.Length;i++) values[i]=Count(int.MaxValue);
        return values;
    }
    internal bool[] Flags(int n)
    {
        if (n>Available || n>32_000_000) throw new InvalidDataException("Invalid PRC flags.");
        bool[] array=new bool[n];
        for (int i=0;i<n;i++) array[i]=Bit();
        return array;
    }
    int Signed(int width)
    {
        if (width==0) return 0;
        bool negative=Bit();
        long value=Get(width-1);
        return checked((int)(negative ? -value : value));
    }
    internal int[] Deltas()
    {
        int[] data=Array(6);
        for (int i=0;i<data.Length;i++) data[i]=Signed(data[i]);
        return data;
    }
    internal int[] Indices(bool? compress=null)
    {
        int[] data=Array(6,false,compress);
        int width=0, value=0;
        for (int i=0;i<data.Length;i++)
        {
            int delta=data[i];
            width+=delta>=128 ? delta-256 : delta>=32 ? delta-64 : delta;
            if (width is <1 or >33) throw new InvalidDataException("Invalid PRC delta width.");
            value=checked(value+Signed(width));
            data[i]=value;
        }
        return data;
    }
    internal int[] Array(int width,bool wide=false,bool? compress=null)
    {
        bool packed=compress??Bit();
        const int limit=12_000_000;
        int n=Count(Math.Min(limit,Available/(packed?32:wide?16:8)));
        if (!packed)
        {
            int[] values=new int[n];
            for (int i=0;i<n;i++) values[i]=(int)(Get(8) | (wide?Get(8)<<8:0));
            return values;
        }
        byte[] buffer=new byte[n*4];
        for (int i=0;i<buffer.Length;i++) buffer[i]=(byte)Get(8);
        int used=0;
        uint Lsb(int count)
        {
            if ((uint)count>32 || used+count>buffer.Length*8)
                throw new InvalidDataException("Short PRC Huffman payload.");
            uint value=0;
            for (int i=0;i<count;)
            {
                int k=Math.Min(count-i,8-used%8);
                value|=(uint)(buffer[used/8]>>(used%8) & ((1<<k)-1))<<i;
                i+=k;
                used+=k;
            }
            return value;
        }
        int size=(int)Lsb(width+1), field=(int)Lsb(8);
        if (size>1<<width || field>32) throw new InvalidDataException("Invalid PRC prefix table.");
        Dictionary<ulong,int> symbols=new(size);
        int longest=0;
        for (int i=0;i<size;i++)
        {
            int value=(int)Lsb(width), length=(int)Lsb(field);
            ulong code=(1ul<<length) | Lsb(length);
            if (length==0 || !symbols.TryAdd(code,value))
                throw new InvalidDataException("Duplicate PRC prefix.");
            longest=Math.Max(longest,length);
        }
        uint count=Lsb(32);
        if (count>limit || count>buffer.Length*8-used)
            throw new InvalidDataException("PRC symbol count limit.");
        int[] result=new int[count];
        for (int i=0;i<result.Length;i++)
        {
            ulong code=1;
            do
            {
                if (code>=1ul<<longest) throw new InvalidDataException("Unknown PRC prefix.");
                code=code*2+Lsb(1);
            } while (!symbols.TryGetValue(code,out result[i]));
        }
        uint final=UInt();
        if (final>32 || used!=32*(n-1)+final && !(final==0 && used==n*32))
            throw new InvalidDataException("Invalid PRC Huffman bit count.");
        return result;
    }
}
