using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Pdf;

// ECMA-363 9.2, 10. A block starts on a byte boundary. After the first
// compressed field even a literal byte goes through the same arithmetic
// interval, with the significance of its bits reversed.
sealed class U3dBits(ReadOnlyMemory<byte> data,bool plain)
{
    static readonly UTF8Encoding Utf8=new(false,true);
    public int Position { get; private set; }
    public int Remaining => data.Length-Position;
    int bit=-1,lo,hi=65535,code;
    readonly Dictionary<int,Histogram> models=[];
    int operations=50_000_000;

    public ReadOnlyMemory<byte> Bytes(int n)
    {
        if (bit>=0 || n<0 || n>Remaining) throw new InvalidDataException("Short U3D block.");
        int start=Position;
        Position+=n;
        return data.Slice(start,n);
    }
    public void Align() => Bytes((-Position)&3);
    int Next()
    {
        int at=bit++;
        if (at>=data.Length*8L) throw new InvalidDataException("Truncated U3D arithmetic code.");
        return (data.Span[at>>3]>>(at&7))&1;
    }
    int Slot(int total)
    {
        if (--operations<0) throw new InvalidDataException("U3D symbol limit.");
        if (bit<0)
        {
            bit=Position*8;
            for (int i=0;i<16;i++) code=2*code+Next();
        }
        return ((code-lo+1)*total-1)/(hi-lo+1);
    }
    void Narrow(int cum,int count,int total)
    {
        int width=hi-lo+1;
        hi=lo+width*(cum+count)/total-1;
        lo+=width*cum/total;
        if (code<lo || code>hi) throw new InvalidDataException("Invalid U3D coding interval.");
        while (true)
        {
            int start;
            if (hi<32768) start=0;
            else if (lo>=32768) start=32768;
            else if (lo>=16384 && hi<49152) start=16384;
            else break;
            code=2*(code-start)+Next();
            lo=2*(lo-start);
            hi=2*(hi-start)+1;
        }
    }

    public int Byte()
    {
        if (bit<0) return Bytes(1).Span[0];
        int b=Slot(256);
        Narrow(b,1,256);
        b=((b&0xaa)>>1)|((b&0x55)<<1);
        b=((b&0xcc)>>2)|((b&0x33)<<2);
        return (b>>4)|((b&15)<<4);
    }
    public int Short() => bit<0 ? BinaryPrimitives.ReadUInt16LittleEndian(Bytes(2).Span) : Byte()|Byte()<<8;
    public uint Word() => bit<0 ? BinaryPrimitives.ReadUInt32LittleEndian(Bytes(4).Span) : (uint)(Short()|Short()<<16);
    public int Count(int max=4_000_000)
    {
        uint n=Word();
        if (n>max) throw new InvalidDataException("U3D count limit.");
        return (int)n;
    }
    public double Real()
    {
        float f=BitConverter.UInt32BitsToSingle(Word());
        return float.IsFinite(f) ? f : throw new InvalidDataException("Nonfinite U3D coordinate.");
    }
    public PdfPoint3 Point() => new(Real(),Real(),Real());
    public PdfPoint3 Quad() { var p=Point(); Real(); return p; }
    public PdfMatrix3 Matrix() => new(Quad(),Quad(),Quad(),Quad());
    public string Name()
    {
        int n=Short();
        if (bit<0) return Utf8.GetString(Bytes(n).Span);
        var bytes=new byte[n];
        for (int i=0;i<n;i++) bytes[i]=(byte)Byte();
        return Utf8.GetString(bytes);
    }

    public int Index(int range)
    {
        if (range<=0) throw new InvalidDataException("Empty U3D index range.");
        if (plain || range>0x3ffe) return Count(range-1);
        int value=Slot(range);
        Narrow(value,1,range);
        return value;
    }
    public uint Symbol(int context,int bits=32)
    {
        uint Literal() => bits==8 ? (uint)Byte() : bits==16 ? (uint)Short() : Word();
        if (plain) return Literal();
        if (!models.TryGetValue(context,out var model)) models.Add(context,model=new());
        var (index,cum,count)=model.Find(Slot(model.Total));
        Narrow(cum,count,model.Total);
        model.Add(index);
        if (index>0) return (uint)(index-1);
        uint value=Literal();
        if (value<65535) model.Add((int)value+1);
        return value;
    }

    // Fenwick tree over the observed symbols. Escape is index zero.
    sealed class Histogram
    {
        int[] counts=[1,0,0,0],tree=[0,1,1,0,1];
        public int Total { get; private set; }=1;
        public (int Index,int Before,int Count) Find(int slot)
        {
            int index=0,sum=0;
            for (int bit=counts.Length>>1;bit>0;bit>>=1)
            {
                int next=index+bit;
                if (sum+tree[next]<=slot) { sum+=tree[next]; index=next; }
            }
            return (index,sum,counts[index]);
        }
        public void Add(int symbol)
        {
            if (Total>=8191 || symbol>=counts.Length)
            {
                if (Total>=8191)
                {
                    for (int i=0;i<counts.Length;i++) counts[i]>>=1;
                    counts[0]++;
                }
                int size=counts.Length;
                while (size<=symbol) size*=2;
                if (size>counts.Length)
                {
                    Array.Resize(ref counts,size);
                    tree=new int[size+1];
                }
                else Array.Clear(tree);
                Total=0;
                for (int i=1;i<=size;i++)
                {
                    Total+=counts[i-1];
                    tree[i]+=counts[i-1];
                    int next=i+(i&-i);
                    if (next<=size) tree[next]+=tree[i];
                }
            }
            counts[symbol]++;
            Total++;
            for (int i=symbol+1;i<tree.Length;i+=i&-i) tree[i]++;
        }
    }
}
