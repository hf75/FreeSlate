namespace FreeSlate.Pdf;

sealed partial class PrcReader
{
    // Bit-packed UV references are distinct from the Huffman streams.
    sealed class UvMap
    {
        readonly byte[] packed;
        readonly int bits;
        readonly int[] refs;
        readonly PdfPoint3[] uv;
        readonly bool[]? present;
        readonly Dictionary<int,List<PdfPoint3>> history=[];
        int at,next,reference;

        internal UvMap(PrcBits b,int faceCount,int corners)
        {
            int n=b.Count(corners/32+1);
            packed=new byte[n*4];
            for (int i=0;i<packed.Length;i++) packed[i]=(byte)b.Get(8);
            int final=b.Count(32);
            // The producer can leave an empty final 32-bit word.
            bits=n==0 || final==0 && n*32==corners ? n*32 : (n-1)*32+final;
            if (bits>corners || bits<0) throw new InvalidDataException("Invalid PRC texture flags.");
            refs=new int[b.Count(bits)];
            for (int i=0;i<refs.Length;i++) refs[i]=(int)b.Get((int)b.Get(5));
            b.Number();
            int count=b.Count(corners*2);
            if (count%2!=0) throw new InvalidDataException("Invalid PRC texture dimensions.");
            uv=new PdfPoint3[count/2];
            for (int i=0;i<uv.Length;i++) uv[i]=new(b.Float(),b.Float(),0);
            if (!b.Bit()) present=b.Flags(faceCount);
        }
        internal PdfPoint3 Read(int face,int v)
        {
            if (present!=null && !present[face]) return default;
            if (at>=bits) throw new InvalidDataException("Missing PRC texture flag.");
            bool reuse=(packed[at/8]&(1<<(at%8)))!=0;
            at++;
            if (!history.TryGetValue(v,out var values)) history[v]=values=[];
            if (reuse)
            {
                int i=Next(refs,ref reference);
                if ((uint)i>=values.Count) throw new InvalidDataException("Invalid PRC texture reference.");
                // Texture indices are in insertion order, including at a
                // UV seam where one geometric point has several mappings.
                return values[i];
            }
            if (next>=uv.Length) throw new InvalidDataException("Short PRC texture coordinates.");
            values.Add(uv[next]);
            return uv[next++];
        }
        internal void End()
        {
            if (reference!=refs.Length || next!=uv.Length || at!=bits)
                throw new InvalidDataException("Unused PRC texture data.");
        }
    }
}
