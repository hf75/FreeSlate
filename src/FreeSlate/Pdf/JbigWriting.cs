using System.Numerics;

namespace FreeSlate.Pdf;

// ISO 32000, 7.4.7. One sequential, embedded page. Palette coding,
// approximate glyph matching, page terminators and file headers are absent.
internal static partial class Jbig2
{
    sealed class Output
    {
        readonly MemoryStream buffer=new();
        int bits,accumulator;

        public void Put(int value,int length)
        {
            for (int i=length-1;i>=0;i--)
            {
                accumulator=(accumulator<<1)|((value>>i)&1);
                if (++bits==8) Align();
            }
        }

        public void Align()
        {
            if (bits==0) return;
            buffer.WriteByte((byte)(accumulator<<(8-bits)));
            bits=accumulator=0;
        }

        public void Bytes(byte[] data)
        {
            Align();
            buffer.Write(data);
        }

        public byte[] Finish()
        {
            Align();
            return buffer.ToArray();
        }
    }

    // One symbol is a fixed 8-column tile, at most eight rows high.
    // The entire bit pattern is the key, including white edge padding.
    // Bound collective bitmap width and the number of placements per region.
    sealed class Tiles(int across,int rows,int height)
    {
        readonly List<ulong> symbols=[];
        readonly int[] ids=new int[across*rows];
        readonly Dictionary<ulong,int> index=[];

        public void Match(byte[] data,int origin,int stride)
        {
            for (int row=0,i=0;row<rows;row++)
                for (int x=0;x<across;x++)
                {
                    ulong key=0;
                    int at=origin+row*height*stride+x;
                    for (int j=0;j<height;j++)
                        key=(key<<8)|(byte)~data[at+j*stride];
                    if (!index.TryGetValue(key,out int id))
                    {
                        index.Add(key,id=symbols.Count);
                        symbols.Add(key);
                    }
                    ids[i++]=id;
                }
        }

        public byte[] Dictionary(CancellationToken token)
        {
            int n=symbols.Count;
            byte[] aggregate=new byte[n*height];
            for (int j=0;j<height;j++)
                for (int i=0;i<n;i++)
                    aggregate[j*n+i]=(byte)(symbols[i]>>(8*(height-1-j)));

            var mmr=Html.Fax.EncodePdf(aggregate,new(n*8,-1,EndOfBlock:false,BlackIs1:true),token);
            var output=new Output();
            output.Put(1,16); // Direct Huffman dictionary using tables D, B and A.
            output.Put(n,32);
            output.Put(n,32);
            standard[3].Write(output,height);
            standard[1].Write(output,8);
            for (int i=1;i<n;i++) output.Put(0,1); // Same width.
            standard[1].Write(output,null);
            standard[0].Write(output,mmr.Length);
            output.Bytes(mmr);
            standard[0].Write(output,0); // Omit none.
            standard[0].Write(output,n); // Export every symbol.
            return output.Finish();
        }

        public byte[] Place(int width,int x,int y)
        {
            var output=new Output();
            output.Put(width,32);
            output.Put(rows*height,32);
            output.Put(x,32);
            output.Put(y,32);
            output.Put(0,8);
            output.Put(0x0011,16); // Huffman, top left, single-row strips.
            output.Put(0,16); // Tables F, H, K.
            output.Put(ids.Length,32);

            // Balanced canonical codes. The first shortCount symbols have
            // one fewer bit. A singleton still has a one-bit code.
            int n=symbols.Count;
            int bits=n==1 ? 1 : 1+BitOperations.Log2((uint)n-1);
            int shortCount=n==1 ? 0 : (1<<bits)-n;
            for (int i=0;i<35;i++) output.Put(i==bits-1 || i==bits ? 1 : 0,4);
            for (int i=0;i<n;i++) output.Put(i<shortCount ? 0 : 1,1);
            output.Align();

            standard[10].Write(output,1); // Initial strip ordinate is -1.
            for (int row=0,i=0;row<rows;row++)
            {
                standard[10].Write(output,row==0 ? 1 : height);
                standard[5].Write(output,0);
                for (int column=0;column<across;column++)
                {
                    if (column!=0) output.Put(1,3); // H, DS=1.
                    int id=ids[i++];
                    if (id<shortCount) output.Put(id,bits-1);
                    else output.Put(id+shortCount,bits);
                }
                standard[7].Write(output,null);
            }
            return output.Finish();
        }
    }

    internal static byte[] Encode(byte[] data,int width,CancellationToken token)
    {
        if (width is <1 or >100000) throw new ArgumentOutOfRangeException(nameof(width));
        int stride=(width+7)/8,height=data.Length/stride;
        if (height==0 || data.Length%stride!=0)
            throw new InvalidDataException("Expected complete JBIG2 rows.");
        // The reader also bounds cumulative region, collective bitmap, ID
        // table and symbol storage. Check the worst case before writing.
        if (height>100000 || (long)stride*((height+7)/8)>380000)
            throw new InvalidDataException("JBIG2 symbol budget exceeded.");
        int unused=(1<<((-width)&7))-1;
        if (unused!=0)
            for (int i=stride-1;i<data.Length;i+=stride)
                if ((data[i]&unused)!=unused)
                    throw new InvalidDataException("Non-white JBIG2 row padding would change the embedded file.");

        var output=new Output();
        int number=0;
        void Segment(int type,byte[] content,bool previous=false)
        {
            output.Put(number,32);
            output.Put(type,8);
            output.Put(previous ? 32 : type==0 ? 1 : 0,8);
            if (previous) output.Put(number-1,number<=256 ? 8 : number<=65536 ? 16 : 32);
            output.Put(1,8);
            output.Put(content.Length,32);
            output.Bytes(content);
            number++;
        }

        var page=new Output();
        page.Put(width,32);
        page.Put(height,32);
        page.Put(0,32);
        page.Put(0,32);
        page.Put(1,8); // Lossless.
        page.Put(0,16);
        Segment(48,page.Finish());
        for (int start=0;start<stride;)
        {
            int across=Math.Min(4096,stride-start);
            for (int y=0;y<height;)
            {
                token.ThrowIfCancellationRequested();
                int lines=Math.Min(8,height-y);
                int rows=Math.Min(4096/across,(height-y)/lines);
                var tiles=new Tiles(across,rows,lines);
                tiles.Match(data,y*stride+start,stride);
                Segment(0,tiles.Dictionary(token));
                Segment(7,tiles.Place(Math.Min(across*8,width-start*8),start*8,y),true);
                y+=rows*lines;
            }
            start+=across;
        }
        return output.Finish();
    }
}
