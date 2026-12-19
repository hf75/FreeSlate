using System.Numerics;

namespace FreeSlate.Pdf;

// ISO 32000 7.4.9 and T.800 Annexes B, C and D. The reversible writer
// uses one quality layer, one precinct per component per tile and no
// decomposition. A partial border tile has its own actual dimensions.
internal static partial class Jpx
{
    // One arithmetic context set per block. Delay the last byte so a
    // carry can increment it, including a change from FE to FF.
    sealed class MqOutput(byte[] states,byte[] predictions)
    {
        readonly MemoryStream encoded=new();
        uint range=0x8000,code;
        int left=12,previous;

        public void Put(int context,int bit)
        {
            int state=states[context];
            uint q=Codeword.Qe[state];
            range-=q;
            if (bit==predictions[context])
            {
                if (range>=0x8000)
                {
                    code+=q;
                    return;
                }
                if (range<q) range=q;
                else code+=q;
                states[context]=Codeword.NextMps(state);
            }
            else
            {
                if (range<q) code+=q;
                else range=q;
                if (state is 0 or 6 or 14) predictions[context]^=1;
                states[context]=Codeword.NextLps[state];
            }
            do
            {
                range<<=1;
                code<<=1;
                if (--left==0) Emit();
            } while (range<0x8000);
        }

        bool pending;
        void Emit()
        {
            if (previous!=255 && (code&0x8000000)!=0)
            {
                previous++;
                code&=0x7ffffff;
            }
            if (pending) encoded.WriteByte((byte)previous);
            pending=true;
            left=previous==255 ? 7 : 8;
            int shift=27-left;
            previous=(int)(code>>shift);
            code&=(1u<<shift)-1;
        }

        public byte[] Finish()
        {
            uint high=code+range;
            code|=0xffff;
            if (code>=high) code-=0x8000;
            code<<=left;
            Emit();
            code<<=left;
            Emit();
            if (previous!=255) encoded.WriteByte((byte)previous);
            return encoded.ToArray();
        }
    }

    sealed partial class Coefficients
    {
        public void Encode(Stream target,PdfRasterPage image,int components,int c,int left,int top)
        {
            int bits=image.BitsPerComponent;
            int stride=(image.Columns*components*bits+7)/8;
            int[] source=new int[values.Length];
            int max=0;
            for (int y=0;y<height;y++)
                for (int x=0;x<width;x++)
                {
                    int sample=PdfFile.Sample(image.Samples,(top+y)*stride,(left+x)*components+c,bits);
                    int value=sample-(1<<(bits-1));
                    source[(y+1)*pitch+x+1]=value;
                    max=Math.Max(max,Math.Abs(value));
                }
            if (max==0)
            {
                target.WriteByte(0); // Empty packet.
                return;
            }

            Reset();
            var arithmetic=new MqOutput(states,predictions);
            int planes=1+BitOperations.Log2((uint)max);
            int passes=3*planes-2;
            for (int p=0;p<passes;p++)
                WritePass(arithmetic,source,p%3,planes-1-(p+2)/3);
            byte[] stream=arithmetic.Finish();

            var header=new PacketOutput(target);
            header.Put(3,2); // Nonempty packet, first inclusion at layer zero.
            header.Put(1,bits+2-planes); // Guard bits = 2.
            if (passes==1) header.Put(0,1);
            else if (passes<=5) header.Put(12+passes-3,4);
            else if (passes<=36) header.Put(0x1e0+passes-6,9);
            else header.Put(0xff80+passes-37,16);
            int n=3+BitOperations.Log2((uint)passes);
            while ((1<<n)<=stream.Length)
            {
                header.Put(1,1);
                n++;
            }
            header.Put(0,1);
            header.Put(stream.Length,n);
            header.Align();
            target.Write(stream);
        }

        void WritePass(MqOutput coder,int[] source,int kind,int plane)
        {
            for (int y=0;y<height;y+=4)
            for (int x=0;x<width;x++)
            {
                int start=(y+1)*pitch+x+1,rows=Math.Min(4,height-y),first=-1;
                if (kind==0 && rows==4 && CanRun(start))
                {
                    first=0;
                    while (first<4 && (Math.Abs(source[start+pitch*first])>>plane)==0) first++;
                    coder.Put(17,first==4 ? 0 : 1);
                    if (first==4) continue;
                    coder.Put(18,first>>1);
                    coder.Put(18,first&1);
                }
                for (int j=Math.Max(0,first);j<rows;j++)
                {
                    int i=start+j*pitch;
                    if (visited[i]) continue;
                    int bit=(Math.Abs(source[i])>>plane)&1;
                    if (kind==2)
                    {
                        if (values[i]==0) continue;
                        int ctx=Math.Abs(values[i])>=(8L<<plane) ? 16 : Context(i,false)!=0 ? 15 : 14;
                        coder.Put(ctx,bit);
                        values[i]+=Math.Sign(values[i])*((2L*bit-1)<<plane);
                        continue;
                    }
                    if (values[i]!=0) continue;
                    if (j!=first)
                    {
                        int ctx=Context(i,false);
                        if (kind==1)
                        {
                            if (ctx==0) continue;
                            visited[i]=true;
                        }
                        coder.Put(ctx,bit);
                        if (bit==0) continue;
                    }
                    int negative=source[i]<0 ? 1 : 0;
                    int context=SignContext(i,false,out int prediction);
                    coder.Put(context,negative^prediction);
                    values[i]=(negative==0 ? 3L : -3L)<<plane;
                }
            }
            if (kind==0) Array.Clear(visited);
        }
    }

    sealed class PacketOutput(Stream target)
    {
        int value,left=8;
        public void Put(int code,int n)
        {
            for (int i=n-1;i>=0;i--)
            {
                value=(value<<1)|((code>>i)&1);
                if (--left==0)
                {
                    target.WriteByte((byte)value);
                    left=value==255 ? 7 : 8;
                    value=0;
                }
            }
        }

        public void Align()
        {
            if (left!=8) Put(0,left);
        }
    }
}
