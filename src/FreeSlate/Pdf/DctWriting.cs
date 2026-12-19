using System.Numerics;

namespace FreeSlate.Pdf;

// ISO 32000 7.4.8, T.81 Annexes B, C, F and G. This encoder keeps every
// colour component at full resolution. The PDF DecodeParms carry the
// transform selector. The JPEG stream supplies its own coding tables.
internal sealed partial class Dct
{
    internal sealed class Encoder(int width,int height,int count,byte[] pixels,
        PdfDctOptions options,CancellationToken token)
    {
        readonly MemoryStream output=new();
        readonly int[] quant=new int[64];
        readonly int[] predictors=new int[count];
        readonly (int Code,int Length)[] acTable=new (int,int)[256];
        readonly bool transform=(options.ColorTransform ?? (count==3 ? 1 : 0))==1;
        int buffer,bits;

        public byte[] Encode()
        {
            if (width is <1 or >65535 || height is <1 or >65535 || count is <1 or >4 ||
                (long)width*height>40000000 || pixels.Length!=width*height*count)
                throw new InvalidDataException("Invalid JPEG sample dimensions.");
            if (options.Quality is <1 or >100 || options.RestartInterval is <0 or >65535 ||
                options.ColorTransform is not (null or 0 or 1) || transform && count<3)
                throw new ArgumentException("Invalid JPEG encoding options.");
            token.ThrowIfCancellationRequested();
            Marker(0xd8);
            Quantization();
            Marker(options.Progressive ? 0xc2 : 0xc0);
            Word(8+3*count);
            Byte(8);
            Word(height);
            Word(width);
            Byte(count);
            for (int c=0;c<count;c++)
            {
                Byte(ComponentId(c));
                Byte(0x11);
                Byte(0);
            }
            Tables();
            if (options.RestartInterval!=0)
            {
                Marker(0xdd);
                Word(4);
                Word(options.RestartInterval);
            }
            Scan(0,count,0,options.Progressive ? 0 : 63);
            if (options.Progressive)
                for (int c=0;c<count;c++) Scan(c,1,1,63);
            Marker(0xd9);
            return output.ToArray();
        }

        int ComponentId(int c) => transform || count<=2 ? c+1 : count==3 ? "RGB"[c] : "CMYK"[c];

        void Byte(int value)
        {
            if (output.Length>=PdfFile.Limit) throw new InvalidDataException("JPEG output size limit.");
            output.WriteByte((byte)value);
        }
        void Word(int value) { Byte(value>>8); Byte(value); }
        void Marker(int id) { Byte(0xff); Byte(id); }

        void Quantization()
        {
            Marker(0xdb);
            Word(67);
            Byte(0);
            // A smooth radial weighting with unit steps at quality 100.
            double scale=options.Quality<50 ? 50.0/options.Quality : (100-options.Quality)/50.0;
            for (int i=0;i<64;i++)
            {
                int u=ZigZag[i]&7,v=ZigZag[i]>>3;
                int q=(int)Math.Round((6+u+v+u*u+v*v)*scale);
                Byte(quant[i]=Math.Clamp(q,1,255));
            }
        }

        void Tables()
        {
            // Fixed four-bit magnitude categories for DC. For AC, reserve
            // shorter canonical prefixes for EOB and small, frequent values.
            var words=new List<(int Size,int Value)> { (2,0),(6,240) };
            for (int run=0;run<16;run++)
                for (int n=1;n<=10;n++)
                {
                    int length=run==0 && n<=3 ? 4 : run==0 && n<=8 || run==1 && n<=3 ? 6 : 9;
                    words.Add((length,(run<<4)|n));
                }
            Marker(0xc4);
            Word(2+17+12+17+words.Count);
            Byte(0);
            for (int i=1;i<=16;i++) Byte(i==4 ? 12 : 0);
            for (int i=0;i<=11;i++) Byte(i);
            Byte(0x10);
            for (int i=1;i<=16;i++) Byte(words.Count(t=>t.Size==i));
            int code=0,last=0;
            foreach (var (length,value) in words.OrderBy(t=>t.Size))
            {
                code<<=length-last;
                acTable[value]=(code++,length);
                last=length;
                Byte(value);
            }
        }

        void Put(int value,int n)
        {
            buffer=(buffer<<n)|(value&((1<<n)-1));
            bits+=n;
            while (bits>=8)
            {
                bits-=8;
                int octet=(buffer>>bits)&255;
                Byte(octet);
                if (octet==255) Byte(0);
            }
        }
        void FinishInterval()
        {
            if (bits>0) Put(-1,8-bits);
            buffer=0;
            Array.Clear(predictors);
        }

        void Ac(int value)
        {
            var word=acTable[value];
            Put(word.Code,word.Length);
        }

        void Number(int value,int run)
        {
            int n=32-BitOperations.LeadingZeroCount((uint)Math.Abs(value));
            if (run<0) Put(n,4);
            else Ac((run<<4)|n);
            Put(value<0 ? value-1 : value,n);
        }

        void Scan(int offset,int components,int first,int last)
        {
            Marker(0xda);
            Word(6+2*components);
            Byte(components);
            for (int i=0;i<components;i++)
            {
                Byte(ComponentId(offset+i));
                Byte(0);
            }
            Byte(first);
            Byte(last);
            Byte(0);
            int units=0,marker=0;
            for (int y=0;y<height;y+=8)
                for (int x=0;x<width;x+=8)
                {
                    if ((x&1023)==0) token.ThrowIfCancellationRequested();
                    if (options.RestartInterval!=0 && units==options.RestartInterval)
                    {
                        FinishInterval();
                        Marker(0xd0+(marker++&7));
                        units=0;
                    }
                    for (int i=0;i<components;i++) Block(x,y,offset+i,first,last);
                    units++;
                }
            FinishInterval();
        }

        int Sample(int at,int c)
        {
            if (!transform || c==3) return pixels[at+c];
            int r=pixels[at],g=pixels[at+1],b=pixels[at+2];
            if (count==4) (r,g,b)=(255-r,255-g,255-b);
            double result=c switch
            {
                0=>.299*r+.587*g+.114*b,
                1=>128-.168736*r-.331264*g+.5*b,
                _=>128+.5*r-.4186876*g-.0813124*b
            };
            return Math.Clamp((int)Math.Floor(result+.5),0,255);
        }

        static double Weight(int x,int k) => x<4 ? Basis[8*x+k] :
            (k%2==0 ? 1 : -1)*Basis[8*(7-x)+k];

        void Block(int left,int top,int c,int first,int last)
        {
            Span<double> intermediate=stackalloc double[64];
            Span<int> row=stackalloc int[8];
            int sum=0;
            for (int y=0;y<8;y++)
            {
                int start=Math.Min(top+y,height-1)*width;
                for (int x=0;x<8;x++)
                {
                    int at=(start+Math.Min(left+x,width-1))*count;
                    row[x]=Sample(at,c)-128;
                    sum+=row[x];
                }
                if (last==0) continue;
                for (int u=0;u<8;u++)
                {
                    double value=0;
                    for (int x=0;x<8;x++) value+=Weight(x,u)*row[x];
                    intermediate[8*y+u]=value;
                }
            }
            if (first==0)
            {
                int dc=(int)Math.Round(sum/(8.0*quant[0]),MidpointRounding.AwayFromZero);
                Number(dc-predictors[c],-1);
                predictors[c]=dc;
            }

            int run=0;
            for (int i=1;i<=last;i++)
            {
                int u=ZigZag[i]&7,v=ZigZag[i]>>3;
                double value=0;
                for (int y=0;y<8;y++) value+=Weight(y,v)*intermediate[8*y+u];
                int ac=(int)Math.Round(value/quant[i],MidpointRounding.AwayFromZero);
                if (ac==0) { run++; continue; }
                while (run>=16)
                {
                    Ac(0xf0);
                    run-=16;
                }
                Number(ac,run);
                run=0;
            }
            if (run>0) Ac(0);
        }
    }
}
