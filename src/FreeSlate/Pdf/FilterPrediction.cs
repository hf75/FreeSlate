namespace FreeSlate.Pdf;

internal static partial class FilterWriter
{
    // 7.4.4.2. The encoder has already assigned the string for a prefix
    // when the decoder still needs the next code to reconstruct that string.
    // Track the decoder's table size separately, including before EOD.
    static byte[] Lzw(byte[] data,int early,CancellationToken token)
    {
        using var output=new MemoryStream();
        var table=new Dictionary<int,int>(4096);
        int bits=9,next=258,buffer=0,used=0;
        bool first=true;
        void Emit(int code)
        {
            buffer=buffer<<bits | code;
            used+=bits;
            while (used>=8)
            {
                used-=8;
                Size(output.Length+1);
                output.WriteByte((byte)(buffer>>used));
            }
            buffer&=(1<<used)-1;
        }
        void Clear()
        {
            Emit(256);
            table.Clear();
            next=258;
            bits=9;
            first=true;
        }
        void Prefix(int prefix)
        {
            Emit(prefix);
            if (!first && ++next+early==1<<bits && bits<12) bits++;
            first=false;
        }

        Clear();
        if (data.Length!=0)
        {
            int prefix=data[0];
            for (int i=1;i<data.Length;i++)
            {
                if ((i&65535)==0) token.ThrowIfCancellationRequested();
                int key=prefix<<8 | data[i];
                if (table.TryGetValue(key,out int longer))
                {
                    prefix=longer;
                    continue;
                }
                Prefix(prefix);
                table.Add(key,258+table.Count);
                if (258+table.Count==4096) Clear();
                prefix=data[i];
            }
            Prefix(prefix);
        }
        Emit(257);
        if (used!=0)
        {
            Size(output.Length+1);
            output.WriteByte((byte)(buffer<<(8-used)));
        }
        return output.ToArray();
    }

    // 7.4.4.4. TIFF differences are per sample and PNG differences
    // per byte. Both formats restart on a byte-aligned row boundary.
    static byte[] Predict(byte[] data,PdfLosslessFilter p,CancellationToken token)
    {
        int bits=p.BitsPerComponent,colors=p.Colors;
        int samples=checked(colors*p.Columns),stride=checked((samples*bits+7)/8);
        if (data.Length%stride!=0) throw new InvalidDataException("Incomplete predictor row.");
        if (p.Predictor==2)
        {
            // Copy unused padding bits verbatim, including the final partial byte.
            var encoded=(byte[])data.Clone();
            for (int row=0;row<data.Length;row+=stride)
            {
                token.ThrowIfCancellationRequested();
                for (int s=colors;s<samples;s++)
                {
                    if ((s&65535)==0) token.ThrowIfCancellationRequested();
                    int value=PdfFile.Sample(data,row,s,bits)-PdfFile.Sample(data,row,s-colors,bits);
                    int at=row+s*bits/8;
                    if (bits==16)
                    {
                        encoded[at]=(byte)(value>>8);
                        encoded[at+1]=(byte)value;
                    }
                    else
                    {
                        int shift=8-bits-s*bits%8,mask=((1<<bits)-1)<<shift;
                        encoded[at]=(byte)((encoded[at]&~mask) | (value<<shift & mask));
                    }
                }
            }
            return encoded;
        }

        int pixel=(bits*colors+7)/8;
        var png=new byte[Size(data.Length+(long)data.Length/stride)];
        int dest=0;
        for (int row=0;row<data.Length;row+=stride)
        {
            token.ThrowIfCancellationRequested();
            int algorithm=p.Predictor-10;
            if (algorithm==5)
            {
                // Pick the least total absolute signed residual. Stable
                // order resolves ties in favour of the lower filter number.
                long best=long.MaxValue;
                for (int candidate=0;candidate<5;candidate++)
                {
                    long score=0;
                    for (int x=0;x<stride && score<best;x++)
                    {
                        if ((x&65535)==0) token.ThrowIfCancellationRequested();
                        score+=Math.Abs((int)(sbyte)Residual(row,x,candidate));
                    }
                    if (score<best) (best,algorithm)=(score,candidate);
                }
            }
            png[dest++]=(byte)algorithm;
            for (int x=0;x<stride;x++)
            {
                if ((x&65535)==0) token.ThrowIfCancellationRequested();
                png[dest++]=Residual(row,x,algorithm);
            }
        }
        return png;

        byte Residual(int row,int x,int algorithm)
        {
            int i=row+x;
            int a=x<pixel ? 0 : data[i-pixel];
            int b=row==0 ? 0 : data[i-stride];
            int c=row==0 || x<pixel ? 0 : data[i-stride-pixel];
            int prediction=algorithm switch
            {
                0=>0, 1=>a, 2=>b, 3=>(a+b)/2, _=>Paeth(a,b,c)
            };
            return (byte)(data[i]-prediction);
        }
    }

    static int Paeth(int a,int b,int c)
    {
        int p=a+b-c;
        int left=Math.Abs(p-a),up=Math.Abs(p-b),corner=Math.Abs(p-c);
        return left<=up && left<=corner ? a : up<=corner ? b : c;
    }
}
