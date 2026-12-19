namespace FreeSlate.Html;

// PDF 7.4.6. Use the same T.4 terminating and makeup tables as the TIFF
// reader. A change at zero denotes a black first pixel. A change at the
// right edge is implicit for either reference colour.
static partial class Fax
{
    internal static byte[] EncodePdf(byte[] bytes,PdfCcittEncoding options,CancellationToken token)
    {
        const string eol="000000000001";
        int width=options.Columns;
        if (width is <1 or >100000) throw new ArgumentOutOfRangeException(nameof(options.Columns));
        int stride=(width+7)/8,rows=bytes.Length/stride;
        if (bytes.Length%stride!=0) throw new InvalidDataException("Incomplete CCITT scan line.");
        if (rows>100000 || (long)rows*width>100_000_000)
            throw new InvalidDataException("CCITT fax dimension limit exceeded.");

        using var buffer=new MemoryStream();
        int remaining=8,accumulator=0;
        void Align()
        {
            if (remaining==8) return;
            if (buffer.Length>=Pdf.PdfFile.Limit) throw new InvalidDataException("CCITT output size limit.");
            buffer.WriteByte((byte)accumulator);
            remaining=8;
            accumulator=0;
        }
        void Bit(bool set)
        {
            if (set) accumulator|=1<<(remaining-1);
            if (--remaining==0) Align();
        }
        void Put(string word)
        {
            foreach (char bit in word) Bit(bit=='1');
        }
        void Run(int length,bool white)
        {
            while (length>=2560)
            {
                Put(ExtendedMakeup[^1]);
                length-=2560;
            }
            if (length>=1792) Put(ExtendedMakeup[(length-1792)/64]);
            else if (length>=64) Put((white ? WhiteMakeup : BlackMakeup)[length/64-1]);
            Put((white ? WhiteTerminating : BlackTerminating)[length%64]);
        }

        List<int> current=[],reference=[];
        void OneDimensional()
        {
            int at=0;
            bool white=true;
            foreach (int change in current)
            {
                Run(change-at,white);
                at=change;
                white=!white;
            }
            Run(width-at,white);
        }
        void TwoDimensional()
        {
            int a0=-1,index=0,from=0;
            bool white=true;
            while (a0<width)
            {
                int a1=index<current.Count ? current[index] : width;
                while (from<reference.Count && reference[from]<=a0) from++;
                int opposing=from;
                if ((opposing%2==0)!=white) opposing++;
                int b1=opposing<reference.Count ? reference[opposing] : width;
                int b2=opposing+1<reference.Count ? reference[opposing+1] : width;
                if (b2<a1)
                {
                    Put("0001");
                    a0=b2;
                }
                else if (Math.Abs(a1-b1)<=3)
                {
                    Put((a1-b1) switch
                    {
                        -3=>"0000010", -2=>"000010", -1=>"010", 0=>"1",
                        1=>"011", 2=>"000011", _=>"0000011"
                    });
                    a0=a1;
                    index++;
                    white=!white;
                }
                else
                {
                    int a2=index+1<current.Count ? current[index+1] : width;
                    Put("001");
                    Run(a1-Math.Max(0,a0),white);
                    Run(a2-a1,!white);
                    a0=a2;
                    index+=2;
                }
            }
        }

        int unused=(1<<((-width)&7))-1;
        for (int row=0;row<rows;row++)
        {
            token.ThrowIfCancellationRequested();
            int start=row*stride;
            // A file attachment must round-trip exactly, including padding.
            // Fax cannot describe non-white unused bits at a row's right edge.
            if ((bytes[start+stride-1]&unused)!=(options.BlackIs1 ? 0 : unused))
                throw new InvalidDataException("Non-white CCITT row padding would change the embedded file.");
            if (options.EncodedByteAlign) Align();
            if (options.EndOfLine) Put(eol);
            bool one=options.K==0 || options.K>0 && row%options.K==0;
            if (options.K>0) Bit(one);
            current.Clear();
            bool wasBlack=false;
            for (int x=0;x<width;x++)
            {
                bool black=((bytes[start+x/8]&(128>>(x%8)))!=0)==options.BlackIs1;
                if (black!=wasBlack) current.Add(x);
                wasBlack=black;
            }
            if (one) OneDimensional();
            else TwoDimensional();
            (current,reference)=(reference,current);
        }
        if (options.EndOfBlock)
        {
            if (options.EncodedByteAlign) Align();
            for (int i=0;i<(options.K<0 ? 2 : 6);i++)
            {
                Put(eol);
                if (options.K>0) Bit(true);
            }
        }
        Align();
        return buffer.ToArray();
    }
}
