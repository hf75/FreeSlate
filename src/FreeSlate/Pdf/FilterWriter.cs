using System.IO.Compression;

namespace FreeSlate
{
    /// <summary>CCITT scan lines of a binary payload. Unused low bits
    /// on the right must represent white to preserve the original bytes.</summary>
    public sealed record PdfCcittEncoding(int Columns=1728,int K=0,bool EndOfLine=false,
        bool EncodedByteAlign=false,bool EndOfBlock=true,bool BlackIs1=false);

    /// <summary>A lossless, one-page bitonal image. Samples use one bit
    /// per pixel, white is one and each row ends in white padding.</summary>
    public sealed record PdfJbig2Encoding(int Columns=1728)
    {
        /// <summary>Encode a PDF image XObject payload for JBIG2Decode.
        /// Use DeviceGray, one bit per component and no globals.</summary>
        public byte[] Encode(byte[] samples,CancellationToken token=default)
        {
            ArgumentNullException.ThrowIfNull(samples);
            token.ThrowIfCancellationRequested();
            return Pdf.Jbig2.Encode(samples,Columns,token);
        }
    }

    /// <summary>A lossless filter for a newly embedded file. Name is a complete
    /// PDF filter name without the slash. Predictor parameters belong to
    /// FlateDecode and LZWDecode. EarlyChange applies to LZWDecode alone.</summary>
    public sealed record PdfLosslessFilter(string Name,int Predictor=1,int Colors=1,
        int BitsPerComponent=8,int Columns=1,int EarlyChange=1,PdfCcittEncoding? Fax=null,
        PdfJbig2Encoding? Jbig2=null)
    {
        internal int ScanLines { get; init; }
    }
}

namespace FreeSlate.Pdf
{
    // 7.3.8.2 and 7.4.1. Encode back to front and describe the actual
    // decoding order. Keep encryption outside the filter pipeline.
    internal static partial class FilterWriter
    {
        const int Limit = PdfFile.Limit;

        internal static PdfLosslessFilter[] Snapshot(IReadOnlyList<PdfLosslessFilter> filters)
        {
            ArgumentNullException.ThrowIfNull(filters);
            if (filters.Count>16) throw new InvalidDataException("PDF filter chain limit.");
            var copy = new PdfLosslessFilter[filters.Count];
            for (int i=0;i<copy.Length;i++)
            {
                var stage = filters[i] ?? throw new ArgumentException("Missing filter stage.");
                if (stage.Name is not ("ASCIIHexDecode" or "ASCII85Decode" or "RunLengthDecode" or "LZWDecode" or "FlateDecode" or "CCITTFaxDecode" or "JBIG2Decode"))
                    throw new ArgumentException("Unsupported lossless PDF filter.");
                if (stage.EarlyChange!=1 && (stage.EarlyChange!=0 || stage.Name!="LZWDecode"))
                    throw new ArgumentException("EarlyChange must be 0 or 1 for LZWDecode.");
                if (stage.Predictor is not (1 or 2 or >=10 and <=15) ||
                    stage.Predictor!=1 && stage.Name is not ("LZWDecode" or "FlateDecode"))
                    throw new ArgumentException("Invalid predictor for this filter.");
                if (stage.Predictor==1 && (stage.Colors!=1 || stage.BitsPerComponent!=8 || stage.Columns!=1))
                    throw new ArgumentException("Row parameters require a predictor.");
                if (stage.Colors is <1 or >32 || stage.Columns is <1 or >1_000_000 ||
                    stage.BitsPerComponent is not (1 or 2 or 4 or 8 or 16))
                    throw new ArgumentException("Invalid or unsupported predictor dimensions.");
                if (stage.Name!="CCITTFaxDecode" && stage.Fax!=null)
                    throw new ArgumentException("Fax parameters apply only to CCITTFaxDecode.");
                if (stage.Name!="JBIG2Decode" && stage.Jbig2!=null)
                    throw new ArgumentException("JBIG2 parameters apply only to JBIG2Decode.");
                copy[i]=stage;
            }
            return copy;
        }

        internal static void Describe(Dict dictionary,PdfLosslessFilter[] stages)
        {
            if (stages.Length==0) return;
            dictionary["Filter"]=stages.Length==1 ? stages[0].Name : stages.Select(s=>(object)s.Name).ToArray();
            object?[] parameters = new object?[stages.Length];
            bool any=false;
            for (int i=0;i<stages.Length;i++)
            {
                var stage = stages[i];
                if (stage.Fax is { } fax)
                {
                    parameters[i]=new Dict
                    {
                        ["Columns"]=fax.Columns,["Rows"]=stage.ScanLines,["K"]=fax.K,
                        ["EndOfLine"]=fax.EndOfLine,["EncodedByteAlign"]=fax.EncodedByteAlign,
                        ["EndOfBlock"]=fax.EndOfBlock,["BlackIs1"]=fax.BlackIs1
                    };
                    any=true;
                    continue;
                }
                if (stage.Predictor==1 && stage.EarlyChange==1) continue;
                var entry = new Dict();
                if (stage.Predictor!=1)
                {
                    entry["Predictor"]=stage.Predictor;
                    entry["Colors"]=stage.Colors;
                    entry["Columns"]=stage.Columns;
                    entry["BitsPerComponent"]=stage.BitsPerComponent;
                }
                if (stage.EarlyChange==0) entry["EarlyChange"]=0;
                parameters[i]=entry;
                any=true;
            }
            if (any) dictionary["DecodeParms"] = stages.Length==1 ? parameters[0] : parameters;
        }

        internal static byte[] Encode(byte[] source,PdfLosslessFilter[] stages,CancellationToken token)
        {
            long budget=512L*1024*1024;
            byte[] data=source;
            for (int i=stages.Length-1;i>=0;i--)
            {
                token.ThrowIfCancellationRequested();
                var stage=stages[i];
                if ((budget-=data.Length)<0) throw new InvalidDataException("PDF encoding budget exceeded.");
                if (stage.Predictor!=1)
                {
                    data=Predict(data,stage,token);
                    if ((budget-=data.Length)<0) throw new InvalidDataException("PDF predictor budget exceeded.");
                }
                if (stage.Name=="CCITTFaxDecode")
                {
                    var options=stage.Fax ?? new PdfCcittEncoding();
                    var compressed=Html.Fax.EncodePdf(data,options,token);
                    stages[i]=stage with { Fax=options,ScanLines=data.Length/((options.Columns+7)/8) };
                    data=compressed;
                    continue;
                }
                data=stage.Name switch
                {
                    "JBIG2Decode"=>(stage.Jbig2 ?? new PdfJbig2Encoding()).Encode(data,token),
                    "FlateDecode"=>Deflate(data,token),
                    "LZWDecode"=>Lzw(data,stage.EarlyChange,token),
                    "ASCII85Decode"=>Ascii85(data,token),
                    "ASCIIHexDecode"=>Hex(data,token),
                    "RunLengthDecode"=>Runs(data,token),
                    _=>throw new ArgumentException("Invalid PDF filter name.")
                };
            }
            token.ThrowIfCancellationRequested();
            return data;
        }

        static int Size(long count)
        {
            if (count>Limit) throw new InvalidDataException("PDF encoded stream size limit.");
            return (int)count;
        }

        static byte[] Deflate(byte[] data,CancellationToken token)
        {
            using var output=new MemoryStream();
            using (var zlib=new ZLibStream(output,CompressionLevel.Optimal,true))
                for (int i=0;i<data.Length;i+=65536)
                {
                    token.ThrowIfCancellationRequested();
                    zlib.Write(data,i,Math.Min(65536,data.Length-i));
                    Size(output.Length);
                }
            Size(output.Length);
            return output.ToArray();
        }

        static byte[] Hex(byte[] data,CancellationToken token)
        {
            var output=new byte[Size(data.Length*2L+1)];
            ReadOnlySpan<byte> table="0123456789ABCDEF"u8;
            for (int i=0;i<data.Length;i++)
            {
                if ((i&65535)==0) token.ThrowIfCancellationRequested();
                output[2*i]=table[data[i]>>4];
                output[2*i+1]=table[data[i]&15];
            }
            output[^1]=(byte)'>';
            return output;
        }

        static byte[] Ascii85(byte[] data,CancellationToken token)
        {
            using var output=new MemoryStream();
            Span<byte> digits=stackalloc byte[5];
            for (int i=0;i<data.Length;i+=4)
            {
                if ((i&65535)==0) token.ThrowIfCancellationRequested();
                int n=Math.Min(4,data.Length-i);
                uint word=0;
                for (int j=0;j<n;j++) word=word<<8 | data[i+j];
                if (word==0 && n==4)
                {
                    Size(output.Length+1);
                    output.WriteByte((byte)'z');
                    continue;
                }
                word<<=(4-n)*8;
                for (int j=4;j>=0;j--)
                {
                    digits[j]=(byte)('!' + word%85);
                    word/=85;
                }
                Size(output.Length+n+1);
                output.Write(digits[..(n+1)]);
            }
            Size(output.Length+2);
            output.Write("~>"u8);
            return output.ToArray();
        }

        static byte[] Runs(byte[] data,CancellationToken token)
        {
            using var output=new MemoryStream();
            for (int i=0;i<data.Length;)
            {
                if ((i&65535)<128) token.ThrowIfCancellationRequested();
                int start=i++;
                while (i<data.Length && i-start<128 && data[i]==data[start]) i++;
                if (i-start>1)
                {
                    Size(output.Length+2);
                    output.WriteByte((byte)(257-(i-start)));
                    output.WriteByte(data[start]);
                }
                else
                {
                    while (i<data.Length && i-start<128 && (i+1==data.Length || data[i]!=data[i+1])) i++;
                    Size(output.Length+i-start+1);
                    output.WriteByte((byte)(i-start-1));
                    output.Write(data,start,i-start);
                }
            }
            Size(output.Length+1);
            output.WriteByte(128);
            return output.ToArray();
        }
    }
}
