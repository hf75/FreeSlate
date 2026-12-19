using System.IO.Compression;

namespace FreeSlate.Pdf;

// StoredRange has checked the stream extent and owns position restoration
// and output rollback. Each filter pulls from the previous stage. No stage
// can read the delimiter or allocate in proportion to the full stream.
internal static class StoredDecoder
{
    const int Block=65536;
    static InvalidDataException Bad() => new("Malformed or unsupported stored stream filter.");
    static InvalidDataException Limit() => new("Decoded stream exceeds the requested processing limit.");

    internal static long Copy(Stream source,PdfStoredStream stream,Dict dict,Stream output,long maximum,
        long offset,long? count,Func<object,int> number,CancellationToken cancel)
    {
        object? name=dict.Get("Filter"), options=dict.Get("DecodeParms");
        object?[] names=name switch { null=>[],object?[] array=>array,_=>[name] };
        if (names.Length>16) throw Bad();
        object?[] parameters=options switch
        {
            null=>new object?[names.Length],
            Dict when names.Length==1=>[options],
            object?[] list when name is not string && list.Length==names.Length=>list,
            _=>throw Bad()
        };
        if (names.Length==0)
        {
            if (stream.Length>maximum) throw Limit();
            if (offset>stream.Length || count>stream.Length-offset) throw new ArgumentOutOfRangeException(nameof(count));
            source.Position=checked(source.Position+offset);
            ClearAttachmentTransfer.Transfer(source,output,count ?? stream.Length,true,cancel);
            return stream.Length;
        }

        // Permit an extra tag per one-byte PNG row, and room for small
        // encoded intermediates. Bound expansion even for nested codecs
        // whose output a later stage could reduce or ignore completely.
        long stageLimit=maximum>(long.MaxValue-Block)/2 ? long.MaxValue : maximum*2+Block;
        int rowBudget=8<<20;
        Stream input=new Slice(source,stream.Length,cancel);
        try
        {
            for (int i=0;i<names.Length;i++)
            {
                if (parameters[i] is not (null or Dict)) throw Bad();
                var p=parameters[i] as Dict;
                int Parameter(string key,int fallback) => p?.Get(key) is { } value ? number(value) : fallback;
                input=names[i] switch
                {
                    "FlateDecode"=>new Flate(new Tail(input,cancel),stageLimit,cancel),
                    "LZWDecode"=>new Codes(input,stageLimit,cancel,Parameter("EarlyChange",1)),
                    "ASCIIHexDecode"=>new Hex(input,stageLimit,cancel),
                    "ASCII85Decode"=>new Ascii85(input,stageLimit,cancel),
                    "RunLengthDecode"=>new Runs(input,stageLimit,cancel),
                    _=>throw Bad()
                };
                if (names[i] is not ("FlateDecode" or "LZWDecode")) continue;
                int predictor=Parameter("Predictor",1);
                if (predictor==1) continue;
                int bits=Parameter("BitsPerComponent",8), colors=Parameter("Colors",1), columns=Parameter("Columns",1);
                if (predictor is not (2 or >=10 and <=15) || bits is not (1 or 2 or 4 or 8 or 16) ||
                    colors is <1 or >32 || columns is <1 or >1000000) throw Bad();
                int stride=(colors*columns*bits+7)/8;
                if ((rowBudget-=stride*(predictor==2 ? 1 : 2))<0) throw Limit();
                input=new Rows(new BufferedStream(input,16384),stageLimit,cancel,predictor==2,stride,bits,colors,columns);
            }

            var buffer=new byte[Block];
            long decoded=0;
            long end=count is long n ? offset+n : maximum;
            for (;;)
            {
                cancel.ThrowIfCancellationRequested();
                long room=maximum-decoded;
                int size=input.Read(buffer,0,room>=Block ? Block : (int)room+1);
                if (size==0) break;
                if (size>room) throw Limit();
                long first=Math.Max(offset,decoded), stop=Math.Min(end,decoded+size);
                cancel.ThrowIfCancellationRequested();
                if (first<stop) output.Write(buffer,(int)(first-decoded),(int)(stop-first));
                decoded+=size;
            }
            if (count.HasValue && decoded<end) throw new ArgumentOutOfRangeException(nameof(count));
            return decoded;
        }
        finally { input.Dispose(); }
    }

    abstract class Stage(Stream input,long limit,CancellationToken cancel,bool leaveOpen=false) : Stream
    {
        protected readonly Stream Input=input;
        protected readonly CancellationToken Cancel=cancel;
        long remaining=limit;
        public override bool CanRead=>true;
        public override bool CanWrite=>false;
        public override bool CanSeek=>false;
        public override void Flush() { }
        public override long Length=>throw new NotSupportedException();
        public override long Position { get=>throw new NotSupportedException(); set=>throw new NotSupportedException(); }
        public override long Seek(long position,SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long length) => throw new NotSupportedException();
        public override void Write(byte[] data,int at,int size) => throw new NotSupportedException();
        protected override void Dispose(bool disposing)
        {
            if (disposing && !leaveOpen) Input.Dispose();
            base.Dispose(disposing);
        }
        public sealed override int Read(byte[] data,int at,int size) => Read(data.AsSpan(at,size));
        public sealed override int Read(Span<byte> data)
        {
            if (data.IsEmpty) return 0;
            Cancel.ThrowIfCancellationRequested();
            int capacity=Math.Min(Block,data.Length);
            if (remaining<capacity) capacity=(int)remaining+1;
            int n=Pull(data[..capacity]);
            if (n>remaining) throw Limit();
            remaining-=n;
            return n;
        }
        protected abstract int Pull(Span<byte> destination);
    }

    sealed class Slice(Stream source,long length,CancellationToken cancel) : Stage(source,long.MaxValue,cancel,true)
    {
        long left=length;
        protected override int Pull(Span<byte> destination)
        {
            if (left==0) return 0;
            int n=Input.Read(destination[..(int)Math.Min(left,destination.Length)]);
            if (n==0) throw new EndOfStreamException();
            left-=n;
            return n;
        }
    }

    // ZLibStream may read ahead or treat physical EOF as successful completion.
    // Present the last byte in a separate read, even after another filter whose
    // output length is unknown. A further request means the trailer is missing.
    sealed class Tail(Stream input,CancellationToken cancel) : Stage(input,long.MaxValue,cancel)
    {
        int held=-1;
        public bool Finished { get; private set; }
        protected override int Pull(Span<byte> destination)
        {
            if (Finished) throw Bad();
            if (held<0)
            {
                int first=Input.Read(destination);
                if (first==0) throw Bad();
                held=destination[first-1];
                if (first>1) return first-1;
            }
            Span<byte> single=stackalloc byte[1];
            Span<byte> next=destination.Length==1 ? single : destination[1..];
            int n=Input.Read(next);
            destination[0]=(byte)held;
            if (n==0)
            {
                Finished=true;
                return 1;
            }
            held=next[n-1];
            return n;
        }
    }

    sealed class Flate(Tail tail,long limit,CancellationToken cancel)
        : Stage(new ZLibStream(tail,CompressionMode.Decompress),limit,cancel)
    {
        protected override int Pull(Span<byte> destination)
        {
            int n=Input.Read(destination);
            if (n==0 && !tail.Finished) throw Bad();
            return n;
        }
    }

    // One finite token at a time. A token can span any number of short
    // reads and its decoded bytes can straddle consecutive output buffers.
    abstract class Tokens(Stream input,long limit,CancellationToken cancel,int capacity) : Stage(input,limit,cancel)
    {
        readonly byte[] block=new byte[16384];
        protected readonly byte[] Token=new byte[capacity];
        int position,length,at,end;
        bool done;
        protected int Next()
        {
            if (position==length)
            {
                position=0;
                length=Input.Read(block);
                if (length==0) return -1;
            }
            return block[position++];
        }
        protected int Symbol()
        {
            int c;
            do c=Next(); while (Lexer.Space(c));
            return c;
        }
        protected void Finish()
        {
            if (Next()!=-1) throw Bad();
            done=true;
        }
        protected abstract int Expand();
        protected sealed override int Pull(Span<byte> destination)
        {
            int n=0;
            while (n<destination.Length)
            {
                if (at==end)
                {
                    if (done) break;
                    at=0;
                    end=Expand();
                    if (end==0) continue;
                }
                int take=Math.Min(end-at,destination.Length-n);
                Token.AsSpan(at,take).CopyTo(destination[n..]);
                at+=take;
                n+=take;
            }
            return n;
        }
    }

    sealed class Hex(Stream input,long limit,CancellationToken cancel) : Tokens(input,limit,cancel,1)
    {
        protected override int Expand()
        {
            int high=Symbol();
            if (high=='>') { Finish(); return 0; }
            int low=Symbol();
            if (low=='>') { Finish(); low='0'; }
            int a=Lexer.Hex(high), b=Lexer.Hex(low);
            if (a<0 || b<0) throw Bad();
            Token[0]=(byte)(a*16+b);
            return 1;
        }
    }

    sealed class Ascii85(Stream input,long limit,CancellationToken cancel) : Tokens(input,limit,cancel,4)
    {
        protected override int Expand()
        {
            long value=0;
            int size=4;
            for (int i=0;i<5;i++)
            {
                int c=Symbol();
                if (i==0 && c=='z') { Array.Clear(Token); return 4; }
                if (c=='~')
                {
                    if (i==1 || Next()!='>') throw Bad();
                    Finish();
                    if (i==0) return 0;
                    size=i-1;
                    for (;i<5;i++) value=value*85+84;
                    break;
                }
                if (c is <'!' or >'u') throw Bad();
                value=value*85+c-'!';
            }
            if (value>uint.MaxValue || size==4 && value==0) throw Bad();
            for (int j=0;j<size;j++) Token[j]=(byte)(value>>(24-8*j));
            return size;
        }
    }

    sealed class Runs(Stream input,long limit,CancellationToken cancel) : Tokens(input,limit,cancel,128)
    {
        protected override int Expand()
        {
            int key=Next();
            if (key==128) { Finish(); return 0; }
            if (key<0) throw Bad();
            int size=key<128 ? key+1 : 257-key;
            if (key<128)
            {
                for (int i=0;i<size;i++)
                {
                    int c=Next();
                    if (c<0) throw Bad();
                    Token[i]=(byte)c;
                }
            }
            else
            {
                int value=Next();
                if (value<0) throw Bad();
                Token.AsSpan(0,size).Fill((byte)value);
            }
            return size;
        }
    }

    sealed class Codes(Stream input,long limit,CancellationToken cancel,int early) : Tokens(input,limit,cancel,4096)
    {
        readonly int change=early is 0 or 1 ? early : throw Bad();
        readonly ushort[] prefix=new ushort[4096];
        readonly byte[] suffix=new byte[4096];
        int bits=9, pending, used, next=258, previous=-1;
        bool first=true;
        byte lead;

        protected override int Expand()
        {
            while (used<bits)
            {
                int b=Next();
                if (b<0) throw Bad();
                pending=pending<<8 | b;
                used+=8;
            }
            used-=bits;
            int code=pending>>used;
            pending&=(1<<used)-1;
            if (first && code!=256) throw Bad();
            first=false;
            if (code==256)
            {
                next=258;
                bits=9;
                previous=-1;
                return 0;
            }
            if (code==257)
            {
                if (pending!=0) throw Bad();
                Finish();
                return 0;
            }
            if (next>=4096 || code>next || code==next && previous<0) throw Bad();
            // The one-code lookahead case spells the previous token
            // followed by its own initial byte. Unwind prefixes in reverse.
            int item=code, size=0;
            if (item==next)
            {
                Token[size++]=lead;
                item=previous;
            }
            while (item>=258)
            {
                Token[size++]=suffix[item];
                item=prefix[item];
            }
            Token[size++]=lead=(byte)item;
            Token.AsSpan(0,size).Reverse();
            if (previous>=0)
            {
                prefix[next]=(ushort)previous;
                suffix[next++]=lead;
                if (bits<12 && next+change==1<<bits) bits++;
            }
            previous=code;
            return size;
        }
    }

    sealed class Rows(Stream input,long limit,CancellationToken cancel,bool tiff,int stride,int bits,int colors,int columns)
        : Stage(input,limit,cancel)
    {
        byte[] current=new byte[stride], above=tiff ? [] : new byte[stride];
        int at=stride;
        protected override int Pull(Span<byte> destination)
        {
            int n=0;
            while (n<destination.Length)
            {
                if (at==current.Length)
                {
                    Cancel.ThrowIfCancellationRequested();
                    int first=Input.ReadByte();
                    if (first<0) break;
                    if (tiff)
                    {
                        current[0]=(byte)first;
                        Input.ReadExactly(current.AsSpan(1));
                        Tiff();
                    }
                    else
                    {
                        (current,above)=(above,current);
                        Input.ReadExactly(current);
                        Png(first);
                    }
                    at=0;
                }
                int take=Math.Min(current.Length-at,destination.Length-n);
                current.AsSpan(at,take).CopyTo(destination[n..]);
                at+=take;
                n+=take;
            }
            return n;
        }

        void Tiff()
        {
            for (int i=colors;i<colors*columns;i++)
            {
                if ((i&65535)==0) Cancel.ThrowIfCancellationRequested();
                int value=PdfFile.Sample(current,0,i,bits)+PdfFile.Sample(current,0,i-colors,bits);
                int index=i*bits/8;
                if (bits==16)
                {
                    current[index]=(byte)(value>>8);
                    current[index+1]=(byte)value;
                }
                else
                {
                    int shift=8-bits-i*bits%8, mask=((1<<bits)-1)<<shift;
                    current[index]=(byte)((current[index]&~mask) | (value<<shift & mask));
                }
            }
        }

        void Png(int tag)
        {
            int pixel=(colors*bits+7)/8;
            for (int i=0;i<current.Length;i++)
            {
                if ((i&65535)==0) Cancel.ThrowIfCancellationRequested();
                int a=i<pixel ? 0 : current[i-pixel], b=above[i], c=i<pixel ? 0 : above[i-pixel];
                int x=Math.Abs(b-c), y=Math.Abs(a-c), z=Math.Abs(a+b-2*c);
                int delta=tag switch
                {
                    0=>0, 1=>a, 2=>b, 3=>(a+b)/2,
                    4=>x<=y && x<=z ? a : y<=z ? b : c,
                    _=>throw Bad()
                };
                current[i]=(byte)(current[i]+delta);
            }
        }
    }
}
