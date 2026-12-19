using System.Globalization;
using System.IO.Compression;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Location of a stored PDF stream from the current input position.
/// Length counts original bytes before any decoding, excluding delimiters.</summary>
public sealed record PdfStoredStream(int Number,int Generation,long DataOffset,long Length,bool Filtered);

public sealed partial class PdfDocument
{
    /// <summary>Read a stream's stored extent without buffering the PDF or opening
    /// any page. Requires a stable seekable, unencrypted, single-revision input
    /// and a complete classic or stream index. Restores the source position.</summary>
    public static PdfStoredStream InspectStoredStream(Stream source,int objectNumber,
        CancellationToken cancellationToken=default) =>
        StoredRange.Read(source,objectNumber,null,0,0,cancellationToken);

    /// <summary>Copy exactly count stored bytes from a stream. The offset is
    /// relative to the stream data. Compressed bytes remain compressed. The
    /// separate destination must be empty and support rollback. The caller
    /// controls output size. Both streams remain open.</summary>
    public static PdfStoredStream CopyStoredStreamRange(Stream source,int objectNumber,
        long offset,long count,Stream destination,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        return StoredRange.Read(source,objectNumber,destination,offset,count,cancellationToken);
    }

    /// <summary>Decode a stored stream to a separate empty, seekable, truncatable
    /// destination and return its byte length. Requires the same input as
    /// InspectStoredStream and direct lossless filter declarations. A caller
    /// limit on the complete decoded stream is required. Both streams stay open.</summary>
    public static long CopyDecodedStream(Stream source,int objectNumber,Stream destination,
        long maximumBytes,CancellationToken cancellationToken=default) =>
        StoredRange.Decode(source,objectNumber,destination,maximumBytes,0,null,cancellationToken);

    /// <summary>Write an exact window and return the complete decoded byte length.
    /// Offsets and counts refer to decoded bytes. Unfiltered input is seekable.
    /// Filtered input is processed through the end, including bytes outside the
    /// requested range. The same limits and rollback rules as CopyDecodedStream apply.</summary>
    public static long CopyDecodedStreamRange(Stream source,int objectNumber,long offset,long count,
        Stream destination,long maximumBytes,CancellationToken cancellationToken=default) =>
        StoredRange.Decode(source,objectNumber,destination,maximumBytes,offset,count,cancellationToken);
}

// 7.3.8.1. Keep file coordinates and stream lengths out of the byte-array
// address space. Resolve a target only from its own complete directory.
// The ordinary file reader remains responsible for decryption and revisions.
sealed class StoredRange(Stream source,long origin,long length,CancellationToken cancel)
{
    const int DirectoryLimit=16<<20, ObjectLimit=1<<18, RowLimit=500000;
    readonly record struct Entry(long Offset,int Generation);
    readonly Dictionary<int,Entry> offsets=[];
    readonly HashSet<long> starts=[];
    readonly HashSet<int> ids=[];
    readonly HashSet<object> reals=new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<object,long> wide=new(ReferenceEqualityComparer.Instance);
    readonly PdfDiagnostics diagnostics=new();
    long directory;
    static InvalidDataException Bad() => new("Invalid or unsupported stored stream directory or extent.");

    internal static PdfStoredStream Read(Stream source,int number,Stream? output,long offset,long count,
        CancellationToken token)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        return Access(source,number,output,count,token,(stream,_,_) =>
        {
            if (offset>stream.Length || count>stream.Length-offset)
                throw new ArgumentOutOfRangeException(nameof(count));
            if (output!=null)
            {
                source.Position=checked(source.Position+offset);
                ClearAttachmentTransfer.Transfer(source,output,count,true,token);
            }
            return stream;
        });
    }

    internal static long Decode(Stream source,int number,Stream output,long maximum,long offset,long? count,
        CancellationToken token)
    {
        ArgumentNullException.ThrowIfNull(output);
        ArgumentOutOfRangeException.ThrowIfNegative(maximum);
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        if (offset>maximum || count<0 || count>maximum-offset) throw new ArgumentOutOfRangeException(nameof(count));
        return Access(source,number,output,maximum,token,(stream,dict,reader) =>
            StoredDecoder.Copy(source,stream,dict,output,maximum,offset,count,
                value=>reader.Small(value,int.MaxValue),token));
    }

    static T Access<T>(Stream source,int number,Stream? output,long maximum,CancellationToken token,
        Func<PdfStoredStream,Dict,StoredRange,T> operation)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(number);
        ClearAttachmentTransfer.Check(source,output,maximum,token);
        if (!source.CanSeek) throw new ArgumentException("Expected a seekable source.",nameof(source));
        long position=source.Position;
        try
        {
            try
            {
                var reader=new StoredRange(source,position,checked(source.Length-position),token);
                var stream=reader.Find(number,out var dictionary);
                if (output!=null) source.Position=checked(position+stream.DataOffset);
                var result=operation(stream,dictionary,reader);
                token.ThrowIfCancellationRequested();
                return result;
            }
            finally { source.Position=position; }
        }
        catch
        {
            if (output!=null) ClearAttachmentTransfer.Rewind(output);
            throw;
        }
    }

    byte[] Window(long at,int limit)
    {
        cancel.ThrowIfCancellationRequested();
        if (at<0 || at>=length) throw Bad();
        source.Position=checked(origin+at);
        var bytes=new byte[(int)Math.Min(limit,length-at)];
        source.ReadExactly(bytes);
        return bytes;
    }

    static long Decimal(ReadOnlySpan<byte> token)
    {
        if (!long.TryParse(token,NumberStyles.None,CultureInfo.InvariantCulture,out long n) ||
            token.IndexOfAnyExceptInRange((byte)'0',(byte)'9')>=0) throw Bad();
        return n;
    }

    Lexer Parser(byte[] data)
    {
        var names=new HashSet<string>(StringComparer.Ordinal);
        return new Lexer(data,0,diagnostics)
        {
            OuterDictionaryKey=name=>{ if (!names.Add(name)) throw Bad(); },
            IntegralRealRead=value=>reals.Add(value),
            WideIntegerRead=(value,integer)=>wide.Add(value,integer)
        };
    }

    long Integer(object? value)
    {
        if (value is not double d || d<0 || d!=Math.Truncate(d) || reals.Contains(value)) throw Bad();
        if (d>=9007199254740992d) return wide.TryGetValue(value,out var exact) ? exact : throw Bad();
        return (long)d;
    }

    int Small(object? x,int max=RowLimit) => Integer(x) is var n && n<=max ? (int)n : throw Bad();

    static void EndLine(Lexer lex,bool stream=false)
    {
        bool cr=lex.Peek==13;
        if (cr) lex.Position++;
        if (lex.Peek==10) lex.Position++;
        else if (!cr || stream) throw Bad();
    }

    void Row(int id,long at,long generation,bool active)
    {
        if (!ids.Add(id) || id<0 || id>=RowLimit || generation is <0 or >65535) throw Bad();
        if ((id&1023)==0) cancel.ThrowIfCancellationRequested();
        if (id==0 && (active || generation!=65535)) throw Bad();
        if (!active) return;
        if (at<9 || at>directory || !starts.Add(at)) throw Bad();
        offsets.Add(id,new(at,(int)generation));
    }

    Dict Table(Lexer lex,byte[] data)
    {
        EndLine(lex);
        while (!lex.Take("trailer"u8))
        {
            int first=lex.Integer(),count=lex.Integer();
            if (count<=0 || first>RowLimit-count || count>RowLimit-ids.Count) throw Bad();
            EndLine(lex);
            for (int i=0;i<count;i++)
            {
                if (lex.Position>data.Length-20) throw Bad();
                var row=data.AsSpan(lex.Position,20);
                if (row[10]!=32 || row[16]!=32 || row[17] is not (110 or 102) ||
                    !(row[18]==13 && row[19]==10 || row[18]==32 && row[19] is 10 or 13)) throw Bad();
                Row(first+i,Decimal(row[..10]),Decimal(row.Slice(11,5)),row[17]=='n');
                lex.Position+=20;
            }
        }
        if (starts.Contains(directory)) throw Bad();
        return lex.Read() as Dict ?? throw Bad();
    }

    Dict IndexStream(Lexer lex,byte[] data)
    {
        int number=lex.Integer(), generation=lex.Integer();
        if (!lex.Take("obj"u8) || lex.Read() is not Dict index || index.Get("Type") is not "XRef" ||
            index.Get("W") is not object?[] { Length:3 } widths || index.Get("F")!=null ||
            index.Get("DecodeParms")!=null || !lex.Take("stream"u8)) throw Bad();
        EndLine(lex,true);
        int size=Small(index.Get("Size")), count=Small(index.Get("Length"),DirectoryLimit);
        if (index.Get("Index") is { } ranges &&
            (ranges is not object?[] { Length:2 } r || Small(r[0])!=0 || Small(r[1])!=size)) throw Bad();
        int a=Small(widths[0],8), b=Small(widths[1],8), c=Small(widths[2],8);
        if (size<2 || a==0 || b==0 || c==0 || lex.Position>data.Length-count) throw Bad();
        int expected=size*(a+b+c);
        var decoded=data.AsSpan(lex.Position,count).ToArray();
        lex.Position+=count;
        if (!lex.Take("endstream"u8) || !lex.Take("endobj"u8)) throw Bad();
        if (index.Get("Filter") is "FlateDecode")
        {
            using var input=new MemoryStream(decoded,false);
            using var inflater=new ZLibStream(input,CompressionMode.Decompress);
            decoded=new byte[expected];
            inflater.ReadExactly(decoded);
            if (inflater.ReadByte()!=-1) throw Bad();
        }
        else if (index.Get("Filter")!=null || count!=expected) throw Bad();
        int cursor=0;
        long Field(int width)
        {
            long x=0;
            while (width-->0) x=checked(x*256+decoded[cursor++]);
            return x;
        }
        for (int i=0;i<size;i++)
        {
            long type=Field(a), at=Field(b), gen=Field(c);
            if (type is not (0 or 1)) throw Bad();
            Row(i,at,gen,type==1);
        }
        if (!offsets.TryGetValue(number,out var self) || self!=new Entry(directory,generation)) throw Bad();
        return index;
    }

    void Directory()
    {
        var header=Window(0,9);
        if (header.Length!=9 || !header.AsSpan().StartsWith("%PDF-"u8) || header[8] is not (13 or 10) ||
            !PdfFile.IsVersion(System.Text.Encoding.ASCII.GetString(header,5,3))) throw Bad();
        var tail=Window(Math.Max(0,length-256),256);
        int stop=tail.Length;
        if (stop>0 && tail[stop-1]==10) stop--;
        if (stop>0 && tail[stop-1]==13) stop--;
        if (!tail.AsSpan(0,stop).EndsWith("%%EOF"u8)) throw Bad();
        int marker=tail.AsSpan(0,stop).LastIndexOf("startxref"u8);
        if (marker<1 || tail[marker-1] is not (10 or 13)) throw Bad();
        var end=new Lexer(tail,marker+9);
        EndLine(end);
        int digits=end.Position;
        while (end.Peek is >=48 and <=57) end.Position++;
        directory=Decimal(tail.AsSpan(digits,end.Position-digits));
        EndLine(end);
        if (end.Position!=stop-5 || directory<9 || directory>=length || length-directory>DirectoryLimit) throw Bad();
        var data=Window(directory,DirectoryLimit);
        if (Lexer.Space(data[0]) || data[0]=='%') throw Bad();
        var lex=Parser(data);
        var trailer=lex.Take("xref"u8) ? Table(lex,data) : IndexStream(lex,data);
        if (!lex.Take("startxref"u8) || lex.Position-9!=data.Length-tail.Length+marker ||
            trailer.Get("Prev")!=null || trailer.Get("XRefStm")!=null || trailer.Get("Encrypt")!=null ||
            Small(trailer.Get("Size"))!=ids.Count || ids.Count<2 || ids.Max()!=ids.Count-1 ||
            trailer.Get("Root") is not Reference root || !offsets.TryGetValue(root.Id,out var address) ||
            address.Generation!=root.Generation || address.Offset>=directory) throw Bad();
    }

    Lexer ObjectHeader(int id,Entry entry)
    {
        if (entry.Offset>=directory) throw Bad();
        byte[] window=Window(entry.Offset,(int)Math.Min(ObjectLimit,directory-entry.Offset));
        var lex=Parser(window);
        if (window[0] is <48 or >57 || lex.Integer()!=id || lex.Integer()!=entry.Generation ||
            !lex.Take("obj"u8)) throw Bad();
        return lex;
    }

    PdfStoredStream Find(int number,out Dict dictionary)
    {
        Directory();
        if (!offsets.TryGetValue(number,out var item)) throw Bad();
        var lex=ObjectHeader(number,item);
        if (lex.Read() is not Dict dict || dict.Get("F")!=null || dict.Get("Type") is "XRef" ||
            !lex.Take("stream"u8)) throw Bad();
        EndLine(lex,true);
        long start=checked(item.Offset+lex.Position);
        object? size=dict.Get("Length");
        if (size is Reference link)
        {
            if (!offsets.TryGetValue(link.Id,out var entry) || link.Generation!=entry.Generation) throw Bad();
            var value=ObjectHeader(link.Id,entry);
            size=value.Read();
            if (!value.Take("endobj"u8) || value.Peek<0) throw Bad();
        }
        long bytes=Integer(size);
        if (bytes>directory-start) throw Bad();
        long stop=start+bytes;
        var suffix=new Lexer(Window(stop,(int)Math.Min(256,directory-stop)));
        if (suffix.Peek is 10 or 13) EndLine(suffix);
        int delimiter=suffix.Position;
        if (!suffix.Take("endstream"u8) || suffix.Position!=delimiter+9 || !suffix.Take("endobj"u8) ||
            suffix.Peek<0) throw Bad();
        if (starts.Any(at=>at>item.Offset && at<stop+suffix.Position)) throw Bad();
        // An external or crypt filter requires the full document and caller's
        // permissions. Do not resolve a plugin or hand out a decrypted fallback.
        if (dict.Get("Filter") is { } filter && (filter is object?[] chain
            ? chain.Any(x=>x is not string || x is "Crypt") : filter is not string || filter is "Crypt"))
            throw Bad();
        if (diagnostics.Report().Issues.Any(x=>x.Severity=="Error")) throw Bad();
        dictionary=dict;
        return new(number,item.Generation,start,bytes,dict.Get("Filter")!=null);
    }
}
