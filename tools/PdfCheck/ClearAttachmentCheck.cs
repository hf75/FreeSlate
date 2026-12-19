using FreeSlate;
using System.Text.Json;

internal static class ClearAttachmentCheck
{
    sealed record Request(string FileName,DateTimeOffset Modified,string MediaType,string Version,
        long Maximum,long Skip,bool Forward,int Chunk,long CancelAt,long FailAt);

    // Probe read sizes, short reads, a forward-only transport and cancellation.
    sealed class Input(Stream file,Request args,CancellationTokenSource cancel):Stream
    {
        public long Count;
        public int Largest;
        public override bool CanSeek=>!args.Forward && file.CanSeek;
        public override bool CanRead=>file.CanRead;
        public override bool CanWrite=>false;
        public override long Position
        {
            get=>CanSeek ? file.Position : throw new NotSupportedException();
            set=>file.Position=CanSeek ? value : throw new NotSupportedException();
        }
        public override long Length=>CanSeek ? file.Length : throw new NotSupportedException();
        public override long Seek(long offset,SeekOrigin origin)=>
            CanSeek ? file.Seek(offset,origin) : throw new NotSupportedException();
        public override void Flush() { }
        public override void SetLength(long value)=>throw new NotSupportedException();
        public override void Write(byte[] buffer,int offset,int count)=>throw new NotSupportedException();
        public override int Read(byte[] buffer,int offset,int count)
        {
            Largest=Math.Max(Largest,count);
            if (Largest>65536) throw new InvalidOperationException();
            int received=file.Read(buffer,offset,Math.Min(count,args.Chunk));
            Count+=received;
            if (args.CancelAt>0 && Count>=args.CancelAt) cancel.Cancel();
            return received;
        }
    }

    // The test may supply a sparse empty file. Only skip all-zero appends,
    // never an overwrite. Every payload byte still passes through Write.
    sealed class Output(Stream file,long failAt):Stream
    {
        public override bool CanSeek=>file.CanSeek;
        public override bool CanRead=>false;
        public override bool CanWrite=>file.CanWrite;
        public override long Position { get=>file.Position; set=>file.Position=value; }
        public override long Length=>file.Length;
        public override long Seek(long offset,SeekOrigin origin)=>file.Seek(offset,origin);
        public override void Flush()=>file.Flush();
        public override void SetLength(long value)=>file.SetLength(value);
        public override int Read(byte[] buffer,int offset,int count)=>throw new NotSupportedException();
        public override void Write(byte[] buffer,int offset,int count)
        {
            if (failAt>0 && Position>=failAt) throw new IOException("Synthetic output failure.");
            if (count>=4096 && buffer.AsSpan(offset,count).IndexOfAnyExcept((byte)0)<0 && Position>=Length)
                Position+=count;
            else file.Write(buffer,offset,count);
        }
    }

    internal static int Run(string mode,string sourcePath,string targetPath)
    {
        var request=JsonSerializer.Deserialize<Request>(Console.In.ReadToEnd()) ?? throw new ArgumentException();
        using var cancel=new CancellationTokenSource();
        using var source=File.OpenRead(sourcePath);
        using var target=new FileStream(targetPath,FileMode.Open,FileAccess.Write);
        using var input=new Input(source,request,cancel);
        using var output=new Output(target,request.FailAt);
        source.Position=request.Skip;
        long before=target.Length;
        try
        {
            long baseline=GC.GetAllocatedBytesForCurrentThread();
            var info=mode switch
            {
                "write"=>PdfDocument.WriteUnencryptedAttachmentPdf(output,input,request.FileName,request.Modified,
                    request.MediaType,request.Version,request.Maximum,cancel.Token),
                "inspect"=>PdfDocument.InspectUnencryptedAttachmentPdf(input,cancel.Token),
                "copy"=>PdfDocument.CopyUnencryptedAttachment(output,input,request.Maximum,cancel.Token),
                _=>throw new ArgumentException()
            };
            long allocated=GC.GetAllocatedBytesForCurrentThread()-baseline;
            if (!input.CanRead || !output.CanWrite || mode!="write" && source.Position!=request.Skip) return 3;
            if (output.Position>output.Length) output.SetLength(output.Position);
            Console.WriteLine(JsonSerializer.Serialize(new { info,input.Count,input.Largest,allocated }));
            return 0;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or ArgumentException or
            OperationCanceledException or NotSupportedException)
        {
            if (target.Length!=before || target.Position!=0 || !input.CanRead || !output.CanWrite ||
                mode!="write" && source.Position!=request.Skip) return 3;
            Console.Error.WriteLine(ex.GetType().Name);
            return 2;
        }
    }
}
