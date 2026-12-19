using FreeSlate;
using System.Text.Json;

internal static class StoredStreamCheck
{
    internal static int Run(string[] args)
    {
        try
        {
            if (args.Length<3 || !int.TryParse(args[2],out int obj)) return 2;
            using var input=File.OpenRead(args[1]);
            if (args.Length>3 && args[3]=="--decode")
            {
                if (args.Length is not (6 or 8) || !long.TryParse(args[4],out long maximum) || maximum<0) return 2;
                long offset=0, size=0;
                if (args.Length==8 && (!long.TryParse(args[5],out offset) || !long.TryParse(args[6],out size) ||
                    offset<0 || offset>maximum || size<0 || size>maximum-offset)) return 2;
                using var decoded=new FileStream(args[^1],FileMode.CreateNew,FileAccess.Write);
                long total;
                try
                {
                    total=args.Length==6 ? PdfDocument.CopyDecodedStream(input,obj,decoded,maximum) :
                        PdfDocument.CopyDecodedStreamRange(input,obj,offset,size,decoded,maximum);
                    if (input.Position!=0 || decoded.Length!=(args.Length==6 ? total : size))
                        throw new IOException("Incomplete transfer.");
                    decoded.Flush();
                }
                catch
                {
                    decoded.Dispose();
                    File.Delete(args[^1]);
                    throw;
                }
                Console.WriteLine(JsonSerializer.Serialize(new { DecodedLength=total,Offset=offset,Written=decoded.Length }));
                return 0;
            }
            if (args.Length is not (3 or 6)) return 2;
            var info=PdfDocument.InspectStoredStream(input,obj);
            if (input.Position!=0) return 3;
            if (args.Length==6)
            {
                if (!long.TryParse(args[3],out long start) || !long.TryParse(args[4],out long count) ||
                    start<0 || start>info.Length || count<0 || count>info.Length-start) return 2;
                using var output=new FileStream(args[5],FileMode.CreateNew,FileAccess.Write);
                if (PdfDocument.CopyStoredStreamRange(input,obj,start,count,output)!=info ||
                    input.Position!=0 || output.Length!=count) return 3;
            }
            Console.WriteLine(JsonSerializer.Serialize(info));
            return 0;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or ArgumentException or
            UnauthorizedAccessException or NotSupportedException or InvalidOperationException or OverflowException)
        {
            Console.Error.WriteLine("Unable to read the requested stored PDF stream.");
            return 2;
        }
    }

    sealed class Fault(bool cancel,CancellationTokenSource stop) : MemoryStream
    {
        public override void Write(byte[] data,int at,int count)
        {
            base.Write(data,at,count);
            if (cancel) stop.Cancel();
            else throw new IOException("Synthetic interruption.");
        }
    }

    sealed class ShortInput(byte[] data) : MemoryStream(data,false)
    {
        public override int Read(byte[] buffer,int offset,int count) => base.Read(buffer,offset,Math.Min(13,count));
        public override int Read(Span<byte> buffer) => base.Read(buffer[..Math.Min(buffer.Length,13)]);
    }

    internal static int Probe(string path)
    {
        using var source=new ShortInput(File.ReadAllBytes(path));
        source.Position=16;
        var info=PdfDocument.InspectStoredStream(source,4);
        foreach (bool decode in new[]{ false,true })
        foreach (bool cancel in new[]{ false,true })
        {
            using var stop=new CancellationTokenSource();
            using var output=new Fault(cancel,stop);
            try
            {
                if (decode) PdfDocument.CopyDecodedStream(source,4,output,long.MaxValue,stop.Token);
                else PdfDocument.CopyStoredStreamRange(source,4,0,info.Length,output,stop.Token);
                return 1;
            }
            catch (OperationCanceledException) when (cancel && stop.IsCancellationRequested) { }
            catch (IOException) when (!cancel) { }
            if (source.Position!=16 || !source.CanRead || !output.CanWrite || output.Position!=0 ||
                output.Length!=0) return 1;
        }
        using var prior=new MemoryStream();
        prior.WriteByte(123);
        try { PdfDocument.CopyDecodedStream(source,4,prior,long.MaxValue); return 1; }
        catch (ArgumentException) { }
        if (prior.Length!=1 || prior.Position!=1 || prior.ToArray()[0]!=123) return 1;
        using var empty=new MemoryStream();
        try { PdfDocument.CopyDecodedStream(source,4,empty,1); return 1; }
        catch (InvalidDataException) { }
        if (empty.Length!=0 || empty.Position!=0 || source.Position!=16) return 1;
        long length=PdfDocument.CopyDecodedStream(source,4,empty,1<<20);
        return length==empty.Length && length>1 && source.Position==16 ? 0 : 1;
    }
}
