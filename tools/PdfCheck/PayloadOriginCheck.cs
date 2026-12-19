using FreeSlate;
using System.Text.Json;

internal static class PayloadOriginCheck
{
    sealed record Request(string? Original,bool Nameless,string? Alias,bool Legacy,bool Cancel);

    sealed class ForwardStream(byte[] data):MemoryStream(data,false)
    {
        public override bool CanSeek=>false;
        public override long Length=>throw new NotSupportedException();
        public override long Position
        {
            get=>throw new NotSupportedException();
            set=>throw new NotSupportedException();
        }
    }

    internal static int Run(string input,string output,string mode)
    {
        using Stream source=mode switch
        {
            "file"=>File.OpenRead(input),
            "memory"=>new MemoryStream(File.ReadAllBytes(input),false),
            "buffered"=>new BufferedStream(File.OpenRead(input)),
            "forward"=>new ForwardStream(File.ReadAllBytes(input)),
            _=>throw new ArgumentException()
        };
        using var buffer=new MemoryStream();
        try
        {
            var args=JsonSerializer.Deserialize<Request>(Console.In.ReadToEnd()) ?? throw new ArgumentException();
            var token=new CancellationToken(args.Cancel);
            if (args.Legacy) PdfDocument.WriteEncryptedPayloadWrapper(buffer,source,args.Alias,"1.7",token);
            else
            {
                if (args.Nameless && args.Original!=null) throw new ArgumentException();
                var origin=args.Nameless ? PdfPayloadSourceName.Nameless :
                    args.Original==null ? null : PdfPayloadSourceName.Named(args.Original);
                PdfDocument.WriteEncryptedPayloadWrapperWithOrigin(buffer,source,origin!,args.Alias,"1.7",token);
            }
            if (!buffer.CanWrite || !source.CanRead || buffer.Length==0) return 3;
            using var target=new FileStream(output,FileMode.CreateNew,FileAccess.Write);
            buffer.WriteTo(target);
            return 0;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or ArgumentException or
            OperationCanceledException or JsonException)
        {
            if (!buffer.CanWrite || !source.CanRead || buffer.Length!=0) return 3;
            Console.Error.WriteLine(ex.GetType().Name);
            return 2;
        }
    }
}
