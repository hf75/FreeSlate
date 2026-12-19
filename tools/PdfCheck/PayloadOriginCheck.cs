using FreeSlate;
using System.Text.Json;

internal static class PayloadOriginCheck
{
    sealed record Request(string? Original,bool Nameless,string? Alias,bool Legacy,bool Cancel,bool Independent=false);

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
            if (args.Independent && (args.Legacy || args.Alias!=null)) throw new ArgumentException();
            if (args.Legacy) PdfDocument.WriteEncryptedPayloadWrapper(buffer,source,args.Alias,"1.7",token);
            else
            {
                if (args.Nameless && args.Original!=null) throw new ArgumentException();
                var origin=args.Nameless ? PdfPayloadSourceName.Nameless :
                    args.Original==null ? null : PdfPayloadSourceName.Named(args.Original);
                if (args.Independent)
                {
                    var receipt=PdfDocument.WriteIndependentPayloadWrapper(buffer,source,origin!,"1.7",token);
                    var bytes=buffer.ToArray();
                    bool Matches(byte[] contents)
                    {
                        using var loaded=PdfDocument.Open(new MemoryStream(contents,false));
                        return loaded.MatchesPayloadNameReceipt(receipt);
                    }
                    if (!Matches(bytes) || Matches([..bytes,10]) || Matches([32,10,..bytes])) return 3;
                    // Same length, same key, different public bytes.
                    bytes[bytes.AsSpan().LastIndexOf("%%EOF"u8)-1]=13;
                    if (Matches(bytes)) return 3;
                }
                else PdfDocument.WriteEncryptedPayloadWrapperWithOrigin(buffer,source,origin!,args.Alias,"1.7",token);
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
