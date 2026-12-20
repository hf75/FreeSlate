using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

internal static class PayloadNameAuditCheck
{
    sealed record Evidence(string Field,string Value,string Origin);
    sealed record Request(string? Original,bool Nameless,Evidence[]? Evidence,byte[]? Signature,string? WrapperSha256,
        string? OriginalHex);

    static Request ReadRequest()
    {
        using var input=Console.OpenStandardInput();
        var buffer=new byte[(1<<20)+1];
        int n=input.ReadAtLeast(buffer,buffer.Length,throwOnEndOfStream:false);
        if (n==buffer.Length) throw new InvalidDataException();
        return JsonSerializer.Deserialize<Request>(buffer.AsSpan(0,n),new JsonSerializerOptions
        {
            MaxDepth=4,
            AllowDuplicateProperties=false,
            UnmappedMemberHandling=JsonUnmappedMemberHandling.Disallow
        }) ?? throw new InvalidDataException();
    }

    // Test helper only. The ephemeral public key is returned for separate
    // cross-process tests. Production issuer keys stay with the API caller.
    static int Issue(string input,string output,PdfPayloadSourceName source)
    {
        using var encrypted=File.OpenRead(input);
        using var buffer=new MemoryStream();
        var receipt=PdfDocument.WriteIndependentPayloadWrapper(buffer,encrypted,source);
        using var issuer=ECDsa.Create(ECCurve.NamedCurves.nistP256);
        var signature=receipt.Sign(issuer);
        buffer.Position=0;
        using var reopened=PdfDocument.Open(buffer);
        var restored=reopened.VerifyPayloadNameReceipt(issuer,signature);
        if (restored==null || reopened.AuditEncryptedPayloadNames(source,receipt).Outcome!="WriterConfirmed" ||
            reopened.AuditEncryptedPayloadNames(receipt:restored).Outcome!="WriterConfirmed") return 3;
        try { restored.Sign(issuer); return 3; }
        catch (InvalidOperationException) { }
        using (var target=new FileStream(output,FileMode.CreateNew,FileAccess.Write))
            buffer.WriteTo(target);
        Console.WriteLine(JsonSerializer.Serialize(new { Issuer=issuer.ExportSubjectPublicKeyInfo(), Signature=signature }));
        return 0;
    }

    static PdfPayloadNameReceipt Verify(PdfDocument document,string keyFile,byte[] signature)
    {
        // The verification key is always an explicit trusted input, never a
        // value taken from the PDF or the request containing the signature.
        using var stream=File.OpenRead(keyFile);
        if (stream.Length is <1 or >4096) throw new InvalidDataException();
        var bytes=new byte[stream.Length];
        stream.ReadExactly(bytes);
        using var issuer=ECDsa.Create();
        issuer.ImportSubjectPublicKeyInfo(bytes,out int read);
        if (read!=bytes.Length) throw new InvalidDataException();
        return document.VerifyPayloadNameReceipt(issuer,signature) ?? throw new InvalidDataException();
    }

    internal static int Run(string[] args)
    {
        try
        {
            if (args.Length is not (2 or 3)) return 2;
            var request=ReadRequest();
            if (request.Nameless && request.Original!=null) return 2;
            if (request.OriginalHex!=null && (request.Original==null || request.OriginalHex.Length>131072)) return 2;
            var source=request.Nameless ? PdfPayloadSourceName.Nameless :
                request.Original==null ? null : request.OriginalHex==null ? PdfPayloadSourceName.Named(request.Original) :
                PdfPayloadSourceName.Named(request.Original,Convert.FromHexString(request.OriginalHex));
            if (args[0]=="--test-payload-name-receipt")
                return args.Length==3 && request.Evidence==null && request.Signature==null &&
                    request.WrapperSha256==null && source!=null
                    ? Issue(args[1],args[2],source) : 2;
            if ((args.Length==3)!=(request.Signature!=null)) return 2;
            using var document=PdfDocument.Open(args[1]);
            var receipt=request.Signature==null ? null : Verify(document,args[2],request.Signature);
            PdfPayloadNameEvidence? archive=null;
            if (request.WrapperSha256!=null)
            {
                if (source==null || receipt!=null || request.WrapperSha256.Length!=64) return 2;
                archive=new PdfPayloadNameEvidence(source,Convert.FromHexString(request.WrapperSha256));
            }
            else if (request.Nameless || request.Evidence!=null) return 2;
            foreach (var item in request.Evidence??[])
            {
                if (archive==null || item==null || item.Value==null || item.Value.Length>131072) return 2;
                var field=item.Field switch
                {
                    "EmbeddedFiles" => PdfPayloadNameField.EmbeddedFiles,
                    "F" => PdfPayloadNameField.F,
                    "UF" => PdfPayloadNameField.UF,
                    _ => throw new InvalidDataException()
                };
                var origin=item.Origin switch
                {
                    "Independent" => PdfPayloadKeyOrigin.Independent,
                    "Derived" => PdfPayloadKeyOrigin.Derived,
                    _ => throw new InvalidDataException()
                };
                archive.Add(field,Convert.FromHexString(item.Value),origin);
            }
            var audit=document.AuditEncryptedPayloadNames(archive==null ? source : null,receipt,archive);
            Console.WriteLine(JsonSerializer.Serialize(audit));
            return audit.Outcome switch { "ViolationsFound"=>1, "Incomplete"=>3, _=>0 };
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or ArgumentException or
            UnauthorizedAccessException or NotSupportedException or InvalidOperationException or
            JsonException or FormatException or CryptographicException or ArithmeticException)
        {
            Console.Error.WriteLine("Unable to audit the supplied wrapper or naming evidence.");
            return 2;
        }
    }
}
