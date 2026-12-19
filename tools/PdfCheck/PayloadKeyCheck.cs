using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

static class PayloadKeyCheck
{
    sealed record Evidence(string? Original,bool Nameless, string[]? Independent, string[]? Derived);

    internal static int Run(PdfDocument document)
    {
        // Original names are private input. Do not put them in process arguments,
        // reports, diagnostics or command history.
        using var input=Console.OpenStandardInput();
        var data=new byte[(1<<20)+1];
        int n=input.ReadAtLeast(data,data.Length,throwOnEndOfStream:false);
        if (n==data.Length) throw new InvalidDataException();
        var evidence=JsonSerializer.Deserialize<Evidence>(data.AsSpan(0,n),new JsonSerializerOptions
        {
            MaxDepth=3,
            AllowDuplicateProperties=false,
            UnmappedMemberHandling=JsonUnmappedMemberHandling.Disallow
        }) ?? throw new InvalidDataException();
        if (evidence.Nameless==(evidence.Original!=null)) throw new InvalidDataException();
        var source=evidence.Nameless ? PdfPayloadSourceName.Nameless : PdfPayloadSourceName.Named(evidence.Original!);
        var known=new Dictionary<string,PdfPayloadKeyOrigin>(StringComparer.Ordinal);
        void Add(string[]? values,PdfPayloadKeyOrigin origin)
        {
            foreach (var value in values??[])
                if (evidence.Nameless || value==null || known.Count>=65536 ||
                    !known.TryAdd(Convert.ToHexString(Convert.FromHexString(value)),origin))
                    throw new InvalidDataException();
        }
        Add(evidence.Independent,PdfPayloadKeyOrigin.Independent);
        Add(evidence.Derived,PdfPayloadKeyOrigin.Derived);
        var report=document.InspectEncryptedPayloadNames(source,
            bytes=>known.Remove(Convert.ToHexString(bytes.Span),out var decision) ? decision : PdfPayloadKeyOrigin.Unknown);
        if (known.Count!=0) throw new InvalidDataException();
        Console.WriteLine(JsonSerializer.Serialize(report));
        return report.Derived>0 || report.SuspectedCopies>0 ? 1 : report.AllAccountedFor ? 0 : 3;
    }
}
