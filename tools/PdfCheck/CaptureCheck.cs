using System.Text.Json;
using FreeSlate;

internal static class CaptureCheck
{
    sealed record Candidate(string Id,string? Field=null,string? Destination=null);

    static object Reserve(PdfDocument doc,Candidate[] candidates)
    {
        var scope=doc.BeginCaptureNames();
        return candidates.Select(item=>
        {
            var id=Convert.FromHexString(item.Id);
            string? destination=null,field=null;
            bool duplicateDestination=false,duplicateField=false;
            if (item.Destination!=null)
            {
                try { destination=Convert.ToHexString(scope.Destination(Convert.FromHexString(item.Destination),id)); }
                catch (InvalidOperationException) { duplicateDestination=true; }
            }
            if (item.Field!=null)
            {
                try { field=scope.Field(item.Field,id); }
                catch (InvalidOperationException) { duplicateField=true; }
            }
            return new { destination, field, duplicateDestination, duplicateField };
        }).ToArray();
    }

    internal static int Inspect(PdfDocument doc,string[] args)
    {
        string? url=null,id=null;
        int? member=null;
        int[]? pages=null;
        bool hashRequests=false;
        string? converter=null;
        string? matches=null;
        Candidate[]? names=null;
        DateTimeOffset? at=null;
        for (int i=0;i<args.Length;i++)
        {
            switch (args[i])
            {
                case "--url" when i+1<args.Length: url=args[++i]; break;
                case "--id" when i+1<args.Length: id=args[++i]; break;
                case "--object" when i+1<args.Length: member=int.Parse(args[++i]); break;
                case "--pages" when i+1<args.Length:
                    pages=args[++i].Split(',',StringSplitOptions.RemoveEmptyEntries).Select(int.Parse).ToArray();
                    break;
                case "--hash-requests": hashRequests=true; break;
                case "--settings" when i+1<args.Length: converter=args[++i]; break;
                case "--matches" when i+1<args.Length: matches=args[++i]; break;
                case "--names" when i+1<args.Length: names=JsonSerializer.Deserialize<Candidate[]>(args[++i]); break;
                case "--at" when i+1<args.Length:
                    at=DateTimeOffset.Parse(args[++i],System.Globalization.CultureInfo.InvariantCulture,
                        System.Globalization.DateTimeStyles.AssumeUniversal);
                    break;
                default: return 2;
            }
        }
        var database=doc.WebCapture;
        static string? Digest(byte[]? input) => input==null ? null :
            Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(input));
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            database.Version,database.Commands,database.Sets,database.Urls,database.Identifiers,database.PreferredZoom,
            ImageSets=pages==null ? null : database.ImageSetsForPages(pages),
            ByUrl=url==null ? null : database.ByUrl(url).Select(set=>set.ObjectNumber),
            ById=id==null ? null : database.ByIdentifier(Convert.FromHexString(id)).Select(set=>set.ObjectNumber),
            Parent=id!=null && member!=null ? database.Parent(Convert.FromHexString(id),member.Value)?.ObjectNumber : null,
            Reserved=names==null ? null : Reserve(doc,names),
            Matches=matches==null ? null : database.Commands.Select(c=>c.Matches(matches)),
            Expirations=at==null ? null : database.Sets.Select(set=>new
            {
                set.ObjectNumber, Expired=set.Sources.Select(origin=>origin.Expired(at.Value))
            }),
            Parameters=converter==null ? null : database.Commands.Select(command=>new
            {
                command.ObjectNumber, Global=doc.CaptureParameters(command),
                Engine=doc.CaptureParameters(command,converter)
            }),
            Requests=hashRequests ? database.Commands.Select(command=>new
            {
                command.ObjectNumber, Headers=Digest(doc.CaptureHeaders(command)), Post=Digest(doc.CapturePost(command))
            }) : null
        }));
        return 0;
    }

    sealed record Request(string? Url=null,string? Base=null,string? Initial=null,string Edition="2.0",
        string? Source=null,string[]? Auxiliary=null,string? Text=null,bool PdfSource=false,
        string? Id=null,string? Destination=null,string? Field=null);

    // Batch interface. Source bytes and identifiers are hexadecimal to
    // avoid losing embedded zero bytes or transcoding binary input.
    internal static int Keys()
    {
        while (Console.ReadLine() is { } line)
        {
            try
            {
                var item=JsonSerializer.Deserialize<Request>(line) ?? throw new JsonException();
                var url=item.Url==null ? null : PdfCaptureUrl.Parse(item.Url,item.Base,item.Edition);
                var initial=item.Initial==null ? null : PdfCaptureUrl.Parse(item.Initial,null,item.Edition);
                var digest=item.Source!=null ? PdfCaptureIdentity.PageIdentifier(Convert.FromHexString(item.Source),
                    (item.Auxiliary??[]).Select(id=>Convert.FromHexString(id)),item.PdfSource)
                    : item.Id!=null ? Convert.FromHexString(item.Id) : null;
                Console.WriteLine(JsonSerializer.Serialize(new
                {
                    url, SameSite=url==null ? null : initial?.SameSite(url), SamePath=url==null ? null : initial?.SamePath(url),
                    Id=digest==null ? null : Convert.ToHexString(digest),
                    TextId=item.Text==null ? null : Convert.ToHexString(PdfCaptureIdentity.Identifier(Convert.FromHexString(item.Text))),
                    Destination=item.Destination==null ? null : Convert.ToHexString(PdfCaptureIdentity.DestinationName(
                        Convert.FromHexString(item.Destination),digest)),
                    Field=item.Field==null ? null : PdfCaptureIdentity.FieldName(item.Field,digest)
                }));
            }
            catch (Exception ex) when (ex is JsonException or FormatException or ArgumentException or InvalidDataException)
            {
                Console.WriteLine(JsonSerializer.Serialize(new { Error=ex.GetType().Name }));
            }
        }
        return 0;
    }
}
