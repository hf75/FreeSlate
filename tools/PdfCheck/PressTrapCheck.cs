using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;
using FreeSlate.Skia;

internal static class PressTrapCheck
{
    internal static int Write(PdfDocument doc,string[] args)
    {
        if (!int.TryParse(args[0],out int page)) return 2;
        string? edition=null;
        bool compress=false;
        for (int i=3;i<args.Length;i++)
            switch (args[i])
            {
                case "--separate" when i+1<args.Length: edition=args[++i]; break;
                case "--compress": compress=true; break;
                default: return 2;
            }
        using var request=File.OpenRead(args[2]);
        if (request.Length>8*1024*1024) return 2;
        var ticket=JsonSerializer.Deserialize<PdfTrapTicket>(request,new JsonSerializerOptions
        {
            UnmappedMemberHandling=JsonUnmappedMemberHandling.Disallow,
            RespectNullableAnnotations=true,RespectRequiredConstructorParameters=true,AllowDuplicateProperties=false,
            Converters={new JsonStringEnumConverter<PdfPageBox>(allowIntegerValues:false)}
        }) ?? throw new InvalidDataException("Expected a trapping ticket.");
        using var buffer=new MemoryStream();
        try
        {
            if (edition==null) doc.WriteTrappedCopy(buffer,page,ticket,compress);
            else doc.WritePreseparatedPage(buffer,page,ticket,edition,compress);
        }
        catch (InvalidOperationException ex) { Console.Error.WriteLine(ex.Message); return 2; }
        using var output=File.Open(args[1],FileMode.CreateNew,FileAccess.Write);
        buffer.WriteTo(output);
        return 0;
    }
}
