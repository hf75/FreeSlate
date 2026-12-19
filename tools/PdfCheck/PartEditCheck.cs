using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

internal static class PartEditCheck
{
    internal static int Write(PdfDocument doc,string[] args)
    {
        if (args.Length!=2 && !(args.Length==3 && args[2]=="--compress")) return 2;
        using var request=File.OpenRead(args[0]);
        if (request.Length>32*1024*1024) return 2;
        var edit=JsonSerializer.Deserialize<PdfPartPlan>(request,new JsonSerializerOptions
        {
            MaxDepth=256,UnmappedMemberHandling=JsonUnmappedMemberHandling.Disallow,
            RespectNullableAnnotations=true,RespectRequiredConstructorParameters=true,AllowDuplicateProperties=false
        }) ?? throw new InvalidDataException("Expected document parts.");
        using var buffer=new MemoryStream();
        try { doc.WriteDocumentPartsCopy(buffer,edit,args.Length==3); }
        catch (InvalidOperationException ex) { Console.Error.WriteLine(ex.Message); return 2; }
        using var output=File.Open(args[1],FileMode.CreateNew,FileAccess.Write);
        buffer.WriteTo(output);
        return 0;
    }
}
