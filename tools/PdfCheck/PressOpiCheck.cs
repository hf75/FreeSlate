using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

internal static class PressOpiCheck
{
    static T Read<T>(string path) where T:class
    {
        using var request=File.OpenRead(path);
        if (request.Length>32*1024*1024) throw new InvalidDataException("OPI data size limit.");
        return JsonSerializer.Deserialize<T>(request,new JsonSerializerOptions
        {
            UnmappedMemberHandling=JsonUnmappedMemberHandling.Disallow,
            RespectNullableAnnotations=true,RespectRequiredConstructorParameters=true,AllowDuplicateProperties=false
        }) ?? throw new InvalidDataException("Invalid OPI data.");
    }

    internal static int Run(PdfDocument doc,string[] args)
    {
        if (args[0]=="--edit" && (args.Length==3 || args.Length==4 && args[3]=="--compress"))
        {
            using var buffer=new MemoryStream();
            doc.WriteOpiCopy(buffer,Read<PdfOpiEdit>(args[1]),args.Length==4);
            using var output=File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
            buffer.WriteTo(output);
            return 0;
        }
        if (!int.TryParse(args[0],out int obj)) return 2;
        if (args.Length==1) Console.WriteLine(JsonSerializer.Serialize(doc.OpiProxy(obj)));
        else if (args.Length==3 && args[1]=="--proof")
            Console.WriteLine(JsonSerializer.Serialize(doc.PrepareOpiImage(obj,Read<PdfOpiSource>(args[2]))));
        else return 2;
        return 0;
    }
}
