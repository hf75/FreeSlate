using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

static class PdfRegistrationInput
{
    sealed record Entries(string[]? DeveloperPrefixes, string[]? DictionaryTypes, string[]? LegacyMarkedTags,
        string[]? DeniedDictionaryTypes,string[]? DeniedLegacyMarkedTags,bool RequireEvidence,
        string[]? PrivateDataKeys,bool RequireExactNames);

    internal static PdfNameRegistrations Read(string path)
    {
        using var source=File.OpenRead(path);
        if (source.Length > 2 << 20) throw new InvalidDataException();
        var data=new byte[(int)source.Length];
        source.ReadExactly(data);
        var item=JsonSerializer.Deserialize<Entries>(data,new JsonSerializerOptions
        {
            MaxDepth=3,
            AllowDuplicateProperties=false,
            UnmappedMemberHandling=JsonUnmappedMemberHandling.Disallow
        }) ?? throw new InvalidDataException();
        return new(item.DeveloperPrefixes,item.DictionaryTypes,item.LegacyMarkedTags,
            item.DeniedDictionaryTypes,item.DeniedLegacyMarkedTags,item.PrivateDataKeys)
            { RequireEvidence=item.RequireEvidence, RequireExactNames=item.RequireExactNames };
    }
}
