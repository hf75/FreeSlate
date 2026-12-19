using System.Text.Json;
using System.Xml;
using System.Xml.Schema;
using FreeSlate;

internal static class PressConditionCheck
{
    internal static int Inspect(PdfDocument doc,string[] args)
    {
        try { return InspectCore(doc,args); }
        catch (Exception ex) when (ex is InvalidOperationException or XmlException or XmlSchemaException)
        {
            Console.Error.WriteLine(ex.Message);
            return 2;
        }
    }

    static int InspectCore(PdfDocument doc,string[] args)
    {
        if (!int.TryParse(args[0],out int page) || !int.TryParse(args[1],out int index)) return 2;
        string? profile=null;
        var paths=new List<string>();
        bool spectra=false;
        bool bind=false;
        for (int i=2;i<args.Length;i++)
            switch (args[i])
            {
                case "--profile" when i+1<args.Length: profile=args[++i]; break;
                case "--schema" when i+1<args.Length && paths.Count<16: paths.Add(args[++i]); break;
                case "--spectra": spectra=true; break;
                case "--bind": bind=true; break;
                default: return 2;
            }
        if (bind && profile==null) return 2;
        var intent=doc.OutputIntents(page).FirstOrDefault(c=>c.Index==index);
        if (intent==null) return 2;
        PdfOutputProfileComparison? comparison=null;
        PdfColorProfile? bound=null;
        bool? detached=null;
        if (profile!=null)
        {
            using var input=File.OpenRead(profile);
            if (input.Length>64L<<20) return 2;
            var bytes=new byte[input.Length];
            input.ReadExactly(bytes);
            comparison=doc.CompareOutputProfile(page,index,bytes);
            if (bind)
            {
                doc.BindOutputIntentProfile(page,index,new(bytes));
                bound=doc.OutputIntentProfile(page,index);
                doc.BindOutputIntentProfile(page,index,null);
                try { _=doc.OutputIntentProfile(page,index); detached=false; }
                catch (InvalidDataException) { detached=true; }
            }
        }
        IReadOnlyList<string>? failures=null;
        if (paths.Count>0)
        {
            var schemas=new XmlSchemaSet { XmlResolver=null };
            foreach (var path in paths)
            {
                using var input=File.OpenRead(path);
                using var reader=XmlReader.Create(input,new XmlReaderSettings
                {
                    DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=8_000_000
                });
                schemas.Add(null,reader);
            }
            schemas.Compile();
            failures=doc.CheckOutputSpectra(page,index,schemas);
        }
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            intent.DisplayLabel,intent.Identifier,intent.PageSpecific,Registered=intent.HasProductionData(true),
            Unlisted=intent.HasProductionData(false),Comparison=comparison,
            Bound=bound==null ? null : new { bound.ColorSpace,bound.DeviceClass,bound.Components,bound.Version },Detached=detached,
            InvalidSpectra=failures,Spectra=spectra ? doc.OutputSpectralData(page,index) : null
        }));
        return 0;
    }
}
