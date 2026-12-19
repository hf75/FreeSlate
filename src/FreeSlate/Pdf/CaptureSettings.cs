using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        readonly HashSet<Dict> softMaskIdentifiers=[];

        internal Dict CaptureImage(int number)
        {
            if (number<=0 || !index.TryGetValue(number,out var where) || where.Offset<0 ||
                Dictionary(new Reference(number,where.Generation)) is not { Stream:not null } image ||
                Name(image.Get("Subtype"))!="Image")
                throw new ArgumentException("Expected an image XObject number.");
            return image;
        }

        // Called during validation after indexed objects have been
        // loaded. Walk the parsed graph, never arbitrary stream bytes.
        internal IEnumerable<Dict> CaptureImages()
        {
            foreach (var (id,address) in index)
                if (address.Offset>=0 && cache.GetValueOrDefault(id) is Dict {Stream:not null} image &&
                    image.Get("ID")!=null && !softMaskIdentifiers.Contains(image) &&
                    Name(image.Get("Subtype"))=="Image") yield return image;
        }

        internal IEnumerable<(int Id,object? Value)> CaptureGraph()
        {
            yield return (0,trailer);
            foreach (var (id,address) in index)
                if (address.Offset>=0 && cache.TryGetValue(id,out var raw)) yield return (id,raw);
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        // The product may be empty. The other fields, including the final
        // content type, must remain. Names are decoded bytes, case sensitive.
        static bool CaptureConverterKey(string name,out string[] fields)
        {
            fields=name.Split(':',5);
            return fields.Length==4 && (fields[0].Length==4 || fields[0].StartsWith("XX",StringComparison.Ordinal)) &&
                fields[2].Length>0 && fields[3].Length>0 && !name.Any(c=>c<=' ' || c>255);
        }

        sealed partial class CaptureReader
        {
            readonly Dictionary<Dict,Dict> settingsOwners=[];

            PdfCaptureSettings? Settings(Dict command)
            {
                if (Get(command,"S") is not { } raw) return null;
                if (raw is not Dict {Stream:null} settings)
                {
                    Error("5.4","settings","Command settings must be a dictionary.",command.Number);
                    return null;
                }
                settingsOwners.Add(command,settings);
                string[] keys=[];
                if (Get(settings,"G") is { } global)
                {
                    if (global is Dict {Stream:null} g)
                    {
                        Charge(g.Count);
                        keys=g.Keys.ToArray();
                    }
                    else Error("5.4","global","Expected a global settings dictionary.",settings.Number ?? command.Number);
                }
                var converters=new List<PdfCaptureConverter>();
                if (Get(settings,"C") is { } indexed)
                {
                    if (indexed is not Dict {Stream:null} perEngine)
                        Error("5.4","converters","Expected converter settings by name.",settings.Number ?? command.Number);
                    else foreach (var (name,value) in perEngine)
                    {
                        Charge(length:name.Length);
                        if (!CaptureConverterKey(name,out var fields) ||
                            file.Resolve(value) is not Dict {Stream:null} parameters)
                        {
                            Error("5.4","converter","Expected a converter identifier and a parameter dictionary.",
                                perEngine.Number ?? settings.Number ?? command.Number);
                            continue;
                        }
                        Charge(parameters.Count);
                        converters.Add(new(fields[0],fields[1],fields[2],fields[3],parameters.Keys.ToArray()));
                    }
                }
                return new(keys,converters.AsReadOnly());
            }

            // Attribute every indirect object reachable from S to its
            // settings root. Several commands may share that root. Check
            // incoming edges even from other, otherwise unused objects.
            void CheckSettings()
            {
                if (settingsOwners.Count==0) return;
                var domains=new Dictionary<Reference,Dict>();
                var reported=new HashSet<Reference>();
                void Shared(Reference r)
                {
                    if (reported.Add(r)) Error("5.4","sharedSettings","A settings object has an outside reference.",r.Id);
                }
                void Visit(object? value,Dict? domain,bool build,int depth)
                {
                    Charge();
                    if (depth>128) throw new InvalidDataException("Web Capture settings depth limit.");
                    switch (value)
                    {
                        case Reference r:
                            if (domains.TryGetValue(r,out var assigned))
                            {
                                if (domain!=assigned) Shared(r);
                            }
                            else if (build)
                            {
                                domains[r]=domain!;
                                Visit(file.Resolve(r),domain,true,depth+1);
                            }
                            break;
                        case Dict d:
                            foreach (var (key,child) in d)
                                Visit(child,!build && key=="S" && settingsOwners.TryGetValue(d,out var root) ? root : domain,build,depth+1);
                            break;
                        case object?[] items:
                            foreach (var child in items) Visit(child,domain,build,depth+1);
                            break;
                    }
                }
                foreach (var (d,root) in settingsOwners) Visit(d.Get("S"),root,true,0);
                if (domains.Count==0) return;
                var byId=domains.GroupBy(pair=>pair.Key.Id).ToDictionary(group=>group.Key,group=>group.First().Value);
                foreach (var (id,raw) in file.CaptureGraph()) Visit(raw,byId.GetValueOrDefault(id),false,0);
            }
        }
    }
}
