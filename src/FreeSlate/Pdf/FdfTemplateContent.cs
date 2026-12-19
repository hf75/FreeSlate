using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class FdfComposer
    {
        readonly Dictionary<(PdfFile,Reference),Reference> imported=[];
        long importedBytes=PdfFile.Limit;

        // A separate Form XObject per template gives each content program
        // its original resource namespace, initial path and graphics stack.
        // Entries in one FDF page are painted in their declared order.
        void Draw(Tile tile)
        {
            var (sheet,ordinal,_,source)=tile;
            var (doc,body,_)=source;
            var (media,crop,clip,unit,angle)=Geometry(source);
            if (ordinal==0)
            {
                // The first template establishes the new page. Later
                // templates contribute forms over that page, not new pages.
                if (String.CompareOrdinal(target.Version,"1.5")>=0)
                {
                    string name=tile.Template.Page.Name;
                    var bytes=new UTF8Encoding(false,true).GetBytes(name);
                    if (bytes.Contains((byte)0) || target.Version!="2.0" && bytes.Length>127)
                        throw new InvalidDataException("Invalid PDF template name for page instantiation.");
                    sheet.Body["TemplateInstantiated"]=Encoding.Latin1.GetString(bytes);
                }
                sheet.Body["MediaBox"]=media.Cast<object>().ToArray();
                sheet.Body["CropBox"]=crop.Cast<object>().ToArray();
                sheet.Body["Rotate"]=sheet.Rotation=angle;
                sheet.Unit=unit;
                if (unit!=1) sheet.Body["UserUnit"]=unit;
                foreach (var key in new[]{"BleedBox","TrimBox","ArtBox","Tabs"})
                    if (body.Get(key) is { } value) sheet.Body[key]=Copy(doc,value);
            }
            else if (sheet.Rotation!=angle || sheet.Unit!=unit)
                throw new NotSupportedException("Overlaid FDF templates must share rotation and user unit.");

            var reference=TemplateForm(source,clip);
            string label=FormattableString.Invariant($"T{ordinal}");
            sheet.Forms[label]=reference;
            sheet.Program.Append("q /").Append(label).Append(" Do Q\n");
        }

        (double[] Media,double[] Crop,double[] Clip,double Unit,int Rotation) Geometry(TemplateSource source)
        {
            var (doc,body,page)=source;
            var file=doc.file;
            double[] media=page?.MediaBox ?? file.Rectangle(body.Get("MediaBox"));
            double[] crop=page?.CropBox ?? (body.Get("CropBox")==null ? media : file.Rectangle(body.Get("CropBox")));
            double unit=file.Num(body.Get("UserUnit"),1);
            double raw=page?.Rotation ?? file.Num(body.Get("Rotate"));
            if (media.Length!=4 || crop.Length!=4 || !double.IsFinite(raw) || raw%90!=0 || Math.Abs(raw)>int.MaxValue ||
                !double.IsFinite(unit) || unit<=0 || media.Concat(crop).Any(x=>!double.IsFinite(x)))
                throw new InvalidDataException("Invalid FDF template geometry.");
            double[] clip=[Math.Max(media[0],crop[0]),Math.Max(media[1],crop[1]),
                Math.Min(media[2],crop[2]),Math.Min(media[3],crop[3])];
            for (int i=0;i<2;i++)
                if (!((clip[i+2]-clip[i])*unit is >0 and <=1000000))
                    throw new InvalidDataException("Empty or excessive FDF template extent.");
            int angle=(((int)raw%360)+360)%360;
            return (media,crop,clip,unit,angle);
        }

        Reference TemplateForm(TemplateSource source,double[] clip)
        {
            var (doc,body,page)=source;
            var file=doc.file;
            if (!programs.TryGetValue(source,out var reference))
            {
                object? resources=page?.Resources ?? file.Dictionary(body.Get("Resources"));
                if (resources is Dict { Number:not null } named) resources=file.ReferenceTo(named);
                var form=new Dict { ["Type"]="XObject",["Subtype"]="Form",
                    ["BBox"]=clip.Cast<object>().ToArray(),["Resources"]=Copy(doc,resources) ?? new Dict(),
                    Stream=ProgramBytes(file,body) };
                if (body.Get("Group") is { } group) form["Group"]=Copy(doc,group);
                reference=plan.Add(form);
                programs.Add(source,reference);
            }
            return reference;
        }

        byte[] ProgramBytes(PdfFile file,Dict page)
        {
            if (file.Resolve(page.Get("Contents")) is not { } contents) return [];
            using var joined=new MemoryStream();
            foreach (var raw in contents as object?[] ?? [contents])
            {
                Charge();
                if (file.Dictionary(raw) is not { Stream:not null } stream || stream.Get("F")!=null)
                    throw new InvalidDataException("Expected a self-contained template content stream.");
                var bytes=file.Decode(stream);
                if (joined.Length+bytes.Length+1>PdfFile.Limit) throw new InvalidDataException("Template content limit.");
                joined.Write(bytes);
                joined.WriteByte(10);
            }
            return joined.ToArray();
        }

        // Copy only the referenced appearance and resource subgraph. Reserve
        // a destination slot before following a reference so shared resources
        // and back edges are mapped exactly once. Never transplant source IDs.
        object? Copy(PdfDocument doc,object? raw) => CopyResource(doc.file,raw);

        object? CopyResource(PdfFile file,object? raw,int depth=0)
        {
            Charge();
            if (ReferenceEquals(file,target.file)) return raw;
            if (depth>96) throw new InvalidDataException("FDF resource nesting limit.");
            if (raw is Reference r)
            {
                if (imported.TryGetValue((file,r),out var prior)) return prior;
                var resolved=file.Resolve(r);
                if (resolved is Reference) throw new InvalidDataException("Invalid indirect template resource.");
                if (resolved==null) return null;
                var slot=plan.Add(null);
                imported.Add((file,r),slot);
                plan.Added[slot.Id-plan.First]=CopyResource(file,resolved,depth+1);
                return slot;
            }
            if (raw is object?[] items)
            {
                Charge(items.Length);
                return items.Select(i=>CopyResource(file,i,depth+1)).ToArray();
            }
            if (raw is Dict d)
            {
                if (ReferenceEquals(file,input) && (d.Get("OpenAction")!=null || d.Get("JavaScript")!=null ||
                    d.Get("OPI")!=null || d.Get("Ref")!=null || file.PostScriptObject(d) ||
                    file.Name(d.Get("S")) is "JavaScript" or "Launch" or "URI" or "ImportData" or "SubmitForm" or "GoToR" or "GoToE"))
                    throw new NotSupportedException("Active or external FDF graphics resource.");
                if (file.Name(d.Get("Type")) is "Page" or "Pages" or "Template" or "Catalog" or "Annot" or
                    "Filespec" or "EmbeddedFile" or "Action" or "OCG" or "OCMD" or "Sig" or "XRef" or "ObjStm" ||
                    d.Get("JS")!=null || d.Get("AA")!=null || d.Get("EF")!=null || d.Get("StructParent")!=null ||
                    d.Get("StructParents")!=null || d.OpenEmbedded!=null || d.ExplicitCryptFilter!=null ||
                    d.Stream!=null && (d.Get("F")!=null || file.Name(d.Get("Filter"))=="Crypt" ||
                        file.Array(d.Get("Filter")).Any(f=>file.Name(f)=="Crypt")))
                    throw new NotSupportedException("External template requires a separate resource import policy.");
                if (d.Stream!=null && (importedBytes-=d.Stream.Length)<0)
                    throw new InvalidDataException("FDF stream import limit.");
                var result=new Dict { Stream=d.Stream };
                foreach (var (key,value) in d)
                    if (key!="Length" || d.Stream==null) result[key]=CopyResource(file,value,depth+1);
                return result;
            }
            if (raw is byte[] bytes && (importedBytes-=bytes.Length)<0)
                throw new InvalidDataException("FDF string import limit.");
            return raw;
        }
    }
}
