using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class FdfComposer
    {
        sealed record TemplateWidget(Dict Widget,Dict Field,string Name);
        static readonly string[] FieldKeys=["FT","T","TU","TM","Ff","V","DV","DA","Q","DS","RV","Opt","MaxLen","TI","I"];
        static readonly string[] WidgetKeys=["Type","Subtype","Rect","Contents","P","NM","M","F","AP","AS","Border","C","H","MK","BS","OC","Lang"];

        void CollectWidgets(Tile tile)
        {
            var template=tile.Template;
            var doc=tile.Source.Document;
            var file=doc.file;
            var seen=new HashSet<Dict>();
            var requested=template.Fields.ToDictionary(x=>x.Name,StringComparer.Ordinal);
            var lengths=requested.Keys.Select(k=>k.Length).ToHashSet();
            var found=new HashSet<string>(StringComparer.Ordinal);
            foreach (var raw in file.Array(tile.Source.Body.Get("Annots")))
            {
                Charge();
                if (file.Dictionary(raw) is not { Stream:null } widget || !seen.Add(widget) ||
                    file.Rectangle(widget.Get("Rect")).Length!=4)
                    throw new InvalidDataException("Invalid or repeated annotation in FDF template.");
                if (widget.Get("A")!=null || widget.Get("AA")!=null || widget.Get("StructParent")!=null ||
                    widget.Get("AF")!=null || widget.Get("OC")!=null && doc!=target)
                    throw new NotSupportedException("Template annotation requires an explicit action or association policy.");
                if (file.Name(widget.Get("Subtype"))!="Widget")
                {
                    if (file.Name(widget.Get("Subtype")) is not ("Text" or "FreeText" or "Stamp" or "Line" or
                        "Square" or "Circle" or "Ink" or "Highlight" or "Underline" or "StrikeOut" or "Squiggly" or
                        "Caret" or "Polygon" or "PolyLine") || widget.Get("IRT")!=null || widget.Get("Popup")!=null)
                        throw new NotSupportedException("Unsupported linked or interactive annotation in FDF template.");
                    var copy=new Dict { ["P"]=tile.Sheet.Address };
                    foreach (var (key,value) in widget)
                        if (key is not ("P" or "NM")) copy[key]=Copy(doc,value);
                    tile.Sheet.Annotations.Add(plan.Add(copy));
                    continue;
                }

                // Reconstruct inherited field attributes separately from the
                // widget attributes, including merged field/widget dictionaries.
                var path=new Stack<string>();
                var field=new Dict();
                var parents=new HashSet<Dict>();
                int length=0;
                for (Dict? d=widget;d!=null;)
                {
                    Charge();
                    if (!parents.Add(d)) throw new InvalidDataException("Invalid template field hierarchy.");
                    if (d.Get("AA")!=null) throw new NotSupportedException("Template field has additional actions.");
                    if (d.Get("T") is { } rawName)
                    {
                        var part=file.Text(rawName);
                        if (part.Length==0 || part.Contains('.') || part.Contains('\0') ||
                            (length+=part.Length+1)>65_537)
                            throw new InvalidDataException("Invalid FDF template field name.");
                        path.Push(part);
                    }
                    foreach (string key in FieldKeys)
                        if (key!="T" && d.Get(key) is { } value && file.Resolve(value)!=null)
                            field.TryAdd(key,value);
                    var next=file.FieldParent(d);
                    if (next==null && file.Resolve(d.Get("Parent"))!=null)
                        throw new InvalidDataException("Invalid template field parent.");
                    d=next;
                }
                string name=string.Join('.',path);
                if (name.Length==0 || (remainingNames-=name.Length)<0)
                    throw new InvalidDataException("Missing or excessive template field names.");
                bool selected=!template.HasFieldSelection;
                for (int end=name.Length;end>0;end=name.LastIndexOf('.',end-1))
                {
                    Charge();
                    if (!lengths.Contains(end)) continue;
                    if ((remainingNames-=end)<0) throw new InvalidDataException("FDF field name limit.");
                    if (!requested.ContainsKey(name[..end])) continue;
                    selected=true;
                    found.Add(name[..end]);
                }
                if (!selected) continue;
                if (file.Name(field.Get("FT")) is not ("Tx" or "Ch" or "Btn") ||
                    file.Name(field.Get("FT"))=="Tx" && ((int)file.Num(field.Get("Ff")) & (1<<13 | 1<<20))!=0)
                    throw new NotSupportedException("FDF templates require ordinary non-password fields.");
                tile.Widgets.Add(new(widget,field,name));
            }
            if (requested.Keys.Any(k=>!found.Contains(k))) throw new InvalidDataException("Unknown FDF template field.");
        }
    }
}
