using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class FdfComposer
    {
        sealed class FieldNode(Reference id,Dict body,bool terminal)
        {
            internal Reference Id=id;
            internal Dict Body=body;
            internal bool Terminal=terminal;
            internal bool Original=>Body.Number!=null;
            internal readonly List<object?> Kids=[];
            internal readonly List<Dict> Widgets=[];
            internal bool Changed;
            internal int? Flags;
        }

        readonly Dictionary<string,FieldNode> names=new(StringComparer.Ordinal);
        readonly List<object?> roots=[];
        readonly Dictionary<Reference,Reference> relocated=[];
        readonly Dictionary<int,string> pagePrefixes=[];
        readonly HashSet<string> reservedRoots=new(StringComparer.Ordinal);
        readonly Dictionary<string,PdfFdfField> values=new(StringComparer.Ordinal);
        readonly HashSet<string> refresh=new(StringComparer.Ordinal);
        readonly Dictionary<string,List<PdfFdfFlagChange>> widgetFlags=new(StringComparer.Ordinal);

        void ImportFields(List<Tile> tiles)
        {
            if (!target.AccessRights.CanEditForms)
                throw new UnauthorizedAccessException("PDF permissions prohibit adding interactive fields.");
            var file=target.file;
            var acro=file.Dictionary(file.Catalog.Get("AcroForm"));
            var form=acro!=null ? target.FormPatch(plan,acro) : new Dict();
            if (acro==null) plan.Patch(file.Catalog)["AcroForm"]=plan.Add(form);
            if (acro!=null)
            {
                roots.AddRange(file.Array(acro.Get("Fields")));
                file.WalkFields(roots.ToArray(),(Prefix:"",Root:true),IndexField);
            }
            foreach (var tile in tiles)
                foreach (var widget in tile.Widgets)
                {
                    Charge();
                    reservedRoots.Add(RootName(widget.Name));
                }
            foreach (var tile in tiles) PlaceFields(tile,form,acro);
            foreach (var item in names.Values.Where(x=>x.Changed)) Set(item,"Kids",item.Kids.ToArray());
            form["Fields"]=roots.ToArray();
            if (relocated.Count>0) RelocateMergedWidgets();
        }

        static string RootName(string name) => name.Split('.',2)[0];

        readonly HashSet<Dict> indexedFields=[];
        (string Prefix,bool Root)? IndexField(object? raw, Dict? body, (string Prefix,bool Root) branch, bool several)
        {
            Charge();
            var file=target.file;
            string prefix=branch.Prefix;
            if (raw is not Reference r || body is not { Stream:null } || !indexedFields.Add(body))
                throw new InvalidDataException("Invalid target field tree.");
            string part=file.Text(body.Get("T"));
            if (part.Length==0 || part.Contains('.') || part.Contains('\0') || prefix.Length+part.Length>65_536)
                throw new InvalidDataException("Invalid target field name.");
            string name=prefix+part;
            var kids=file.Array(body.Get("Kids"));
            Charge(kids.Length);
            bool terminal=kids.Length==0 || kids.All(x=>file.Dictionary(x)?.Get("T")==null);
            var node=new FieldNode(r,body,terminal);
            if ((remainingNames-=name.Length)<0 || !names.TryAdd(name,node))
                throw new InvalidDataException("Ambiguous target field path.");
            node.Kids.AddRange(kids);
            if (branch.Root) reservedRoots.Add(name);
            if (!terminal) return (name+".",false);
            foreach (var child in kids)
                if (file.Dictionary(child) is { } widget) node.Widgets.Add(widget);
            return null;
        }

        void Set(FieldNode node,string key,object? value)
        {
            if (node.Original) plan.Patch(node.Body)[key]=value;
            else if (value==null) node.Body.Remove(key);
            else node.Body[key]=value;
        }

        // A conflict can involve a complete name or a terminal at a
        // prefix of another path. Generate a real field hierarchy, as a
        // partial field name cannot itself contain a period.
        bool Conflict(string name)
        {
            if (names.ContainsKey(name)) return true;
            for (int end=name.LastIndexOf('.');end>0;end=name.LastIndexOf('.',end-1))
            {
                Charge();
                if (names.TryGetValue(name[..end],out var ancestor) && ancestor.Terminal) return true;
            }
            return false;
        }

        string Prefix(Tile tile)
        {
            int number=tile.Sheet.Number;
            if (!pagePrefixes.TryGetValue(number,out var first))
            {
                string basis=FormattableString.Invariant($"P{number}");
                first=basis;
                for (int suffix=1;!reservedRoots.Add(first);suffix++)
                {
                    Charge();
                    first=FormattableString.Invariant($"{basis}_{suffix}");
                }
                pagePrefixes.Add(number,first);
            }
            string part=tile.Template.Page.Name.Replace("%","%25",StringComparison.Ordinal)
                .Replace(".","%2E",StringComparison.Ordinal).Replace("\0","%00",StringComparison.Ordinal);
            return FormattableString.Invariant($"{first}.{part}_{tile.Ordinal}.");
        }

        void PlaceFields(Tile tile,Dict form,Dict? acro)
        {
            var template=tile.Template;
            var doc=tile.Source.Document;
            // Keep each imported root together even if only one leaf collides.
            var conflicts=new HashSet<string>(StringComparer.Ordinal);
            if (template.Rename)
                foreach (var widget in tile.Widgets)
                    if (Conflict(widget.Name)) conflicts.Add(RootName(widget.Name));
            string prefix=conflicts.Count==0 ? "" : Prefix(tile);
            string Name(string path)=>conflicts.Contains(RootName(path)) ? prefix+path : path;
            foreach (var group in tile.Widgets.GroupBy(w=>w.Name,StringComparer.Ordinal))
            {
                Charge();
                string name=Name(group.Key);
                if (name.Length>65_536 || (remainingNames-=name.Length)<0 || Placements.Count>=100000)
                    throw new InvalidDataException("FDF placement limit.");
                Placements.Add(new(tile.Sheet.Number,tile.Ordinal,template.Page.Name,group.Key,name));
                var field=group.First().Field;
                var node=EnsureField(name,doc,field,form,acro);
                var type=doc.file.Name(field.Get("FT"));
                foreach (var item in group)
                {
                    if (doc.file.Name(item.Field.Get("FT"))!=type) throw new InvalidDataException("Incompatible template field types.");
                    var copy=new Dict { ["Parent"]=node.Id,["P"]=tile.Sheet.Address };
                    foreach (var key in WidgetKeys)
                        if (key is not ("P" or "NM") && item.Widget.Get(key) is { } val)
                            copy[key]=Copy(doc,val);
                    var id=plan.Add(copy);
                    node.Kids.Add(id);
                    node.Widgets.Add(copy);
                    node.Changed=true;
                    tile.Sheet.Annotations.Add(id);
                    if (copy.Get("AP")==null && type is "Tx" or "Ch") refresh.Add(name);
                }
            }
            foreach (var attr in template.Fields)
            {
                string name=Name(attr.Name);
                if (!names.TryGetValue(name,out var node)) throw new InvalidDataException("Unknown FDF field name.");
                ApplyAttributes(name,node,attr);
            }
        }

        FieldNode EnsureField(string name,PdfDocument doc,Dict field,Dict form,Dict? acro)
        {
            var parts=name.Split('.');
            FieldNode? parent=null;
            string current="";
            for (int i=0;i<parts.Length;i++)
            {
                Charge();
                bool terminal=i==parts.Length-1;
                current+=(i==0?"":".")+parts[i];
                if (names.TryGetValue(current,out var prior))
                {
                    if (terminal!=prior.Terminal) throw new InvalidDataException("Field name conflicts with a group.");
                    if (terminal)
                    {
                        string kind=prior.Original ? target.Binding(name).Field.Type : prior.Body.Get("FT") as string ?? "";
                        if (kind!=doc.file.Name(field.Get("FT")) || prior.Original && IsPassword(target.Binding(name).Field))
                            throw new InvalidDataException("Incompatible shared template fields.");
                        if (prior.Original && !prior.Changed && target.file.Name(prior.Body.Get("Subtype"))=="Widget")
                            SplitWidget(prior);
                        refresh.Add(name);
                    }
                    parent=prior;
                    continue;
                }
                if ((remainingNames-=current.Length)<0) throw new InvalidDataException("FDF field name limit.");
                var body=new Dict { ["T"]=PdfFile.TextBytes(parts[i]) };
                if (parent!=null) body["Parent"]=parent.Id;
                var node=new FieldNode(plan.Add(body),body,terminal);
                if (parent==null) roots.Add(node.Id);
                else { parent.Kids.Add(node.Id); parent.Changed=true; }
                if (terminal)
                {
                    foreach (var (key,value) in field)
                        if (key is not ("DA" or "FT" or "Ff")) body[key]=Copy(doc,value);
                    body["FT"]=doc.file.Name(field.Get("FT"));
                    body["Ff"]=doc.file.Num(field.Get("Ff"));
                    DefaultAppearance(doc,field,body,form,acro);
                }
                names.Add(current,node);
                parent=node;
            }
            return parent!;
        }

        // Preserve the original field object so calculations, reset actions
        // and existing node references still point to the named field.
        void SplitWidget(FieldNode field)
        {
            var original=field.Body;
            if (original.Get("AA")!=null || original.Get("A")!=null || original.Get("StructParent")!=null ||
                original.Get("Kids")!=null || original.Get("Popup")!=null)
                throw new NotSupportedException("Cannot split a linked field/widget pair.");
            var widget=new Dict { ["Parent"]=field.Id };
            foreach (string key in WidgetKeys)
                if (original.Get(key) is { } value)
                {
                    widget[key]=value;
                    Set(field,key,null);
                }
            var id=plan.Add(widget);
            field.Kids.Add(id);
            field.Widgets.Add(widget);
            relocated.Add(field.Id,id);
        }

        void RelocateMergedWidgets()
        {
            var file=target.file;
            var found=new HashSet<Reference>();
            var hidden=target.NamedPageEntries().Where(p=>p.Entry.Template).Select(p=>p.Body).Distinct();
            foreach (var body in target.pages.Select(p=>p.Page).Concat(hidden))
            {
                var old=file.Array(body.Get("Annots"));
                Charge(old.Length+1);
                object?[]? next=null;
                for (int i=0;i<old.Length;i++)
                    if (old[i] is Reference r && relocated.TryGetValue(r,out var replacement))
                    {
                        if (!found.Add(r)) throw new InvalidDataException("Repeated field/widget pair.");
                        (next ??= old.ToArray())[i]=replacement;
                    }
                if (next!=null) plan.Patch(body)["Annots"]=plan.Add(next);
            }
            if (found.Count!=relocated.Count) throw new InvalidDataException("Unattached merged form widget.");
        }
    }
}
