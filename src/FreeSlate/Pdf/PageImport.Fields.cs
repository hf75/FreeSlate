using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class PageImport
    {
        // 12.7. The fields of the source that have to do with its pages.
        PdfFile.FormEditor? sourceForm;
        List<PdfFile.FormEditor.Node> nodes = [], roots = [];
        readonly Dictionary<Reference,PdfFile.FormEditor.Node> fields = [];
        readonly Dictionary<PdfFile.FormEditor.Node,Reference> made = [];
        // Fields that only their widgets know about. The form of the document does not list them.
        readonly HashSet<PdfFile.FormEditor.Node> unlisted = [];
        // The names that fields without a parent get because the document has such a field already.
        readonly Dictionary<string,string> names = new(StringComparer.Ordinal);

        void LoadFields()
        {
            var widgets = numbers.SelectMany(n => origin.Array(source.pages[n-1].Page.Get("Annots"))).OfType<Reference>().Select(origin.Final)
                .Where(r => origin.Dictionary(r) is { Stream:null } d && origin.Name(d.Get("Subtype")) == "Widget").Distinct().ToArray();
            if (widgets.Length == 0) return;
            sourceForm = new(origin,sourceCatalog);
            nodes = sourceForm.Load(out roots);
            foreach (var node in nodes)
                if (node.Id is { } id) fields.TryAdd(id,node);
            foreach (var widget in widgets)
            {
                if (fields.ContainsKey(widget)) continue;
                var top = widget;
                var path = new HashSet<Reference> { widget };
                while (origin.Dictionary(top)!.Get("Parent") is Reference up && origin.Dictionary(up) is { Stream:null } && !fields.ContainsKey(origin.Final(up)) && path.Add(origin.Final(up)))
                    top = origin.Final(up);
                var others = sourceForm.Load([top],out var found);
                if (!others.Exists(o => o.Id == widget)) others = sourceForm.Load([widget],out found);
                foreach (var node in others)
                    if (node.Id is { } id) fields.TryAdd(id,node);
                nodes.AddRange(others);
                roots.AddRange(found);
                unlisted.UnionWith(found);
            }
        }

        bool Signed(Reference widget) => fields.TryGetValue(widget,out var node) && origin.Name(sourceForm!.Inherited(node,"FT")) == "Sig" &&
            sourceForm.Inherited(node,"V") is Dict;

        void SelectFields()
        {
            if (sourceForm == null) return;
            for (int i = nodes.Count-1; i >= 0; i--)
            {
                var node = nodes[i];
                node.Gone = node.Kids.Count == 0 ? node.Id is not { } id || !copies.ContainsKey(id) : node.Kids.TrueForAll(k => k.Gone);
            }
            foreach (var node in nodes.Where(n => !n.Gone))
            {
                Charge();
                if (node.Id is { } id && copies.TryGetValue(id,out var known) && known is { } note) made[node] = note;
                else
                {
                    made[node] = objects.Add(new Dict());
                    if (node.Id is { } own) copies[own] = made[node];
                }
            }
            // 12.7.4.2. Two fields with one name are one field with one value.
            HashSet<string>? used = null;
            foreach (var root in roots.Where(r => !r.Gone && !unlisted.Contains(r)))
            {
                if (Name(root.Values!) is not { } name || names.ContainsKey(name)) continue;
                if (used == null)
                {
                    new PdfFile.FormEditor(objects,catalog).Load(out var others);
                    used = others.Select(o => o.Values is { } d && objects.Resolve(d.Get("T")) is byte[] text ? objects.File.Text(text) : "").ToHashSet(StringComparer.Ordinal);
                }
                string own = name;
                for (int i = 2; !used.Add(own); i++) own = name+"_"+i.ToString(CultureInfo.InvariantCulture);
                names.Add(name,own);
            }
        }

        string? Name(Dict field) => origin.Resolve(field.Get("T")) is byte[] text ? from.Text(text) : null;

        // A full name as the field is called in the new place. Null if the field stays behind.
        byte[]? Renamed(byte[] text)
        {
            if (within) return text;
            string name = from.Text(text);
            var parts = name.Split('.');
            var level = roots.Where(r => !r.Gone);
            foreach (string part in parts)
            {
                var next = level.Where(n => n.Values is { } d && Name(d) == part).ToArray();
                if (next.Length == 0) return null;
                level = next.SelectMany(n => n.Kids).Where(k => !k.Gone);
            }
            return names.TryGetValue(parts[0],out var own) && own != parts[0] ? PdfFile.TextBytes(own+name[parts[0].Length..]) : text;
        }

        // Fields that an action names or refers to, without those that stay behind.
        object? FieldList(object? raw)
        {
            switch (origin.Resolve(raw))
            {
                case byte[] name: return Renamed(name);
                case object?[] items: return items.Select(FieldList).Where(i => i != null).ToArray();
                case Dict: return Convert(raw);
                default: return null;
            }
        }

        // 12.7.5.5. The fields that a signature locks.
        object? Lock(object? raw)
        {
            if (origin.Dictionary(raw) is not { Stream:null } d || origin.Resolve(d.Get("Fields")) == null) return Convert(raw);
            var copy = (Dict)Convert(ObjectPlan.Copy(d,"Fields"))!;
            copy["Fields"] = FieldList(d.Get("Fields"));
            return within ? copy : objects.Add(copy);
        }

        void FillFields()
        {
            if (made.Count == 0) return;
            var form = sourceForm!.Form;
            var tops = new List<object?>();
            // A field with one widget is one object with it.
            var shown = annotations.Values.SelectMany(a => a).Select(a => a.To).ToHashSet();
            bool signature = false, written = false;
            foreach (var node in nodes)
            {
                if (node.Gone) continue;
                Charge();
                var id = made[node];
                var values = node.Values!;
                if (!shown.Contains(id))
                {
                    var copy = new Dict();
                    foreach (var (key,value) in values)
                    {
                        object? next = key switch
                        {
                            "Kids" or "Parent" => null,
                            "AA" => Events(value),
                            "DA" => LocalFonts(value),
                            "Lock" => Lock(value),
                            _ => Convert(value)
                        };
                        if (next != null) copy[key] = next;
                    }
                    objects.Fill(id,copy);
                }
                if (node.Kids.Count != 0)
                {
                    objects.Set(id,"Kids",node.Kids.Where(k => !k.Gone).Select(k => (object?)made[k]).ToArray());
                    foreach (var (key,value) in sourceForm.WithoutGone(node)) objects.Set(id,key,Convert(value));
                }
                string type = origin.Name(sourceForm.Inherited(node,"FT"));
                signature |= type == "Sig";
                written |= type is "Tx" or "Ch";
                if (node.Parent != null)
                {
                    objects.Set(id,"Parent",made[node.Parent]);
                    continue;
                }
                if (!unlisted.Contains(node)) tops.Add(id);
                if (Name(values) is { } name && names.TryGetValue(name,out var renamed) && renamed != name) objects.Set(id,"T",PdfFile.TextBytes(renamed));
                if (within) continue;
                // What the form of the source says about all of its fields.
                if (values.Get("DA") == null && form?.Get("DA") is { } look) objects.Set(id,"DA",LocalFonts(look));
                double adjust = origin.Number(form?.Get("Q")) ?? 0;
                if (values.Get("Q") == null && adjust != (objects.Number(TargetForm?.Get("Q")) ?? 0)) objects.Set(id,"Q",adjust);
            }
            if (tops.Count == 0) return;
            var there = OwnForm();
            objects.Set(there,"Fields",objects.Array(objects.Dictionary(there)!.Get("Fields")).Concat(tops).ToArray());
            // Table 224. The fields with a calculation, in the order in which they are calculated.
            var order = origin.Array(form?.Get("CO")).OfType<Reference>().Select(r => copies.GetValueOrDefault(origin.Final(r))).Where(r => r != null).Select(r => (object?)r!.Value).ToArray();
            if (order.Length != 0) objects.Set(there,"CO",objects.Array(objects.Dictionary(there)!.Get("CO")).Concat(order).ToArray());
            if (within) return;
            int flags = (int)(objects.Number(objects.Dictionary(there)!.Get("SigFlags")) ?? 0);
            if (signature && (flags & 1) == 0) objects.Set(there,"SigFlags",flags | 1);
            // 12.7.3. The values can be newer than what the fields show.
            if (written && origin.Resolve(form?.Get("NeedAppearances")) is true) objects.Set(there,"NeedAppearances",true);
        }

        Dict? TargetForm => objects.Dictionary(objects.Dictionary(catalog)!.Get("AcroForm"));

        Reference OwnForm()
        {
            var form = objects.Own(catalog,"AcroForm",create:true)!.Value;
            if (objects.Resolve(objects.Dictionary(form)!.Get("Fields")) is not object?[]) objects.Set(form,"Fields",Array.Empty<object?>());
            return form;
        }

        readonly Dictionary<string,string> localFonts = new(StringComparer.Ordinal);

        // 12.7.4.3. The instructions for new text name fonts that the form of the document has.
        object? LocalFonts(object? raw)
        {
            if (within) return Convert(raw);
            if (origin.Resolve(raw) is not byte[] program) return null;
            if (program.Length > 65536) return program;
            using var output = new MemoryStream();
            int start = 0, begin = 0, end = 0;
            string? font = null;
            try
            {
                var lex = new Lexer(program);
                while (true)
                {
                    Charge();
                    lex.Skip();
                    if (lex.Peek < 0) break;
                    int at = lex.Position;
                    switch (lex.Read(false))
                    {
                        case string name: (font,begin,end) = (name,at,lex.Position); break;
                        case Keyword word:
                            if (word.Value == "Tf" && font != null && LocalFont(font) is var own && own != font)
                            {
                                output.Write(program.AsSpan(start,begin-start));
                                output.Write(Encoding.ASCII.GetBytes(PdfFile.PdfName(own)));
                                start = end;
                            }
                            font = null;
                            break;
                    }
                }
            }
            catch (InvalidDataException) { return program; }
            if (start == 0) return program;
            output.Write(program.AsSpan(start));
            return output.ToArray();
        }

        string LocalFont(string name)
        {
            if (localFonts.TryGetValue(name,out var known)) return known;
            var form = origin.Dictionary(from.Catalog.Get("AcroForm"));
            var raw = origin.Dictionary(origin.Dictionary(form?.Get("DR"))?.Get("Font"))?.Get(name);
            if (origin.Dictionary(raw) == null) return localFonts[name] = name;
            var resources = objects.Own(OwnForm(),"DR",create:true)!.Value;
            var fonts = objects.Own(resources,"Font",create:true)!.Value;
            string own = name;
            for (int i = 2; objects.Dictionary(fonts)!.Get(own) is { } other && !Alike(raw,other); i++) own = name+"_"+i.ToString(CultureInfo.InvariantCulture);
            if (objects.Dictionary(fonts)!.Get(own) == null) objects.Set(fonts,own,Convert(raw));
            return localFonts[name] = own;
        }
    }
}
