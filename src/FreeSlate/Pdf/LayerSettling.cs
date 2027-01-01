using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>8.11.2. What is decided once some layers are shown for ever, or never again. Something can depend on several layers.</summary>
    /// <param name="settled">The layers by the objects that stand for them, and whether they are shown.</param>
    sealed class LayerFates(PdfFile file,IReadOnlyDictionary<Reference,bool> settled)
    {
        internal IEnumerable<Reference> Settled => settled.Keys;

        /// <summary>Whether something on a layer is shown. Null as long as that depends on others, or on nothing that is decided.</summary>
        /// <param name="raw">A layer, or what says how several belong together.</param>
        internal bool? Of(object? raw)
        {
            if (file.Dictionary(raw) is not { Stream:null } d) return null;
            if (file.Name(d.Get("Type")) != "OCMD") return d.Number != null && settled.TryGetValue(file.ReferenceTo(d),out bool on) ? on : null;
            if (file.Resolve(d.Get("VE")) is object?[] { Length:>0 } rule) return Folded(rule,0) as bool?;
            var states = Members(d).Select(Of).ToArray();
            // Table 97. Without any layer it does not matter for anything.
            if (states.Length == 0) return true;
            return file.Name(d.Get("P"),"AnyOn") switch
            {
                "AllOn" => states.Contains(false) ? false : states.All(s => s == true) ? true : null,
                "AnyOff" => states.Contains(false) ? true : states.All(s => s == true) ? false : null,
                "AllOff" => states.Contains(true) ? false : states.All(s => s == false) ? true : null,
                _ => states.Contains(true) ? true : states.All(s => s == false) ? false : null
            };
        }

        IEnumerable<object?> Members(Dict d) => (file.Resolve(d.Get("OCGs")) is object?[] several ? several : [d.Get("OCGs")]).Where(g => file.Dictionary(g) != null);

        // 8.11.2.2. An expression in which what is decided has its value: true, false, or what still depends on other layers.
        object? Folded(object? raw,int depth)
        {
            if (depth > 48) throw new InvalidDataException("PDF nesting limit.");
            if (file.Resolve(raw) is not object?[] { Length:>1 } rule) return Of(raw) is bool on ? on : raw;
            string kind = file.Name(rule[0]);
            var parts = rule[1..].Select(r => Folded(r,depth+1)).ToArray();
            if (kind == "Not") return parts[0] is bool known ? !known : new[] { rule[0],parts[0] };
            bool all = kind == "And";
            if (parts.Any(p => p is bool b && b != all)) return !all;
            var rest = parts.Where(p => p is not bool).ToArray();
            return rest.Length == 0 ? all : new[] { rule[0] }.Concat(rest).ToArray();
        }

        /// <summary>What still says how several layers belong together when the ones that are decided are not among them any more.</summary>
        /// <returns>Null if none of them is.</returns>
        internal Dict? Rest(Dict d)
        {
            var groups = Members(d).ToArray();
            var kept = groups.Where(g => Of(g) == null).ToArray();
            var rule = file.Resolve(d.Get("VE")) as object?[];
            bool among = rule != null && Among(rule,0);
            if (kept.Length == groups.Length && !among) return null;
            var next = ObjectPlan.Copy(d,"OCGs");
            if (kept.Length != 0) next["OCGs"] = kept.Length == 1 ? kept[0] : kept;
            if (among) next["VE"] = Folded(rule,0);
            return next;
        }

        bool Among(object? raw,int depth)
        {
            if (depth > 48) throw new InvalidDataException("PDF nesting limit.");
            return file.Resolve(raw) is object?[] rule ? rule.Any(r => Among(r,depth+1)) : raw is Reference && Of(raw) != null;
        }
    }

    /// <summary>The layers of the document, by their places among them.</summary>
    LayerFates Fates(IReadOnlyDictionary<int,bool> layers) =>
        new(file,layers.Where(l => layerObjects[l.Key].Number != null).ToDictionary(l => file.ReferenceTo(layerObjects[l.Key]),l => l.Value));

    /// <summary>Takes the layers that are decided out of everything that draws: what is shown stands on no layer any more, and what is not
    /// does not draw anything, also within patterns, masks and the looks of comments.</summary>
    void SettleLayers(PdfFile.PlannedObjects objects,LayerFates fates,CancellationToken token)
    {
        var reader = Reader(pages[0],token);
        var catalog = file.ReferenceTo(file.Catalog);
        for (int number = 1; number <= PageCount; number++)
        {
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            var page = Page(number);
            var id = file.ReferenceTo(page.Page);
            var now = objects.Dictionary(id)!;
            var contents = now.Get("Contents");
            bool changed = contents is Reference own && objects.IsNew(own);
            if (Program(() => changed ? file.Decode(objects.Dictionary(contents)!) : Reader(page,token).PageProgram().Program,
                objects.Dictionary(now.Get("Resources")) ?? page.Resources,changed) is { } program) objects.Set(id,"Contents",objects.Add(PageOverlay.Stream(program)));
        }
        int left = 20_000_000;
        var seen = new HashSet<Reference> { catalog };
        var pending = new Queue<Reference>([catalog]);
        while (pending.TryDequeue(out var r))
        {
            if (objects.Resolve(r) is Dict { ExplicitCryptFilter:null } d) Object(r,d);
            Follow(objects.Resolve(r),0);
        }

        void Follow(object? raw,int depth)
        {
            if (--left < 0) throw new InvalidDataException("PDF resource limit.");
            if ((left & 1023) == 0) token.ThrowIfCancellationRequested();
            if (depth > 80) throw new InvalidDataException("PDF nesting limit.");
            switch (raw)
            {
                case Reference next:
                    next = objects.Final(next);
                    if (seen.Add(next)) pending.Enqueue(next);
                    break;
                case object?[] items:
                    foreach (var item in items) Follow(item,depth+1);
                    break;
                case Dict inner:
                    foreach (var (key,item) in inner)
                        if (key != "Length" || inner.Stream == null) Follow(item,depth+1);
                    break;
            }
        }

        void Object(Reference r,Dict d)
        {
            if (d.ContainsKey("OC") && fates.Of(d.Get("OC")) == true) objects.Set(r,"OC",null);
            if (objects.Name(d.Get("Type")) == "OCMD" && fates.Of(r) == null && fates.Rest(d) is { } rest)
                foreach (string key in new[] { "OCGs","VE" })
                    if (d.ContainsKey(key)) objects.Set(r,key,rest.Get(key));
            if (d.Stream != null && (objects.Name(d.Get("Subtype")) == "Form" || objects.Natural(d.Get("PatternType")) == 1))
            {
                if (Program(() => file.Decode(d),objects.Dictionary(d.Get("Resources"))) is { } program) objects.Rewrite(r,program);
            }
            else if (objects.Name(d.Get("Subtype")) == "Type3" && objects.Dictionary(d.Get("CharProcs")) is { Stream:null } letters)
                foreach (var raw in letters.Values)
                    if (raw is Reference own && objects.Dictionary(own) is { Stream:not null } letter && Program(() => file.Decode(letter),objects.Dictionary(d.Get("Resources"))) is { } program) objects.Rewrite(own,program);
        }

        // Null if nothing changes in it. What has gone with a layer leaves settings behind that nothing needs any more.
        byte[]? Program(Func<byte[]?> read,Dict? resources,bool changed = false)
        {
            if (resources == null) return null;
            var named = new Dictionary<string,bool>(StringComparer.Ordinal);
            foreach (var (name,raw) in objects.Dictionary(resources.Get("Properties")) ?? [])
                if (fates.Of(raw) is bool on) named[name] = on;
            var hidden = (objects.Dictionary(resources.Get("XObject")) ?? []).Where(x => objects.Dictionary(x.Value) is { } item && item.ContainsKey("OC") && fates.Of(item.Get("OC")) == false)
                .Select(x => x.Key).ToHashSet(StringComparer.Ordinal);
            if (named.Count+hidden.Count == 0 && !changed || read() is not { } program) return null;
            var parts = new List<(int From,int To,string Text)>();
            var open = new Stack<bool?>();
            int off = 0;
            foreach (var operation in reader.Operations(program,resources,out _,token))
            {
                string? text = null;
                switch (operation.Name)
                {
                    case "BMC": open.Push(null); break;
                    case "BDC":
                        bool? shown = operation.Operands is ["OC",string layer] && named.TryGetValue(layer,out bool on) ? on : null;
                        open.Push(shown);
                        if (shown == false) off++;
                        if (shown != null) text = "";
                        break;
                    case "EMC":
                        if (!open.TryPop(out var before)) break;
                        if (before == false) off--;
                        if (before != null) text = "";
                        break;
                    case "Do" when off != 0 || operation.Operands is [string item] && hidden.Contains(item): text = ""; break;
                    // 8.11.3.2. Nothing is painted, and everything else has its effect.
                    case "f" or "F" or "f*" or "S" or "s" or "B" or "B*" or "b" or "b*" when off != 0: text = "n"; break;
                    case "sh" or "BI" or "Tj" or "TJ" when off != 0: text = ""; break;
                    case "'" when off != 0: text = "T*"; break;
                    case "\"" when off != 0: text = operation.Operands is [double word,double letter,_] ? $"{PageOverlay.Number(word)} Tw {PageOverlay.Number(letter)} Tc T*" : "T*"; break;
                }
                if (text != null) parts.Add((operation.Start,operation.End,text));
            }
            if (parts.Count == 0 && !changed) return null;
            var next = ProgramEdit.Spliced(program,parts);
            var operations = reader.Operations(next,resources,out bool whole,token);
            return whole ? ProgramEdit.Settled(next,operations,name => objects.Dictionary(objects.Dictionary(resources.Get("Properties"))?.Get(name))) : next;
        }
    }

    internal void BuildLayerName(ObjectPlan plan,int layer,string name)
    {
        RequireDocumentChange();
        if (layerObjects[layer].Number == null) throw new InvalidDataException("Invalid layer.");
        new PdfFile.PlannedObjects(file,plan).Set(file.ReferenceTo(layerObjects[layer]),"Name",PdfFile.TextBytes(name));
    }
}
