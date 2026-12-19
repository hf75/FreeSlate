using System.Text;
using System.Xml;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A typed, passive DPM value. A date remains in its source spelling.
/// Dictionaries and arrays have their own collections, including when empty.</summary>
public sealed record PdfPartValue(string? Text = null,string? Name = null,double? Number = null,bool? Boolean = null,
    IReadOnlyList<PdfPartValue>? Items = null,IReadOnlyDictionary<string,PdfPartValue>? Properties = null)
{
    /// <summary>Exact normalized digits for a number, including a decimal
    /// point for integral reals. Supply this when double precision is insufficient.</summary>
    public string? NumberToken { get; init; }
}

/// <summary>One ISO 32000-2 document part in depth-first order. Levels and
/// sibling groups start at zero. Page ranges are inclusive and one-based.</summary>
public sealed record PdfDocumentPart(int ObjectNumber,int? ParentNumber,int Level,int Group,string? LevelName,
    bool Record,int? Start,int? End,IReadOnlyDictionary<string,PdfPartValue>? Metadata);

public sealed partial class PdfDocument
{
    PartTree? documentParts;
    PartTree Parts => documentParts ??= new PartTree(this).Read();

    public IReadOnlyList<PdfDocumentPart> DocumentParts
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            return Parts.Nodes.AsReadOnly();
        }
    }

    internal void CheckParts() => _ = Parts;
    internal bool IsPartTarget(object? raw) => PartDestination(raw) != null;

    PdfDestination? PartDestination(object? raw)
    {
        if (file.Version != "2.0" || raw is not Reference || file.Dictionary(raw) is not { } target ||
            !Parts.Valid || !Parts.Starts.TryGetValue(target,out int n)) return null;
        return new(n,"XYZ");
    }

    // 14.12. Traverse the nested arrays once. The next unassigned page
    // enforces order, absence of overlaps and total coverage simultaneously.
    sealed class PartTree(PdfDocument doc)
    {
        readonly PdfFile file = doc.file;
        readonly PdfDiagnostics? report = doc.file.Diagnostics;
        readonly HashSet<Dict> seen = [];
        readonly HashSet<object> pending = new(ReferenceEqualityComparer.Instance);
        static readonly Encoding Utf8 = new UTF8Encoding(false,true);
        public readonly List<PdfDocumentPart> Nodes = [];
        public readonly Dictionary<Dict,int> Starts = [];
        public bool Valid { get; private set; }=true;
        int remaining = 1_000_000, expected = 1, levels;
        long bytes = 32*1024*1024;
        string?[]? names;
        int? recordLevel;

        void Charge(int depth,int size = 0)
        {
            report?.Cancellation.ThrowIfCancellationRequested();
            if (--remaining < 0 || depth > 96 || (bytes -= size) < 0)
                throw new InvalidDataException("PDF document part inspection limit.");
        }

        void Error(string code,string message,int? owner,string clause = "14.12.4.1")
        {
            Valid=false;
            if (report == null) return;
            int? saved = report.ObjectNumber;
            report.ObjectNumber = owner;
            report.Add(clause,"part."+code,message);
            report.ObjectNumber = saved;
        }

        string? XmlName(string? encoded,int? owner,bool dpm)
        {
            Charge(0,encoded?.Length ?? 0);
            try
            {
                if (!string.IsNullOrEmpty(encoded))
                    return XmlConvert.VerifyName(Utf8.GetString(Encoding.Latin1.GetBytes(encoded)));
            }
            catch (Exception ex) when (ex is XmlException or DecoderFallbackException) { }
            Error("name","Expected a PDF name representing an XML Name.",owner,dpm?"14.12.4.2":"14.12.4.1");
            return null;
        }

        PdfPartValue? Data(object? raw,int? owner,int depth)
        {
            Charge(depth);
            var value = file.Resolve(raw);
            switch (value)
            {
                case bool flag: return new(Boolean:flag);
                case double number:
                    string digits=PdfFile.NumericText(value);
                    if (!digits.Contains('.') && !file.IsInteger(value)) digits+=".0";
                    Charge(depth,digits.Length);
                    return new(Number:number) { NumberToken=digits };
                // EC3 #86 permits name values and requires valid UTF-8 bytes.
                case string nameValue:
                    Charge(depth,nameValue.Length);
                    try { return new(Name:Utf8.GetString(Encoding.Latin1.GetBytes(nameValue))); }
                    catch (DecoderFallbackException)
                    {
                        Error("metadataValue","Invalid UTF-8 in a document part name value.",owner,"14.12.4.2");
                        return null;
                    }
                case byte[] s:
                    Charge(depth,s.Length);
                    return new(Text:report != null ? file.CheckedText(s,owner:owner) : file.Text(s));
                case object?[] or Dict { Stream:null }:
                    if (!pending.Add(value))
                    {
                        Error("metadataCycle","Circular document part metadata.",owner,"14.12.4.2");
                        return null;
                    }
                    try
                    {
                        if (value is object?[] array)
                        {
                            var list = new List<PdfPartValue>();
                            foreach (var item in array)
                                if (Data(item,owner,depth+1) is { } member) list.Add(member);
                            return new(Items:list.AsReadOnly());
                        }
                        var map = (Dict)value;
                        var properties = new Dictionary<string,PdfPartValue>(StringComparer.Ordinal);
                        foreach (var (key,item) in map)
                        {
                            string? name = XmlName(key,map.Number ?? owner,true);
                            if (Data(item,map.Number ?? owner,depth+1) is { } child && name != null)
                                properties[name]=child;
                        }
                        return new(Properties:properties.AsReadOnly());
                    }
                    finally { pending.Remove(value); }
                default:
                    Error("metadataValue","Unsupported document part metadata value.",owner,"14.12.4.2");
                    return null;
            }
        }

        public PartTree Read()
        {
            if (file.Version != "2.0") return this;
            object? raw = file.Catalog.Get("DPartRoot");
            if (file.Resolve(raw) == null)
            {
                if (report != null)
                    foreach (var page in doc.pages)
                        if (file.Resolve(page.Page.Get("DPart")) != null)
                            Error("page","A page refers to a part without a document part hierarchy.",page.Page.Number,"14.12.3");
                return this;
            }
            if (raw is not Reference || file.Dictionary(raw) is not { Stream:null } root)
            {
                Error("root","DPartRoot must refer indirectly to a dictionary.",file.Catalog.Number,"14.12.2");
                return this;
            }
            if (file.Resolve(root.Get("Type")) is not (null or "DPartRoot"))
                Error("type","Incorrect document part root type.",root.Number);
            if (file.Resolve(root.Get("NodeNameList")) is object?[] list)
            {
                if (list.Length>remaining) throw new InvalidDataException("PDF document part name limit.");
                names = list.Select(k => XmlName(file.Resolve(k) as string,root.Number,false)).ToArray();
            }
            else if (file.Resolve(root.Get("NodeNameList")) != null)
                Error("levels","NodeNameList must be an array.",root.Number);
            if (file.Resolve(root.Get("RecordLevel")) is { } record)
            {
                if (file.IntegerValue(record)) recordLevel = (int)(double)record;
                else Error("recordLevel","Expected a zero-based record level.",root.Number);
            }
            seen.Add(root);
            // Use an explicit stack for the hierarchy. The nesting limit
            // on a DPM value is independent of the number of part levels.
            remainingNodes.Push((root.Get("DPartRootNode"),root,0,0));
            while (remainingNodes.TryPop(out var next))
                Visit(next.Source,next.Parent,next.Level,next.Group);
            if (names != null && names.Length != levels)
                Error("levels","NodeNameList must name each level once.",root.Number);
            if (recordLevel >= levels) Error("recordLevel","RecordLevel exceeds the last document part level.",root.Number);
            if (expected != doc.PageCount+1) Error("coverage","The part ranges do not cover the page tree.",root.Number,"14.12.2");
            return this;
        }

        int? Page(object? source) =>
            source is Reference && file.Dictionary(source) is { } page && doc.numbers.TryGetValue(page,out int n) ? n : null;

        readonly Stack<(object? Source,Dict Parent,int Level,int Group)> remainingNodes=[];

        void Visit(object? source,Dict parent,int level,int group)
        {
            Charge(0);
            if (source is not Reference id || file.Dictionary(source) is not { Stream:null } item)
            {
                Error("node","Expected an indirect reference to a document part.",parent.Number);
                return;
            }
            if (!seen.Add(item))
            {
                Error("repeated","Repeated or cyclic part in the document hierarchy.",id.Id,"14.12.2");
                return;
            }
            object? Value(string key) => file.Resolve(item.Get(key));
            bool linked = item.Get("Parent") is Reference && Value("Parent") == parent;
            if (!linked) Error("parent","Document part Parent does not refer to its immediate owner.",id.Id);
            if (Value("Type") is not (null or "DPart")) Error("type","Incorrect document part type.",id.Id);
            var nested = Value("DParts");
            bool leaf = nested == null;
            int? start = Page(item.Get("Start")), end = Value("End") == null ? start : Page(item.Get("End"));
            // The EC3 correction #290 removes XMP on a document part.
            if (Value("Metadata") != null)
                Error("stream","A document part may use DPM but cannot carry a Metadata stream.",id.Id);
            IReadOnlyDictionary<string,PdfPartValue>? properties = null;
            if (Value("DPM") is Dict { Stream:null } map)
                properties = Data(map,id.Id,0)?.Properties;
            else if (Value("DPM") != null)
                Error("metadata","Expected a document part metadata dictionary.",id.Id,"14.12.4.2");
            levels = Math.Max(levels,level+1);
            Nodes.Add(new(id.Id,level == 0 ? null : parent.Number,level,group,
                names?.ElementAtOrDefault(level),level == recordLevel,start,end,properties));
            if (!leaf)
            {
                if (Value("Start") != null || Value("End") != null)
                    Error("range","Only a leaf part may contain a page range.",id.Id);
                if (nested is not object?[] { Length:>0 } groups)
                {
                    Error("children","DParts must be a non-empty array of arrays.",id.Id);
                    return;
                }
                for (int i=groups.Length-1;i>=0;i--)
                {
                    Charge(0);
                    if (file.Resolve(groups[i]) is object?[] { Length:>0 } children)
                    {
                        if (children.Length>remaining-remainingNodes.Count)
                            throw new InvalidDataException("PDF document part inspection limit.");
                        for (int j=children.Length-1;j>=0;j--)
                            remainingNodes.Push((children[j],item,level+1,i));
                    }
                    else Error("children","DParts group must be a non-empty array.",id.Id);
                }
                return;
            }
            if (start == null && Value("Start") == null && Value("End") == null) return;
            if (start == null || end == null || end < start || end == start && Value("End") != null)
            {
                Error("range","Expected a Start page and an optional later End page.",id.Id);
                return;
            }
            if (start != expected) Error("order","Part ranges must follow page order without gaps or overlaps.",id.Id,"14.12.3");
            expected = end.Value+1;
            if (linked) Starts[item] = start.Value;
            for (int n=start.Value;n<=end.Value;n++)
            {
                Charge(0);
                var page = doc.pages[n-1].Page;
                if (page.Get("DPart") is not Reference || file.Dictionary(page.Get("DPart")) != item)
                    Error("page","Page DPart must refer to the leaf that contains the page.",page.Number,"14.12.3");
            }
        }
    }
}
