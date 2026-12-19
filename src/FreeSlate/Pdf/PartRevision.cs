using System.Text;
using System.Xml;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A new part in depth-first order. Parent is the zero-based index
/// in Nodes, null only for the root. Group is the zero-based sibling group
/// within a parent. Page numbers are one-based and inclusive.</summary>
public sealed record PdfPartNode(int? Parent,int Group=0,int? Start=null,int? End=null,
    IReadOnlyDictionary<string,PdfPartValue>? Metadata=null);

/// <summary>Replace the metadata local to one existing node. Null removes
/// the DPM dictionary. Other nodes and links retain their object numbers.</summary>
public sealed record PdfPartMetadataEdit(int ObjectNumber,IReadOnlyDictionary<string,PdfPartValue>? Metadata);

/// <summary>Supply either a new hierarchy or metadata edits on an existing tree.</summary>
public sealed record PdfPartPlan
{
    public IReadOnlyList<PdfPartNode>? Nodes { get; init; }
    public int? RecordLevel { get; init; }
    public IReadOnlyList<string>? LevelNames { get; init; }
    public IReadOnlyList<PdfPartMetadataEdit>? Updates { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Author a PDF 2.0 document part hierarchy or revise local DPM.
    /// The new hierarchy partitions the existing page order. A production
    /// order can be chosen independently using PagesForDocumentParts.</summary>
    public void WriteDocumentPartsCopy(Stream output,PdfPartPlan parts,bool compressObjects=false,
        CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(parts);
        WriteIncrementalCopy(output,new PdfRevisionEdit { Parts=parts,CompressObjects=compressObjects },cancellationToken);
    }

    void BuildDocumentParts(ObjectPlan plan,PdfPartPlan parts,CancellationToken token)
    {
        RequireDocumentChange();
        if (Version!="2.0") throw new NotSupportedException("Document parts require PDF 2.0.");
        var metadata=new PartValues(plan,token);
        if (parts.Nodes==null)
        {
            if (parts.RecordLevel!=null || parts.LevelNames!=null || parts.Updates is not { Count:>0 } edits)
                throw new ArgumentException("Expected metadata edits for existing document parts.");
            var touched=new HashSet<int>();
            var index=PartSelection;
            foreach (var edit in edits)
            {
                token.ThrowIfCancellationRequested();
                ArgumentNullException.ThrowIfNull(edit);
                if (!index.ByNumber.ContainsKey(edit.ObjectNumber) || !touched.Add(edit.ObjectNumber) ||
                    file.ActiveObject(edit.ObjectNumber) is not Dict { Stream:null } item)
                    throw new ArgumentException("Expected distinct existing document parts.");
                plan.Patch(item)["DPM"]=edit.Metadata==null ? null : metadata.Dictionary(edit.Metadata,0);
            }
            return;
        }
        if (parts.Updates!=null || parts.Nodes.Count is <1 or >240_000)
            throw new ArgumentException("Expected a complete new document part hierarchy.");
        if (file.Resolve(file.Catalog.Get("DPartRoot"))!=null)
            throw new InvalidOperationException("Replacing an existing hierarchy could break part links.");

        var root=new Dict { ["Type"]="DPartRoot" };
        var rootId=plan.Add(root);
        plan.Patch(file.Catalog)["DPartRoot"]=rootId;
        // The active path makes a return to a closed branch impossible.
        var stack=new Stack<int>();
        var dictionaries=new List<Dict>();
        var ids=new List<Reference>();
        var groups=new Dictionary<int,List<List<object>>>();
        int levels=0,nextPage=1;
        foreach (var node in parts.Nodes)
        {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(node);
            int i=ids.Count;
            var dict=new Dict { ["Type"]="DPart" };
            var id=plan.Add(dict);
            ids.Add(id);
            dictionaries.Add(dict);
            if (i==0)
            {
                if (node.Parent!=null || node.Group!=0)
                    throw new ArgumentException("The root part has no sibling group or parent node.");
                dict["Parent"]=rootId;
                root["DPartRootNode"]=id;
            }
            else
            {
                if (node.Parent is not int parent)
                    throw new ArgumentException("Every child part requires a parent index.");
                while (stack.Count>0 && stack.Peek()!=parent) stack.Pop();
                if (stack.Count==0 || parts.Nodes[parent].Start!=null)
                    throw new ArgumentException("Expected an open parent without a page range.");
                dict["Parent"]=ids[parent];
                if (!groups.TryGetValue(parent,out var siblings)) groups.Add(parent,siblings=[]);
                if (node.Group<0 || node.Group>siblings.Count || node.Group<siblings.Count-1)
                    throw new ArgumentException("Sibling groups must be consecutive and nonempty.");
                if (node.Group==siblings.Count) siblings.Add([]);
                siblings[^1].Add(id);
            }
            stack.Push(i);
            levels=Math.Max(levels,stack.Count);
            if (node.Metadata!=null) dict["DPM"]=metadata.Dictionary(node.Metadata,0);
            if (node.Start is not int first)
            {
                if (node.End!=null) throw new ArgumentException("End requires Start.");
                continue;
            }
            int last=node.End ?? first;
            if (first!=nextPage || last<first || last>PageCount || node.End==first)
                throw new ArgumentException("Expected the next contiguous range. Omit End for a single page.");
            dict["Start"]=file.ReferenceTo(Page(first).Page);
            if (last!=first) dict["End"]=file.ReferenceTo(Page(last).Page);
            for (int page=first;page<=last;page++)
            {
                token.ThrowIfCancellationRequested();
                var owner=Page(page).Page;
                if (file.Resolve(owner.Get("DPart"))!=null)
                    throw new InvalidDataException("A page already carries a document part link.");
                plan.Patch(owner)["DPart"]=id;
            }
            nextPage=last+1;
        }
        if (nextPage!=PageCount+1) throw new ArgumentException("Document parts must cover all pages.");
        foreach (var (index,siblings) in groups)
        {
            token.ThrowIfCancellationRequested();
            dictionaries[index]["DParts"]=siblings.Select(group=>(object)group.ToArray()).ToArray();
        }
        if (parts.RecordLevel is int record)
        {
            if (record<0 || record>=levels) throw new ArgumentOutOfRangeException(nameof(parts.RecordLevel));
            root["RecordLevel"]=record;
        }
        if (parts.LevelNames is { } names)
        {
            if (names.Count!=levels) throw new ArgumentException("Supply one name for every document part level.");
            root["NodeNameList"]=names.Select(s=>(object)metadata.Name(s,true)).ToArray();
        }
    }

    sealed class PartValues(ObjectPlan plan,CancellationToken token)
    {
        static readonly Encoding Utf8=new UTF8Encoding(false,true);
        int remaining=1_000_000;
        long bytes=32_000_000;

        void Charge(int depth,int size=0)
        {
            token.ThrowIfCancellationRequested();
            if (depth>96 || --remaining<0 || (bytes-=size)<0)
                throw new InvalidDataException("Document part metadata limit.");
        }

        public string Name(string value,bool key)
        {
            ArgumentNullException.ThrowIfNull(value);
            Charge(0,Utf8.GetByteCount(value));
            if (value.Contains('\0')) throw new ArgumentException("Invalid zero byte in a PDF name.");
            if (key)
            {
                try { XmlConvert.VerifyName(value); }
                catch (XmlException ex) { throw new ArgumentException("Expected an XML name.",ex); }
            }
            return Encoding.Latin1.GetString(Utf8.GetBytes(value));
        }

        public Dict Dictionary(IReadOnlyDictionary<string,PdfPartValue> entries,int depth)
        {
            Charge(depth);
            var result=new Dict();
            foreach (var (key,value) in entries)
                result.Add(Name(key,true),Value(value,depth+1));
            return result;
        }

        object Value(PdfPartValue item,int depth)
        {
            Charge(depth);
            ArgumentNullException.ThrowIfNull(item);
            int count=(item.Boolean!=null ? 1 : 0)+(item.Name!=null ? 1 : 0)+(item.Text!=null ? 1 : 0)+
                (item.Number!=null || item.NumberToken!=null ? 1 : 0)+(item.Properties!=null ? 1 : 0)+(item.Items!=null ? 1 : 0);
            if (count!=1) throw new ArgumentException("DPM values must have exactly one type.");
            if (item.Boolean is bool flag) return flag;
            if (item.Name is { } name) return Name(name,false);
            if (item.Text is { } text)
            {
                Charge(depth,Utf8.GetByteCount(text));
                return PdfFile.TextBytes(text);
            }
            if (item.NumberToken is { } tokenText)
            {
                Charge(depth,tokenText.Length);
                object value=PdfFile.ParseCollectionNumber(tokenText);
                if (item.Number is double expected && expected!=(double)value)
                    throw new ArgumentException("The number does not match its exact token.");
                return value;
            }
            if (item.Number is double n)
            {
                if (!double.IsFinite(n)) throw new ArgumentException("Invalid DPM number.");
                return n;
            }
            object container=item.Properties is { } dict ? Dictionary(dict,depth) :
                item.Items!.Select(child=>Value(child,depth+1)).ToArray();
            // Keep individual serialized dictionaries below the PDF writer's
            // object nesting limit even when DPM contains deep local values.
            return depth%32==0 ? plan.Add(container) : container;
        }
    }
}
