using System.Text;
using System.Xml;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A page comment in thread order. All indices use the original
    /// zero-based Annots positions. GroupMembers excludes the primary.
    /// Content uses the rich text representation when it can be read locally.</summary>
    public sealed record PdfPageComment(int Index,int? ObjectNumber,int? ReplyTo,int Depth,string Type,
        string Author,string Subject,string Content,string Modified,string Created,string StateModel,
        string State,int? PopupIndex,IReadOnlyList<int> GroupMembers)
    {
        /// <summary>Explicit language runs in plain text. Rich XML has its own language markup.</summary>
        public IReadOnlyList<PdfTextLanguageRange> ContentLanguages { get; init; } = [];
    }

    /// <summary>Root followed by replies in depth-first order. Sibling order
    /// follows Annots. Broken indicates a cycle or dangling reference.</summary>
    public sealed record PdfCommentThread(int Page,int Root,bool Broken,IReadOnlyList<PdfPageComment> Messages);

    public sealed partial class PdfDocument
    {
        /// <summary>Read the page's markup, including replies, state changes
        /// and grouped annotations. This is a stored-data query, independent
        /// of current print, view, layer, 3D or note visibility.</summary>
        public IReadOnlyList<PdfCommentThread> CommentThreads(int page)
        {
            CheckExtraction();
            return file.Threads(Page(page).Page).Read(page);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        readonly Dictionary<Dict,CommentLayout> comments=[];

        internal CommentLayout Threads(Dict page)
        {
            if (!comments.TryGetValue(page,out var layout))
                comments[page]=layout=new CommentLayout(this,Array(page.Get("Annots")));
            return layout;
        }

        internal static bool IsMarkup(object? kind) => kind is "Text" or "FreeText" or "Line" or "Square" or "Circle" or
            "Polygon" or "PolyLine" or "Highlight" or "Underline" or "Squiggly" or "StrikeOut" or
            "Stamp" or "Caret" or "Ink" or "FileAttachment" or "Sound" or "Redact" or "Projection";

        internal sealed class CommentLayout
        {
            readonly PdfFile file;
            readonly Dictionary<Dict,int> indices=[];
            readonly Dictionary<int,Dict> entries=[];
            readonly Dictionary<int,int> parents=[], roots=[];
            readonly Dictionary<int,List<int>> members=[], children=[];
            readonly HashSet<int> broken=[], included=[];
            readonly Dictionary<int,Dict> effective=[];
            long groupBudget=2_000_000;

            public CommentLayout(PdfFile pdf,object?[] items)
            {
                file=pdf;
                if (items.Length>500_000) throw new InvalidDataException("PDF comment count limit.");
                for (int i=0;i<items.Length;i++)
                {
                    if (file.Dictionary(items[i]) is not { Stream:null } d || !indices.TryAdd(d,i)) continue;
                    entries[i]=d;
                }
                foreach (var (i,d) in entries)
                {
                    if (!IsMarkup(file.Resolve(d.Get("Subtype")))) continue;
                    included.Add(i);
                    if (file.Resolve(d.Get("IRT")) is not { } target) continue;
                    if (target is not Dict other || !indices.TryGetValue(other,out int parent) ||
                        file.Resolve(other.Get("Subtype")) is "Popup")
                    {
                        broken.Add(i);
                        continue;
                    }
                    included.Add(parent);
                    parents[i]=parent;
                }

                // Edges point towards the root. Resolve each edge once and
                // break bad cycles at the earliest Annots entry. The source
                // dictionaries stay unchanged for diagnostics and saving.
                var path=new List<int>();
                var positions=new Dictionary<int,int>();
                foreach (var item in included)
                {
                    if (roots.ContainsKey(item)) continue;
                    path.Clear();
                    positions.Clear();
                    int current=item,root;
                    while (true)
                    {
                        if (roots.TryGetValue(current,out root)) break;
                        if (!positions.TryAdd(current,path.Count))
                        {
                            root=current;
                            for (int j=positions[current];j<path.Count;j++) root=Math.Min(root,path[j]);
                            parents.Remove(root);
                            broken.Add(root);
                            break;
                        }
                        path.Add(current);
                        if (!parents.TryGetValue(current,out int next)) { root=current; break; }
                        current=next;
                    }
                    foreach (var index in path) roots[index]=root;
                }
                foreach (var (index,parent) in parents)
                {
                    if (file.Resolve(entries[index].Get("RT")) is "Group" && parents.ContainsKey(parent))
                        broken.Add(roots[index]);
                    var map=Group(index) ? members : children;
                    if (!map.TryGetValue(parent,out var bucket)) map[parent]=bucket=[];
                    bucket.Add(index);
                }
            }

            public bool Group(int index) => parents.TryGetValue(index,out var parent) &&
                !parents.ContainsKey(parent) && file.Resolve(entries[index].Get("RT")) is "Group";

            public IReadOnlyList<int> Members(int index) =>
                members.TryGetValue(index,out var list) ? list : [];

            public bool IsBroken(int index) => broken.Contains(Root(index));
            public int Root(int index) => roots.GetValueOrDefault(index,index);
            public bool Reply(int index) => parents.ContainsKey(index) && !Group(index);
            public int? Parent(int index) => parents.TryGetValue(index,out int parent) ? parent : null;
            public Dict? Item(int index) => entries.GetValueOrDefault(index);

            public Dict GroupAttributes(int index,Dict original)
            {
                if (!Group(index)) return original;
                if (effective.TryGetValue(index,out var result)) return result;
                if ((groupBudget-=original.Count+9)<0) throw new InvalidDataException("PDF annotation group size limit.");
                result=new() { Number=original.Number };
                foreach (var (key,value) in original) result[key]=value;
                var first=entries[Root(index)];
                foreach (var key in new[] {"Contents","RC","DS","M","C","T","Popup","CreationDate","Subj","Open"})
                {
                    if (first.TryGetValue(key,out var value)) result[key]=value;
                    else result.Remove(key);
                }
                return effective[index]=result;
            }

            // Keep the walk iterative. Reply chains may be much deeper than
            // object nesting, including replies addressed to a group member.
            public IEnumerable<(int Index,int Depth)> Walk(int root,Func<int,Dict,bool>? visible=null)
            {
                var stack=new Stack<(int Index,int Depth)>();
                stack.Push((root,0));
                while (stack.TryPop(out var item))
                {
                    if (item.Index!=root && visible!=null && !visible(item.Index,entries[item.Index])) continue;
                    if (!Group(item.Index)) yield return item;
                    int depth=item.Depth + (Group(item.Index) ? 0 : 1);
                    Push(members.GetValueOrDefault(item.Index));
                    Push(children.GetValueOrDefault(item.Index));

                    void Push(List<int>? group)
                    {
                        if (group == null) return;
                        for (int i=group.Count-1;i>=0;i--) stack.Push((group[i],depth));
                    }
                }
            }

            public bool HasReplies(int index) => children.ContainsKey(index) ||
                members.TryGetValue(index,out var list) && list.Any(children.ContainsKey);

            internal string Text(Dict d,string key,ref int budget)
            {
                if (file.Resolve(d.Get(key)) is not byte[] data) return "";
                if ((budget-=data.Length)<0) throw new InvalidDataException("PDF comment text limit.");
                return file.Text(data);
            }

            public string Content(Dict d,ref int budget,List<PdfTextLanguageRange>? languages=null)
            {
                if (file.Resolve(d.Get("RC")) is { } raw)
                {
                    bool fragments=file.Version=="2.0";
                    var settings=new XmlReaderSettings
                    {
                        DtdProcessing=DtdProcessing.Prohibit, XmlResolver=null, MaxCharactersInDocument=1_048_576,
                        ConformanceLevel=fragments ? ConformanceLevel.Fragment : ConformanceLevel.Document, CloseInput=true
                    };
                    byte[]? xml=raw is Dict { Stream:not null } source && file.DataAvailable(source) ? file.Decode(source) : null;
                    if ((budget-=xml?.Length ?? (raw as byte[])?.Length ?? 0)<0)
                        throw new InvalidDataException("PDF comment text limit.");
                    try
                    {
                        using var reader=xml != null ? XmlReader.Create(new MemoryStream(xml,false),settings) :
                            XmlReader.Create(new StringReader(file.Text(raw).TrimStart('\ufeff')),settings);
                        return PdfDocument.RichPlainText(reader,fragments);
                    }
                    catch (Exception ex) when (ex is XmlException or InvalidDataException)
                    {
                        file.Warnings.Add("The plain comment was used because the rich text could not be displayed.");
                    }
                }
                if (file.Resolve(d.Get("Contents")) is not byte[] data) return "";
                if ((budget-=data.Length)<0) throw new InvalidDataException("PDF comment text limit.");
                string value=file.DecodeTextString(data,ranges:languages);
                if (languages!=null && (budget-=languages.Count*32)<0) throw new InvalidDataException("PDF comment language limit.");
                return value;
            }

            public IReadOnlyList<PdfCommentThread> Read(int page)
            {
                int budget=32_000_000;
                var result=new List<PdfCommentThread>();
                foreach (var first in entries.Keys)
                {
                    if (!included.Contains(first) || parents.ContainsKey(first)) continue;
                    var messages=new List<PdfPageComment>();
                    foreach (var (index,depth) in Walk(first))
                    {
                        var d=entries[index];
                        string kind=file.Name(d.Get("Subtype"));
                        string model=kind=="Text" ? Text(d,"StateModel",ref budget) : "";
                        string state=kind=="Text" ? Text(d,"State",ref budget) : "";
                        if (state.Length==0 && file.Resolve(d.Get("State"))==null)
                            state=model switch { "Marked"=>"Unmarked","Review"=>"None",_=>"" };
                        int? popup=file.Dictionary(d.Get("Popup")) is { } note &&
                            file.Name(note.Get("Subtype"))=="Popup" && indices.TryGetValue(note,out int i) ? i : null;
                        var languages=new List<PdfTextLanguageRange>();
                        messages.Add(new(index,d.Number,parents.TryGetValue(index,out int parent) ? parent : null,depth,
                            kind,Text(d,"T",ref budget),Text(d,"Subj",ref budget),Content(d,ref budget,languages),
                            Text(d,"M",ref budget),Text(d,"CreationDate",ref budget),model,state,popup,
                            members.TryGetValue(index,out var group) ? group.AsReadOnly() : [])
                            { ContentLanguages=languages.AsReadOnly() });
                    }
                    result.Add(new(page,first,broken.Contains(first),messages.AsReadOnly()));
                }
                return result.AsReadOnly();
            }
        }
    }
}
