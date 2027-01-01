using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

/// <summary>What is known of the document that a new file shows: its parts, by the numbers of the figures in the program of each page
/// (see PageMarks), and its title.</summary>
sealed record PageTags(IReadOnlyList<IReadOnlyList<TagKey>> Keys,string? Title);

/// <summary>A document has more parts than a file can say of it.</summary>
sealed class TooManyPartsException() : InvalidOperationException("Too many parts of a document.");

sealed partial class PdfFile
{
    // The tag at a piece of a page itself is the element's, or that of a stretch
    // of text where the element is no kind of text.
    internal static string MarkedRole(string role) => role is "LBody" or "TD" or "TH" or "Sect" or "Document" or "Note" or "TOCI" ? "Span" : role;

    // 14.8.5. What an element says about itself besides its role.
    /// <param name="area">Where a drawing or a table is on its page: left, bottom, right and top.</param>
    internal static object? Attributes(TagNode node,double[]? area)
    {
        var attributes = new List<object>();
        if (node.Numbering is { } numbering) attributes.Add(new Dict { ["O"] = "List", ["ListNumbering"] = numbering });
        if (node.ColumnSpan > 1 || node.RowSpan > 1 || node.Scope != null)
        {
            var cell = new Dict { ["O"] = "Table" };
            if (node.Scope != null) cell["Scope"] = node.Scope;
            if (node.ColumnSpan > 1) cell["ColSpan"] = node.ColumnSpan;
            if (node.RowSpan > 1) cell["RowSpan"] = node.RowSpan;
            attributes.Add(cell);
        }
        if (node.Summary is { Length:>0 } summary) attributes.Add(new Dict { ["O"] = "Table", ["Summary"] = Words(summary) });
        if (area is [var left,var bottom,var right,var top])
        {
            var layout = new Dict { ["O"] = "Layout", ["BBox"] = new object[] { left,bottom,right,top } };
            // 14.8.5.4.6. A drawing that stands between lines says how high it is.
            if (node.Role != "Table") (layout["Placement"],layout["Width"],layout["Height"]) = ("Block",Math.Round(right-left,2),Math.Round(top-bottom,2));
            attributes.Add(layout);
        }
        return attributes.Count switch { 0 => null, 1 => attributes[0], _ => attributes.ToArray() };
    }

    // 14.7 and 14.8. The structure of an exported document: what its pages have
    // drawn is marked, and the elements hold the marks in reading order. The
    // file says that it is accessible (ISO 14289-1) where all of it is known.
    sealed class PageStructure
    {
        // More elements help nobody who has a document read to him.
        const int MostElements = 500_000, MostDepth = 200, HeldPrograms = 64 << 20;

        sealed class Element(string role,Element? parent,Reference id,Dict values)
        {
            internal readonly string Role = role;
            internal Element? Parent = parent;
            internal readonly Reference Id = id;
            internal readonly Dict Values = values;
            // Elements, pieces of pages (TagContent) and annotations (OBJR).
            internal readonly List<object> Kids = [];
            internal int? Page;
        }

        readonly PdfFile file;
        readonly List<Dict> nodes;
        readonly IReadOnlyList<PageLeads> leads;
        readonly PageTags tags;
        readonly ObjectPlan plan;
        readonly Dictionary<int,Dict> changed;
        readonly CancellationToken token;

        readonly PageMarks[] marks;
        readonly byte[]?[] programs;
        // By the numbers of the pieces of each page.
        readonly string?[][] roles;
        readonly Reference?[][] holders;
        readonly List<Reference> annotated = [];
        readonly List<(string Name,Reference Element)> named = [];
        readonly Dictionary<(int Page,TagKey Key),List<Element>> links = [];
        readonly Dictionary<object,Element> owners = [];
        readonly Dictionary<int,Element> whole = [];
        readonly Element document;
        readonly string? language;
        int deepest, heading;
        // Whether something is missing that a program needs to read all of the document to somebody.
        bool gaps;

        internal PageStructure(PdfFile file,List<Dict> nodes,IReadOnlyList<PageScene> pages,IReadOnlyList<PageLeads> leads,PageTags tags,
            ObjectPlan plan,Dictionary<int,Dict> changed,CancellationToken token)
        {
            (this.file,this.nodes,this.leads,this.tags,this.plan,this.changed,this.token) = (file,nodes,leads,tags,plan,changed,token);
            if (tags.Keys.Count != nodes.Count) throw new InvalidDataException("Export page count mismatch.");
            (marks,programs) = (new PageMarks[nodes.Count],new byte[]?[nodes.Count]);
            (roles,holders) = (new string?[nodes.Count][],new Reference?[nodes.Count][]);
            var sources = new List<(ITagSource Source,DrawnTags Drawn)>();
            long held = 0;
            for (int i = 0; i < nodes.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var program = Program(i);
                marks[i] = new PageMarks(program,tags.Keys[i],Masking(nodes[i]),token);
                if ((held += program.Length) <= HeldPrograms) programs[i] = program;
                (roles[i],holders[i]) = (new string?[marks[i].Contents.Count],new Reference?[marks[i].Contents.Count]);
                if (pages[i].Tagged is not { } source) continue;
                int known = sources.FindIndex(s => ReferenceEquals(s.Source,source));
                if (known < 0) { known = sources.Count; sources.Add((source,new())); }
                for (int k = 0; k < marks[i].Contents.Count; k++) sources[known].Drawn.Add(new(i,k,marks[i].Contents[k]));
            }
            document = Create("Document",null);
            foreach (var (source,drawn) in sources)
            {
                language ??= Tongue(source.Language);
                foreach (var node in source.Structure(drawn)) Take(node,document,0);
                // Nothing that a page says gets lost, though nobody has said where it belongs.
                foreach (var (owner,pieces) in drawn.Rest()) Take(new TagNode("P") { Owner = owner }.With(TagNode.Pieces(pieces)),document,0);
            }
        }

        Element Create(string role,Element? parent)
        {
            if (++count > MostElements) throw new TooManyPartsException();
            var values = new Dict { ["Type"] = "StructElem", ["S"] = role };
            var element = new Element(role,parent,plan.Add(values),values);
            parent?.Kids.Add(element);
            return element;
        }
        int count;

        // Whether some of what it holds is text, also in the forms that are drawn.
        bool Speaks(TagNode node,int depth) => node.Kids.Any(k => k is TagContent piece ? marks[piece.Page].Speaks(piece.Number,name => Written(nodes[piece.Page],name,0))
            : k is TagNode next && depth < MostDepth && Speaks(next,depth+1));

        readonly Dictionary<Dict,bool> written = new(ReferenceEqualityComparer.Instance);

        bool Written(Dict owner,string name,int depth)
        {
            if (file.Dictionary(file.Dictionary(file.Dictionary(owner.Get("Resources"))?.Get("XObject"))?.Get(name)) is not { Stream:not null } form || file.Name(form.Get("Subtype")) != "Form") return false;
            if (written.TryGetValue(form,out bool known)) return known;
            written[form] = false;
            var program = Encoding.Latin1.GetString(file.Decode(form));
            return written[form] = program.StartsWith("BT\n",StringComparison.Ordinal) || program.Contains("\nBT\n",StringComparison.Ordinal) ||
                depth < 20 && file.Dictionary(file.Dictionary(form.Get("Resources"))?.Get("XObject")) is { } inner && inner.Keys.Any(k => program.Contains("/"+k+" Do",StringComparison.Ordinal) && Written(form,k,depth+1));
        }

        static bool Drawn(TagNode node,int depth) =>
            node.Kids.Any(k => k is TagContent || k is TagNode next && depth < MostDepth && Drawn(next,depth+1));

        void Take(TagNode node,Element parent,int depth)
        {
            token.ThrowIfCancellationRequested();
            // Only what the pages show has a place in the structure, but a table keeps all of its cells.
            if (node.Role is not ("TR" or "TH" or "TD") && !Drawn(node,depth)) return;
            var element = depth < MostDepth ? Create(node.Role,parent) : parent;
            if (node.Owner is { } owner) owners.TryAdd(owner,element);
            if (node.Page is { } page) whole.TryAdd(page,element);
            if (element != parent) Describe(node,element);
            foreach (var kid in node.Kids)
                if (kid is TagNode next) Take(next,element,depth+1);
                else if (kid is TagContent piece)
                {
                    element.Kids.Add(piece);
                    element.Page ??= piece.Page;
                    (roles[piece.Page][piece.Number],holders[piece.Page][piece.Number]) = (MarkedRole(element.Role),element.Id);
                    if (piece.Key.Link == null) continue;
                    if (!links.TryGetValue((piece.Page,piece.Key),out var known)) links.Add((piece.Page,piece.Key),known = []);
                    known.Add(element);
                }
        }

        // 14.9.2. Word has names of its own for some languages: es-ES_tradnl.
        static string? Tongue(string? name) =>
            name is not { Length:>0 } ? null : PdfLanguage.Valid(name) ? name : name.Split('_')[0] is var known && PdfLanguage.Valid(known) ? known : null;

        void Describe(TagNode node,Element element)
        {
            var values = element.Values;
            if (node.Alternative is { Length:>0 } alternative) values["Alt"] = Words(alternative);
            else if (node.Role is "Figure" or "Formula") gaps = true;
            // 14.9.4. Letters that are there as text speak for themselves.
            if (node.Actual is { Length:>0 } actual && !Speaks(node,0)) values["ActualText"] = Words(actual);
            if (Tongue(node.Language) is { } own && own != language) values["Lang"] = Words(own);
            if (node.Title is { Length:>0 } title) values["T"] = Words(title);
            if (node.Role == "Note")
            {
                // ISO 14289-1, 7.9. A note has a name of its own.
                string name = string.Create(CultureInfo.InvariantCulture,$"Note{named.Count+1:D6}");
                values["ID"] = Encoding.ASCII.GetBytes(name);
                named.Add((name,element.Id));
            }
            if (node.Role is ['H',>='1' and <='9'])
            {
                int level = node.Role[1]-'0';
                deepest = Math.Max(deepest,level);
                // ISO 14289-1, 7.4.2. No level is left out on the way down.
                if (level > heading+1) gaps = true;
                heading = level;
            }
            if (Attributes(node,node.Role is "Figure" or "Formula" && node.Owner is { } owner ? Area(owner) : null) is { } attributes) values["A"] = attributes;
        }

        // 14.8.5.4.3. Where a drawing is on the page that shows it.
        double[]? Area(object owner)
        {
            for (int i = 0; i < leads.Count; i++)
                if (leads[i].Areas.TryGetValue(owner,out var area))
                {
                    if (file.Numbers(nodes[i].Get("MediaBox")) is not [var left,_,_,var top]) return null;
                    double unit = file.Num(nodes[i].Get("UserUnit"),1);
                    return [Hundredths(left+area.X/unit),Hundredths(top-(area.Y+area.Height)/unit),Hundredths(left+(area.X+area.Width)/unit),Hundredths(top-area.Y/unit)];
                }
            return null;
        }

        // 14.8.4.4.2. The annotation of a link belongs to the element that has
        // its text. One that covers a drawing holds the drawing's element.
        internal void Link(int page,PageLink area,Dict note,Reference reference)
        {
            Element element;
            if (area.Key is { Link:not null } key && links.TryGetValue((page,key),out var known))
                element = known.Find(e => e.Kids.Any(k => k is TagContent piece && ReferenceEquals(piece.Key,key))) ?? known[^1];
            else
            {
                var holder = area.Key?.Owner is { } owner ? owners.GetValueOrDefault(owner) : null;
                if (holder != null && area.Key!.Link == null) element = Around(holder,area.Link);
                // The text of the link is a part of a piece, or nowhere.
                else if (!loose.TryGetValue((holder ??= whole.GetValueOrDefault(page) ?? document,page,area.Link),out element!))
                    loose.Add((holder,page,area.Link),element = Create("Link",holder));
            }
            element.Page ??= page;
            note["StructParent"] = nodes.Count+annotated.Count;
            annotated.Add(element.Id);
            element.Kids.Add(new Dict { ["Type"] = "OBJR", ["Pg"] = file.ReferenceTo(nodes[page]), ["Obj"] = reference });
            // ISO 14289-1, 7.18.5. What the link leads to, where its author does not say it.
            if (note.Get("Contents") == null)
                note["Contents"] = Words(area.Says is { } says && !string.IsNullOrWhiteSpace(says) ? says
                    : area.Link.Href?.TrimStart('#') is { Length:>0 } href ? href : area.Link.Action ?? "link");
        }

        readonly Dictionary<(Element Element,TextLink Link),Element> around = [];
        readonly Dictionary<(Element Holder,int Page,TextLink Link),Element> loose = [];

        Element Around(Element element,TextLink link)
        {
            if (around.TryGetValue((element,link),out var known)) return known;
            Element made;
            if (element.Role is "Figure" or "Formula" && element.Parent is { } parent)
            {
                made = Create("Link",null);
                (made.Parent,element.Parent) = (parent,made);
                parent.Kids[parent.Kids.IndexOf(element)] = made;
                made.Kids.Add(element);
            }
            else
            {
                made = Create("Link",null);
                made.Parent = element;
                foreach (var kid in element.Kids)
                    if (kid is Element inner) inner.Parent = made;
                    else if (kid is TagContent piece) (roles[piece.Page][piece.Number],holders[piece.Page][piece.Number]) = ("Link",made.Id);
                made.Kids.AddRange(element.Kids);
                element.Kids.Clear();
                element.Kids.Add(made);
            }
            made.Page = element.Page;
            around.Add((element,link),made);
            return made;
        }

        internal void Write(Dict catalog)
        {
            var root = new Dict { ["Type"] = "StructTreeRoot" };
            var top = plan.Add(root);
            root["K"] = document.Id;
            Finish(document,top);
            for (int i = 0; i < nodes.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var (id,_) = ContentOf(i);
                changed.Add(id,new Dict { ["Filter"] = "FlateDecode", Stream = FilterWriter.Encode(marks[i].Write(programs[i] ?? Program(i),roles[i]),[new("FlateDecode")],token) });
                programs[i] = null;
            }
            // 7.9.7 and 14.7.4.4. From the pieces and annotations back to their elements.
            var parents = new List<object?>();
            for (int i = 0; i < nodes.Count; i++) parents.Add(holders[i].Select(h => (object?)h).ToArray());
            parents.AddRange(annotated.Select(a => (object?)a));
            root["ParentTree"] = Tree(parents.Count,i => i,i => parents[i],"Nums");
            root["ParentTreeNextKey"] = parents.Count;
            if (named.Count > 0) root["IDTree"] = Tree(named.Count,i => Encoding.ASCII.GetBytes(named[i].Name),i => named[i].Element,"Names");
            if (deepest > 6)
            {
                // The standard structure has six levels of headings.
                var map = new Dict();
                for (int level = 7; level <= deepest; level++) map["H"+level.ToString(CultureInfo.InvariantCulture)] = "P";
                root["RoleMap"] = map;
            }
            catalog["StructTreeRoot"] = top;
            catalog["MarkInfo"] = new Dict { ["Marked"] = true };
            if (language != null) catalog["Lang"] = Words(language);
            bool titled = !string.IsNullOrWhiteSpace(tags.Title);
            if (titled)
            {
                var preferences = ObjectPlan.Copy(file.Dictionary(catalog.Get("ViewerPreferences")));
                preferences["DisplayDocTitle"] = true;
                catalog["ViewerPreferences"] = preferences;
            }
            // ISO 14289-1, 5. A file says that everybody can read it where nothing
            // is missing. An archive needs only the structure for its level A.
            bool everybody = titled && !gaps && language != null;
            var archive = file.Dictionary(catalog.Get("Metadata"));
            if (!everybody && archive?.Stream == null || !file.Readable(out bool usual) || !everybody && !usual) return;
            var packet = file.AccessibleMetadata(archive,everybody,usual);
            if (catalog.Get("Metadata") is Reference known) changed.Add(known.Id,packet);
            else catalog["Metadata"] = plan.Add(packet);
        }

        // Its kids as the file holds them. The pieces on the page the element
        // names need no more than their numbers.
        void Finish(Element element,Reference parent)
        {
            var waiting = new Stack<(Element Element,Reference Parent)>([(element,parent)]);
            while (waiting.TryPop(out var next))
            {
                var (values,kids) = (next.Element.Values,new object?[next.Element.Kids.Count]);
                values["P"] = next.Parent;
                if (next.Element.Page is { } page) values["Pg"] = file.ReferenceTo(nodes[page]);
                for (int i = 0; i < kids.Length; i++)
                    switch (next.Element.Kids[i])
                    {
                        case Element inner:
                            kids[i] = inner.Id;
                            waiting.Push((inner,next.Element.Id));
                            break;
                        case TagContent piece when piece.Page == next.Element.Page:
                            kids[i] = piece.Number;
                            break;
                        case TagContent piece:
                            kids[i] = new Dict { ["Type"] = "MCR", ["Pg"] = file.ReferenceTo(nodes[piece.Page]), ["MCID"] = piece.Number };
                            break;
                        case var other:
                            kids[i] = other;
                            break;
                    }
                if (kids.Length > 0) values["K"] = kids is [var only] ? only : kids;
            }
        }

        // 7.9.6 and 7.9.7. A tree by names or numbers, in order already.
        Reference Tree(int count,Func<int,object> key,Func<int,object?> value,string kind)
        {
            const int most = 64;
            var level = new List<(Reference Node,object First,object Last)>();
            for (int from = 0; from < Math.Max(1,count); from += most)
            {
                int to = Math.Min(count,from+most);
                var pairs = new object?[2*(to-from)];
                for (int i = from; i < to; i++) (pairs[2*(i-from)],pairs[2*(i-from)+1]) = (key(i),value(i));
                var leaf = new Dict { [kind] = pairs };
                if (count > most) leaf["Limits"] = new object[] { key(from),key(to-1) };
                level.Add((plan.Add(leaf),count > 0 ? key(from) : 0,count > 0 ? key(to-1) : 0));
            }
            while (level.Count > 1)
            {
                bool last = level.Count <= most;
                level = [.. level.Chunk(most).Select(part =>
                {
                    var node = new Dict { ["Kids"] = part.Select(n => (object?)n.Node).ToArray() };
                    if (!last) node["Limits"] = new object[] { part[0].First,part[^1].Last };
                    return (plan.Add(node),part[0].First,part[^1].Last);
                })];
            }
            return level[0].Node;
        }

        (int Id,Dict Stream) ContentOf(int page) =>
            nodes[page].Get("Contents") is Reference id && file.Dictionary(id) is { Stream:not null } stream ? (id.Id,stream)
                : throw new InvalidDataException("Unexpected PDF export content.");

        byte[] Program(int page)
        {
            var (_,stream) = ContentOf(page);
            if (stream.Get("Filter") is not "FlateDecode" || stream.Get("DecodeParms") != null) return file.Decode(stream);
            using var packed = new ZLibStream(new MemoryStream(stream.Stream!),CompressionMode.Decompress);
            using var program = new MemoryStream();
            packed.CopyTo(program);
            return program.ToArray();
        }

        HashSet<string> Masking(Dict page) =>
            file.Dictionary(file.Dictionary(page.Get("Resources"))?.Get("ExtGState")) is { } states
                ? [.. states.Where(s => file.Dictionary(s.Value)?.Get("SMask") != null).Select(s => s.Key)] : [];
    }
}
