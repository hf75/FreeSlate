using System.Globalization;
using System.Text;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>14.7. Whether elements are there that say what the document consists of.</summary>
    bool HasElements => file.Dictionary(file.Catalog.Get("StructTreeRoot")) is { Stream:null } root && file.Resolve(root.Get("K")) is { } kids && kids is not object?[] { Length:0 };

    /// <summary>14.7 and 14.8. Give a document elements that has none: its pages tell what they are, as they do for a program that sets text.</summary>
    internal PdfTagReport BuildTags(ObjectPlan plan,PdfTagOptions options,CancellationToken token)
    {
        if (options.Language is { } wanted && !PdfLanguage.Valid(wanted)) throw new ArgumentException("Expected a language such as de-DE.",nameof(options));
        RequireContentChange();
        CheckExtraction();
        if (HasElements) throw new InvalidOperationException("The document has tags already.");
        var objects = new PdfFile.PlannedObjects(file,plan);
        var catalog = file.ReferenceTo(file.Catalog);
        RequireVersion(objects,"1.4");
        var flow = new FlowDocument(this,Enumerable.Range(1,PageCount),comments:false,keeps:false,token,placed:true);
        var tags = flow.FindTags(Links,Boxes);

        // First the programs of the pages.
        var ids = pages.Select(p => file.ReferenceTo(p.Page)).ToArray();
        var programs = new List<TaggedProgram>();
        var drawn = new DrawnObjects(file,pages,p => Reader(p,token),token);
        var known = new HashSet<Dict>(ReferenceEqualityComparer.Instance);
        foreach (var sheet in flow.Sheets)
        {
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            var page = Page(sheet.Number);
            var editor = new ContentEditor(objects,ids[sheet.Number-1],page,sheet.Number,ContentReader(page,token,paths:true),drawn,token);
            var tagging = new ContentTagging(editor,sheet.Number,sheet.Trace,tags,token);
            tagging.Run();
            editor.Write();
            foreach (var (run,program) in tagging.Programs)
            {
                program.Owner = editor.Written[run];
                programs.Add(program);
            }
            // Numbers in a structure that is not there any more.
            Forget(page.Page);
            foreach (var run in editor.Trace.Runs)
            {
                if (run.Owner != null) Forget(run.Owner);
                foreach (var mark in run.Marks)
                    if (mark is ContentTrace.ImageMark { Image: { Number:not null } image }) Forget(image);
            }
            foreach (var raw in file.Array(page.Page.Get("Annots")))
                if (file.Dictionary(raw) is { } note) Forget(note);
        }
        drawn.Clear(objects);

        // 14.8.4.5. A formula does not begin within a text object, but words in it can.
        foreach (var part in programs.SelectMany(p => p.Parts).Distinct())
            if (part is { Within:true, Node: { Role: "Formula" or "Figure" } drawing })
            {
                part.Node = new TagNode("Span").With(part);
                drawing.Kids[drawing.Kids.IndexOf(part)] = part.Node;
            }

        // Then the elements, which lead to what the programs draw and to the annotations.
        var structure = PdfFile.StructureEditor.Create(objects,catalog);
        var alive = new HashSet<TagNode>(ReferenceEqualityComparer.Instance);
        Lives(tags.Document,0);
        alive.Add(tags.Document);
        var made = new Dictionary<TagNode,Reference>(ReferenceEqualityComparer.Instance);
        var notes = new Dictionary<Reference,Reference>();
        var pictures = new List<PdfTaggedPicture>();
        int signs = 0;
        structure.SetKids(structure.Root,[Element(tags.Document,structure.Root)]);
        foreach (var program in programs)
        {
            token.ThrowIfCancellationRequested();
            objects.Set(program.Owner,"StructParents",structure.Enter(objects.Add(program.Parts.Select(p => (object?)made[p.Node!]).ToArray())));
        }
        foreach (var (note,element) in notes) objects.Set(note,"StructParent",structure.Enter(element));
        var others = new List<(IReadOnlyList<Reference>,int,Reference?)>();
        for (int i = 0; i < ids.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var items = file.Array(pages[i].Page.Get("Annots"));
            var own = items.OfType<Reference>().Where(r => file.Dictionary(r) is { Stream:null } note && file.Name(note.Get("Subtype")) is { Length:>0 } kind and not ("Popup" or "PrinterMark" or "TrapNet" or "Watermark") && !notes.ContainsKey(objects.Final(r))).ToArray();
            if (own.Length != 0) others.Add((own,i,null));
            // Table 30. Who goes from field to field by the keyboard follows the elements.
            if (items.Length != 0) objects.Set(ids[i],"Tabs","S");
            foreach (var link in items.Length == 0 ? [] : Links(i+1))
                if (string.IsNullOrWhiteSpace(link.Description) && items[link.Index] is Reference id)
                    objects.Set(id,"Contents",PdfFile.TextBytes(FlowText.Clean(Leads(link))));
        }
        structure.AddAnnotations(others,ids);
        structure.Write();
        var marked = ObjectPlan.Copy(file.Dictionary(file.Catalog.Get("MarkInfo")),"Suspects");
        marked["Marked"] = true;
        objects.Set(catalog,"MarkInfo",marked);
        string language = options.Language ?? (CatalogLanguage is { Length:>0 } said ? said : flow.Language);
        if (language.Length != 0 && language != CatalogLanguage) objects.Set(catalog,"Lang",PdfFile.TextBytes(language));
        int Count(Func<string,bool> role) => alive.Count(n => role(n.Role));
        return new(Count(r => r is ['H',>='1' and <='6']),Count(r => r is "P" or "Caption" or "LBody" or "TOCI"),Count(r => r == "L"),Count(r => r == "Table"),pictures.AsReadOnly()) { Language = language };

        IReadOnlyList<(int,PdfViewBox)> Boxes(int number)
        {
            var page = Page(number);
            var items = file.Array(page.Page.Get("Annots"));
            if (items.Length == 0) return [];
            var reader = new Interpreter(file,fonts,hidden,page,_ => null);
            var result = new List<(int,PdfViewBox)>();
            for (int i = 0; i < items.Length; i++)
                if (items[i] is Reference && file.Dictionary(items[i]) is { Stream:null } note && file.Name(note.Get("Subtype")) == "Widget" && reader.Bounds(note) is { Width:>0,Height:>0 } box) result.Add((i,box));
            return result;
        }

        void Forget(Dict item)
        {
            if (item.Number == null || !known.Add(item)) return;
            foreach (string key in new[] { "StructParents","StructParent" })
                if (item.ContainsKey(key)) objects.Set(file.ReferenceTo(item),key,null);
        }

        // Only what the pages show has a place in the structure, but a table keeps all of its cells.
        bool Lives(TagNode node,int depth)
        {
            bool any = false;
            foreach (var kid in node.Kids) any |= kid switch { DrawnPart part => part.Contents.Count != 0, TagNode inner => Lives(inner,depth+1), _ => true };
            if (any) alive.Add(node);
            return any;
        }

        Reference Element(TagNode node,Reference parent)
        {
            token.ThrowIfCancellationRequested();
            var values = new Dict { ["Type"] = "StructElem", ["S"] = node.Role, ["P"] = parent };
            var own = made[node] = objects.Add(values);
            var kids = new List<object?>();
            int? home = null;
            foreach (var kid in node.Kids)
                switch (kid)
                {
                    case TagNode inner when alive.Contains(inner) || inner.Role is "TR" or "TH" or "TD": kids.Add(Element(inner,own)); break;
                    case DrawnPart part:
                        foreach (var (program,number,_) in part.Contents.OrderBy(c => c.Order))
                        {
                            home ??= program.Page;
                            if (home == program.Page && !program.Form)
                            {
                                kids.Add(number);
                                continue;
                            }
                            // 14.7.4.2. The content of a form has numbers of its own.
                            var content = new Dict { ["Type"] = "MCR", ["Pg"] = ids[program.Page-1], ["MCID"] = number };
                            if (program.Form) content["Stm"] = program.Owner;
                            kids.Add(content);
                        }
                        break;
                    case TaggedAnnotation note:
                        home ??= note.Page;
                        var annotation = objects.Final((Reference)file.Array(pages[note.Page-1].Page.Get("Annots"))[note.Index]!);
                        notes[annotation] = own;
                        kids.Add(new Dict { ["Type"] = "OBJR", ["Pg"] = ids[note.Page-1], ["Obj"] = annotation });
                        break;
                }
            if (home is int number1) values["Pg"] = ids[number1-1];
            if (kids.Count != 0) values["K"] = kids.Count == 1 ? kids[0] : kids.ToArray();
            double[]? area = null;
            if (node.Owner is (FlowSheet sheet,ValueTuple<double,double,double,double> box))
            {
                var (x,y,r,t) = box;
                var place = new PdfViewBox(x,y,r-x,t-y);
                area = Area(sheet.Number,place);
                if (node.Role == "Figure" && string.IsNullOrWhiteSpace(node.Alternative))
                {
                    var picture = new PdfTaggedPicture(sheet.Number,place);
                    node.Alternative = options.Describe?.Invoke(picture);
                    if (string.IsNullOrWhiteSpace(node.Alternative)) pictures.Add(picture);
                }
            }
            if (!string.IsNullOrWhiteSpace(node.Alternative)) values["Alt"] = PdfFile.TextBytes(FlowText.Clean(node.Alternative).Trim());
            if (PdfFile.Attributes(node,area) is { } attributes) values["A"] = attributes;
            if (node.Role == "Note")
            {
                // ISO 14289-1, 7.9. A note has a name of its own.
                var name = Encoding.ASCII.GetBytes("Note"+(++signs).ToString("D6",CultureInfo.InvariantCulture));
                values["ID"] = name;
                structure.Identifiers.Set(name,own);
            }
            return own;
        }

        // 14.8.5.4.3. The place of a drawing or a table in the units of its page.
        double[] Area(int number,PdfViewBox box)
        {
            var map = Page(number).Transform.Invert();
            var corners = new[] { map.Map((box.Left,box.Top)),map.Map((box.Left+box.Width,box.Top+box.Height)) };
            return [Tidy(corners.Min(c => c.X)),Tidy(corners.Min(c => c.Y)),Tidy(corners.Max(c => c.X)),Tidy(corners.Max(c => c.Y))];

            static double Tidy(double value) => Math.Round(value,2);
        }

        // ISO 14289-1, 7.18.5. The words of a link, or what it leads to.
        string Leads(PdfLink link)
        {
            string words = tags.Leads.TryGetValue((link.Page,link.Index),out var said) ? string.Join(' ',said.ToString().Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries)) : "";
            if (words.Length != 0) return words.Length > 1000 ? words[..1000] : words;
            return link.Target switch
            {
                PdfWebTarget { Address: { Length:>0 } address } => address, PdfFileTarget { Path: { Length:>0 } path } => path,
                PdfPageTarget target => PageLabel(target.Page) is { Length:>0 } label ? label : target.Page.ToString(CultureInfo.InvariantCulture), _ => "Link"
            };
        }
    }
}
