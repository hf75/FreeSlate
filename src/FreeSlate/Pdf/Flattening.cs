using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate
{
    // Steps of an editing session that make fields and comments a part of their pages.
    public sealed partial class PdfDocument
    {
        /// <summary>What becomes a part of a page: the boxes of fields, and comments with all that belongs to them, by their place
        /// in the annotations of the page.</summary>
        sealed record Flat(int Page,HashSet<int> Boxes,HashSet<int> Comments);

        IEnumerable<Flat> Flats(PdfFlattenOptions options,CancellationToken token)
        {
            // Only to look things up.
            var step = new AnnotationStep(this,file.CreatePlan(),token);
            var named = options.Fields && options.Names.Count != 0 ? step.Boxes(options.Names) : null;
            foreach (int number in options.Pages.Count == 0 ? Enumerable.Range(1,PageCount) : options.Pages.Distinct().Order())
            {
                var items = file.Array(Page(number).Page.Get("Annots"));
                HashSet<int> boxes = [], comments = [], windows = [];
                for (int i = 0; i < items.Length; i++)
                    if (file.Dictionary(items[i]) is { Stream:null } note)
                        switch (file.Name(note.Get("Subtype")))
                        {
                            case "Widget": if (options.Fields && (named == null || items[i] is Reference r && named.Contains(r))) boxes.Add(i); break;
                            // What is only marked would still be there under its frame.
                            case "Redact": break;
                            case "Popup": if (options.Comments && file.Dictionary(note.Get("Parent")) == null) windows.Add(i); break;
                            case var kind when options.Comments && PdfFile.IsMarkup(kind): comments.Add(i); break;
                        }
                if (comments.Count != 0) comments = step.Related(number,comments,locked:true);
                comments.UnionWith(windows);
                if (boxes.Count+comments.Count != 0) yield return new(number,boxes,comments);
            }
        }

        void RequireFlattening(PdfFlattenOptions options)
        {
            RequireContentChange();
            if (options.Fields) RequireFormChange();
            if (options.Comments) RequireComments("Comments");
        }

        // How an annotation is seen, null if it is not. A layer it belongs to can be off and still be there.
        static int? Display(Interpreter reader,PdfFile file,Dict note,int number,int index,bool printed)
        {
            string kind = file.Name(note.Get("Subtype"));
            int flags = file.DisplayFlags(note,number,index);
            return (flags & 2) != 0 || (flags & 1) != 0 && !Interpreter.KnownAnnotation(kind) || (printed ? (flags & 4) == 0 : (flags & 32) != 0) || kind == "Popup" ||
                file.Rectangle(note.Get("Rect")) is not [var x,var y,var r,var t] || r <= x || t <= y ? null : flags;
        }

        /// <summary>Give those fields and comments a stored look that a viewer would have to draw by itself.</summary>
        internal void BuildFlatLooks(ObjectPlan plan,PdfFlattenOptions options,CancellationToken token)
        {
            RequireFlattening(options);
            AddLooks(plan,options,token);
        }

        void AddLooks(ObjectPlan plan,PdfFlattenOptions options,CancellationToken token)
        {
            var work = new FormWork();
            foreach (var flat in Flats(options,token))
            {
                token.ThrowIfCancellationRequested();
                var page = Page(flat.Page).Page;
                var items = file.Array(page.Get("Annots"));
                var reader = new Interpreter(file,fonts,hidden,Page(flat.Page),_ => null) { TraceToken = token };
                foreach (int index in flat.Boxes)
                    if (file.Dictionary(items[index]) is { } box && Display(reader,file,box,flat.Page,index,options.AsPrinted) != null && reader.StoredLook(box) == null) work.Boxes.Add((flat.Page,index));
                var layout = flat.Comments.Count == 0 ? null : file.Threads(page);
                foreach (int index in flat.Comments.Order())
                {
                    if (layout!.Reply(index) || file.Dictionary(items[index]) is not { } note || Display(reader,file,note,flat.Page,index,options.AsPrinted) == null || reader.StoredLook(note) != null) continue;
                    plan.Patch(note)["AP"] = new Dict { ["N"] = reader.SaveMarkupAppearance(plan,layout.GroupAttributes(index,note),file.Name(note.Get("Subtype"))) };
                }
            }
            if (work.Boxes.Count != 0) BuildFormLooks(plan,work,token);
        }

        /// <summary>The same document with what has been typed into it, and with a stored look for all fields and comments that can be seen. It is this one
        /// if nothing is missing.</summary>
        internal PdfDocument WithLooks(PdfFlattenOptions options,CancellationToken token)
        {
            var result = this;
            if (HasXfa && pages.Any(p => p.Xfa != null)) return result;
            foreach (bool typed in new[] { true,false })
            {
                if (typed && fieldChanges.Count == 0) continue;
                PdfDocument? next = null;
                try
                {
                    var plan = result.file.CreateWholePlan();
                    if (typed) result.BuildFieldValues(plan);
                    else result.AddLooks(plan,options,token);
                    if (plan.Empty) continue;
                    next = result.Next(result.CanContinue ? result.Appended(plan,token) : result.Consolidated(plan,token));
                }
                // A form that cannot be drawn is no reason to do without the rest of the document.
                catch (Exception e) when (e is InvalidDataException or NotSupportedException or UnauthorizedAccessException) { continue; }
                if (result != this) result.Dispose();
                result = next;
                result.ShowLayersOf(this);
            }
            return result;
        }

        /// <summary>The stored looks of fields, films and models, and of those comments and watermarks on a page that draw or say something by themselves, as
        /// they are seen on the screen. Buttons to be pushed are no content.</summary>
        (IReadOnlyList<(Matrix Place,Dict Look,int Index)> Fields,IReadOnlyList<(Matrix Place,Dict Look,int Index)> Comments) OwnLooks(int number,PdfPage page,bool comments,CancellationToken token)
        {
            var items = page.Xfa != null ? [] : file.Array(page.Page.Get("Annots"));
            if (items.Length == 0) return ([],[]);
            var (written,drawn) = (new List<(Matrix,Dict,int)>(),new List<(Matrix,Dict,int)>());
            var reader = new Interpreter(file,fonts,hidden,page,_ => null) { LayerUsage = activeLayerUsage,ViewZoom = viewZoom,TraceToken = token };
            var threads = file.Threads(page.Page);
            for (int i = 0; i < items.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                if (file.Dictionary(items[i]) is not { Stream:null } note) continue;
                string kind = file.Name(note.Get("Subtype"));
                bool part = kind is "Widget" or "3D" or "RichMedia" or "Screen" or "Movie";
                bool own = kind == "Widget" ? file.Name(file.FieldAttribute(note,"FT")) != "Btn" || ((int)file.Num(file.FieldAttribute(note,"Ff")) & AnnotationWriter.Push) == 0 :
                    part || kind == "Watermark" || comments && kind is "FreeText" or "Stamp" or "Ink" or "Line" or "Square" or "Circle" or "Polygon" or "PolyLine" && !threads.Reply(i);
                if (!own || Display(reader,file,note,number,i,printed:false) is not int flags || !reader.Visible(note.Get("OC")) || reader.StoredLook(note,renewed:true) is not { } look ||
                    Placed(note,look,page,flags) is not var (place,_)) continue;
                // Table 95. It can leave out what a form always says, and take its fonts from the form of the document.
                if (file.Name(look.Get("Subtype")) != "Form" || file.Dictionary(look.Get("Resources")) == null)
                {
                    var whole = new Dict { Number = look.Number,Stream = look.Stream };
                    foreach (var (key,value) in look) whole[key] = value;
                    whole["Subtype"] = "Form";
                    if (file.Dictionary(look.Get("Resources")) == null) whole["Resources"] = file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("DR") ?? page.Resources;
                    look = whole;
                }
                (part ? written : drawn).Add((place,look,i));
            }
            return (written,drawn);
        }

        /// <summary>Draw fields and comments into the pages and take them away.</summary>
        /// <returns>How many there were, without the answers and windows of comments.</returns>
        internal int BuildFlattening(ObjectPlan plan,PdfFlattenOptions options,CancellationToken token)
        {
            RequireFlattening(options);
            int count = 0;
            var step = new AnnotationStep(this,plan,token);
            var objects = new PdfFile.PlannedObjects(file,plan);
            var tags = IsTagged ? PdfFile.StructureEditor.Open(objects,file.ReferenceTo(file.Catalog)) : null;
            var gone = new HashSet<Reference>();
            var form = file.Dictionary(file.Catalog.Get("AcroForm"));
            foreach (var flat in Flats(options,token).ToArray())
            {
                token.ThrowIfCancellationRequested();
                var page = Page(flat.Page);
                var id = file.ReferenceTo(page.Page);
                var items = step.Items(flat.Page);
                var reader = new Interpreter(file,fonts,hidden,page,_ => null) { TraceToken = token };
                var program = reader.PageProgram().Program;
                var overlay = new PageOverlay(objects,id,page.Resources);
                var layout = flat.Comments.Count == 0 ? null : file.Threads(page.Page);
                var written = new List<(int Content,Reference Element)>();
                int content = -1;
                foreach (int index in flat.Boxes.Union(flat.Comments).Order())
                {
                    var own = (Reference)items[index]!;
                    var note = file.Dictionary(own)!;
                    bool box = flat.Boxes.Contains(index);
                    if (box) gone.Add(objects.Final(own));
                    if (!box && (layout!.Reply(index) || file.Name(note.Get("Subtype")) == "Popup")) continue;
                    count++;
                    if (Display(reader,file,note,flat.Page,index,options.AsPrinted) is not int flags || reader.StoredLook(note,renewed:true) is not { } look || Placed(note,look,page,flags) is not var (place,extent)) continue;
                    var stored = file.ReferenceTo(look);
                    // Table 95. It could leave out what a form always says, and take its fonts from the form of the document.
                    if (file.Name(look.Get("Subtype")) != "Form") objects.Set(stored,"Subtype","Form");
                    if (file.Dictionary(look.Get("Resources")) == null) objects.Set(stored,"Resources",form?.Get("DR") ?? page.Page.Get("Resources") ?? page.Resources);

                    var text = overlay.Over;
                    int open = 0;
                    if (note.Get("OC") is { } layer && file.Dictionary(layer) != null)
                    {
                        text.Append("/OC ").Append(overlay.Use("Properties",layer is Reference ? layer : objects.Add(layer),"OC")).Append(" BDC\n");
                        open++;
                    }
                    // 14.7.5.2.2. A look that has tags for its own content cannot be content of another element.
                    if (tags != null && look.Get("StructParents") == null)
                    {
                        if (content < 0) content = reader.NextContent(program,page.Resources,token);
                        content = Math.Max(content,tags.Contents(id));
                        if (tags.Absorb(own,id,content,Said(note,box,extent)) is var (element,role))
                        {
                            written.Add((content,element));
                            text.Append(PdfFile.PdfName(role)).Append(" <</MCID ").Append(content++).Append(">> BDC\n");
                        }
                        else text.Append("/Artifact BMC\n");
                        open++;
                    }
                    text.Append("q\n");
                    if (note.Get("BM") is { } blend) text.Append(overlay.Use("ExtGState",objects.Add(new Dict { ["Type"] = "ExtGState",["BM"] = blend }),"GS")).Append(" gs\n");
                    if (place != Matrix.Identity) text.Append(PageOverlay.Numbers(place)).Append(" cm\n");
                    text.Append(overlay.Use("XObject",stored,"Fm")).Append(" Do\nQ\n");
                    while (open-- > 0) text.Append("EMC\n");
                }
                overlay.Write(program == null ? null : reader.Isolation(program,page.Resources,token));
                if (written.Count != 0) tags!.Enter(id,written);
                step.Take(flat.Page,flat.Boxes.Union(flat.Comments).ToHashSet());
            }
            tags?.Write();
            if (gone.Count != 0) step.FinishControls(gone);
            else step.Finish();
            if (options is { Fields:true,Names.Count:0,Pages.Count:0 } && form != null) DropForm(objects);
            return count;
        }

        // How the look of an annotation gets to its place in the space of the page, and what it covers there.
        (Matrix Place,object?[] Extent)? Placed(Dict note,Dict look,PdfPage page,int flags)
        {
            var rect = file.Rectangle(note.Get("Rect"));
            if (PageOverlay.Placement(file,look,rect) is not { } place) return null;
            var turned = Interpreter.AnnotationTransform(page.Transform,flags,file.Name(note.Get("Subtype")),rect[0],rect[3],1);
            if (turned == page.Transform) return (place,rect.Select(v => (object?)v).ToArray());
            turned = page.Transform.Invert().Then(turned);
            var (a,b) = (turned.Map((rect[0],rect[1])),turned.Map((rect[2],rect[3])));
            return (turned.Then(place),[Math.Min(a.X,b.X),Math.Min(a.Y,b.Y),Math.Max(a.X,b.X),Math.Max(a.Y,b.Y)]);
        }

        /// <summary>What the tags of a page say about the picture of a field or a comment.</summary>
        internal sealed record FlatContent(string? Role,byte[]? Alternative = null,params Dict[] Attributes);

        // 14.8.4.5 and 14.8.5.6. A field that cannot be filled in says what kind it was and what is chosen. Of the comments those are content
        // that are a text themselves or that have one for their picture.
        FlatContent Said(Dict note,bool box,object?[] extent)
        {
            var bounds = new Dict { ["O"] = "Layout",["BBox"] = extent };
            if (!box)
                return file.Name(note.Get("Subtype")) switch
                {
                    "FreeText" => new("P"),
                    "Stamp" or "Ink" or "Line" or "Square" or "Circle" or "Polygon" or "PolyLine" when file.Text(note.Get("Contents")) is { Length:>0 } text => new("Figure",PdfFile.TextBytes(text),bounds),
                    _ => new(null)
                };
            string kind = file.Name(file.FieldAttribute(note,"FT"));
            int flags = (int)file.Num(file.FieldAttribute(note,"Ff"));
            bool button = kind == "Btn" && (flags & (AnnotationWriter.Push|AnnotationWriter.Radio)) == 0;
            string? role = kind switch
            {
                "Tx" => "tv", "Ch" => (flags & AnnotationWriter.Combo) == 0 && Version == "2.0" ? "lb" : "tv",
                "Btn" => (flags & AnnotationWriter.Push) != 0 ? "pb" : button ? "cb" : "rb", _ => null
            };
            if (role == null) return new(null);
            var print = new Dict { ["O"] = "PrintField",["Role"] = role };
            if (role is "cb" or "rb") print[Version == "2.0" ? "Checked" : "checked"] = file.Name(note.Get("AS"),"Off") == "Off" ? "off" : "on";
            if (file.TerminalAttribute(note,"TU") is byte[] { Length:>0 } name) print["Desc"] = name;
            return new("Form",null,bounds,print);
        }

        // 12.7.3. Nothing is left of the form but what the text boxes of other annotations refer to.
        void DropForm(PdfFile.PlannedObjects objects)
        {
            var catalog = file.ReferenceTo(file.Catalog);
            bool needed = pages.SelectMany(p => objects.Array(objects.Dictionary(file.ReferenceTo(p.Page))!.Get("Annots"))).Any(a => objects.Dictionary(a)?.Get("DA") != null);
            if (!needed)
            {
                objects.Set(catalog,"AcroForm",null);
                return;
            }
            var own = objects.Own(catalog,"AcroForm")!.Value;
            foreach (string key in new[] { "CO","NeedAppearances","SigFlags" })
                if (objects.Dictionary(own)!.ContainsKey(key)) objects.Set(own,key,null);
            objects.Set(own,"Fields",Array.Empty<object?>());
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        /// <summary>12.5.5. The stored look an annotation is shown with. Null if there is none, or if whoever shows it has to draw it again.</summary>
        /// <param name="renewed">Whether this has been done.</param>
        internal Dict? StoredLook(Dict d,bool renewed = false)
        {
            string kind = file.Name(d.Get("Subtype")) == "Widget" ? file.Name(Inherited(d,"FT")) : "";
            int flags = kind.Length == 0 ? 0 : (int)file.Num(Inherited(d,"Ff"));
            var acro = file.Dictionary(file.Catalog.Get("AcroForm"));
            if (!renewed && (kind == "Tx" && (flags & 8192) != 0 || kind is "Tx" or "Ch" && !file.IgnoreLegacyFormsAndMedia && file.Resolve(acro?.Get("NeedAppearances")) is true)) return null;
            var normal = file.Dictionary(file.Dictionary(d.Get("AP"))?.Get("N"));
            string state = file.Name(d.Get("AS"));
            if (kind == "Btn" && file.Resolve(d.Get("AS")) is not string)
                state = Inherited(d,"V") is { } value && value is not (object?[] or Dict) ? file.Text(value) : (flags & 1 << 16) == 0 ? "Off" : "";
            var look = SelectAppearance(normal,state,kind == "Btn") ?? file.Dictionary(normal?.Get("Off"));
            return look?.Stream != null && AppearanceMap(look,0,0,1,1) != null ? look : null;
        }

        /// <summary>14.7.4.2. The first number that no marked content of a program has.</summary>
        internal int NextContent(byte[]? program,Dict resources,CancellationToken token = default)
        {
            int next = 0;
            if (program != null)
                foreach (var op in Operations(program,resources,out _,token))
                    if (op is { Name:"BDC",Operands:[_,var list] } &&
                        (list as Dict ?? (list is string name ? file.Dictionary(file.Dictionary(resources.Get("Properties"))?.Get(name)) : null))?.Get("MCID") is { } raw &&
                        file.Resolve(raw) is double number && number >= next && number < int.MaxValue) next = (int)number+1;
            return next;
        }
    }

    sealed partial class PdfFile
    {
        internal sealed partial class StructureEditor
        {
            /// <summary>How many places the tags of a page have for its content.</summary>
            internal int Contents(Reference page) =>
                objects.Natural(objects.Dictionary(page)?.Get("StructParents")) is int key ? objects.Array(parents.Find(key)).Length : 0;

            /// <summary>14.7.4. What an annotation has said is said by content of its page from now on. Its element stays where it is.</summary>
            /// <param name="content">The number of the content on the page.</param>
            /// <returns>The element and the name of its kind. Null if the content is not part of the document as it is read.</returns>
            internal (Reference Element,string Role)? Absorb(Reference annotation,Reference page,int content,PdfDocument.FlatContent said)
            {
                if (said.Role == null || Annotated(annotation) is not { } element) return null;
                var kids = Kids(element);
                int at = System.Array.FindIndex(kids,k => objects.Dictionary(k) is { } d && objects.Name(d.Get("Type")) == "OBJR" && d.Get("Obj") is Reference r && objects.Final(r) == objects.Final(annotation));
                if (at < 0) return null;
                var d = objects.Dictionary(element)!;
                string role = said.Role;
                if (Role(d) is "Annot" or "Form")
                {
                    // 14.8.4.4. Between paragraphs it is one of them, within one it is a part of it.
                    if (role == "P" && !(d.Get("P") is Reference above && objects.Dictionary(above) is { } parent && (objects.Final(above) == root || Container(Role(parent))))) role = "Span";
                    if (Role(d) != role)
                    {
                        objects.Set(element,"S",role);
                        if (objects.Dictionary(d.Get("NS")) is { } space && !(objects.Resolve(space.Get("NS")) is byte[] name && objects.File.Text(name) == Modern))
                            objects.Set(element,"NS",null);
                    }
                    else role = objects.Name(d.Get("S"));
                }
                else role = objects.Name(d.Get("S"));
                bool here = d.Get("Pg") is Reference p && objects.Final(p) == objects.Final(page);
                if (!here && kids.Length == 1)
                {
                    objects.Set(element,"Pg",page);
                    here = true;
                }
                var next = kids.ToArray();
                next[at] = here ? (double)content : new Dict { ["Type"] = "MCR",["Pg"] = page,["MCID"] = (double)content };
                SetKids(element,next);
                if (said.Alternative is { } text && !d.ContainsKey("Alt") && !d.ContainsKey("ActualText")) objects.Set(element,"Alt",text);
                object?[] known = objects.Resolve(d.Get("A")) switch { null => [], object?[] several => several, _ => [d.Get("A")] };
                var more = said.Attributes.Where(a => !System.Array.Exists(known,k => objects.Dictionary(k) is { } one && objects.Name(one.Get("O")) == objects.Name(a.Get("O")) &&
                    one.Get(a.ContainsKey("BBox") ? "BBox" : "Role") != null)).ToArray();
                if (more.Length != 0) objects.Set(element,"A",known.Length+more.Length == 1 ? more[0] : known.Concat(more).ToArray());
                return (element,role);
            }

            /// <summary>14.7.4.4. Say which elements the marked content of a page belongs to.</summary>
            internal void Enter(Reference page,IReadOnlyList<(int Content,Reference Element)> contents)
            {
                int? known = objects.Natural(objects.Dictionary(page)!.Get("StructParents"));
                var entries = new List<object?>(known is int there ? objects.Array(parents.Find(there)) : []);
                foreach (var (content,element) in contents)
                {
                    Charge();
                    while (entries.Count <= content) entries.Add(null);
                    entries[content] = element;
                }
                if (known is int key) parents.Set(key,entries.ToArray());
                else
                {
                    key = NewKey();
                    parents.Set(key,entries.ToArray());
                    objects.Set(page,"StructParents",(double)key);
                }
            }
        }
    }
}
