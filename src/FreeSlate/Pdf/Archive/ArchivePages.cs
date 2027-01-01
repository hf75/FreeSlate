using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    /// <summary>What is told about a conversion for archives, each thing once.</summary>
    sealed class ArchiveNotes
    {
        readonly List<PdfArchiveNote> changes = [], problems = [];
        readonly HashSet<PdfArchiveNote> known = [];

        internal IReadOnlyList<PdfArchiveNote> Changes => changes;
        internal IReadOnlyList<PdfArchiveNote> Problems => problems;

        internal void Changed(PdfArchiveTopic topic,int? page,string text) => Add(changes,new(topic,page,text));
        internal void Problem(PdfArchiveTopic topic,int? page,string text) => Add(problems,new(topic,page,text));

        void Add(List<PdfArchiveNote> list,PdfArchiveNote note)
        {
            if (list.Count < 10_000 && known.Add(note)) list.Add(note);
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        // ISO 19005-2, 6.3.1. The kinds of annotations of ISO 32000-1 without films, sounds, models and the windows for them.
        static readonly HashSet<string> Archived = ["Text","Link","FreeText","Line","Square","Circle","Polygon","PolyLine","Highlight","Underline","Squiggly","StrikeOut","Stamp","Caret","Ink",
            "Popup","FileAttachment","Widget","PrinterMark","Watermark","Redact"];

        /// <summary>6.3 of ISO 19005-2. Fields, links and comments as an archive can have them. What can be seen of the others becomes a part of the page.</summary>
        internal void BuildArchivePages(ObjectPlan plan,ArchiveNotes notes,CancellationToken token)
        {
            var step = new AnnotationStep(this,plan,token);
            var objects = new PdfFile.PlannedObjects(file,plan);
            var gone = new HashSet<Reference>();
            Reference? blank = null;
            for (int number = 1; number <= PageCount; number++)
            {
                token.ThrowIfCancellationRequested();
                var page = Page(number);
                if (file.Array(page.Page.Get("Annots")).Length == 0) continue;
                var id = file.ReferenceTo(page.Page);
                var items = step.Items(number);
                var reader = new Interpreter(file,fonts,hidden,page,_ => null) { TraceToken = token };
                var layout = file.Threads(page.Page);
                PageOverlay? overlay = null;
                HashSet<int> boxes = [], others = [];
                for (int i = 0; i < items.Length; i++)
                {
                    if (items[i] is not Reference own || file.Dictionary(own) is not { Stream:null } note) continue;
                    string kind = file.Name(note.Get("Subtype"));
                    int flags = (int)file.Num(note.Get("F"));
                    bool box = kind == "Widget", window = kind == "Popup";
                    if (!Archived.Contains(kind))
                    {
                        if (Display(reader,file,note,number,i,printed:false) is int shown && reader.StoredLook(note,renewed:true) is { } look && Placed(note,look,page,shown) is var (place,_))
                            Draw(overlay ??= new(objects,id,page.Resources),note,look,place);
                        others.Add(i);
                        notes.Changed(PdfArchiveTopic.Comment,number,$"{Called(kind)} cannot be part of an archive. What was to be seen of it is part of the page now.");
                        continue;
                    }
                    if (!window && (flags & (2|32|256)) != 0)
                    {
                        (box ? boxes : others).Add(i);
                        string name = box ? file.QualifiedFieldName(note) : "", value = box && file.FieldAttribute(note,"V") is byte[] text ? file.Text(text) : "";
                        notes.Changed(box ? PdfArchiveTopic.Field : PdfArchiveTopic.Comment,number,box
                            ? $"The hidden field {name}{(value.Length == 0 ? "" : " with the value "+HiddenFindings.Beginning(value))} is left out." : $"A hidden {(kind == "Link" ? "link" : "comment")} is left out.");
                        continue;
                    }
                    if (window) continue;
                    if ((flags & 4) == 0 && kind != "Link") notes.Changed(box ? PdfArchiveTopic.Field : PdfArchiveTopic.Comment,number,$"{(box ? "Fields" : "Comments")} that were not printed are printed now.");
                    if ((flags | 4) is var next && (next & ~1) != flags || !note.ContainsKey("F")) objects.Set(own,"F",(double)((flags | 4) & ~1));
                    Look(own,note,kind,layout.Reply(i));
                }
                if (overlay != null)
                {
                    var program = reader.PageProgram().Program;
                    overlay.Write(program == null ? null : reader.Isolation(program,page.Resources,token));
                }
                if (boxes.Count+others.Count == 0) continue;
                foreach (int i in boxes) gone.Add(objects.Final((Reference)items[i]!));
                if (others.Count != 0) others = step.Related(number,others,locked:true);
                step.Take(number,boxes.Union(others).ToHashSet());
            }
            if (gone.Count != 0) step.FinishControls(gone);
            else step.Finish();

            // 6.3.3. There is one look only, whatever the mouse does, and buttons name the state it belongs to.
            void Look(Reference own,Dict note,string kind,bool reply)
            {
                var reader = new Interpreter(file,fonts,hidden,Page(1),_ => null);
                var looks = file.Dictionary(note.Get("AP"));
                var normal = file.Dictionary(looks?.Get("N"));
                bool button = kind == "Widget" && file.Name(file.FieldAttribute(note,"FT")) == "Btn";
                var chosen = reader.StoredLook(note,renewed:true);
                if (chosen == null && normal?.Stream != null && !button) chosen = normal;
                if (normal == null && chosen == null || !button && chosen == null)
                {
                    bool empty = file.Rectangle(note.Get("Rect")) is not [var x,var y,var r,var t] || r <= x || t <= y;
                    if (kind == "Link" || empty && !button)
                    {
                        if (looks != null) objects.Set(own,"AP",null);
                        return;
                    }
                    blank ??= objects.Add(Blank());
                    objects.Set(own,"AP",new Dict { ["N"] = button ? new Dict { ["Off"] = blank } : blank });
                    if (button) objects.Set(own,"AS","Off");
                    return;
                }
                object? now = looks!.Get("N");
                if (button && normal!.Stream != null)
                {
                    now = new Dict { ["Off"] = looks.Get("N") };
                    objects.Set(own,"AS","Off");
                }
                else if (button && file.Resolve(note.Get("AS")) is not string)
                {
                    // 12.5.5. Without a state nobody could tell which one is shown.
                    string state = normal!.FirstOrDefault(s => ReferenceEquals(file.Dictionary(s.Value),chosen)).Key ?? "Off";
                    objects.Set(own,"AS",state);
                }
                else if (!button && normal!.Stream == null) now = file.ReferenceTo(chosen!);
                if (looks.Count == 1 && PdfFile.PlannedObjects.Same(now,looks.Get("N"))) return;
                if (looks.Count > 1) notes.Changed(PdfArchiveTopic.Field,null,"Fields and comments look the same whether the mouse is over them or not.");
                objects.Set(own,"AP",new Dict { ["N"] = now });
            }

            void Draw(PageOverlay overlay,Dict note,Dict look,Matrix place)
            {
                var stored = file.ReferenceTo(look);
                if (file.Name(look.Get("Subtype")) != "Form") objects.Set(stored,"Subtype","Form");
                var text = overlay.Over;
                if (IsTagged) text.Append("/Artifact BMC\n");
                text.Append("q\n");
                if (note.Get("OC") is Reference layer) text.Append("/OC ").Append(overlay.Use("Properties",layer,"OC")).Append(" BDC\n");
                if (place != Matrix.Identity) text.Append(PageOverlay.Numbers(place)).Append(" cm\n");
                text.Append(overlay.Use("XObject",stored,"Fm")).Append(" Do\n");
                if (note.Get("OC") is Reference) text.Append("EMC\n");
                text.Append("Q\n");
                if (IsTagged) text.Append("EMC\n");
            }
        }

        static string Called(string kind) => kind switch
        {
            "3D" => "A 3D model", "Sound" => "A sound", "Movie" => "A film", "Screen" => "A place for a film", "RichMedia" => "A film or sound", "Projection" => "A projection of a 3D model",
            _ => "Something that no reader of PDF 1.7 knows"
        };

        /// <summary>A look that shows nothing.</summary>
        internal static Dict Blank()
        {
            var form = PageOverlay.Stream([]);
            (form["Type"],form["Subtype"],form["BBox"],form["Resources"]) = ("XObject","Form",new object[] { 0,0,1,1 },new Dict());
            return form;
        }
    }
}
