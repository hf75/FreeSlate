using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A stored form of a printer's mark. Only normal appearances
    /// are candidates for display or print. Slot is N, R or D. State is null
    /// for a single appearance stream.</summary>
    public sealed record PdfPrinterMarkForm(string Slot,string? State,int? ObjectNumber,
        string Style,IReadOnlyList<string> Colorants,bool Selected);
    public sealed record PdfPrinterMark(int AnnotationIndex,string Name,string State,
        IReadOnlyList<PdfPrinterMarkForm> Forms);

    public sealed partial class PdfDocument
    {
        // PDF 2.0 recommends clear separation from the finished page.
        // A shared edge with no common area does not obscure the trim.
        bool PrinterMarkOverlapsTrim(PdfPage page,PdfDiagnostics report,ref int remaining)
        {
            foreach (var raw in file.Array(page.Page.Get("Annots")))
            {
                if (--remaining<0) throw new InvalidDataException("PDF printer's mark validation limit.");
                if (file.Dictionary(raw) is not { Stream:null } mark || file.Name(mark.Get("Subtype"))!="PrinterMark" ||
                    file.Rectangle(mark.Get("Rect")) is not { Length:4 } box ||
                    Boundary(page,PdfPageBox.TrimBox).Bounds is not { } trim) continue;
                if (Math.Max(trim.Left,box[0])>=Math.Min(trim.Right,box[2]) ||
                    Math.Max(trim.Bottom,box[1])>=Math.Min(trim.Top,box[3])) continue;
                report.Advise("PrinterMarkTrim","Keep printer's marks outside the trim box.",mark.Number,"14.11.3");
                return true;
            }
            return false;
        }

        bool ChangePrinterStates(ObjectPlan plan,Dict page,IReadOnlyDictionary<int,string> states,
            string target,DateTime utc,CancellationToken token)
        {
            if (string.CompareOrdinal(target,"1.4")<0)
                throw new NotSupportedException("Printer's marks require PDF 1.4.");
            var items=file.Array(page.Get("Annots"));
            bool changed=false;
            foreach (var (index,state) in states)
            {
                token.ThrowIfCancellationRequested();
                if (index<0 || index>=items.Length || items[index] is not Reference r ||
                    file.Dictionary(r) is not { Stream:null } mark || file.Name(mark.Get("Subtype"))!="PrinterMark" ||
                    file.Resolve(mark.Get("F")) is not 68d || state==null ||
                    file.Dictionary(mark.Get("AP")) is not { Stream:null } ap ||
                    file.Dictionary(ap.Get("N")) is not { Stream:null } normal ||
                    file.Dictionary(normal.Get(state)) is not { Stream:not null } program ||
                    file.Name(program.Get("Subtype"))!="Form")
                    throw new ArgumentException("Expected an existing normal appearance of an indirect printer's mark.");
                if (file.Resolve(mark.Get("AS")) is string old && old==state) continue;
                var patch=plan.Patch(mark);
                if (patch.ContainsKey("AS")) throw new ArgumentException("Repeated printer's mark selection.");
                patch["AS"]=state;
                if (mark.Get("M")!=null) patch["M"]=InfoStamp(utc);
                changed=true;
            }
            if (changed)
                foreach (var item in items)
                {
                    token.ThrowIfCancellationRequested();
                    if (file.Name(file.Dictionary(item)?.Get("Subtype"))=="TrapNet")
                        throw new NotSupportedException("Changing this mark also requires a replacement trap network.");
                }
            return changed;
        }

        /// <summary>Printer's mark definitions, including unselected states.
        /// This describes the file before any view, crop or device filtering.</summary>
        public IReadOnlyList<PdfPrinterMark> PrinterMarks(int page)
        {
            CheckExtraction();
            var items=file.Array(Page(page).Page.Get("Annots"));
            var result=new List<PdfPrinterMark>();
            int remaining=1_000_000;
            long bytes=16_777_216;
            void Charge()
            {
                if (--remaining<0) throw new InvalidDataException("PDF printer's mark count limit.");
            }
            string Bounded(string text)
            {
                if ((bytes-=text.Length)<0) throw new InvalidDataException("PDF printer's mark label limit.");
                return text;
            }
            for (int i=0;i<items.Length;i++)
            {
                Charge();
                if (file.Dictionary(items[i]) is not { } mark || file.Name(mark.Get("Subtype"))!="PrinterMark")
                    continue;
                string state=Bounded(file.Name(mark.Get("AS")));
                var forms=new List<PdfPrinterMarkForm>();
                foreach (var (slot,key,form) in file.MarkForms(mark,Charge))
                {
                    var colorants=new List<string>();
                    if (file.Dictionary(form.Get("Colorants")) is { Stream:null } colors)
                        foreach (var name in colors.Keys)
                        {
                            Charge();
                            colorants.Add(Bounded(name));
                        }
                    forms.Add(new(slot,key==null ? null : Bounded(key),form.Number,
                        Bounded(file.Text(form.Get("MarkStyle"))),colorants.AsReadOnly(),slot=="N" && (key==null || key==state)));
                }
                result.Add(new(i,Bounded(file.Name(mark.Get("MN"))),state,forms.AsReadOnly()));
            }
            return result.AsReadOnly();
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // Tables 362-363 (1.7), 398-399 (2.0). Both nested state maps and
        // form programs can be shared. Validate each definition once while
        // keeping all associations for callers inspecting a specific page.
        internal IEnumerable<(string Slot,string? State,Dict Program)> MarkForms(
            Dict mark,Action charge,HashSet<Dict>? seen=null)
        {
            if (Dictionary(mark.Get("AP")) is not { Stream:null } ap) yield break;
            foreach (string key in new[]{"N","R","D"})
            {
                if (Dictionary(ap.Get(key)) is not { } slot || seen?.Add(slot)==false) continue;
                if (slot.Stream!=null)
                {
                    charge();
                    yield return (key,null,slot);
                    continue;
                }
                foreach (var (name,raw) in slot)
                {
                    charge();
                    if (Dictionary(raw) is { Stream:not null } program && seen?.Add(program)!=false)
                        yield return (key,name,program);
                }
            }
        }

        void CheckMarkForm(Dict form, Interpreter? interpreter,Action charge, HashSet<Dict> checkedColors)
        {
            void Error(string key,string detail) => Violation("14.11.3","annotation."+key,detail);
            if (Resolve(form.Get("MarkStyle")) is { } style)
            {
                if (style is byte[] text) CheckedText(text);
                else Error("markStyle","A printer's mark description must be a text string.");
            }
            if (Resolve(form.Get("Colorants")) is not { } entry) return;
            if (entry is not Dict { Stream:null } colors)
            {
                Error("markColorants","Expected a dictionary of Separation definitions.");
                return;
            }
            if (!checkedColors.Add(colors)) return;
            foreach (var (name,raw) in colors)
            {
                charge();
                if (Resolve(raw) is not object?[] {Length:4} space || Name(space[0])!="Separation" ||
                    Resolve(space[1]) is not string ink || ink!=name)
                {
                    Error("markSeparation","The key and the name of the Separation colour space must match.");
                    continue;
                }
                interpreter?.CheckResourceColor("Colorants",space);
            }
        }
    }
}
