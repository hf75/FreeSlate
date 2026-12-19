using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>One marked-content point or sequence. Parent indices are local
    /// to a program invocation. Counts describe enclosed painting instructions,
    /// including nested sequences but excluding the internals of invoked forms.
    /// IncludedClips applies the marked clipping rules specific to PDF 1.7.</summary>
    public sealed record PdfMarkedElement(PdfProgramUse Program, string Tag, PdfContentPosition Start,
        PdfContentPosition? End, int? ParentIndex, bool? MemberOfParent, bool Point, bool Empty,
        bool ClippingSequence, int Visible, int Invisible, int Clips, int IncludedClips);

    public sealed partial class PdfDocument
    {
        /// <summary>Inspect all MP, DP, BMC and BDC uses, in opening order,
        /// including invocations in alternate appearances and hidden content.</summary>
        public IReadOnlyList<PdfMarkedElement> MarkedContent(int pageNumber, CancellationToken token=default)
        {
            CheckExtraction();
            var entries = new List<MarkedProgram.Entry>();
            var properties = new PropertyScan(file,pageNumber,token);
            new Interpreter(file,fonts,hidden,Page(pageNumber),_=>null)
                .FindPageLayers(new Interpreter.LayerScan { Properties=properties, Marks=entries });
            var result = new PdfMarkedElement[entries.Count];
            for (int i=0;i<entries.Count;i++)
            {
                token.ThrowIfCancellationRequested();
                result[i]=entries[i].Describe(file.Version=="2.0");
            }
            return Array.AsReadOnly(result);
        }
    }
}

namespace FreeSlate.Pdf
{
    // One stack per invoked program. Only the innermost scope sees a mark
    // directly. Fold the summary into its parent when EMC is reached. A
    // later visible mark can change whether an earlier clip belongs to it.
    sealed class MarkedProgram
    {
        internal sealed class Entry(Entry? parent)
        {
            internal PdfProgramUse? Program;
            internal PdfContentPosition? Start,End;
            internal string Tag="";
            internal int Visible,Invisible,Clips;
            internal bool SaveOrRestore,Point,DirectClip;
            internal bool OnlyClips => Clips!=0 && Visible==0;
            internal void Enclose(Entry inner)
            {
                Visible+=inner.Visible;
                Invisible+=inner.Invisible;
                Clips+=inner.Clips;
                SaveOrRestore|=inner.SaveOrRestore;

            }

            internal PdfMarkedElement Describe(bool modern)
            {
                bool clipping=!modern && OnlyClips;
                bool? belongs=parent==null ? null : !clipping || parent.OnlyClips;
                return new(Program!,Tag,Start!,End,parent?.Start?.OperatorIndex,belongs,Point,
                    Visible+Invisible+Clips==0,clipping,Visible,Invisible,Clips,modern || clipping ? Clips : 0);
            }
        }

        readonly Stack<Entry> stack=[];
        bool clip;
        internal bool InvalidIllustrationClip { get; private set; }

        // True when a just-closed clipping sequence enclosed q or Q.
        // Validation supplies no output list and retains only open scopes.
        internal bool Visit(string op,int mode,List<Entry>? entries=null,PdfProgramUse? program=null,
            PdfContentPosition? at=null,string? tag=null)
        {
            InvalidIllustrationClip=false;
            if (op is "BMC" or "BDC" or "MP" or "DP")
            {
                bool point=op is "MP" or "DP";
                if (point && entries==null) return false;
                if (stack.Count>=4096) throw new InvalidDataException("PDF marked-content nesting limit.");
                var open=new Entry(stack.Count==0 ? null : stack.Peek()) { Point=point, Tag=tag ?? "" };
                if (entries!=null)
                {
                    if (entries.Count>=100000) throw new InvalidDataException("PDF marked-content count limit.");
                    open.Program=program;
                    open.Start=at;
                    entries.Add(open);
                }
                if (!point) stack.Push(open);
                return false;
            }
            if (!stack.TryPeek(out var item)) return false;
            switch (op)
            {
                case "EMC":
                    stack.Pop();
                    item.End=at;
                    // ISO 32000-1, 14.6.3. A W n path or mode-7 text
                    // belongs to a sequence only if the completed sequence
                    // has no visible objects. Nested clips are checked at
                    // their own EMC, independently of surrounding paint.
                    InvalidIllustrationClip=item.DirectClip && item.OnlyClips && item.Tag!="Clip";
                    if (stack.TryPeek(out var parent)) parent.Enclose(item);
                    return item.OnlyClips && item.SaveOrRestore;
                case "q" or "Q": item.SaveOrRestore=true; break;
                case "W" or "W*": clip=true; break;
                case "n":
                    if (clip) { item.Clips++; item.DirectClip=true; } else item.Invisible++;
                    clip=false;
                    break;
                case "S" or "s" or "F" or "f" or "f*" or "B" or "B*" or "b" or "b*":
                    // A painted path that also changes the clip cannot
                    // be isolated in a clipping-only sequence.
                    InvalidIllustrationClip=clip;
                    item.Visible++;
                    clip=false;
                    break;
                case "Do" or "sh" or "BI": item.Visible++; break;
                case "Tj" or "TJ" or "'" or "\"":
                    InvalidIllustrationClip=mode is >=4 and <=6;
                    if (mode==7) { item.Clips++; item.DirectClip=true; }
                    else if (mode==3) item.Invisible++;
                    else item.Visible++;
                    break;
            }
            return false;
        }
    }
}
