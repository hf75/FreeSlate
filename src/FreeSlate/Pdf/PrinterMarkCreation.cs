using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Single printer's marks from ISO 32000, 14.11.3. Straight
/// cuts and bars follow the longer side, starting at the left or bottom.</summary>
public enum PdfPrinterMarkSymbol { RegistrationTarget=1, Cut, GrayRamp, ColorBar }

/// <summary>One normal appearance. StrokeWidth is in default user units
/// for target and cut marks. Steps applies only to a black ink ramp.</summary>
public sealed record PdfPrinterMarkAppearance(PdfPrinterMarkSymbol Symbol)
{
    public string? State { get; init; }
    public string? Style { get; init; }
    public double? StrokeWidth { get; init; }
    public int? Steps { get; init; }
}

/// <summary>One independent printer's mark. Specify its rectangle in
/// default user space. Prefer space outside the trim. For multiple
/// appearances, name every state and select one on this record.</summary>
public sealed record PdfPrinterMarkEdit(PdfPageRectangle Rectangle,IReadOnlyList<PdfPrinterMarkAppearance> Appearances)
{
    public string? Name { get; init; }
    public string? State { get; init; }
}

public sealed partial class PdfDocument
{
    // Append after the note writer has resolved additions or removals.
    // Preserve the exact array object when that writer already owns it.
    void BuildPrinterMarks(ObjectPlan plan,IReadOnlyList<PdfPageEdit> edits,string target,DateTime utc,CancellationToken token)
    {
        int remaining=1_000_000;
        long textBudget=16_777_216;
        var inks=new Dictionary<string,Reference>();
        foreach (var edit in edits)
        {
            if (edit.PrinterMarks is not { Count:>0 } marks) continue;
            token.ThrowIfCancellationRequested();
            if (string.CompareOrdinal(target,"1.4")<0)
                throw new NotSupportedException("Printer's marks require PDF 1.4.");
            var page=Page(edit.Page).Page;
            var patch=plan.Patch(page);
            var prior=file.Resolve(page.Get("Annots")) switch
            {
                object?[] items=>items,
                null when page.Get("Annots")==null=>[],
                _=>throw new InvalidDataException("Invalid printer's mark annotation list.")
            };
            foreach (var raw in prior)
            {
                token.ThrowIfCancellationRequested();
                if (--remaining<0 || file.Dictionary(raw) is not { Stream:null } entry)
                    throw new InvalidDataException("Invalid printer's mark annotation list.");
                if (file.Name(entry.Get("Subtype"))=="TrapNet")
                    throw new NotSupportedException("Adding a printer's mark also requires a replacement trap network.");
            }

            int added=-1;
            Reference? updated=null;
            if (patch.TryGetValue("Annots",out var revised))
            {
                if (revised is Reference r && r.Id>=plan.First && r.Id<plan.Size &&
                    plan.Added[r.Id-plan.First] is object?[] saved)
                {
                    prior=saved;
                    added=r.Id-plan.First;
                }
                else if (revised is object?[] direct) prior=direct;
                else throw new InvalidOperationException("Conflicting printer's mark annotation update.");
            }
            else if (page.Get("Annots") is Reference list && plan.Arrays.TryGetValue(list,out var replacement))
            {
                prior=replacement;
                updated=list;
            }

            if (marks.Count>remaining || prior.Length>1_000_000-marks.Count)
                throw new InvalidDataException("Printer's mark annotation count limit.");
            var combined=new object?[prior.Length+marks.Count];
            prior.CopyTo(combined,0);
            int next=prior.Length;
            var owner=file.ReferenceTo(page);
            var separated=file.Resolve(page.Get("SeparationInfo"));
            bool black=separated is Dict info && (file.Resolve(info.Get("DeviceColorant")) switch
            {
                "Black"=>true,
                byte[] bytes=>bytes.AsSpan().SequenceEqual("Black"u8),
                _=>false
            });
            foreach (var mark in marks)
            {
                token.ThrowIfCancellationRequested();
                ArgumentNullException.ThrowIfNull(mark);
                var rect=mark.Rectangle;
                double w=rect.Right-rect.Left,h=rect.Top-rect.Bottom;
                if (!(w is >=0.001 and <=1e6 && h is >=0.001 and <=1e6) ||
                    mark.Appearances is not { Count:>0 } forms || forms.Count>remaining)
                    throw new ArgumentException("Expected a bounded printer's mark with a normal appearance.");
                var annotation=new Dict
                {
                    ["Type"]="Annot",["Subtype"]="PrinterMark",["F"]=68,["P"]=owner,["M"]=InfoStamp(utc),
                    ["Rect"]=new object[] { rect.Left,rect.Bottom,rect.Right,rect.Top }
                };
                if (mark.Name!=null) annotation["MN"]=Name(mark.Name);
                var named=new Dict();
                var appearance=new Dict();
                foreach (var form in forms)
                {
                    token.ThrowIfCancellationRequested();
                    ArgumentNullException.ThrowIfNull(form);
                    if (--remaining<0 || (textBudget-=form.Style?.Length ?? 0)<0)
                        throw new InvalidDataException("Printer's mark appearance limit.");
                    if (separated!=null && (form.Symbol==PdfPrinterMarkSymbol.ColorBar ||
                        !black && form.Symbol==PdfPrinterMarkSymbol.GrayRamp))
                        throw new NotSupportedException("The selected mark needs other process plates.");
                    var program=plan.Add(PrinterSymbol(plan,inks,form,w,h));
                    if (forms.Count==1 && form.State==null && mark.State==null)
                        appearance["N"]=program;
                    else if (!named.TryAdd(Name(form.State),program))
                        throw new ArgumentException("Duplicate printer's mark appearance state.");
                }
                if (named.Count>0)
                {
                    var state=Name(mark.State);
                    if (!named.ContainsKey(state)) throw new ArgumentException("Unknown printer's mark state.");
                    appearance["N"]=named;
                    annotation["AS"]=state;
                }
                annotation["AP"]=appearance;
                combined[next++]=plan.Add(annotation);
            }
            if (added>=0) plan.Added[added]=combined;
            else if (updated is Reference current) plan.Arrays[current]=combined;
            else patch["Annots"]=plan.Add(combined);
            if (page.Get("LastModified")!=null || page.Get("PieceInfo")!=null)
                patch["LastModified"]=InfoStamp(utc);
        }

        string Name(string? value)
        {
            if (value is not { Length:>0 and <=127 } || value.Any(c=>c is (char)0 or > (char)255) ||
                (textBudget-=value.Length)<0)
                throw new ArgumentException("Expected a printer's mark name.");
            return value;
        }
    }

    static Dict PrinterSymbol(ObjectPlan plan,Dictionary<string,Reference> inks,
        PdfPrinterMarkAppearance form,double w,double h)
    {
        var spaces=new Dict();
        // Keep one common definition per ink across the entire job. All
        // places a registration mark on process and spot plates alike.
        void Ink(string name,int index)
        {
            if (!inks.TryGetValue(name,out var reference))
            {
                object[] cmyk=index<0 ? [1,1,1,1] : [0,0,0,0];
                if (index>=0) cmyk[index]=1;
                var tint=new Dict
                {
                    ["FunctionType"]=2,["Domain"]=new object[] { 0,1 },["N"]=1,
                    ["C0"]=new object[] { 0,0,0,0 },["C1"]=cmyk
                };
                reference=plan.Add(new object[] { "Separation",name,"DeviceCMYK",tint });
                inks.Add(name,reference);
            }
            spaces[name]=reference;
        }
        var body=new StringBuilder("q\n");
        static string N(double n)=>PdfFile.NumberText(n);
        void Point(double x,double y,string op)=>body.Append($"{N(x)} {N(y)} {op}\n");
        double minor=Math.Min(w,h),cx=w/2,cy=h/2;
        bool along=w>=h;
        if (form.Symbol!=PdfPrinterMarkSymbol.GrayRamp && form.Steps!=null)
            throw new ArgumentException("Only a gray ramp has a step count.");
        switch (form.Symbol)
        {
            case PdfPrinterMarkSymbol.Cut:
            case PdfPrinterMarkSymbol.RegistrationTarget:
                double width=form.StrokeWidth ?? Math.Min(0.25,minor/8);
                if (!(width>=0.0001 && width<=minor))
                    throw new ArgumentOutOfRangeException(nameof(form.StrokeWidth));
                Ink("All",-1);
                body.Append($"/All CS 1 SCN {N(width)} w 0 J [] 0 d\n");
                bool target=form.Symbol==PdfPrinterMarkSymbol.RegistrationTarget;
                if (target || along) { Point(0,cy,"m"); Point(w,cy,"l"); }
                if (target || !along) { Point(cx,0,"m"); Point(cx,h,"l"); }
                if (target)
                {
                    double r=0.3*minor,k=0.5522847498307936*r;
                    if (width>=r) throw new ArgumentException("Registration stroke obscures the ring.");
                    void Arc(double x,double y,double u,double v,double a,double b) =>
                        body.Append($"{N(x)} {N(y)} {N(u)} {N(v)} {N(a)} {N(b)} c\n");
                    Point(cx+r,cy,"m");
                    Arc(cx+r,cy+k,cx+k,cy+r,cx,cy+r);
                    Arc(cx-k,cy+r,cx-r,cy+k,cx-r,cy);
                    Arc(cx-r,cy-k,cx-k,cy-r,cx,cy-r);
                    Arc(cx+k,cy-r,cx+r,cy-k,cx+r,cy);
                    body.Append("h\n");
                }
                body.Append("S\n");
                break;
            case PdfPrinterMarkSymbol.GrayRamp:
            case PdfPrinterMarkSymbol.ColorBar:
                if (form.StrokeWidth!=null) throw new ArgumentException("A filled mark has no stroke.");
                bool gray=form.Symbol==PdfPrinterMarkSymbol.GrayRamp;
                int count=gray ? form.Steps ?? 11 : 4;
                if (count is <2 or >256) throw new ArgumentOutOfRangeException(nameof(form.Steps));
                if (gray) Ink("Black",3);
                string[] process=["Cyan","Magenta","Yellow","Black"];
                double step=(along ? w : h)/count;
                for (int i=0;i<count;i++)
                {
                    if (!gray) Ink(process[i],i);
                    string paint=gray ? $"/Black cs {N((double)i/(count-1))} scn" : $"/{process[i]} cs 1 scn";
                    string box=along ? $"{N(i*step)} 0 {N(step)} {N(h)}" : $"0 {N(i*step)} {N(w)} {N(step)}";
                    body.Append($"{paint} {box} re f\n");
                }
                break;
            default: throw new ArgumentOutOfRangeException(nameof(form.Symbol));
        }
        var program=new Dict
        {
            ["Type"]="XObject",["Subtype"]="Form",["FormType"]=1,["BBox"]=new object[] { 0,0,w,h },
            ["Resources"]=new Dict { ["ColorSpace"]=spaces },
            Stream=Encoding.ASCII.GetBytes(body.Append("Q\n").ToString())
        };
        if (!spaces.ContainsKey("All")) program["Colorants"]=spaces;
        if (form.Style!=null) program["MarkStyle"]=PdfFile.TextBytes(form.Style);
        return program;
    }
}
