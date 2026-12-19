using System.Text;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Use the ordinary fallback geometry and text layout. A stored AP must
    // carry its own alpha values. Annotation-level BM is applied on display.
    internal Reference SaveMarkupAppearance(ObjectPlan objects,Dict note,string type)
    {
        if (file.Rectangle(note.Get("Rect")) is not [var x,var y,var r,var t] ||
            r<=x || t<=y || !(r-x+t-y<=2_000_000))
            throw new InvalidDataException("Invalid FDF markup appearance extent.");
        var marks=new List<VectorMark>();
        var graphics=ObjectPlan.Copy(note,"CA","ca","BM");
        savedPart=WidgetPart.All;
        try { Markup(graphics,new State(Matrix.Translate(-x,-y),marks),type,x,y,r-x,t-y); }
        finally { savedPart=WidgetPart.Live; }

        var resources=new Dict();
        var fontsHere=new Dict();
        var writing=new WidgetFonts(file,objects,fontsHere);
        var paint=new SavedPaint(file,resources);
        var body=new StringBuilder("q\n");
        double stroke=file.Num(note.Get("CA"),1);
        double fill=file.Num(note.Get("ca"),stroke);
        bool multiply=type=="Highlight" && file.Resolve(note.Get("BM"))==null;
        if (stroke!=1 || fill!=1 || multiply)
        {
            var alpha=new Dict { ["CA"]=stroke,["ca"]=fill };
            if (multiply) alpha["BM"]="Multiply";
            resources["ExtGState"]=new Dict { ["Markup"]=alpha };
            body.Append("/Markup gs\n");
        }
        PaintSaved(marks,body,writing,paint);
        body.Append("Q\n");
        if (fontsHere.Count!=0) resources["Font"]=fontsHere;
        writing.Finish();
        return objects.Add(new Dict { ["Type"]="XObject",["Subtype"]="Form",
            ["BBox"]=new object[] { 0,0,r-x,t-y },["Resources"]=resources,
            ["Filter"]="FlateDecode",Stream=PdfFile.Deflated(Encoding.ASCII.GetBytes(body.ToString())) });
    }
}

sealed partial class PdfFile
{
    // Apply the same page-local rules to the reopened copy as to a full
    // inspection. Only the copied objects determine whether import succeeds.
    internal void CheckImportedMarkup(IEnumerable<(int Number,Dict Body)> pages,CancellationToken token)
    {
        var checks=new AnnotationChecks(this,token);
        foreach (var (number,body) in pages)
        {
            token.ThrowIfCancellationRequested();
            diagnostics!.Page=number;
            CheckAnnotations(body);
            checks.ImportedPage(number,body);
        }
    }

    sealed partial class AnnotationChecks
    {
        internal void ImportedPage(int number,Dict body)
        {
            page=number-1;
            Visit(body);
        }
    }
}
