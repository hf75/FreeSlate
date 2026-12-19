using Avalonia.Controls;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckFragments(MainWindow app, string folder)
    {
        string path = Path.Combine(folder,"dest.pdf");
        var view = app.PageView;
        async Task OpenAt(string fragment,string name="dest.pdf")
        {
            await app.LoadAsync(Path.Combine(folder,name),pdfFragment:fragment);
            await Task.Delay(150);
            Check(Find<Button>(app,"PdfOptionsButton").IsVisible, "Open local PDF at "+fragment);
        }
        void At(int page,double ratio,double left,double top,string reason)
        {
            var box = view.DisplayedPage(page);
            Check(Math.Abs(view.DisplayZoom-ratio)<.0001 && Math.Abs(box.X+left*ratio*4/3)<1.1 &&
                  Math.Abs(box.Y+top*ratio*4/3)<1.1, $"{reason}, page {page}, {box.X:F2} {box.Y:F2} at {view.DisplayZoom:F4}");
        }
        await OpenAt("#zoom=175");
        At(1,1.75,44,125,"Apply a parameter after the opening action");
        await OpenAt("#nameddest=end&zoom=125&highlight=3,7,9,21");
        At(2,1.25,1140,770,"Retain rotated named destination under a new zoom");
        Check(view.FragmentMarks is [{ Page:2,Box:{ Left:6,Top:18,Width:8,Height:24 } }],
              "Overlay uses displayed points of the selected page");
        await OpenAt("page=2&viewrect=160,90,80,150&view=XYZ,null,null,1.5");
        var port = Find<ScrollViewer>(app,"SkiaScroll").Viewport;
        double w = port.Width*.75,h = port.Height*.75,z = Math.Min(w/160,h/300);
        At(2,1.5,320+(160-w/z)/2,180+(300-h/z)/2,"Null axes inherit the fitted rectangle");
        Check(view.FragmentMarks.Count == 0,"Clear temporary highlights on new load");
        await OpenAt("page=2&comment=note","fragment-comment.pdf");
        Check(view.FragmentMarks is [{ Page:2,AnnotationIndex:0 } mark] && view.FragmentBox(mark) is { Width:>0 },
              "Select displayed annotation without dispatching its action");
        await OpenAt("search=%22alpha%20word%22","fragment-search.pdf");
        Check(view.FragmentMarks is [{ Page:1,Box:{Left:10,Top:32} },_,_,_],
              "Mark first matching word in physical page coordinates");
        await OpenAt("page=2&zoom=0");
        At(1,1.5,44,125,"Malformed fragment keeps the opening action");
        var status = Find<TextBlock>(app,"StatusText");
        Check(status.Text?.Contains("PDF-Verweis") == true,"Report an invalid parameter without hiding the file");
        await OpenAt("page=2&fdf=https%3A%2F%2Fexample.invalid%2Ff");
        At(2,1.5,0,0,"Navigate without fetching form data");
        Check(status.Text?.Contains("nicht automatisch geladen") == true,"Show deferred file request");
        await app.LoadAsync(path);
        Check(view.FragmentMarks.Count == 0,"No selection is persisted");
        using var doc = PdfDocument.Open(Path.Combine(folder,"fragment-form.pdf"));
        doc.SetFieldValue("given","Local");
        var input = new PdfFragmentInput("data.fdf",File.ReadAllBytes(Path.Combine(folder,"fragment-data.fdf")));
        string Value() => doc.Fields.Single(f=>f.Name=="given").Values.Single();
        foreach (var tail in new[] {"fdf=missing","zoom=bad","fdf=bad.xfdf"})
        {
            bool refused = false;
            try
            {
                doc.ApplyFragment("#fdf=data.fdf&"+tail,[input,new("bad.xfdf","<bad>"u8.ToArray(),true)]);
            }
            catch (Exception ex) when (ex is InvalidDataException or FormatException or System.Xml.XmlException)
            {
                refused = true;
            }
            Check(refused && Value()=="Local","Roll back the whole fragment on "+tail);
        }
        doc.ApplyFragment("fdf=data.fdf",[input]);
        Check(Value()=="FromFDF","Import a bound file after failed transactions");
    }
}
