using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // Do not turn a partial scene into an HTML document on disk. Check
    // unfamiliar files before choosing between browser and native display.
    static IReadOnlyList<PageScene> CompatibilityPages(PdfInputSession owner)
    {
        var document=owner.Doc;
        var reader=owner.Compatibility;
        var scenes=new PageScene[document.PageCount];
        for (int i=0;i<scenes.Length;i++)
        {
            var item=reader.DisplayPage(i+1);
            if (item.Complete) scenes[i]=item.Result!.Scene;
            else
            {
                var (width,height)=document.Size(i+1);
                var scene=item.Result?.Scene ?? new PageScene
                {
                    Number=i+1, Width=width, Height=height, Paper="pdf"+(i+1)
                };
                // The first error goes to the status bar once. A persistent
                // mark on each affected page distinguishes gaps from blanks.
                string label=item.Result==null ? "Keine Vorschau" : "Unvollständige Vorschau";
                var font=FontResolver.Default.Resolve("Arial",false,false).Data;
                double length=font.Width(label,false);
                double size=Math.Min(13,Math.Min(width/(length+2),height/3));
                double top=item.Result==null ? (height-2*size)/2 : 0;
                scene.Items.Add(new RectItem(0,top,width,2*size,new(1,.93,.78)));
                scene.Items.Add(new LabelItem(label,(width+length*size)/2,top+1.34*size,
                    font,size,new(.29,.16,.03),false,false));
                scenes[i]=scene;
            }
        }
        return scenes;
    }

    static string PartialStatus(PdfCompatibilityReader reader)
    {
        string reason=reader.OpeningNotice?.Reason switch
        {
            "VersionAndRequirements" => "Unbekannte PDF-Version und unerfüllte Anforderungen",
            "Version" => "Unbekannte PDF-Version",
            _ => "Unerfüllte PDF-Anforderungen"
        };
        return $"{reason} · Fehler auf Seite {reader.FirstError!.Page} · Weitere Fehler sind auf den Seiten markiert · Kein Druck oder Export";
    }
}
