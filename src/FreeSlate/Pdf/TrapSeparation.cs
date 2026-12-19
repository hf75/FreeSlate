using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // One finished composite input produces a new group of monochrome pages.
    // The trap forms below derive from differences calculated on the full
    // colour vector, before individual sheets lose the other components.
    internal static void WriteSeparatedPlanes(Stream output,PdfTrapDrawing drawing,double width,double height,
        int columns,int rows,IReadOnlyList<byte[]> planes,string edition,bool compress,CancellationToken token)
    {
        if (edition is not ("1.7" or "2.0")) throw new ArgumentOutOfRangeException(nameof(edition));
        ArgumentNullException.ThrowIfNull(output);
        if (!output.CanWrite || output.CanSeek && (output.Length!=0 || output.Position!=0))
            throw new ArgumentException("Expected an empty writable output stream.",nameof(output));
        token.ThrowIfCancellationRequested();
        var objects=new ObjectPlan(1);
        var directory=new Dict { ["Type"]="Pages",["Count"]=planes.Count };
        var tree=objects.Add(directory);
        var root=objects.Add(new Dict { ["Type"]="Catalog",["Pages"]=tree });
        object[] box={0,0,width,height};
        object[] pages=new object[planes.Count];
        var group=objects.Add(pages);
        directory["Kids"]=pages;
        double scale=72d/drawing.Dpi;
        double w=columns*scale,h=rows*scale;
        var matrix=new Matrix(scale,0,0,-scale,0,height);
        string program=FormattableString.Invariant($"q {w:0.########} 0 0 {h:0.########} 0 {height-h:0.########} cm /Plane Do Q\n");
        for (int i=0;i<planes.Count;i++)
        {
            token.ThrowIfCancellationRequested();
            string ink=drawing.Inks[i];
            var gray=new byte[planes[i].Length];
            for (int p=0;p<gray.Length;p++) gray[p]=(byte)(255-planes[i][p]);
            var image=objects.Add(new Dict
            {
                ["Type"]="XObject",["Subtype"]="Image",["ColorSpace"]="DeviceGray",["Width"]=columns,["Height"]=rows,
                ["BitsPerComponent"]=8,["Filter"]="FlateDecode",Stream=PdfFile.Deflated(gray)
            });
            var resources=new Dict { ["XObject"]=new Dict { ["Plane"]=image } };
            if (edition=="1.7") resources["ProcSet"]=new object[] { "PDF","ImageB" };
            var content=objects.Add(new Dict { Stream=Encoding.ASCII.GetBytes(program) });
            var info=new Dict { ["DeviceColorant"]=ink, ["Pages"]=group };
            if (i>=4 && drawing.Spots.TryGetValue(ink,out uint rgb)) info["ColorSpace"]=SpotAlternate(ink,rgb);
            var page=new Dict
            {
                ["Type"]="Page",["Parent"]=tree,["MediaBox"]=box,
                ["SeparationInfo"]=info,["Resources"]=resources,["Contents"]=content
            };
            pages[i]=objects.Add(page);
            if (drawing.Layers.Count==0) continue;
            var normal=new Dict();
            foreach (var layer in drawing.Layers)
                normal.Add(layer.State,objects.Add(TrapForm(drawing,layer,box,matrix,i,null,token)));
            var trap=new Dict
            {
                ["Type"]="Annot",["Subtype"]="TrapNet",["P"]=pages[i],["Rect"]=box,
                ["F"]=68,["AS"]=drawing.State,["AP"]=new Dict { ["N"]=normal },
                // Every separated page has a new content stream and image.
                // Neither the old Version list nor its annotation states apply.
                ["Version"]=new object[] { content,image },["AnnotStates"]=Array.Empty<object>()
            };
            page["Annots"]=new object[] { objects.Add(trap) };
        }
        var packing=compress ? new ObjectStreamWriter(objects,token) : null;
        WriteStandalone(output,objects,root,edition,packing,token);
    }
}
