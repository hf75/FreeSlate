using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

// A compact, immutable description of changes to uncalibrated ink planes.
// Coordinates are device pixels in the selected, rotated page frame.
internal readonly record struct PdfTrapBand(int Channel,int Left,int Top,int Width,int Height,byte Ink);
internal sealed record PdfTrapLayer(string State,string? Style,IReadOnlyList<PdfTrapBand> Marks);
internal sealed record PdfTrapDrawing(int Page,int Dpi,PdfPageBox Box,string State,string[] Inks,
    IReadOnlyList<PdfTrapLayer> Layers,IReadOnlyDictionary<string,uint> Spots);

public sealed partial class PdfDocument
{
    internal void CheckTrapSource(int page,bool separate)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        if (!separate)
        {
            RequireDocumentChange();
            if (string.CompareOrdinal(Version,"1.3")<0) throw new NotSupportedException("Trapping requires PDF 1.3.");
        }
        if (PageSeparations(page).Count>0)
            throw new InvalidOperationException("Apply trapping to the composite page before preseparation.");
        // Check the previous annotation before calculating a complete
        // replacement. Its appearance never enters the untrapped baseline.
        _=ReadTraps(page);
    }

    void BuildTrapChanges(ObjectPlan plan,PdfTrapDrawing drawing,DateTime utc,CancellationToken token)
    {
        CheckTrapSource(drawing.Page,false);
        var page=FramedPage(drawing.Page,drawing.Box);
        if (page.Page.Number==null || drawing.Layers.Count==0)
            throw new InvalidDataException("A trap update requires a page and at least one network.");
        int budget=1_000_000;
        void Charge()
        {
            token.ThrowIfCancellationRequested();
            if (--budget<0) throw new InvalidDataException("Trap network dependency limit.");
        }
        var annotations=new List<object?>();
        var states=new List<object?>();
        Dict? old=null;
        foreach (var raw in file.Array(page.Page.Get("Annots")))
        {
            Charge();
            if (file.Dictionary(raw) is not { Stream:null } item)
                throw new InvalidDataException("Invalid page annotation.");
            if (file.Name(item.Get("Subtype"))=="TrapNet")
            {
                if (old!=null) throw new InvalidDataException("Several trap annotations on one page.");
                old=item;
                continue;
            }
            annotations.Add(raw);
            var active=file.Resolve(item.Get("AS"));
            if (active is not (null or string)) throw new InvalidDataException("Invalid annotation state.");
            states.Add(active);
        }
        var rect=page.CropBox.Cast<object>().ToArray();
        var reference=file.ReferenceTo(page.Page);
        var scale=72d/drawing.Dpi;
        var matrix=page.Transform.Invert().Then(Matrix.Scale(scale,scale));
        var spotSpaces=new Dictionary<string,object>(StringComparer.Ordinal);
        // Existing Separation definitions keep their exact tint functions.
        if (file.Dictionary(page.Resources?.Get("ColorSpace")) is { } colors)
            foreach (var entry in colors.Values)
            {
                Charge();
                if (entry!=null && file.Array(entry) is { Length:4 } space &&
                    file.Name(space[0])=="Separation" && file.Resolve(space[1]) is string ink)
                    spotSpaces.TryAdd(ink,entry);
            }

        var normal=new Dict();
        foreach (var layer in drawing.Layers)
        {
            Charge();
            normal.Add(layer.State,plan.Add(TrapForm(drawing,layer,rect,matrix,-1,spotSpaces,token)));
        }
        var trap=old?.Number!=null ? plan.Patch(old) : ObjectPlan.Copy(old,"Version","LastModified","AnnotStates","FontFauxing");
        trap["Type"]="Annot";
        trap["Subtype"]="TrapNet";
        trap["Rect"]=rect;
        trap["P"]=reference;
        trap["F"]=68;
        trap["AS"]=drawing.State;
        trap["AP"]=new Dict { ["N"]=normal };
        if (old?.Number!=null)
        {
            trap["Version"]=trap["LastModified"]=trap["AnnotStates"]=trap["FontFauxing"]=null;
            if (old.Get("M")!=null) trap["M"]=InfoStamp(utc);
        }
        if (Version=="2.0") trap["LastModified"]=InfoStamp(utc);
        else
        {
            var refs=new HashSet<Reference>();
            trap["Version"]=TrapDependencies(page,Charge).Where(v=>v is not Reference r || refs.Add(r)).ToArray();
            trap["AnnotStates"]=states.ToArray();
        }
        annotations.Add(old?.Number!=null ? file.ReferenceTo(old) : plan.Add(trap));
        var patch=plan.Patch(page.Page);
        patch["Annots"]=annotations.ToArray();
        if (Version=="2.0" || page.Page.Get("PieceInfo")!=null || page.Page.Get("LastModified")!=null)
            patch["LastModified"]=InfoStamp(utc);
    }

    static object[] SpotAlternate(string ink,uint rgb)
    {
        object[] target={((rgb>>16)&255)/255d,((rgb>>8)&255)/255d,(rgb&255)/255d};
        return ["Separation",ink,"DeviceRGB",new Dict
        {
            ["FunctionType"]=2,["Domain"]=new object[] { 0,1 },["N"]=1,
            ["C0"]=new object[] { 1,1,1 },["C1"]=target
        }];
    }

    // One form per state. Emit only the affected pixels as merged vector
    // rectangles. A Separation colour with overprint leaves other inks alone.
    static Dict TrapForm(PdfTrapDrawing drawing,PdfTrapLayer layer,object[] rect,Matrix matrix,int separated,
        Dictionary<string,object>? spots,CancellationToken token)
    {
        var resources=new Dict();
        var spaces=new Dict();
        var program=new StringBuilder("q ");
        static string Number(double n)=>PdfFile.NumberText(n);
        foreach (var n in new[]{matrix.A,matrix.B,matrix.C,matrix.D,matrix.E,matrix.F})
            program.Append(Number(n)).Append(' ');
        program.Append("cm\n");
        if (separated<0)
        {
            resources["ExtGState"]=new Dict { ["Paint"]=new Dict { ["OP"]=true,["op"]=true,["OPM"]=1 } };
            program.Append("/Paint gs\n");
        }
        int last=-1,previous=-1;
        foreach (var band in layer.Marks)
        {
            token.ThrowIfCancellationRequested();
            if (separated>=0 && separated!=band.Channel) continue;
            if (separated<0 && last!=band.Channel)
            {
                last=band.Channel;
                previous=-1;
                string name=FormattableString.Invariant($"Ink{last}");
                string ink=drawing.Inks[last];
                if (last<4)
                {
                    object[] c1={0,0,0,0};
                    c1[last]=1;
                    spaces[name]=new object[] { "Separation",ink,"DeviceCMYK",new Dict
                    {
                        ["FunctionType"]=2, ["Domain"]=new object[] { 0,1 }, ["N"]=1,
                        ["C0"]=new object[] { 0,0,0,0 }, ["C1"]=c1
                    } };
                }
                else if (spots!=null && spots.TryGetValue(ink,out var existing)) spaces[name]=existing;
                else if (drawing.Spots.TryGetValue(ink,out uint rgb)) spaces[name]=SpotAlternate(ink,rgb);
                else throw new InvalidDataException("Supply an alternate RGB colour for the trapped spot ink "+ink+".");
                program.Append('/').Append(name).Append(" cs\n");
            }
            if (previous!=band.Ink)
            {
                previous=band.Ink;
                if (separated<0) program.Append(Number(previous/255d)).Append(" scn\n");
                else program.Append(Number((255-previous)/255d)).Append(" g\n");
            }
            program.Append(FormattableString.Invariant($"{band.Left} {band.Top} {band.Width} {band.Height} re f\n"));
            if (program.Length>32_000_000) throw new InvalidDataException("Trap appearance size limit.");
        }
        if (spaces.Count!=0) resources["ColorSpace"]=spaces;
        program.Append("Q\n");
        var form=new Dict
        {
            ["Type"]="XObject", ["Subtype"]="Form", ["BBox"]=rect, ["Resources"]=resources,
            ["PCM"]="DeviceCMYK", ["Filter"]="FlateDecode",
            Stream=PdfFile.Deflated(Encoding.ASCII.GetBytes(program.ToString()))
        };
        // The job ticket is external. No TrapRegions pointer belongs here.
        if (drawing.Inks.Length>4) form["SeparationColorNames"]=drawing.Inks.Skip(4).Cast<object>().ToArray();
        if (!string.IsNullOrEmpty(layer.Style)) form["TrapStyles"]=PdfFile.TextBytes(layer.Style);
        return form;
    }
}
