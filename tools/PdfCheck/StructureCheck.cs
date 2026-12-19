using System.Text.Json;
using FreeSlate;
using FreeSlate.Skia;

internal static class StructureCheck
{
    sealed record Run(int Object,double Inline,double Block,double? FontSize=null,double? Baseline=null,
        double[]? BreakOffsets=null,bool EndLine=false,PdfStructureGraphic[]? Graphics=null,double? FloatBaseline=null);
    sealed record Options(PdfViewBox? Area=null,string? Format=null,int[]? Objects=null,
        int? Parent=null,Run[]? Runs=null,bool First=true,bool Last=true,string[]? Attributes=null,
        bool Reflow=false,PdfViewBox[]? Areas=null,PdfStructurePaintState? Paint=null,
        bool Ruby=false,int? WarichuBreakAfter=null,PdfStructureGlyphMetrics? Glyph=null,double GlyphBaseline=0,int? MeasureBoundsDpi=null,
        bool Warichu=false);

    static readonly string[] DefaultKeys = ("WritingMode Placement Color BackgroundColor StartIndent EndIndent " +
        "TextIndent SpaceBefore SpaceAfter TextAlign BlockAlign InlineAlign TextPosition LineHeight BBox Width Height " +
        "TextDecorationType TextDecorationColor TextDecorationThickness RubyPosition RubyAlign GlyphOrientationVertical " +
        "ColumnCount ListNumbering ContinuedList ContinuedFrom RowSpan ColSpan Scope Headers Summary Short Type Subtype").Split(' ');

    internal static int Layout(PdfDocument doc,string? options)
    {
        try { return MeasureLayout(doc,options); }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or InvalidDataException or
            IOException or NotSupportedException or UnauthorizedAccessException or KeyNotFoundException or JsonException)
        {
            Console.Error.WriteLine(ex.Message);
            return 2;
        }
    }

    static int MeasureLayout(PdfDocument doc,string? options)
    {
        var input=options==null ? new Options() :
            JsonSerializer.Deserialize<Options>(File.ReadAllBytes(options)) ?? throw new InvalidDataException("Missing layout request.");
        if ((input.Ruby || input.Warichu) && (input.Parent==null || input.Runs==null))
            throw new ArgumentException("Expected an interlinear parent and shaped runs.");
        var area=input.Area ?? new PdfViewBox(0,0,612,792);
        var selected=input.Objects?.ToHashSet();
        if (input.MeasureBoundsDpi!=null && selected is not { Count:>0 and <=16 })
            throw new ArgumentException("Select between one and sixteen structures for bounds measurement.");
        var measurements=input.Runs?.GroupBy(r=>r.Object).ToDictionary(g=>g.Key,g=>g.First());
        PdfStructureSize Intrinsic(Run run,PdfWritingMode mode) => run.Graphics==null ?
            new(run.Inline,run.Block) : PdfStructureGraphic.Extent(run.Graphics,mode);
        var keys=input.Attributes ?? DefaultKeys;
        var styles=new Dictionary<int,PdfStructureStyle>();
        var output=new List<object>();
        long budget=2_000_000;
        foreach (var style in doc.StructureStyles(input.Format))
        {
            var node=style.Element;
            if (node.ObjectNumber is int id && !style.IsContent) styles[id]=style;
            if (selected!=null && (node.ObjectNumber is not int n || !selected.Contains(n))) continue;
            if ((budget-=keys.Length+1)<0) throw new InvalidDataException("Select fewer structure elements or attributes.");
            var columns=style.Columns(area);
            if ((budget-=columns.Count)<0) throw new InvalidDataException("Column output limit.");
            int[] Orientation(bool full,bool alternate)
            {
                var (angle,vertical)=style.GlyphOrientation(full,alternate);
                return [angle,vertical ? 1 : 0];
            }
            var table=node.Role=="Table" && style.Category=="Block" && node.Namespace is
                "http://iso.org/pdf/ssn" or "http://iso.org/pdf2/ssn" ? style.Table() : null;
            PdfStructureSize Measure(PdfStructureElement e) => e.ObjectNumber is int key &&
                measurements?.GetValueOrDefault(key) is Run run ? Intrinsic(run,style.WritingMode) : default;
            var geometry=table?.Geometry(area,Measure);
            var fragments=input.Reflow && input.Areas!=null ? table?.Paginate(input.Areas,Measure) : null;
            output.Add(new
            {
                node.ObjectNumber, node.Role, node.IdHex, node.MarkedContentId, style.Depth,
                style.Category, style.Placement, style.WritingMode, style.BaselineShift, style.IsFloat,
                MeasuredBounds=input.MeasureBoundsDpi is int dpi && !style.IsContent && node.ObjectNumber is int objectId ?
                    PdfStructureCoverage.Propose(doc,objectId,dpi) : null,
                Values=keys.ToDictionary(key=>key,key=>style.Value(key)),
                Sources=keys.Where(key=>style.Source(key)!=null).ToDictionary(key=>key,key=>
                {
                    var item=style.Source(key)!;
                    return new { item.Owner, item.Namespace, item.ClassName, item.Revision };
                }),
                Table=table, Grid=geometry?.Cells, GridSize=geometry?.Intrinsic, Fragments=fragments, Columns=columns, Edges=style.Borders(), Size=geometry?.Size ?? style.Measure(Measure(node)),
                Glyph=input.Glyph is { } glyph ? style.Glyph(area,glyph,input.GlyphBaseline) : (PdfStructureGlyphPlacement?)null,
                Orientation=new { Narrow=Orientation(false,false), Full=Orientation(true,false), Alternate=Orientation(true,true) }
            });
        }
        PdfStructureLayout? stack=null, line=null;
        PdfStructureReflow? flow=null;
        PdfStructurePainting? drawing=null;
        PdfStructureRubyLayout? ruby=null;
        PdfStructureWarichuLayout? warichu=null;
        if (input.Parent is int parent && input.Runs is { } runs)
        {
            var measures=runs.Select(r=>new PdfStructureRun(styles[r.Object],Intrinsic(r,styles[parent].WritingMode),r.FontSize,r.Baseline)
                { BreakOffsets=r.BreakOffsets, EndLine=r.EndLine, FloatBaseline=r.FloatBaseline }).ToArray();
            if (input.Warichu)
            {
                if (input.Ruby) throw new ArgumentException("Select one interlinear assembly.");
                warichu=styles[parent].Warichu(area,measures,input.WarichuBreakAfter);
                measures=[warichu.AsRun(styles[parent])];
            }
            else if (input.Ruby)
            {
                ruby=styles[parent].Ruby(area,measures,input.First,input.Last,input.WarichuBreakAfter);
                measures=[ruby.AsRun(styles[parent])];
            }
            if (input.Reflow) flow=input.Areas==null ? styles[parent].Reflow(area,measures) :
                styles[parent].Reflow(input.Areas,measures);
            stack=styles[parent].Stack(area,measures);
            line=styles[parent].Line(area,measures,input.First,input.Last);
            if (input.Paint!=null) drawing=styles[parent].Paint(area,input.Paint,line,measures);
        }
        Console.WriteLine(JsonSerializer.Serialize(new { Elements=output, Stack=stack, Line=line, Flow=flow, Lists=doc.StructureLists(input.Format),
            Ruby=ruby, Warichu=warichu, Drawing=drawing, Svg=drawing?.ToSvg(area) }));
        return 0;
    }
}
