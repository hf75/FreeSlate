namespace FreeSlate;

/// <summary>One already measured child in reading order. Intrinsic sizes
/// use the enclosing progression axes. For text, Baseline is the distance
/// from the before edge of the unshifted run to the baseline.</summary>
public sealed record PdfStructureRun(PdfStructureStyle Style,PdfStructureSize Intrinsic,
    double? FontSize=null,double? Baseline=null)
{
    /// <summary>Optional increasing inline advances inside this run at
    /// which the producer permits a line break after shaping.</summary>
    public IReadOnlyList<double>? BreakOffsets { get; init; }

    /// <summary>Force a line break immediately after the final fragment.</summary>
    public bool EndLine { get; init; }

    /// <summary>For a side illustration, distance from the nominal
    /// start of the float to the adjacent line's text baseline. If no
    /// baseline is available, retain the intrinsic after edge.</summary>
    public double? FloatBaseline { get; init; }
}

/// <summary>Layout within one reference area. Boxes retain the input
/// order even when their physical positions follow a different axis.</summary>
public sealed record PdfStructureLayout(IReadOnlyList<PdfStructureBox> Boxes,double BlockSize,double? Baseline);

public sealed partial class PdfStructureStyle
{
    /// <summary>Stack measured blocks. Consecutive floats at the same
    /// edge are placed serially. Before floats precede the normal flow.</summary>
    public PdfStructureLayout Stack(PdfViewBox area,IReadOnlyList<PdfStructureRun> blocks)
    {
        if (!area.Valid) throw new ArgumentOutOfRangeException(nameof(area));
        var mode = WritingMode;
        double extent = mode.InlineSize(area);
        var boxes = new PdfStructureBox[blocks.Count];
        if (blocks.Count==0) return new(boxes,0,null);
        bool onlyBefore=blocks.All(b=>b.Style.Placement=="Before");
        int last = -1;
        double cursor = 0, trailing = 0;
        bool first = true;
        for (int i=0;i<blocks.Count;i++)
        {
            var block = blocks[i];
            var style = block.Style;
            if (style.Placement != "Before")
            {
                if (!style.IsFloat) last=i;
                continue;
            }
            double height = style.Measure(block.Intrinsic).Block;
            if (!first) cursor += Math.Max(trailing,style.Number("SpaceBefore"));
            boxes[i] = style.Rectangles(mode,area,0,cursor,new(extent,height),first,onlyBefore && i==blocks.Count-1);
            cursor += height;
            trailing = style.Number("SpaceAfter");
            first = false;
        }
        double startBottom=0, endBottom=0, startInset=0, endInset=0;
        bool hasFloats = false;
        for (int i=0;i<blocks.Count;i++)
        {
            var block = blocks[i];
            var style = block.Style;
            if (style.Placement=="Before") continue;
            var size = style.Measure(block.Intrinsic);
            double blockStart = cursor+(first ? 0 : Math.Max(trailing,style.Number("SpaceBefore")));
            if (style.Placement is "Start" or "End")
            {
                bool near = style.Placement=="Start";
                hasFloats = true;
                double before = Math.Max(blockStart,near ? startBottom : endBottom);
                double indent = style.Number(near ? "StartIndent" : "EndIndent");
                if (before < (near ? endBottom : startBottom) &&
                    indent+size.Inline+(near ? endInset : startInset)>extent)
                    before=near ? endBottom : startBottom;
                double offset = near ? indent : extent-indent-size.Inline;
                before+=FloatOffset(block,size);
                bool final=i==blocks.Count-1;
                boxes[i] = style.Rectangles(mode,area,offset,before,size,first,final);
                double bottom = before+size.Block+(final ? 0 : style.Number("SpaceAfter"));
                if (near) (startBottom,startInset)=(bottom,indent+size.Inline);
                else (endBottom,endInset)=(bottom,indent+size.Inline);
                continue;
            }
            double start = style.Placement=="Block" ? style.Number("StartIndent") : 0;
            double end = style.Placement=="Block" ? style.Number("EndIndent") : 0;
            if (blockStart < startBottom && blockStart < endBottom && startInset+endInset>=extent)
                blockStart = Math.Min(startBottom,endBottom);
            if (blockStart < startBottom) start = Math.Max(start,startInset);
            if (blockStart < endBottom) end = Math.Max(end,endInset);
            double available = Math.Max(0,extent-start-end);
            if (size.Inline==0 && !style.IsIllustration && style.Element.Role!="Table")
                size = size with { Inline=available };
            if (IsCell) start += Value("InlineAlign") switch
            {
                "Center" => (available-size.Inline)/2, "End" => available-size.Inline, _ => 0
            };
            boxes[i] = style.Rectangles(mode,area,start,blockStart,size,first,i==last);
            cursor = blockStart+size.Block;
            trailing = style.Number("SpaceAfter");
            first = false;
        }
        double used=Math.Max(cursor,Math.Max(startBottom,endBottom));
        if (IsCell && !hasFloats && !blocks.Any(b => b.Style.IsFloat))
        {
            double remaining=Math.Max(0,mode.BlockSize(area)-used);
            for (int i=0;i<blocks.Count;i++)
            {
                double offset=Value("BlockAlign") switch
                {
                    "After" => remaining, "Middle" => remaining/2,
                    "Justify" when blocks.Count>1 => remaining*i/(blocks.Count-1), _ => 0
                };
                if (offset==0) continue;
                if (mode.Before is "Right" or "Bottom") offset=-offset;
                PdfViewBox Move(PdfViewBox box) => mode.Vertical ? box with { Left=box.Left+offset } :
                    box with { Top=box.Top+offset };
                var b=boxes[i];
                boxes[i]=new(Move(b.Content),Move(b.Allocation),Move(b.Background));
            }
        }
        return new(boxes,used,null);
    }

    /// <summary>Lay out one line of shaped runs or atomic illustrations.
    /// The caller selects line breaks and passes the advances after text
    /// shaping. Positive baseline shifts move towards the before edge.</summary>
    public PdfStructureLayout Line(PdfViewBox area,IReadOnlyList<PdfStructureRun> runs,bool first=true,bool last=true)
        => LineCore(area,runs,first,last,false);

    double FloatOffset(PdfStructureRun run,PdfStructureSize size)
    {
        double shift=run.Style.BaselineShift-BaselineShift;
        if (!run.Style.IsIllustration || run.FloatBaseline is not double baseline) return -shift;
        if (!double.IsFinite(baseline)) throw new ArgumentOutOfRangeException(nameof(run));
        return baseline-size.Block-shift;
    }

    (PdfStructureSize Size,double Rise,double Extent) InlineMetrics(PdfStructureRun run,bool measuredWidths)
    {
        var style = run.Style;
        var size = measuredWidths ? run.Intrinsic : style.Measure(run.Intrinsic);
        double shift = style.BaselineShift-BaselineShift;
        bool text = run.FontSize.HasValue;
        if (run.FontSize is double fontSize)
        {
            // Add a shift only once. Normal grows to accommodate
            // raised and lowered text. Auto retains its original strut.
            double line=style.Value("LineHeight") is double n ? n : 1.2*fontSize;
            if (!(line>=0 && double.IsFinite(line))) throw new ArgumentOutOfRangeException(nameof(run));
            size = size with {Block=line};
        }
        double baseDistance = run.Baseline ?? (text ? size.Block*.8 : size.Block);
        double extent = text && style.Value("LineHeight") is "Auto" ? baseDistance : baseDistance+shift;
        return (size,baseDistance+shift,extent);
    }

    PdfStructureLayout LineCore(PdfViewBox area,IReadOnlyList<PdfStructureRun> runs,bool first,bool last,bool measuredWidths)
    {
        if (!area.Valid) throw new ArgumentOutOfRangeException(nameof(area));
        var mode = WritingMode;
        double indent = first ? FirstLineIndent : 0;
        double used = indent, above = 0, below = 0;
        bool mixed=runs.Any(run=>!run.FontSize.HasValue);
        var measured = new (PdfStructureSize Size,double Rise)[runs.Count];
        for (int i=0;i<runs.Count;i++)
        {
            var (size,rise,_)=InlineMetrics(runs[i],measuredWidths);
            if (mixed)
            {
                // Auto leaves the text run at its original height. The mixed
                // line still encloses its shifted edges (14.8.5.4.5).
                above = Math.Max(above,rise);
                below = Math.Max(below,size.Block-rise);
            }
            else
            {
                // In a text-only line Normal reserves the unshifted
                // strut too. Numeric and Auto struts stay fixed even
                // though the glyph baseline moves.
                var style=runs[i].Style;
                double shift=style.BaselineShift-BaselineShift;
                double anchor=rise-shift;
                bool normal=style.Value("LineHeight") is "Normal";
                above=Math.Max(above,anchor+(normal ? Math.Max(0,shift) : 0));
                below=Math.Max(below,size.Block-anchor+(normal ? Math.Max(0,-shift) : 0));
            }
            measured[i]=(size,rise);
            used += size.Inline;
        }
        string? align = Value(IsCell ? "InlineAlign" : "TextAlign") as string;
        double spare = mode.InlineSize(area)-used;
        double start = indent+(align switch { "Center" => spare/2, "End" => spare, _ => 0 });
        double gap = !last && align=="Justify" && runs.Count>1 ? Math.Max(0,spare)/(runs.Count-1) : 0;
        var boxes=new PdfStructureBox[runs.Count];
        for (int i=0;i<runs.Count;i++)
        {
            var (size,rise)=measured[i];
            boxes[i]=runs[i].Style.Rectangles(mode,area,start,above-rise,size,true,true);
            start+=size.Inline+gap;
        }
        return new(boxes,above+below,above);
    }
}
