namespace FreeSlate;

public sealed partial record PdfStructureElement
{
    // A NonStruct wrapper has no role in the interlinear sequence. Its
    // descendants still participate in their original reading order.
    internal IEnumerable<PdfStructureElement> InterlinearParts()
    {
        var path=new Stack<(PdfStructureElement Element,int Start)>();
        path.Push((this,0));
        while (path.TryPop(out var entry))
        {
            var children=entry.Element.Children;
            for (int i=entry.Start;i<children.Count;i++)
            {
                var child=children[i];
                if (child.MarkedContentId!=null || child.ObjectReference!=null ||
                    child is { IsStandard:true, Role:"Private" }) continue;
                if (child is { IsStandard:true, Role:"NonStruct" })
                {
                    path.Push((entry.Element,i+1));
                    path.Push((child,0));
                    break;
                }
                yield return child;
            }
        }
    }
}

/// <summary>One input run in an inline warichu. Line is zero or one
/// for WT. Surrounding WP punctuation shares the outer baseline.</summary>
public sealed record PdfStructureWarichuFragment(int Index,string Role,int? Line,PdfViewBox Bounds);

/// <summary>Measured WP, WT, WP assembly. BreakAfter counts the shaped
/// WT runs assigned to the first of its two lines.</summary>
public sealed record PdfStructureWarichuLayout(PdfStructureSize Size,double Baseline,int BreakAfter,
    IReadOnlyList<PdfStructureWarichuFragment> Fragments,bool Overset)
{
    public PdfStructureRun AsRun(PdfStructureStyle style)=>new(style,Size,Baseline:Baseline);
}

public sealed partial class PdfStructureStyle
{
    PdfStructureStyle InterlinearComponent(PdfStructureStyle style,ref int remaining)
    {
        PdfStructureStyle? part=null;
        for (PdfStructureStyle? node=style;node!=this;node=node.Parent)
        {
            if (node==null) throw new ArgumentException("Run does not belong to this assembly.");
            if (--remaining<0) throw new InvalidDataException("Interlinear layout limit.");
            if (node.Element is not { IsStandard:true, Role:"NonStruct" }) part=node;
        }
        return part ?? throw new ArgumentException("Expected a run inside an interlinear component.");
    }

    /// <summary>Place one inline warichu in the logical writing direction.
    /// The caller shapes both WP marks and supplies at least two WT runs.
    /// Keep inseparable clusters together. Each boundary between WT runs
    /// is an allowed split. A supplied split takes precedence over balancing.</summary>
    public PdfStructureWarichuLayout Warichu(PdfViewBox area,IReadOnlyList<PdfStructureRun> contents,
        int? breakAfter=null)
    {
        ArgumentNullException.ThrowIfNull(contents);
        if (!area.Valid) throw new ArgumentOutOfRangeException(nameof(area));
        if (Element is not { IsStandard:true, Role:"Warichu" })
            throw new InvalidOperationException("Warichu assembly expected.");
        var parts=Element.InterlinearParts().Take(4).ToArray();
        if (parts is not [{IsStandard:true,Role:"WP"},{IsStandard:true,Role:"WT"},{IsStandard:true,Role:"WP"}])
            throw new InvalidOperationException("Expected WP, WT and WP in structural order.");
        if (contents.Count is <4 or >1_000_000) throw new ArgumentOutOfRangeException(nameof(contents));
        var units=new (PdfStructureSize Size,double Rise,double Extent)[contents.Count];
        int remaining=4_000_000,component=-1;
        int[] start=new int[3];
        for (int i=0;i<contents.Count;i++)
        {
            var run=contents[i];
            ArgumentNullException.ThrowIfNull(run);
            if (run.BreakOffsets is { Count:>0 } || run.EndLine && i!=contents.Count-1)
                throw new ArgumentException("Supply complete warichu runs at legal split boundaries.");
            var part=InterlinearComponent(run.Style,ref remaining).Element;
            if (component<0 || !ReferenceEquals(part,parts[component]))
            {
                if (++component>=parts.Length || !ReferenceEquals(part,parts[component]))
                    throw new ArgumentException("Warichu run order differs from structural order.");
                start[component]=i;
            }
            units[i]=InlineMetrics(run,false);
        }

        int count=start[2]-start[1];
        if (component!=2 || count<2)
            throw new ArgumentException("Both punctuation marks and a legal WT split are required.");
        int cut=breakAfter ?? 1;
        if (cut<1 || cut>=count) throw new ArgumentOutOfRangeException(nameof(breakAfter));
        if (breakAfter==null)
        {
            double total=Track(start[1],start[2]).Width;
            double first=0,best=double.PositiveInfinity;
            for (int i=1;i<count;i++)
            {
                first+=units[start[1]+i-1].Size.Inline;
                double imbalance=Math.Abs(total/2-first);
                if (imbalance<best) (best,cut)=(imbalance,i);
            }
        }
        var opening=Track(0,start[1]);
        var closing=Track(start[2],contents.Count);
        var upper=Track(start[1],start[1]+cut);
        var lower=Track(start[1]+cut,start[2]);
        double text=Math.Max(upper.Width,lower.Width);
        double width=opening.Width+text+closing.Width;
        double above=Math.Max(opening.Above,closing.Above);
        double outer=above+Math.Max(opening.Below,closing.Below);
        double middle=upper.Height+lower.Height;
        double height=Math.Max(outer,middle);
        double baseline=(height-outer)/2+above;
        if (!double.IsFinite(width+height+baseline)) throw new ArgumentException("Invalid warichu measurements.");

        var placed=new List<PdfStructureWarichuFragment>(contents.Count);
        Place(opening,0,baseline,null);
        double before=(height-middle)/2;
        Place(upper,opening.Width+(text-upper.Width)/2,before+upper.Above,0);
        Place(lower,opening.Width+(text-lower.Width)/2,before+upper.Height+lower.Above,1);
        Place(closing,opening.Width+text,baseline,null);
        return new(new(width,height),baseline,cut,placed.AsReadOnly(),
            width>WritingMode.InlineSize(area) || height>WritingMode.BlockSize(area));

        RubyTrack Track(int first,int end)=>InterlinearTrack(contents[first].Style,first,end,units);

        void Place(RubyTrack track,double offset,double rowBaseline,int? line)
        {
            for (int i=track.Start;i<track.End;i++)
            {
                var (size,rise,_)=units[i];
                var rectangle=WritingMode.Rectangle(area,offset,rowBaseline-rise,size.Inline,size.Block);
                placed.Add(new(i,line==null ? "WP" : "WT",line,rectangle));
                offset+=size.Inline;
            }
        }
    }
}
