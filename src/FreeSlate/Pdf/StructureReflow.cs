namespace FreeSlate;

/// <summary>A run or fragment in one reference area. Run, area and line
/// indices are zero-based. Offset is the shaped advance from the run's
/// start. Baseline is a distance from the reference area's before edge.</summary>
public sealed record PdfStructurePlacement(int Run,int Area,int? Line,double Offset,double? Baseline,
    PdfStructureBox Box);

/// <summary>Placements retain source order. BlockSizes includes the space
/// used in each area. Overset indicates an unsplittable item or lines that
/// extended beyond the final area. The remaining placements are retained.</summary>
public sealed record PdfStructureReflow(IReadOnlyList<PdfStructurePlacement> Items,
    IReadOnlyList<double> BlockSizes,bool Overset);

public sealed partial class PdfStructureStyle
{
    /// <summary>Pack measured children into the columns of one area.</summary>
    public PdfStructureReflow Reflow(PdfViewBox area,IReadOnlyList<PdfStructureRun> runs) =>
        Reflow(Columns(area),runs);

    /// <summary>Pack inline children and direct text into lines among
    /// atomic blocks. Supply the reference areas in reading order. Breaks
    /// within a run come from the caller's language and shaping data.</summary>
    public PdfStructureReflow Reflow(IReadOnlyList<PdfViewBox> areas,IReadOnlyList<PdfStructureRun> runs)
    {
        ArgumentNullException.ThrowIfNull(areas);
        ArgumentNullException.ThrowIfNull(runs);
        if (areas.Count is <1 or >65536 || areas.Any(a=>!a.Valid))
            throw new ArgumentOutOfRangeException(nameof(areas));
        const int limit=1_000_000;
        if (runs.Count>limit) throw new InvalidDataException("Structure layout limit.");
        static bool InlineBlock(PdfStructureStyle style) => !style.Modern && !style.IsFloat &&
            style.Category=="Block" && style.Parent?.IsInline==true;
        bool Inline(int i) => runs[i].Style.IsInline || InlineBlock(runs[i].Style) ||
            runs[i].Style==this && runs[i].FontSize!=null;
        var sizes=new PdfStructureSize[runs.Count];
        int capacity=runs.Count;
        double[]? rubyWidths=null;
        for (int i=0;i<runs.Count;i++)
        {
            var run=runs[i];
            sizes[i]=run.Style.Measure(run.Intrinsic);
            if (!Inline(i) && (run.EndLine || run.BreakOffsets is { Count:>0 }))
                throw new ArgumentException("Only inline runs can declare line breaks.",nameof(runs));
            if (run.Style.RubyAssembly is { } ruby)
            {
                if (run.BreakOffsets is { Count:>0 } || run.EndLine && i+1<runs.Count && runs[i+1].Style.RubyAssembly==ruby)
                    throw new ArgumentException("A ruby assembly occupies one line.",nameof(runs));
                rubyWidths ??= new double[runs.Count];
            }
            if ((InlineBlock(run.Style) || run.Style.IsIllustration && !run.Style.Modern) && run.BreakOffsets is { Count:>0 })
                throw new ArgumentException("PDF 1.7 illustrations and inline blocks are atomic items.",nameof(runs));
            if (run.BreakOffsets is not { } stops) continue;
            if (stops.Count>limit-capacity) throw new InvalidDataException("Structure layout limit.");
            capacity+=stops.Count;
            double prior=0;
            foreach (double stop in stops)
            {
                if (!(prior<stop && stop<sizes[i].Inline))
                    throw new ArgumentOutOfRangeException(nameof(runs),"Expected increasing break advances inside a run.");
                prior=stop;
            }
        }

        // Match Stack's placement of Before floats. Keep source indices
        // for selection and the mapping back to the structure tree.
        var order=new int[runs.Count];
        int position=0;
        for (int i=0;i<runs.Count;i++)
            if (runs[i].Style.Placement=="Before") order[position++]=i;
        bool reordered=position>0;
        for (int i=0;i<runs.Count;i++)
            if (runs[i].Style.Placement!="Before") order[position++]=i;
        if (rubyWidths!=null)
            for (int n=order.Length-1;n>=0;n--)
                if (runs[order[n]].Style.RubyAssembly is { } ruby)
                    rubyWidths[n]=sizes[order[n]].Inline+(n+1<order.Length && runs[order[n+1]].Style.RubyAssembly==ruby ?
                        rubyWidths[n+1] : 0);
        var output=new List<PdfStructurePlacement>(runs.Count);
        var used=new double[areas.Count];
        var mode=WritingMode;
        int area=0, line=0, current=0, remainingWork=4*limit;
        (int Index,double Start,double Before,PdfStructureSize Size,bool First)? lastBlock=null;
        double cursor=0, after=0, offset=0, nearBottom=0, farBottom=0, nearWidth=0, farWidth=0;
        bool first=true, overset=false;

        void EndArea()
        {
            if (lastBlock is not { } last) return;
            var tail=output[last.Index];
            // SpaceAfter at the end of a reference area is suppressed.
            var box=runs[tail.Run].Style.Rectangles(mode,areas[area],last.Start,last.Before,last.Size,last.First,true);
            output[last.Index]=tail with { Box=box };
        }
        bool Carry(double end)
        {
            if (end<=mode.BlockSize(areas[area])) return false;
            // Each occupied area advances at most once. An atomic run
            // taller than an empty area is allowed to overflow it.
            if (used[area]==0 || area+1>=areas.Count)
            {
                overset=true;
                return false;
            }
            EndArea();
            area++;
            first=true;
            lastBlock=null;
            cursor=after=nearBottom=farBottom=nearWidth=farWidth=0;
            return true;
        }

        while (current<order.Length)
        {
            var region=areas[area];
            double width=mode.InlineSize(region);
            int i=order[current];
            var style=runs[i].Style;
            bool inline=Inline(i);
            double before=cursor+(first ? 0 : Math.Max(after,inline ? 0 : style.Number("SpaceBefore")));
            var size=sizes[i];
            bool start=style.Placement=="Start";
            if (!inline && (start || style.Placement=="End"))
            {
                before=Math.Max(before,start ? nearBottom : farBottom);
                double indent=style.Number(start ? "StartIndent" : "EndIndent");
                if (before<(start ? farBottom : nearBottom) &&
                    indent+size.Inline+(start ? farWidth : nearWidth)>width)
                    before=start ? farBottom : nearBottom;
                before+=FloatOffset(runs[i],size);
                double bottom=before+size.Block;
                if (Carry(bottom)) continue;
                if (size.Inline+indent>width) overset=true;
                double inset=start ? indent : width-indent-size.Inline;
                bool final=current==order.Length-1;
                output.Add(new(i,area,null,0,null,style.Rectangles(mode,region,inset,before,size,first,final)));
                if (!final) bottom+=style.Number("SpaceAfter");
                if (start) (nearBottom,nearWidth)=(bottom,indent+size.Inline);
                else (farBottom,farWidth)=(bottom,indent+size.Inline);
                used[area]=Math.Max(used[area],bottom);
                current++;
                continue;
            }

            // Advance past side floats that leave no room. A line which
            // cannot place its first word also tries the next free band.
            double left=before<nearBottom ? nearWidth : 0, right=before<farBottom ? farWidth : 0;
            double clear=Math.Min(left>0 ? nearBottom : double.PositiveInfinity,right>0 ? farBottom : double.PositiveInfinity);
            if (left+right>=width && double.IsFinite(clear))
            {
                cursor=clear;
                after=0;
                continue;
            }
            if (!inline)
            {
                if (Carry(before+size.Block)) continue;
                if (style.Placement=="Block")
                {
                    left=left>0 ? Math.Max(left,style.Number("StartIndent")) : style.Number("StartIndent");
                    right=right>0 ? Math.Max(right,style.Number("EndIndent")) : style.Number("EndIndent");
                }
                double available=Math.Max(0,width-left-right);
                if (style.Placement=="Before" || size.Inline==0 && !style.IsIllustration && style.Element.Role!="Table")
                    size=size with { Inline=available };
                if (size.Inline>available) overset=true;
                lastBlock=(output.Count,left,before,size,first);
                output.Add(new(i,area,null,0,null,style.Rectangles(mode,region,left,before,size,first,false)));
                cursor=before+size.Block;
                after=style.Number("SpaceAfter");
                used[area]=Math.Max(used[area],cursor);
                first=false;
                current++;
                continue;
            }

            int next=current;
            double from=offset, availableInline=width-left-right;
            double spare=availableInline-(line==0 ? FirstLineIndent : 0);
            var parts=new List<PdfStructureRun>();
            var sources=new List<(int Index,double Start)>();
            while (next<order.Length && Inline(order[next]))
            {
                if (--remainingWork<0) throw new InvalidDataException("Structure line packing limit.");
                int index=order[next];
                var child=runs[index];
                var intrinsic=sizes[index];
                double end=intrinsic.Inline;
                if (child.Style.RubyAssembly is { } ruby)
                {
                    bool begins=next==current || runs[order[next-1]].Style.RubyAssembly!=ruby;
                    if (begins && rubyWidths![next]>spare && (parts.Count>0 || double.IsFinite(clear))) break;
                }
                else if (end-from>spare)
                {
                    var breaks=child.BreakOffsets;
                    int lo=0, hi=breaks?.Count ?? 0;
                    while (lo<hi)
                    {
                        int mid=(lo+hi)/2;
                        if (breaks![mid]-from<=Math.Max(0,spare)) lo=mid+1;
                        else hi=mid;
                    }
                    if (lo>0 && breaks![lo-1]>from) end=breaks[lo-1];
                    else if (parts.Count>0 || double.IsFinite(clear)) break;
                    else if (breaks!=null && lo<breaks.Count) end=breaks[lo];
                }
                sources.Add((index,from));
                parts.Add(child with { Intrinsic=intrinsic with { Inline=end-from } });
                spare-=end-from;
                if (end<intrinsic.Inline) { from=end; break; }
                from=0;
                next++;
                if (child.EndLine) break;
            }
            if (parts.Count==0)
            {
                cursor=clear;
                after=0;
                continue;
            }
            bool last=next==order.Length || !Inline(order[next]) || from==0 && parts[^1].EndLine;
            var band=mode.Rectangle(region,left,before,availableInline,mode.BlockSize(region));
            var layout=LineCore(band,parts,line==0,last,true);
            if (Carry(before+layout.BlockSize)) continue;
            if (spare<0) overset=true;
            for (int p=0;p<parts.Count;p++)
                output.Add(new(sources[p].Index,area,line,sources[p].Start,before+layout.Baseline,layout.Boxes[p]));
            line++;
            lastBlock=null;
            cursor=before+layout.BlockSize;
            used[area]=Math.Max(used[area],cursor);
            first=false;
            after=0;
            current=next;
            offset=from;
        }
        EndArea();
        if (reordered)
            output=output.OrderBy(item=>item.Run).ToList();
        return new(output,used,overset);
    }
}
