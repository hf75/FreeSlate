namespace FreeSlate;

/// <summary>One shaped cluster placed in a ruby assembly. Index refers
/// to the input sequence. Line identifies a warichu's second row.</summary>
public sealed record PdfStructureRubyFragment(int Index,string Role,int Line,PdfViewBox Bounds);

/// <summary>Absolute placement and measured size for inline composition.</summary>
public sealed record PdfStructureRubyLayout(string Position,PdfStructureSize Size,double Baseline,
    IReadOnlyList<PdfStructureRubyFragment> Fragments,bool Overset)
{
    public PdfStructureRun AsRun(PdfStructureStyle style) => new(style,Size,Baseline:Baseline);
}

public sealed partial class PdfStructureStyle
{
    /// <summary>Compose one Ruby in the containing progression. Supply a
    /// run per shaped spacing unit, in tree order, including both RP runs
    /// when present. For Warichu, provide legal split positions by grouping
    /// inseparable clusters into one run. A specific break may be selected
    /// by passing the number of RT runs on the first of the two lines.</summary>
    public PdfStructureRubyLayout Ruby(PdfViewBox area,IReadOnlyList<PdfStructureRun> contents,
        bool atStart=false,bool atEnd=false,int? warichuBreakAfter=null)
    {
        if (RubyAssembly!=this) throw new InvalidOperationException("Ruby assembly expected.");
        if (!area.Valid) throw new ArgumentOutOfRangeException(nameof(area));
        var mode=WritingMode;
        var components=new List<(PdfStructureStyle Style,int Start,int End)>();
        var units=new (PdfStructureSize Size,double Rise,double Extent)[contents.Count];
        int remaining=4_000_000;
        for (int i=0;i<contents.Count;i++)
        {
            var run=contents[i];
            if (run.Style.RubyAssembly!=this || run.Style==this || run.BreakOffsets is { Count:>0 } ||
                run.EndLine && i!=contents.Count-1)
                throw new ArgumentException("Expected unbroken ruby components.",nameof(contents));
            var item=InterlinearComponent(run.Style,ref remaining);
            if (components.Count>0 && components[^1].Style==item)
                components[^1]=(item,components[^1].Start,i+1);
            else components.Add((item,i,i+1));
            units[i]=InlineMetrics(run,false);
        }

        if (components.Count is not (2 or 4) || components.Any(c=>!c.Style.Element.IsStandard) ||
            !Element.InterlinearParts().SequenceEqual(components.Select(c=>c.Style.Element),ReferenceEqualityComparer.Instance) ||
            components[0].Style.Element.Role!="RB" ||
            components.Count==4 && (components[1].Style.Element.Role!="RP" || components[3].Style.Element.Role!="RP") ||
            components[components.Count/2].Style.Element.Role!="RT")
            throw new ArgumentException("Expected RB followed by RT with optional surrounding RP.",nameof(contents));
        var text=components[components.Count/2];
        var position=text.Style.Value("RubyPosition") as string;
        if (position is not ("After" or "Inline" or "Warichu")) position="Before";
        if (warichuBreakAfter is int split && (position!="Warichu" || split<1 || split>=text.End-text.Start))
            throw new ArgumentOutOfRangeException(nameof(warichuBreakAfter));
        var placed=new List<PdfStructureRubyFragment>(contents.Count);
        var basis=Track(components[0]);
        var note=Track(text);
        double width,height,baseline;
        if (position is "Before" or "After")
        {
            width=Math.Max(basis.Width,note.Width);
            height=basis.Height+note.Height;
            double offset=position=="Before" ? note.Height : 0;
            baseline=offset+basis.Above;
            Place(basis,0,offset,width);
            Place(note,0,position=="Before" ? 0 : basis.Height,width);
        }
        else
        {
            var opening=components.Count==4 ? Track(components[1]) : null;
            var closing=components.Count==4 ? Track(components[3]) : null;
            RubyTrack? second=null;
            bool pair=position=="Warichu" && text.End-text.Start>1;
            if (pair)
            {
                int cut=text.Start+(warichuBreakAfter ?? 1);
                if (warichuBreakAfter==null)
                {
                    double before=0,best=double.PositiveInfinity;
                    for (int i=text.Start;i<text.End-1;i++)
                    {
                        before+=units[i].Size.Inline;
                        double difference=Math.Abs(note.Width-2*before);
                        if (difference<best) (best,cut)=(difference,i+1);
                    }
                }
                note=Track((text.Style,text.Start,cut));
                second=Track((text.Style,cut,text.End));
            }
            double textWidth=Math.Max(note.Width,second?.Width ?? 0);
            double textHeight=note.Height+(second?.Height ?? 0);
            double start=basis.Width+(opening?.Width ?? 0);
            width=start+textWidth+(closing?.Width ?? 0);
            if (position=="Warichu")
            {
                height=Math.Max(Math.Max(basis.Height,textHeight),Math.Max(opening?.Height ?? 0,closing?.Height ?? 0));
                baseline=(height-basis.Height)/2+basis.Above;
            }
            else
            {
                baseline=Math.Max(Math.Max(basis.Above,note.Above),Math.Max(opening?.Above ?? 0,closing?.Above ?? 0));
                height=baseline+Math.Max(Math.Max(basis.Below,note.Below),Math.Max(opening?.Below ?? 0,closing?.Below ?? 0));
            }
            double Align(RubyTrack track) => position=="Warichu" ? (height-track.Height)/2 : baseline-track.Above;
            Place(basis,0,Align(basis),basis.Width);
            if (opening!=null) Place(opening,basis.Width,Align(opening),opening.Width);
            double top=position=="Warichu" ? (height-textHeight)/2 : Align(note);
            Place(note,start,top,textWidth);
            if (second!=null) Place(second,start,top+note.Height,textWidth,1);
            if (closing!=null) Place(closing,start+textWidth,Align(closing),closing.Width);
        }
        return new(position,new(width,height),baseline,placed.AsReadOnly(),
            width>mode.InlineSize(area) || height>mode.BlockSize(area));

        RubyTrack Track((PdfStructureStyle Style,int Start,int End) item)=>
            InterlinearTrack(item.Style,item.Start,item.End,units);

        void Place(RubyTrack track,double start,double before,double extent,int line=0)
        {
            double extra=extent-track.Width,gap=0;
            if (extra>0)
            {
                int count=track.End-track.Start;
                switch (track.Style.Value("RubyAlign"))
                {
                    case "Center": start+=extra/2; break;
                    case "End": start+=extra; break;
                    case "Justify":
                        if (count>1) gap=extra/(count-1);
                        else start+=extra/2;
                        break;
                    case "Distribute":
                        gap=extra/count;
                        start+=atStart && !atEnd ? 0 : atEnd && !atStart ? gap : gap/2;
                        break;
                }
            }
            for (int i=track.Start;i<track.End;i++)
            {
                var (size,rise,_)=units[i];
                var rectangle=mode.Rectangle(area,start,before+track.Above-rise,size.Inline,size.Block);
                placed.Add(new(i,track.Style.Element.Role,line,rectangle));
                start+=size.Inline+gap;
            }
        }
    }

    static RubyTrack InterlinearTrack(PdfStructureStyle style,int first,int end,
        (PdfStructureSize Size,double Rise,double Extent)[] units)
    {
        double advance=0,above=0,below=0;
        for (int i=first;i<end;i++)
        {
            var (size,_,extent)=units[i];
            advance+=size.Inline;
            above=Math.Max(above,extent);
            below=Math.Max(below,size.Block-extent);
        }
        return new(style,first,end,advance,above,below);
    }

    sealed record RubyTrack(PdfStructureStyle Style,int Start,int End,double Width,double Above,double Below)
    {
        internal double Height => Above+Below;
    }
}
