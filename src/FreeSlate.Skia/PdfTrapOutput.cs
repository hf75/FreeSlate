namespace FreeSlate.Skia;

/// <summary>One externally supplied trapping job with an appearance name.</summary>
public sealed record PdfTrapPreset(string State,PdfTrapJob Job,string? Style=null);

/// <summary>External job ticket for a single composite page. Dpi sets the
/// sampling grid used to find edges. Stored marks are vector rectangles.
/// SpotColors optionally maps raw spot ink names to 0xRRGGBB alternates.</summary>
public sealed record PdfTrapTicket(IReadOnlyList<PdfTrapPreset> Presets)
{
    public int Dpi { get; init; } = 300;
    public PdfPageBox Box { get; init; } = PdfPageBox.CropBox;
    public string? State { get; init; }
    public IReadOnlyDictionary<string,uint> SpotColors { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,uint>.Empty;
}

public static partial class PdfSeparations
{
    /// <summary>Append a complete replacement set of trap networks to a copy.
    /// The caller supplies one job per desired state, including every state
    /// that should survive replacement. The open source remains unchanged.</summary>
    public static void WriteTrappedCopy(this PdfDocument source,Stream output,int page,PdfTrapTicket ticket,
        bool compressObjects=false,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(output);
        var prepared=PrepareTraps(source,page,ticket,false,cancellationToken);
        source.WriteIncrementalCopy(output,new PdfRevisionEdit
            { TrapDrawing=prepared.Drawing,CompressObjects=compressObjects },cancellationToken);
    }

    /// <summary>Export a new, raster-based monochrome page for each ink.
    /// Run supplied trapping jobs on the composite first. With no supplied
    /// jobs, retain all valid existing trap states or export untrapped content
    /// if none exist. No external files or jobs are opened.</summary>
    public static void WritePreseparatedPage(this PdfDocument source,Stream output,int page,PdfTrapTicket ticket,
        string edition="1.7",bool compressObjects=false,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(output);
        var prepared=PrepareTraps(source,page,ticket,true,cancellationToken);
        var (w,h)=source.Size(page,ticket.Box);
        PdfDocument.WriteSeparatedPlanes(output,prepared.Drawing,w,h,prepared.Width,prepared.Height,
            prepared.Baseline,edition,compressObjects,cancellationToken);
    }

    sealed record TrapSheet(PdfTrapDrawing Drawing,int Width,int Height,byte[][] Baseline);

    static TrapSheet PrepareTraps(PdfDocument source,int page,PdfTrapTicket ticket,bool separate,CancellationToken token)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(ticket);
        ArgumentNullException.ThrowIfNull(ticket.Presets);
        ArgumentNullException.ThrowIfNull(ticket.SpotColors);
        token.ThrowIfCancellationRequested();
        RequirePlateAccess(source);
        source.CheckTrapSource(page,separate);
        if (!separate && ticket.Presets.Count==0)
            throw new ArgumentException("Supply at least one trapping job.");
        if (ticket.Presets.Count>64 || ticket.SpotColors.Count>256 || ticket.SpotColors.Any(p=>p.Value>0xffffff))
            throw new ArgumentException("Invalid trap ticket states or spot colours.");
        var states=new HashSet<string>(StringComparer.Ordinal);
        void Register(string name)
        {
            if (string.IsNullOrEmpty(name) || name.Length>16384 || name.Any(c=>c is (char)0 or > (char)255) ||
                !states.Add(name)) throw new ArgumentException("Expected distinct trap state names.");
        }
        foreach (var preset in ticket.Presets)
        {
            ArgumentNullException.ThrowIfNull(preset);
            ArgumentNullException.ThrowIfNull(preset.Job);
            Register(preset.State);
        }
        PdfTrapNetwork? stored=null;
        if (ticket.Presets.Count==0 && source.ActiveTraps(page) is { Count:>0 } existing)
        {
            if (existing.Count!=1 || existing[0].Status is not ("Matched" or "DateOnly") ||
                existing[0].Alternatives.Count>64)
                throw new InvalidDataException("A fresh job ticket is required for invalid or stale trap networks.");
            stored=existing[0];
            foreach (var alt in stored.Alternatives) Register(alt.State);
        }
        string active=ticket.State ?? stored?.State ?? ticket.Presets.FirstOrDefault()?.State ?? "";
        if ((states.Count!=0 || ticket.State!=null) && !states.Contains(active))
            throw new ArgumentException("The selected trap state is not in this ticket.");

        var options=new PdfPlateOptions { Dpi=ticket.Dpi,Box=ticket.Box,OmitStoredTraps=true };
        var first=RenderPlane(source,page,"Cyan",options,token);
        int width=first.Plate.Width,height=first.Plate.Height;
        var inks=new List<string> { "Cyan","Magenta","Yellow","Black" };
        foreach (var name in first.Plate.SpotNames)
            if (!inks.Contains(name)) inks.Add(name);
        if (stored!=null)
            foreach (var alt in stored.Alternatives)
            {
                var choice=options with { OmitStoredTraps=false,TrapAppearance=alt.State };
                var selected=RenderPlane(source,page,"Cyan",choice,token);
                foreach (var name in selected.Plate.SpotNames)
                    if (!inks.Contains(name)) inks.Add(name);
            }
        if (inks.Count>36 || (long)first.Plate.Ink.Length*inks.Count>80_000_000)
            throw new InvalidDataException("Trap plane size limit.");
        var planes=new List<Plane> { first };
        foreach (var ink in inks.Skip(1)) planes.Add(RenderPlane(source,page,ink,options,token));
        if (planes.Any(plane=>plane.Plate.Limitations.Count!=0))
            throw new NotSupportedException("Cannot store traps for a page with unresolved plate limitations.");
        byte[][] baseline=planes.Select(p=>(byte[])p.Plate.Ink.Clone()).ToArray();
        int remaining=1_000_000;
        long work=800_000_000;
        var layers=new List<PdfTrapLayer>();

        void SaveLayer(string state,string? style)
        {
            var bands=new List<PdfTrapBand>();
            for (int i=0;i<inks.Count;i++)
            {
                token.ThrowIfCancellationRequested();
                if ((work-=baseline[i].Length)<0) throw new InvalidDataException("Trap comparison work limit.");
                var actual=stored==null ? planes[i] : RenderPlane(source,page,inks[i],
                    options with { OmitStoredTraps=false,TrapAppearance=state },token);
                if (actual.Plate.Limitations.Count!=0)
                    throw new NotSupportedException("Cannot retain a trap state with unresolved plate limitations.");
                RecordBands(bands,i,width,height,baseline[i],actual.Plate.Ink,ref remaining,token);
                baseline[i].CopyTo(planes[i].Plate.Ink,0);
            }
            layers.Add(new(state,style,bands.AsReadOnly()));
        }
        if (stored!=null)
            foreach (var alt in stored.Alternatives) SaveLayer(alt.State,alt.Styles);
        else foreach (var preset in ticket.Presets)
        {
            Trap(planes,preset.Job,token);
            SaveLayer(preset.State,preset.Style);
        }
        return new(new(page,ticket.Dpi,ticket.Box,active,inks.ToArray(),layers,ticket.SpotColors),width,height,baseline);
    }

    // Merge adjacent rows of identical horizontal runs. The resulting
    // rectangles never cover an unchanged pixel, even for narrow gaps.
    static void RecordBands(List<PdfTrapBand> bands,int channel,int width,int height,
        byte[] before,byte[] after,ref int remaining,CancellationToken token)
    {
        Dictionary<(int Left,int Width,byte Ink),int> prior=[],current=[];
        for (int y=0;y<height;y++)
        {
            token.ThrowIfCancellationRequested();
            current.Clear();
            int offset=y*width;
            for (int x=0;x<width;)
            {
                int start=x;
                byte ink=after[offset+x];
                if (ink==before[offset+x++]) continue;
                while (x<width && after[offset+x]==ink && before[offset+x]!=ink) x++;
                var key=(start,x-start,ink);
                if (prior.TryGetValue(key,out int index))
                    bands[index]=bands[index] with { Height=bands[index].Height+1 };
                else
                {
                    if (--remaining<0) throw new InvalidDataException("Trap band count limit.");
                    index=bands.Count;
                    bands.Add(new(channel,start,y,x-start,1,ink));
                }
                current.Add(key,index);
            }
            (prior,current)=(current,prior);
        }
    }
}
