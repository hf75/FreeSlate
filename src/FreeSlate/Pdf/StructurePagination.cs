namespace FreeSlate;

/// <summary>Logical row and optional group, in table order.</summary>
public sealed record PdfStructureRow(int Number,int? ObjectNumber,int? GroupObjectNumber,string? GroupRole);

/// <summary>Index into the table's Cells array, and one displayed copy.</summary>
public sealed record PdfStructureCellPlacement(int Index,PdfViewBox Rectangle);

/// <summary>A visual fragment of a logical table. Row numbers begin at one.
/// Areas and cell indices begin at zero. Repeated headers and footers retain
/// the same logical cell and row identifiers in every area.</summary>
public sealed record PdfStructureTableFragment(int Area,IReadOnlyList<int> Rows,
    IReadOnlyList<PdfStructureCellPlacement> Cells,double BlockSize,bool Overset);

public sealed partial class PdfStructureTable
{
    public IReadOnlyList<PdfStructureRow> RowInfo { get; }

    static PdfStructureRow DescribeRow(PdfStructureStyle style,int index)
    {
        var group=style.Parent;
        while (group?.Element.Role=="NonStruct") group=group.Parent;
        if (group?.Element.Role is not ("THead" or "TBody" or "TFoot")) group=null;
        return new(index+1,style.Element.ObjectNumber,group?.Element.ObjectNumber,group?.Element.Role);
    }

    /// <summary>Fit whole rows into successive areas in logical order.
    /// Spanning cells join their rows into one unit. Repeat contiguous
    /// leading THead and trailing TFoot groups if no cell crosses their
    /// boundary. Retain all remaining cells in the last supplied area.</summary>
    public IReadOnlyList<PdfStructureTableFragment> Paginate(IReadOnlyList<PdfViewBox> areas,
        Func<PdfStructureElement,PdfStructureSize> measure)
    {
        ArgumentNullException.ThrowIfNull(areas);
        if (areas.Count is <1 or >65536 || areas.Any(a=>!a.Valid))
            throw new ArgumentOutOfRangeException(nameof(areas));
        if (Rows==0) return [];
        var (widths,heights)=Tracks(measure);
        var firstCell=new int[Rows+2];
        var through=new int[Rows+1];
        int header=0, footer=Rows+1;
        while (header<Rows && RowInfo[header].GroupRole=="THead") header++;
        while (footer>header+1 && RowInfo[footer-2].GroupRole=="TFoot") footer--;
        int cell=0;
        for (int row=1;row<=Rows;row++)
        {
            through[row]=row;
            firstCell[row]=cell;
            while (cell<entries.Count && entries[cell].Row==row)
            {
                through[row]=Math.Max(through[row],row+entries[cell].RowSpan-1);
                cell++;
            }
            if (row<=header && through[row]>header) header=0;
            if (row<footer && through[row]>=footer) footer=Rows+1;
        }
        firstCell[Rows+1]=entries.Count;
        if (footer==header+1) (header,footer)=(0,Rows+1);

        double repeated=heights[header]+(heights[Rows]-heights[footer-1]);
        var fragments=new List<PdfStructureTableFragment>();
        int start=header+1, budget=2_000_000;
        for (int index=0;index<areas.Count && start<footer;index++)
        {
            var area=areas[index];
            double block=WritingMode.BlockSize(area);
            int end=start-1;
            while (end+1<footer)
            {
                int next=end+1;
                // The closure of overlapping row spans is indivisible.
                for (int row=next;row<=next;row++) next=Math.Max(next,through[row]);
                if (end>=start && index+1<areas.Count &&
                    repeated+(heights[next]-heights[start-1])>block) break;
                end=next;
            }
            var rows=new List<int>();
            var placements=new List<PdfStructureCellPlacement>();
            double cursor=0;
            Place(1,header);
            Place(start,end);
            Place(footer,Rows);
            bool overflow=cursor>block || widths[Columns]>WritingMode.InlineSize(area);
            fragments.Add(new(index,rows.AsReadOnly(),placements.AsReadOnly(),cursor,overflow));
            start=end+1;

            void Place(int first,int last)
            {
                if (first>last) return;
                int count=last-first+1+firstCell[last+1]-firstCell[first];
                if ((budget-=count)<0) throw new InvalidDataException("Structure table pagination limit.");
                for (int row=first;row<=last;row++)
                {
                    rows.Add(row);
                    for (int n=firstCell[row];n<firstCell[row+1];n++)
                    {
                        var e=entries[n];
                        double x=widths[e.Column-1];
                        placements.Add(new(n,WritingMode.Rectangle(area,x,cursor+(heights[row-1]-heights[first-1]),
                            widths[e.Column+e.ColSpan-1]-x,heights[row+e.RowSpan-1]-heights[row-1])));
                    }
                }
                cursor+=heights[last]-heights[first-1];
            }
        }
        return fragments.AsReadOnly();
    }
}
