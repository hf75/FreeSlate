namespace FreeSlate;

/// <summary>A table header, with its logical position and optional short
/// text for repeated readings. Identifier values are hexadecimal bytes.</summary>
public sealed record PdfStructureHeader(int? ObjectNumber,string? IdHex,int Row,int Column,string Scope,string? Short);

/// <summary>One cell in structural reading order. Positions are one-based
/// and precede the physical transformation by the table's writing mode.</summary>
public sealed record PdfStructureCell(int? ObjectNumber,string? IdHex,int Row,int Column,int RowSpan,int ColSpan,
    string? Scope,string? Short,IReadOnlyList<PdfStructureHeader> Headers);

public sealed partial class PdfStructureStyle
{
    internal IEnumerable<PdfStructureStyle> Contents(params string[] transparent)
    {
        var path = new Stack<(PdfStructureStyle Parent,int Child)>();
        path.Push((this,0));
        while (path.TryPop(out var cursor))
        {
            var (parent,index) = cursor;
            var children = parent.Element.Children;
            for (; index < children.Count; index++)
            {
                var child = children[index];
                if (!child.IsStandard || child.Role is "Artifact" or "Private") continue;
                var style = new PdfStructureStyle(child,parent,Modern,Format);
                if (child.Role=="NonStruct" || transparent.Contains(child.Role))
                {
                    path.Push((parent,index+1));
                    path.Push((style,0));
                    break;
                }
                yield return style;
            }
        }
    }

    /// <summary>Resolve this table's row groups, spans and headers.
    /// Tables within a cell form independent grids.</summary>
    public PdfStructureTable Table()
    {
        if (!Element.IsStandard || Element.Role!="Table") throw new InvalidOperationException("Expected a PDF table.");
        return new(this,null);
    }
}

/// <summary>Grid measurement before and after the table's own explicit
/// dimensions. Cell extents retain all row and column minima.</summary>
public sealed record PdfStructureTableGeometry(PdfStructureSize Intrinsic,PdfStructureSize Size,
    IReadOnlyList<PdfViewBox> Cells);

/// <summary>Logical table with explicit or inferred header associations.
/// Reading order does not change for right-to-left or vertical tables.</summary>
public sealed partial class PdfStructureTable
{
    public int? ObjectNumber { get; }
    public string? Summary { get; }
    public PdfWritingMode WritingMode { get; }
    public int Rows { get; }
    public int Columns { get; }
    public IReadOnlyList<PdfStructureCell> Cells { get; }
    readonly PdfStructureStyle owner;
    readonly List<Entry> entries=[];

    sealed class Entry(PdfStructureStyle style,int row,int column,int rowSpan,int colSpan)
    {
        internal readonly PdfStructureStyle Style=style;
        internal readonly int Row=row, Column=column, RowSpan=rowSpan, ColSpan=colSpan;
        internal readonly string?[]? Ids=style.Value("Headers") as string?[];
        internal readonly PdfStructureHeader? Header=style.Element.Role!="TH" ? null :
            new(style.Element.ObjectNumber,style.Element.IdHex,row,column,
                style.Value("Scope") is string scope && scope is "Row" or "Column" or "Both" ? scope : ((row,column) switch
                {
                    (1,1) => "Both", (1,_) => "Column", (_,1) => "Row", _ => "Both"
                }),style.Modern ? style.Value("Short") as string : null);
    }

    internal PdfStructureTable(PdfStructureStyle table,Action<int?,string,string>? error)
    {
        owner=table;
        ObjectNumber=table.Element.ObjectNumber;
        Summary=table.Value("Summary") as string;
        WritingMode=table.WritingMode;
        var grid=new Dictionary<(int Row,int Column),Entry>();
        var headers=new Dictionary<string,Entry>(StringComparer.Ordinal);
        HashSet<int> rowsWithHeaders=[], columnsWithHeaders=[];
        var rows=table.Contents("THead","TBody","TFoot").Where(r=>r.Element.Role=="TR").ToArray();
        RowInfo=rows.Select(DescribeRow).ToArray();
        Rows=rows.Length;
        int budget=8_000_000;
        void Charge(int units=1)
        {
            if (units<0 || (budget-=units)<0) throw new InvalidDataException("Structure table expansion limit.");
        }
        for (int r=1;r<=Rows;r++)
        {
            int c=1;
            foreach (var cell in rows[r-1].Contents())
            {
                if (!cell.IsCell) continue;
                int width=cell.Count("ColSpan"), height=cell.Count("RowSpan");
                if (height>Rows-r+1)
                {
                    error?.Invoke(cell.Element.ObjectNumber,"tableSpan","RowSpan extends beyond the table.");
                    height=Rows-r+1;
                }
                if ((long)width*height>1_000_000-grid.Count) throw new InvalidDataException("Table cell span limit.");
                // Occupied slots come from earlier row spans. Find the
                // first contiguous run large enough for the new cell.
                for (int offset=0;offset<width;)
                {
                    Charge();
                    if (grid.TryGetValue((r,c+offset),out var previous))
                    {
                        c=previous.Column+previous.ColSpan;
                        offset=0;
                    }
                    else offset++;
                }
                var entry=new Entry(cell,r,c,height,width);
                entries.Add(entry);
                if (entry.Header?.IdHex is string id) headers.TryAdd(id,entry);
                for (int y=r;y<r+height;y++)
                {
                    if (entry.Header!=null) rowsWithHeaders.Add(y);
                    for (int x=c;x<c+width;x++)
                    {
                        grid.Add((y,x),entry);
                        if (entry.Header!=null) columnsWithHeaders.Add(x);
                    }
                }
                c+=width;
                Columns=Math.Max(Columns,c-1);
            }
        }

        // All IDs must be available before following Headers. Validate
        // direct edges once, including forward references.
        foreach (var cell in entries)
        {
            if (cell.Ids==null) continue;
            bool foundColumn=false;
            foreach (var id in cell.Ids)
            {
                Charge();
                if (id==null || !headers.TryGetValue(id,out var target))
                {
                    error?.Invoke(cell.Style.Element.ObjectNumber,"tableHeader","Headers must identify TH cells of this table.");
                    continue;
                }
                if (table.Modern && foundColumn && target.Header!.Scope=="Row")
                    error?.Invoke(cell.Style.Element.ObjectNumber,"tableHeaderOrder","Row headers must precede column headers.");
                foundColumn |= target.Header!.Scope=="Column";
            }
            if (table.Modern && error!=null && cell.Ids.Length>1 && !SpecificFirst(cell.Ids))
                error(cell.Style.Element.ObjectNumber,"tableHeaderOrder",
                    "List the more specific row and column headers before their general headers.");
        }
        var result=new List<PdfStructureCell>(entries.Count);
        foreach (var cell in entries)
        {
            var resolved=Resolve(cell);
            var element=cell.Style.Element;
            result.Add(new(element.ObjectNumber,element.IdHex,cell.Row,cell.Column,cell.RowSpan,cell.ColSpan,
                cell.Header?.Scope,cell.Header?.Short,resolved));
        }
        Cells=result.AsReadOnly();

        // Explicit links supply a partial ordering without assuming that
        // physical proximity alone implies semantic specificity. Scan in
        // reverse. Any previously seen ancestor now precedes the header
        // that refers to it. Keep row and column constraints independent.
        bool SpecificFirst(string?[] ids)
        {
            HashSet<Entry> rowsSeen=[],columnsSeen=[];
            var pending=new Stack<Entry>();
            bool IncludeAxis(Entry target,HashSet<Entry> seen)
            {
                if (seen.Contains(target)) return false;
                pending.Push(target);
                while (pending.TryPop(out var item))
                {
                    if (item.Ids==null) continue;
                    foreach (var reference in item.Ids)
                    {
                        Charge();
                        if (reference!=null && headers.TryGetValue(reference,out var ancestor) && seen.Add(ancestor))
                            pending.Push(ancestor);
                    }
                }
                return true;
            }
            var direct=new HashSet<Entry>();
            for (int i=ids.Length-1;i>=0;i--)
            {
                if (ids[i] is not { } id || !headers.TryGetValue(id,out var target) || !direct.Add(target)) continue;
                if (target.Header!.Scope!="Column" && !IncludeAxis(target,rowsSeen)) return false;
                if (target.Header.Scope!="Row" && !IncludeAxis(target,columnsSeen)) return false;
            }
            return true;
        }

        IReadOnlyList<PdfStructureHeader> Resolve(Entry origin)
        {
            if (origin.Ids==null && (headers.Count==0 && rowsWithHeaders.Count==0 || error!=null)) return [];
            var ordered=new List<PdfStructureHeader>();
            var seen=new HashSet<Entry> { origin };
            var active=new HashSet<Entry> { origin };

            // Expand only explicitly listed associations of an encountered
            // TH. An empty Headers array deliberately disables inference.
            void Include(Entry start)
            {
                if (start.Header==null) return;
                var stack=new Stack<(Entry Item,int Next)>();
                stack.Push((start,-1));
                while (stack.TryPop(out var frame))
                {
                    Charge();
                    var (item,next)=frame;
                    if (next<0)
                    {
                        if (active.Contains(item))
                            error?.Invoke(origin.Style.Element.ObjectNumber,"tableHeaderCycle","Cycle in explicit header associations.");
                        if (!seen.Add(item)) continue;
                        active.Add(item);
                        ordered.Add(item.Header!);
                        next=0;
                    }
                    if (item.Ids is not { } ids || next==ids.Length)
                    {
                        active.Remove(item);
                        continue;
                    }
                    stack.Push((item,next+1));
                    if (ids[next] is { } id && headers.TryGetValue(id,out var header)) stack.Push((header,-1));
                }
            }

            void Search(bool row,int axis)
            {
                if (!(row ? rowsWithHeaders : columnsWithHeaders).Contains(axis)) return;
                int index=(row ? origin.Column : origin.Row)-1;
                bool matched=false;
                while (index>0)
                {
                    Charge();
                    if (!grid.TryGetValue(row ? (axis,index) : (index,axis),out var previous))
                    {
                        index--;
                        continue;
                    }
                    index=(row ? previous.Column : previous.Row)-1;
                    if (previous.Header==null)
                    {
                        if (matched) break;
                        continue;
                    }
                    // ISO 32000-2 EC3 issue 200. A header for the other
                    // direction neither contributes nor ends the search,
                    // even if it supplies an explicit Headers array.
                    if (previous.Header.Scope!="Both" && previous.Header.Scope!=(row ? "Row" : "Column")) continue;
                    matched=true;
                    Include(previous);
                    if (previous.Ids!=null) break;
                }
            }

            if (origin.Ids is { } explicitIds)
            {
                foreach (var id in explicitIds)
                    if (id!=null && headers.TryGetValue(id,out var header)) Include(header);
            }
            else
            {
                for (int r=origin.Row;r<origin.Row+origin.RowSpan;r++) Search(true,r);
                for (int c=origin.Column;c<origin.Column+origin.ColSpan;c++) Search(false,c);
            }
            return ordered.AsReadOnly();
        }
    }

    /// <summary>Compute grid edges from the largest measured size on
    /// each track. Extra space required by spanning cells is shared by
    /// the covered tracks. Physical coordinates follow WritingMode.</summary>
    public PdfStructureTableGeometry Geometry(PdfViewBox area,
        Func<PdfStructureElement,PdfStructureSize> measure)
    {
        var (widths,heights)=Tracks(measure);
        var cells=entries.Select(e=>WritingMode.Rectangle(area,widths[e.Column-1],heights[e.Row-1],
            widths[e.Column+e.ColSpan-1]-widths[e.Column-1],heights[e.Row+e.RowSpan-1]-heights[e.Row-1])).ToArray();
        PdfStructureSize intrinsic=new(widths[^1],heights[^1]);
        return new(intrinsic,owner.Measure(intrinsic),cells);
    }

    public IReadOnlyList<PdfViewBox> Rectangles(PdfViewBox area,
        Func<PdfStructureElement,PdfStructureSize> measure) => Geometry(area,measure).Cells;

    (double[] Widths,double[] Heights) Tracks(Func<PdfStructureElement,PdfStructureSize> measure)
    {
        ArgumentNullException.ThrowIfNull(measure);
        var widths=new double[Columns+1];
        var heights=new double[Rows+1];
        var sizes=entries.Select(e=>e.Style.Measure(measure(e.Style.Element))).ToArray();
        static void Extend(double[] values,int first,int count,double needed)
        {
            double gap=needed;
            for (int i=first;i<first+count;i++) gap-=values[i];
            if (gap>0) for (int i=first;i<first+count;i++) values[i]+=gap/count;
        }
        foreach (bool spanning in new[] {false,true})
            for (int i=0;i<entries.Count;i++)
            {
                var cell=entries[i];
                if ((cell.ColSpan>1)==spanning) Extend(widths,cell.Column,cell.ColSpan,sizes[i].Inline);
                if ((cell.RowSpan>1)==spanning) Extend(heights,cell.Row,cell.RowSpan,sizes[i].Block);
            }
        for (int i=1;i<=Columns;i++) widths[i]+=widths[i-1];
        for (int i=1;i<=Rows;i++) heights[i]+=heights[i-1];
        return (widths,heights);
    }
}

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        void CheckTableAttributes()
        {
            foreach (var element in elements.Values)
            {
                if (!element.IsStandard || element.Role!="Table") continue;
                _=new PdfStructureTable(new(element,null,modern,null),(owner,code,description)=>
                {
                    diagnosticObject=owner;
                    Error("structure."+code,description,"14.8.5.7");
                });
            }
        }
    }
}
