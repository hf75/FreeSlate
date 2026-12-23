using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>The picture behind a sheet's cells, which only a screen shows (see Worksheet.BackgroundPicture).</summary>
sealed partial class ScreenDevice
{
    (string Uri, double Width, double Height)? background = like?.background;
    bool backgroundRead = like?.backgroundRead ?? false;
    (int Line, long Sum) rowsBefore, columnsBefore;

    /// <summary>The picture and its size in pixels; null for none, or for one that cannot be read.</summary>
    public (string Uri, double Width, double Height)? Background
    {
        get
        {
            if (!backgroundRead)
                (background, backgroundRead) = (ReadBackground(), true);
            return background;
        }
    }

    (string, double, double)? ReadBackground()
    {
        if (Sheet.BackgroundPart is not { } part || Sheet.BackgroundPicture is not { Length: > 0 } data)
            return null;
        // Its pixels count, not the resolution it names (measured: one of 144 to the inch is as large as one of 96).
        var (width, height, _, _) = Html.ImageInfo.Read(data);
        if (width <= 0 || height <= 0)
            (width, height) = Html.ImageInfo.Size(data) is var (w, h) ? ((int)Math.Round(w), (int)Math.Round(h)) : default;
        return width > 0 && height > 0 ? ($"data:{Sheet.Workbook.Package.ContentType(part)};base64,{Convert.ToBase64String(data)}", width, height) : null;
    }

    PageBreaks? breaks = like?.breaks;

    /// <summary>The pages of the sheet where the window shows its page layout: columns are then as wide as they print.</summary>
    public SheetPrint? Paper { get; init; }

    readonly (List<Span> Known, IEnumerator<Span>? More)[] strips = [([], null), ([], null)];

    /// <summary>The rows (columns) of a page of the page layout, counted from the sheet's first; null behind its last one.</summary>
    public Span? Strip(bool rows, int index)
    {
        ref var own = ref strips[rows ? 0 : 1];
        own.More ??= Paper!.Strips(rows).GetEnumerator();
        while (own.Known.Count <= index && own.More.MoveNext())
            own.Known.Add(own.More.Current);
        return index < own.Known.Count ? own.Known[index] : null;
    }

    /// <summary>The pages the sheet prints on, for the preview of its breaks.</summary>
    public PageBreaks Breaks => breaks ??= new PageBreaks(Sheet);

    /// <summary>How many pixels the rows (columns) before one take together.</summary>
    public long Before(int line, bool rows)
    {
        ref var known = ref rows ? ref rowsBefore : ref columnsBefore;
        while (known.Line < line)
            known = (known.Line + 1, known.Sum + (rows ? RowHeight(known.Line) : ColumnWidth(known.Line)));
        while (known.Line > line)
            known = (known.Line - 1, known.Sum - (rows ? RowHeight(known.Line - 1) : ColumnWidth(known.Line - 1)));
        return known.Sum;
    }
}
