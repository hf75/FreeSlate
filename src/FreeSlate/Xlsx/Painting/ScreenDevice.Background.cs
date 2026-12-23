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
