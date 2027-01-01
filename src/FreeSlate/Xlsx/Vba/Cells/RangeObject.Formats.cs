using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

// How the cells look: fonts, fills, lines, number formats, alignment, styles, merged cells, the sizes of rows and columns.
sealed partial class RangeObject
{
    static void DescribeFormats(VbaTypeBuilder<RangeObject> t)
    {
        t.Get("Font As Font", o => new FontObject(o.Looks));
        t.Get("Interior As Interior", o => new InteriorObject(o.Looks));
        t.Get("Borders As Borders", o => new BordersObject(o.Looks));
        t.Get("DisplayFormat As DisplayFormat", o => new DisplayFormatObject(o));
        t.Get("Characters([Start], [Length]) As Characters", (o, a) => o.Characters(a));
        LookProperties.Describe(t, o => o.Looks);
        t.Property("Style", o => o.Style, (o, value) => o.SetStyle(value));
        t.Method("InsertIndent(InsertAmount As Long)", (o, a) => o.Indent(a[0].ToInt32()));
        const string Around = "([LineStyle], [Weight], [ColorIndex], [Color]";
        t.Method("BorderAround" + Around + ", [ThemeColor]) As Variant", (o, a) => o.Surround(a));
        t.Method("_BorderAround" + Around + ") As Variant", (o, a) => o.Surround(a));

        t.Get("AllowEdit As Boolean", o => o.AllowsEdit);
        t.Property("MergeCells", o => o.Merged, (o, value) =>
        {
            if (value.IsNull)
                return default;
            var merged = value.ToBoolean();
            foreach (var area in o.Areas)
                o.sheet.SetMerged(area, merged);
            return o.Excel.Affected(o.Book);
        });
        t.Get("MergeArea As Range", o => !o.HasSeveral && o.Area.IsSingleCell ? o.On(o.sheet.MergedRange(o.Area.Row, o.Area.Column) ?? o.Area) : throw ExcelErrors.Failed());
        t.Method("Merge([Across])", (o, a) =>
        {
            o.Merge(a.Flag(0, false));
            return o.Excel.Affected(o.Book);
        });
        t.Method("UnMerge", (o, _) =>
        {
            o.Unmerge();
            return o.Excel.Affected(o.Book);
        });

        // Of columns and rows of several sizes the first one's (measured, though Excel's documentation says Null).
        t.Property("ColumnWidth", o => o.Sheet.ColumnWidth(o.first.Column), (o, value) => o.SetColumnWidth(value));
        t.Property("RowHeight", o => o.Sheet.RowHeight(o.first.Row), (o, value) => o.SetRowHeight(value));
        t.Property("UseStandardWidth", o => Alike(o.Columns().Select(c => o.sheet.ColumnWidth(c) == o.sheet.StandardWidth)), (o, value) =>
        {
            foreach (var area in value.ToBoolean() ? o.Areas : [])
                o.sheet.SetColumnWidth(area.Column, area.LastColumn, null);
        });
        t.Property("UseStandardHeight", o => Alike(o.Rows().Select(o.sheet.FollowsContent)), (o, value) =>
        {
            foreach (var area in value.ToBoolean() ? o.Areas : [])
                o.sheet.SetRowHeight(area.Row, area.LastRow, null);
        });
        t.Property("Hidden", o => o.Hidden, (o, value) =>
        {
            o.Hide(value.ToBoolean());
            return o.Excel.Affected(o.Book);
        });
        t.Method("AutoFit As Variant", o => o.Fit());
    }

    CellsLook Looks => new(this);

    // ---- Styles

    /// <summary>The named style of the cells; Nothing where they have different ones.</summary>
    internal VbaValue Style => Looks.Same(l => l.NamedStyle, out var place)
        ? new StyleObject(Book, Book.Styles.NamedStyles.FirstOrDefault(s => s.FormatIndex == place) is { } style ? StyleName.Of(style) : StyleName.Normal) : VbaValue.Nothing;

    /// <summary>Gives the cells a style by its name, or that of a Style.</summary>
    /// <exception cref="VbaException">Error 450: there is none of the name, or the sheet's protection forbids it (measured).</exception>
    void SetStyle(VbaValue value)
    {
        if (value.AsObject is { } held)
            value = held.GetDefault();
        if (!value.IsText || StyleName.Find(Book, value.ToText()) is not { } name)
            throw new VbaException(450);
        try
        {
            foreach (var area in Areas is [{ IsSingleCell: true }] ? Areas : Visible(Areas))
                sheet.SetNamedStyle(area, name.Filed);
        }
        catch (InvalidOperationException)
        {
            throw new VbaException(450);
        }
    }

    // ---- Alignment and lines

    /// <summary>Makes the indent wider or narrower; narrower than none is refused.</summary>
    void Indent(int steps)
    {
        var look = Looks;
        if (look.Looks.Any(l => l.Indent + steps is < 0 or > 250))
            throw ExcelErrors.MethodFailed("InsertIndent", "Range");
        look.Change(l => new FormatChange { Indent = l.Indent + steps });
    }

    /// <summary>
    /// A line around each area. Without a kind or a weight there is none, and a color given beside none in the palette is not heard (measured): the automatic one is
    /// the default.
    /// </summary>
    bool Surround(VbaArguments a)
    {
        if (!a.Has(0) && !a.Has(1) && !a.Has(2) && !a.Has(3) && !a.Has(4))
            return true;
        var look = Looks;
        foreach (var place in new[] { BorderPlace.Left, BorderPlace.Top, BorderPlace.Bottom, BorderPlace.Right })
        {
            var line = new BorderObject(look, place, LineChange.Together);
            line.SetStyle(a.Has(0) ? a[0] : 1);
            if (a.Has(1) && !(a.Has(0) && a[1].ToInt32() == 2))
                line.SetWeight(a[1]);
            if (a.Has(4) && !a.Has(2) && !a.IsSkipped(2))
                line.SetThemeColor(a[4]);
            // A color beside a number for it does not count, nor behind the place of one left out, for which the automatic one stands (measured).
            else if (a.Has(3) && !a.Has(2) && !a.IsSkipped(2))
                line.SetColor(a[3]);
            else
                line.SetColorIndex(a.Whole(2, -4105));
        }
        return true;
    }

    /// <summary>The characters of the cells' text.</summary>
    internal CharactersObject Characters(VbaArguments a) => new(new CellCharacters(this), a.Whole(0, 1), a.Has(1) ? a[1].ToInt32() : null);

    // ---- Merged cells

    /// <summary>Whether all cells belong to merged ones; Null where some do.</summary>
    internal VbaValue Merged
    {
        get
        {
            var (inside, all) = (0L, 0L);
            foreach (var area in Areas)
            {
                all += area.Count;
                foreach (var merged in sheet.MergedRanges)
                    inside += merged.Intersect(area)?.Count ?? 0;
            }
            return inside == 0 ? false : inside == all ? (VbaValue)true : VbaValue.Null;
        }
    }

    void Merge(bool across)
    {
        foreach (var area in Areas)
            sheet.Merge(area, across);
    }

    void Unmerge()
    {
        foreach (var area in Areas)
            sheet.Unmerge(area);
    }

    // ---- Sizes

    IEnumerable<int> Columns() => Areas.SelectMany(a => Enumerable.Range(a.Column, a.Columns));

    /// <summary>The rows of all areas; of those below the last one the sheet says something about, which are all alike, the first.</summary>
    IEnumerable<int> Rows()
    {
        var end = Sheet.Cells.RowCount;
        return Areas.SelectMany(a => Enumerable.Range(a.Row, Math.Min(a.LastRow, Math.Max(a.Row, end)) - a.Row + 1));
    }

    static VbaValue Alike(IEnumerable<bool> values)
    {
        bool? one = null;
        foreach (var value in values)
        {
            if (one != null && one != value)
                return VbaValue.Null;
            one = value;
        }
        return one;
    }

    void SetColumnWidth(VbaValue value)
    {
        if (value.IsNull)
            return;
        var width = Size(value, "ColumnWidth", 255);
        foreach (var area in Areas)
            sheet.SetColumnWidth(area.Column, area.LastColumn, width);
    }

    void SetRowHeight(VbaValue value)
    {
        if (value.IsNull)
            return;
        var height = Size(value, "RowHeight", 409.5);
        foreach (var area in Visible(Areas))
            sheet.SetRowHeight(area.Row, area.LastRow, height);
    }

    static double Size(VbaValue value, string property, double most)
    {
        double size;
        try
        {
            size = value.ToDouble();
        }
        catch (VbaException)
        {
            throw ExcelErrors.CannotSet(property, "Range");
        }
        return size >= 0 && size <= most ? size : throw ExcelErrors.CannotSet(property, "Range");
    }

    /// <summary>Whether whole rows or columns are hidden: of several columns the first; rows that differ cannot be told (measured).</summary>
    /// <exception cref="VbaException">Error 1004: the cells are neither whole rows nor whole columns, or rows that differ.</exception>
    VbaValue Hidden => Areas.All(a => a.IsWholeRows) && Alike(Rows().Select(Sheet.IsRowHidden)) is { IsNull: false } hidden ? hidden
        : Areas.All(a => a.IsWholeColumns) ? Sheet.IsColumnHidden(first.Column) : throw ExcelErrors.CannotGet("Hidden", "Range");

    void Hide(bool hidden)
    {
        foreach (var area in Areas)
        {
            if (!area.IsWholeRows && !area.IsWholeColumns)
                throw ExcelErrors.CannotSet("Hidden", "Range");
        }
        foreach (var area in Areas)
        {
            switch (area.IsWholeRows, hidden)
            {
                case (true, true):
                    sheet.HideRows(area.Row, area.LastRow);
                    break;
                case (true, false):
                    sheet.ShowRows(area.Row, area.LastRow);
                    break;
                case (false, true):
                    sheet.HideColumns(area.Column, area.LastColumn);
                    break;
                default:
                    sheet.ShowColumns(area.Column, area.LastColumn);
                    break;
            }
        }
    }

    /// <summary>Makes rows as high or columns as wide as what stands in them needs.</summary>
    /// <exception cref="VbaException">Error 1004: the range counts cells and is neither whole rows nor whole columns.</exception>
    bool Fit()
    {
        foreach (var area in Areas)
        {
            if (Kind == RangeKind.Rows || Kind == RangeKind.Cells && area.IsWholeRows)
                sheet.AutoFitRows(area.Row, area.LastRow);
            else if (Kind == RangeKind.Columns || area.IsWholeColumns)
                sheet.AutoFitColumns(area);
            else
                throw ExcelErrors.MethodFailed("AutoFit", "Range");
        }
        return true;
    }
}
