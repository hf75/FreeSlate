using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

using CellBorder = Styles.CellBorder;

/// <summary>How a macro changes a line of cells: one side by itself, one side's color, or a side together with all the others.</summary>
enum LineChange
{
    Alone,
    Colored,
    Together,
}

/// <summary>
/// What has a look that macros read and change through the same objects (Font, Interior, Borders) and properties (NumberFormat, HorizontalAlignment …): cells, a
/// named style, cells as they are shown, what Find looks for, a rule of conditional formatting, characters of a text.
/// </summary>
abstract class LookTarget(Workbook book, VbaObject owner)
{
    public Workbook Book => book;

    /// <summary>The object of the macro whose look it is: the Parent of its Font.</summary>
    public VbaObject Owner => owner;

    /// <summary>What its object is called in the texts of errors.</summary>
    public string Kind => owner.Type.Name;

    /// <summary>The looks there are, each different one at least once and the first cell's first.</summary>
    public abstract IEnumerable<Formatting> Looks { get; }

    /// <summary>Changes the look; what a target cannot take raises error 1004.</summary>
    public abstract void Change(Func<Formatting, FormatChange> change);

    public void Change(FormatChange change) => Change(_ => change);

    /// <summary>Whether its lines have the names of a range's edges (xlEdgeLeft …) beside those of a cell's sides (xlLeft …): those of a rule of conditional formatting have not (measured).</summary>
    public virtual bool HasEdges => true;

    /// <summary>What writing Null to a property does: nothing, but where a look says only what was set, it says nothing of it any more.</summary>
    public virtual void Forget(string property)
    {
    }

    /// <summary>What all looks have alike; false where they differ or one says nothing.</summary>
    public bool Same<T>(Func<Formatting, T?> of, out T value) where T : struct
    {
        T? one = null;
        foreach (var look in Looks)
        {
            if (of(look) is not { } next || one is { } before && !EqualityComparer<T>.Default.Equals(before, next))
            {
                value = default;
                return false;
            }
            one = next;
        }
        value = one ?? default;
        return one != null;
    }

    public bool Same<T>(Func<Formatting, T?> of, out T value) where T : class
    {
        T? one = null;
        foreach (var look in Looks)
        {
            if (of(look) is not { } next || one != null && !EqualityComparer<T>.Default.Equals(one, next))
            {
                value = null!;
                return false;
            }
            one = next;
        }
        value = one!;
        return one != null;
    }

    /// <summary>What all looks have alike as a value for a macro; Null where they differ or one says nothing of it.</summary>
    public VbaValue Read(Func<Formatting, bool?> of) => Same(of, out var value) ? value : VbaValue.Null;

    public VbaValue Read<T>(Func<Formatting, T?> of, Func<T, VbaValue> give) where T : struct => Same(of, out var value) ? give(value) : VbaValue.Null;

    public VbaValue Read(Func<Formatting, string?> of) => Same(of, out var value) ? value : VbaValue.Null;

    public VbaValue Read(Func<Formatting, string?> of, Func<string, VbaValue> give) => Same(of, out var value) ? give(value) : VbaValue.Null;

    /// <summary>The look of the first cell: what counts for lines and patterns where cells differ (measured).</summary>
    public Formatting First => Looks.First();

    // ---- Lines

    /// <summary>The lines at one side, each different one at least once and the first cell's first: of a look that is no range's every side is one of the border's.</summary>
    public virtual IEnumerable<BorderEdge?> Lines(BorderPlace place) => Looks.Select(l => l.Border is { } border ? Edge(border, place) : (BorderEdge?)null);

    /// <summary>Changes the lines at some sides, each by what it is.</summary>
    public virtual void Line(BorderPlace place, Func<BorderEdge, BorderEdge> change, LineChange how) =>
        Change(look => new FormatChange { Border = With(look.Border ?? new CellBorder(), place, change) });

    protected static BorderEdge Edge(CellBorder border, BorderPlace place) => place switch
    {
        BorderPlace.Left or BorderPlace.EachLeft => border.Left,
        BorderPlace.Right or BorderPlace.EachRight => border.Right,
        BorderPlace.Top or BorderPlace.EachTop => border.Top,
        BorderPlace.Bottom or BorderPlace.EachBottom => border.Bottom,
        BorderPlace.DiagonalDown => border.DiagonalDown ? border.Diagonal : default,
        BorderPlace.DiagonalUp => border.DiagonalUp ? border.Diagonal : default,
        BorderPlace.InsideVertical => border.Vertical,
        _ => border.Horizontal,
    };

    static CellBorder With(CellBorder border, BorderPlace place, Func<BorderEdge, BorderEdge> change)
    {
        var line = change(Edge(border, place));
        var there = line.Style != BorderStyle.None;
        return place switch
        {
            BorderPlace.Left or BorderPlace.EachLeft => border with { Left = line },
            BorderPlace.Right or BorderPlace.EachRight => border with { Right = line },
            BorderPlace.Top or BorderPlace.EachTop => border with { Top = line },
            BorderPlace.Bottom or BorderPlace.EachBottom => border with { Bottom = line },
            BorderPlace.DiagonalDown => border with { DiagonalDown = there, Diagonal = there ? line : border.DiagonalUp ? border.Diagonal : default },
            BorderPlace.DiagonalUp => border with { DiagonalUp = there, Diagonal = there ? line : border.DiagonalDown ? border.Diagonal : default },
            BorderPlace.InsideVertical => border with { Vertical = line },
            _ => border with { Horizontal = line },
        };
    }

    /// <summary>Those of some sides there are lines at: none between cells where there is but one.</summary>
    public virtual IEnumerable<BorderPlace> Places(IEnumerable<BorderPlace> places) => places.Where(p => p is not (BorderPlace.InsideVertical or BorderPlace.InsideHorizontal));

    // ---- Colors

    /// <summary>The number of a line's color; 0, black, for the automatic one, which may have a shade (measured).</summary>
    public int Number(StyleColor? color) => color is not { } given ? 0 : Number(given) ?? (given.Tint != 0 ? Number(StyleColor.FromRgb(0) with { Tint = given.Tint })!.Value : 0);

    /// <summary>A color as macros know it, blue before green before red; null for the automatic one.</summary>
    public int? Number(StyleColor color) => book.Styles.Resolve(color) is { } rgb ? (int)((rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 & 0xFF) : null;

    /// <summary>The color a macro gives as a number.</summary>
    public static StyleColor ColorOf(VbaValue value)
    {
        // Only the lowest 24 bits count (measured: -5 and 16777216 are colors).
        var number = (long)value.ToDouble();
        return StyleColor.FromRgb((uint)((number & 0xFF) << 16 | number & 0xFF00 | number >> 16 & 0xFF));
    }

    /// <summary>The number, from 1 to 56, of the color of the workbook's palette that is nearest to a color.</summary>
    public int Nearest(StyleColor color)
    {
        if (color.Kind == ColorKind.Indexed && color is { Tint: 0, Index: >= 8 and < 64 })
            return color.Index - 7;
        var rgb = book.Styles.Resolve(color) ?? 0;
        var (best, least) = (1, int.MaxValue);
        for (var i = 1; i <= 56; i++)
        {
            var other = book.Styles.IndexedColors[i + 7];
            var (r, g, b) = ((int)(rgb >> 16 & 0xFF) - (int)(other >> 16 & 0xFF), (int)(rgb >> 8 & 0xFF) - (int)(other >> 8 & 0xFF), (int)(rgb & 0xFF) - (int)(other & 0xFF));
            var far = r * r + g * g + b * b;
            if (far < least)
                (best, least) = (i, far);
        }
        return best;
    }

    /// <summary>The color of the palette with a number from 1 to 56, by its red, green and blue.</summary>
    /// <exception cref="VbaException">Error 9: there is none.</exception>
    public StyleColor FromPalette(int number) => number is >= 1 and <= 56 ? StyleColor.FromRgb(book.Styles.IndexedColors[number + 7]) : throw ExcelErrors.OutOfRange();

    /// <summary>A color of the theme by the number macros have for it, 1 to 12.</summary>
    /// <exception cref="VbaException">Error 9: there is none.</exception>
    public static StyleColor FromTheme(VbaValue number) => number.ToInt32() is >= 1 and <= 12 and var place ? StyleColor.FromTheme(place - 1) : throw ExcelErrors.OutOfRange();

    /// <summary>A color made lighter (up to 1) or darker (down to -1), in the steps Excel keeps.</summary>
    /// <exception cref="VbaException">Error 5: the shade is none.</exception>
    public static StyleColor Shaded(StyleColor color, VbaValue shade)
    {
        var tint = shade.ToDouble();
        return tint is >= -1 and <= 1 ? color with { Tint = Math.Truncate(tint * 32767) / 32767 } : throw ExcelErrors.Invalid();
    }

    /// <summary>Whether a color is the one the system has for the place.</summary>
    public static bool IsAutomatic(StyleColor color) => color.Kind == ColorKind.Automatic || color.Kind == ColorKind.Indexed && color.Value >= 64;
}

/// <summary>The sides of cells and ranges a macro names a line by.</summary>
enum BorderPlace : byte
{
    /// <summary>Around the range.</summary>
    Left, Top, Bottom, Right,

    /// <summary>Between its cells.</summary>
    InsideVertical, InsideHorizontal,

    /// <summary>Across each cell.</summary>
    DiagonalDown, DiagonalUp,

    /// <summary>At the same side of every cell.</summary>
    EachLeft, EachRight, EachTop, EachBottom,
}

/// <summary>Cells of a range. Rows a filter hides keep their look (measured).</summary>
sealed class CellsLook(RangeObject cells) : LookTarget(cells.Book, cells)
{
    public override IEnumerable<Formatting> Looks
    {
        get
        {
            var styles = Book.Styles;
            var areas = cells.Areas;
            foreach (var index in areas is [{ IsSingleCell: true } one] ? [cells.Sheet.FormatIndex(one.Row, one.Column)] : areas.SelectMany(cells.Sheet.FormatsIn).Distinct())
                yield return new Formatting(styles.CellFormat(index));
            // The pieces of a text may have fonts of their own.
            foreach (var (row, column, runs) in areas.SelectMany(cells.Sheet.RichTexts))
            {
                foreach (var run in runs)
                    yield return new Formatting(styles.CellFormat(cells.Sheet.FormatIndex(row, column)), run.Font);
            }
        }
    }

    public override void Change(Func<Formatting, FormatChange> change)
    {
        foreach (var area in Parts())
            cells.Sheet.Format(area, format => change(new Formatting(format)));
    }

    IReadOnlyList<RangeRef> Parts() => cells.Areas is [{ IsSingleCell: true }] ? cells.Areas : cells.Visible(cells.Areas);

    public override IEnumerable<BorderEdge?> Lines(BorderPlace place)
    {
        var sheet = cells.Sheet;
        return place switch
        {
            BorderPlace.EachLeft or BorderPlace.EachRight or BorderPlace.EachTop or BorderPlace.EachBottom =>
                cells.Areas.SelectMany(sheet.FormatsIn).Distinct().Select(i => (BorderEdge?)Edge(Book.Styles.CellFormat(i).Border, place)),
            // Between cells only areas that have several there count.
            BorderPlace.InsideVertical when cells.Areas.Any(a => a.Columns > 1) => Of(cells.Areas.Where(a => a.Columns > 1)),
            BorderPlace.InsideHorizontal when cells.Areas.Any(a => a.Rows > 1) => Of(cells.Areas.Where(a => a.Rows > 1)),
            _ => Of(cells.Areas),
        };

        IEnumerable<BorderEdge?> Of(IEnumerable<RangeRef> areas) => areas.SelectMany(area => sheet.LinesIn(area, Side(place))).Select(line => (BorderEdge?)line);
    }

    public override IEnumerable<BorderPlace> Places(IEnumerable<BorderPlace> places) => places.Where(p => p switch
    {
        BorderPlace.InsideVertical => cells.Areas.Any(a => a.Columns > 1),
        BorderPlace.InsideHorizontal => cells.Areas.Any(a => a.Rows > 1),
        _ => true,
    });

    static BorderSides Side(BorderPlace place) => place switch
    {
        BorderPlace.Left => BorderSides.Left,
        BorderPlace.Top => BorderSides.Top,
        BorderPlace.Bottom => BorderSides.Bottom,
        BorderPlace.Right => BorderSides.Right,
        BorderPlace.InsideVertical => BorderSides.InsideVertical,
        BorderPlace.InsideHorizontal => BorderSides.InsideHorizontal,
        BorderPlace.DiagonalDown => BorderSides.DiagonalDown,
        _ => BorderSides.DiagonalUp,
    };

    static readonly BorderPlace[] Edges = [BorderPlace.Left, BorderPlace.Top, BorderPlace.Bottom, BorderPlace.Right];

    /// <remarks>
    /// Of a line two cells share each may have its own. A side changed alone makes the lines the neighbours have all along the other
    /// sides the cells' own as well, and theirs at this side go where it changed; a color takes the neighbours' away at all sides. All
    /// sides changed together leave the neighbours alone and begin from what the cells have themselves (all measured, with single cells and ranges).
    /// </remarks>
    public override void Line(BorderPlace place, Func<BorderEdge, BorderEdge> change, LineChange how)
    {
        var sheet = cells.Sheet;
        foreach (var area in Parts())
        {
            switch (place)
            {
                case BorderPlace.EachLeft or BorderPlace.EachRight:
                    for (var c = area.Column; c <= area.LastColumn; c++)
                        sheet.SetBorder(area with { Column = c, LastColumn = c }, place == BorderPlace.EachLeft ? BorderSides.Left : BorderSides.Right, change);
                    break;
                case BorderPlace.EachTop or BorderPlace.EachBottom:
                    // All rows of whole columns are alike.
                    if (area.IsWholeColumns)
                        sheet.SetBorder(area, BorderSides.InsideHorizontal, change);
                    for (var r = area.Row; r <= area.LastRow && !area.IsWholeColumns; r++)
                        sheet.SetBorder(area with { Row = r, LastRow = r }, place == BorderPlace.EachTop ? BorderSides.Top : BorderSides.Bottom, change);
                    break;
                // The upper edge of whole columns is that of their first cells, the left one of whole rows too (measured).
                case BorderPlace.Top when area.IsWholeColumns:
                    sheet.SetBorder(area with { LastRow = 0 }, BorderSides.Top, change);
                    break;
                case BorderPlace.Left when area.IsWholeRows:
                    sheet.SetBorder(area with { LastColumn = 0 }, BorderSides.Left, change);
                    break;
                case BorderPlace.Left or BorderPlace.Top or BorderPlace.Bottom or BorderPlace.Right when how == LineChange.Together:
                    sheet.SetBorder(area, Side(place), change, both: true);
                    break;
                default:
                    foreach (var other in how == LineChange.Together ? [] : Edges)
                    {
                        if (other != place && LineAt(area, other) is { Style: not BorderStyle.None } seen)
                            sheet.LineCells(area, Side(other), _ => seen, both: how != LineChange.Colored);
                    }
                    if (LineAt(area, place) is { } only)
                    {
                        // One line all along: it may stand at the neighbours, whose edges are the same.
                        var line = change(only);
                        sheet.SetBorder(area, Side(place), _ => line, both: line == only && how != LineChange.Colored);
                    }
                    else
                        sheet.SetBorder(area, Side(place), change);
                    break;
            }
        }
    }

    /// <summary>The line of a side where it is one all along; null where there are several.</summary>
    BorderEdge? LineAt(RangeRef area, BorderPlace place)
    {
        BorderEdge? one = null;
        foreach (var line in cells.Sheet.LinesIn(area, Side(place)))
        {
            if (one != null && one != line)
                return null;
            one = line;
        }
        return one;
    }
}

/// <summary>Cells as they are shown, with what tables and conditional formats make of them. That is only read.</summary>
sealed class ShownLook(DisplayFormatObject owner, RangeObject cells) : LookTarget(cells.Book, owner)
{
    public override IEnumerable<Formatting> Looks
    {
        get
        {
            cells.Excel.Settle(Book);
            var sheet = cells.Sheet;
            var told = new HashSet<CellFormat>();
            foreach (var area in cells.Areas)
            {
                // Beyond the cells in use, the rules and the tables all rows are as the one after them, and the columns too.
                var (lastRow, lastColumn) = (Math.Min(area.LastRow, Math.Max(area.Row, End(false))), Math.Min(area.LastColumn, Math.Max(area.Column, End(true))));
                for (var r = area.Row; r <= lastRow; r++)
                {
                    for (var c = area.Column; c <= lastColumn; c++)
                    {
                        var format = sheet.DisplayFormat(r, c);
                        if (told.Add(format))
                            yield return new Formatting(format);
                    }
                }
            }

            int End(bool columns)
            {
                var last = columns ? 0 : sheet.Cells.RowCount;
                if (sheet.UsedRange is { } used)
                    last = Math.Max(last, (columns ? used.LastColumn : used.LastRow) + 1);
                foreach (var range in sheet.ConditionalRules.SelectMany(r => r.Ranges))
                    last = Math.Max(last, Math.Min((columns ? range.LastColumn : range.LastRow) + 1, 1 << 12));
                return last;
            }
        }
    }

    public override void Change(Func<Formatting, FormatChange> change) => throw ExcelErrors.Failed("What a cell is shown with is only read.");
}
