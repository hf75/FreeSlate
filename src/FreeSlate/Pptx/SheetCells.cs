using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Pptx;

/// <summary>Cells of a sheet written as cells of a slide's table: their texts, letters, fills, alignments and borders.</summary>
static class SheetCells
{
    static readonly XNamespace A = Ns.A;

    /// <summary>The room round the text in points; there is none beneath it. Tables pasted from Excel have as much.</summary>
    const double Edge = 0.75;

    /// <summary>How far one step of a cell's indent goes, in points: three blanks of the usual font.</summary>
    const double Step = 6.75;

    static string? Hex(Worksheet sheet, StyleColor? color) => color is { Kind: not ColorKind.Automatic } said && sheet.Workbook.Styles.Resolve(said) is { } rgb ? (rgb & 0xFFFFFF).ToString("X6", System.Globalization.CultureInfo.InvariantCulture) : null;

    static XElement? Solid(string? hex) => hex == null ? null : new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", hex)));

    /// <summary>Writes the text, the letters, the fill and the alignment of a cell of a sheet into an empty one of a table.</summary>
    public static void Write(XElement cell, Worksheet sheet, int row, int column, double scale, string? language)
    {
        var format = sheet.DisplayFormat(row, column);
        var fill = Fill(sheet, format.Fill);
        var runs = sheet.TextRuns(row, column) is { Count: > 1 } several ? several : [new(sheet.Text(row, column), format.Font)];
        var paragraph = cell.Element(A + "txBody")!.Element(A + "p")!;
        paragraph.RemoveNodes();
        XElement Letters(string name, CellFont font)
        {
            var letters = new XElement(A + name, new XAttribute("lang", language ?? "en-US"));
            SlideEdits.Give(letters, new TextFormatting
            {
                Size = Math.Max(1, Math.Round(font.Size * scale, 1)), Bold = font.Bold, Italic = font.Italic, Font = font.Name, Strike = font.Strike ? true : null,
                Underline = font.Underline switch { UnderlineStyle.None => null, UnderlineStyle.Double or UnderlineStyle.DoubleAccounting => "double", _ => "single" },
                VerticalAlign = font.VerticalAlign switch { FontVerticalAlign.Superscript => "superscript", FontVerticalAlign.Subscript => "subscript", _ => null },
                // Letters without a color of their own are black as on the sheet where the cell has a fill, and otherwise in the color of the slide's texts.
                Color = Hex(sheet, font.Color) ?? (fill != null ? "000000" : null),
            });
            return letters;
        }

        foreach (var run in runs)
        {
            var lines = run.Text.Replace("\r\n", "\n").Split('\n', '\r');
            for (var i = 0; i < lines.Length; i++)
            {
                if (i > 0)
                    paragraph.Add(new XElement(A + "br", Letters("rPr", run.Font)));
                if (lines[i].Length > 0)
                    paragraph.Add(new XElement(A + "r", Letters("rPr", run.Font), new XElement(A + "t", Cleaned(lines[i]))));
            }
        }
        paragraph.Add(Letters("endParaRPr", runs[^1].Font));
        var (align, place) = (format.Alignment, cell.Element(A + "tcPr")!);
        var side = align.Horizontal switch
        {
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => "ctr",
            HorizontalAlignment.Right => "r",
            HorizontalAlignment.Justify => "just",
            HorizontalAlignment.Distributed => "dist",
            HorizontalAlignment.General => sheet[row, column] switch { { Kind: ValueKind.Number } => "r", { Kind: ValueKind.Logical or ValueKind.Error } => "ctr", _ => "l" },
            _ => "l",
        };
        paragraph.AddFirst(new XElement(A + "pPr", new XAttribute("algn", side)));
        string Emu(double points) => Dml.Text(points * scale * Units.EmuPerPoint);
        var inset = align.Indent * Step;
        place.Add(new XAttribute("marL", Emu(Edge + (side == "r" ? 0 : inset))), new XAttribute("marR", Emu(Edge + (side is "r" or "dist" ? inset : 0))), new XAttribute("marT", Emu(Edge)), new XAttribute("marB", 0));
        if (align.TextRotation == 255)
            place.Add(new XAttribute("vert", "wordArtVert"));
        else if (align.Degrees is > 45 or < -45)
            place.Add(new XAttribute("vert", align.Degrees > 0 ? "vert270" : "vert"));
        if (align.Vertical is not (VerticalAlignment.Top or VerticalAlignment.Justify or VerticalAlignment.Distributed))
            place.Add(new XAttribute("anchor", align.Vertical == VerticalAlignment.Center ? "ctr" : "b"));
        if (fill != null)
            place.Add(fill);
    }

    /// <summary>Control characters, which a file may hold in a cell and XML does not take, go.</summary>
    static string Cleaned(string text) => text.Any(c => char.IsControl(c) && c != '\t') ? string.Concat(text.Where(c => !char.IsControl(c) || c == '\t')) : text;

    static XElement? Fill(Worksheet sheet, CellFill fill)
    {
        if (fill.Gradient is { Stops.Count: > 0 } gradient)
            return Xlsx.ShapeLook.Markup(gradient with { Stops = [.. gradient.Stops.Select(s => s with { Color = StyleColor.FromRgb(Convert.ToUInt32(Hex(sheet, s.Color) ?? "FFFFFF", 16)) })] });
        var (fore, back) = (Hex(sheet, fill.Foreground), Hex(sheet, fill.Background));
        return fill.Pattern switch
        {
            FillPattern.None => null,
            FillPattern.Solid => Solid(fore ?? "000000"),
            _ => new XElement(A + "pattFill", new XAttribute("prst", fill.Pattern switch
            {
                FillPattern.Gray0625 => "pct5", FillPattern.Gray125 => "pct10", FillPattern.LightGray => "pct25", FillPattern.MediumGray => "pct50", FillPattern.DarkGray => "pct75",
                FillPattern.DarkHorizontal => "dkHorz", FillPattern.DarkVertical => "dkVert", FillPattern.DarkDown => "dkDnDiag", FillPattern.DarkUp => "dkUpDiag", FillPattern.DarkGrid => "smCheck", FillPattern.DarkTrellis => "trellis",
                FillPattern.LightHorizontal => "ltHorz", FillPattern.LightVertical => "ltVert", FillPattern.LightDown => "ltDnDiag", FillPattern.LightUp => "ltUpDiag", FillPattern.LightGrid => "smGrid", _ => "pct25",
            }), new XElement(A + "fgClr", new XElement(A + "srgbClr", new XAttribute("val", fore ?? "000000"))), new XElement(A + "bgClr", new XElement(A + "srgbClr", new XAttribute("val", back ?? "FFFFFF")))),
        };
    }

    // ---- Borders

    /// <summary>How wide a border is in points, how it is broken, and whether it is doubled: as wide as Excel prints it.</summary>
    static TableLine? Line(Worksheet sheet, BorderEdge edge, double scale)
    {
        if (edge.Style == BorderStyle.None)
            return null;
        var (width, dash) = edge.Style switch
        {
            BorderStyle.Medium => (1.0, LineDash.Solid),
            BorderStyle.Thick => (1.5, LineDash.Solid),
            BorderStyle.Double => (1.5, LineDash.Solid),
            BorderStyle.Hair => (0.25, LineDash.SquareDot),
            BorderStyle.Dotted => (0.5, LineDash.SquareDot),
            BorderStyle.Dashed => (0.5, LineDash.Dash),
            BorderStyle.MediumDashed => (1.0, LineDash.Dash),
            BorderStyle.DashDot => (0.5, LineDash.DashDot),
            BorderStyle.MediumDashDot or BorderStyle.SlantDashDot => (1.0, LineDash.DashDot),
            BorderStyle.DashDotDot => (0.5, LineDash.LongDashDotDot),
            BorderStyle.MediumDashDotDot => (1.0, LineDash.LongDashDotDot),
            _ => (0.5, LineDash.Solid),
        };
        return new TableLine(width * Math.Max(scale, 0.5), StyleColor.FromRgb(Convert.ToUInt32(Hex(sheet, edge.Color) ?? "000000", 16)), dash, edge.Style == BorderStyle.Double ? LineCompound.Double : LineCompound.Single);
    }

    static int Weight(BorderEdge edge) => edge.Style switch { BorderStyle.None => 0, BorderStyle.Hair => 1, BorderStyle.Double => 9, BorderStyle.Thick => 8, BorderStyle.Medium => 7, BorderStyle.Thin => 5, _ => 4 };

    /// <summary>Writes the borders: the line two cells share is the heavier of what they say, and both say it then.</summary>
    public static void Border(List<List<XElement>> cells, Worksheet sheet, List<int> rows, List<int> columns, double scale)
    {
        var borders = rows.Select(r => columns.Select(c => sheet.DisplayFormat(r, c).Border).ToList()).ToList();
        static BorderEdge Of(BorderEdge one, BorderEdge other) => Weight(other) > Weight(one) ? other : one;
        for (var r = 0; r < rows.Count; r++)
        {
            for (var c = 0; c < columns.Count; c++)
            {
                var mine = borders[r][c];
                foreach (var (side, edge) in new[]
                {
                    ("lnL", c > 0 ? Of(borders[r][c - 1].Right, mine.Left) : mine.Left),
                    ("lnR", c + 1 < columns.Count ? Of(mine.Right, borders[r][c + 1].Left) : mine.Right),
                    ("lnT", r > 0 ? Of(borders[r - 1][c].Bottom, mine.Top) : mine.Top),
                    ("lnB", r + 1 < rows.Count ? Of(mine.Bottom, borders[r + 1][c].Top) : mine.Bottom),
                    ("lnTlToBr", mine.DiagonalDown ? mine.Diagonal : default),
                    ("lnBlToTr", mine.DiagonalUp ? mine.Diagonal : default),
                })
                {
                    if (Line(sheet, edge, scale) is { } line)
                        TableGrid.Said(cells[r][c], SlideTable.Markup(line, side), side);
                }
            }
        }
    }
}
