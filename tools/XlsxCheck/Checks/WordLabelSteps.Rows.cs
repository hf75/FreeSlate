namespace XlsxCheck.Checks;

/// <summary>Rows of an exact height whose cells hold more than fits (measured with Word 365 in the compatibility modes 12 and 15): lines below the row's end do not show, nor those of a cell that goes on below the last of its rows.</summary>
public sealed partial class WordLabelSteps
{
    /// <summary>Two rows of an exact height with five lines each, or one cell over both, and a third row.</summary>
    static string LowRows(int height, bool joined)
    {
        const string look = "<w:sz w:val=\"24\"/>", start = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>";
        static string Line(string text) => $"{start}{Run(text, look)}</w:p>";
        static string Cell(string inner, string more = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"1700\" w:type=\"dxa\"/>{more}</w:tcPr>{inner}</w:tc>";
        string Row(string first, int number) => $"<w:tr><w:trPr><w:trHeight w:val=\"{height * 20}\" w:hRule=\"exact\"/></w:trPr>{first}{Cell(Line("r" + number))}</w:tr>";
        var five = string.Concat(Enumerable.Range(0, 5).Select(k => Line("L" + k)));
        var rows = joined ? Row(Cell(five, "<w:vMerge w:val=\"restart\"/>"), 0) + Row(Cell(start + "</w:p>", "<w:vMerge/>"), 1) + Row(Cell(Line("n2")), 2) : Row(Cell(five), 0) + Row(Cell(five), 1);
        return Line("above") + "<w:tbl><w:tblPr><w:tblW w:w=\"3400\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1700\"/><w:gridCol w:w=\"1700\"/></w:tblGrid>" + rows + "</w:tbl>" + Line("below");
    }

    void LowRows(string folder)
    {
        foreach (var (height, joined, shown) in new[] { (10, false, "above|L0 r0|L0 r1|below"), (22, false, "above|L0 r0|L1|L0 r1|L1|below"), (40, false, "above|L0 r0|L1|L2|L0 r1|L1|L2|below"), (20, true, "above|L0 r0|L1|r1|L2|n2 r2|below") })
            Is($"Rows exactly {height} points high show what fits{(joined ? ", a cell over two of them" : "")}{(copied ? ", in a copy as OpenDocument" : "")}", shown, Lines(folder, LowRows(height, joined)));
    }
}
