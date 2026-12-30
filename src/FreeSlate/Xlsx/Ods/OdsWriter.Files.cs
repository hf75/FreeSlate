using System.Globalization;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Ods;

// The values kept of other files' cells, in tables as LibreOffice has them: 'file:///C:/a.ods'#Sheet1. Without them it cannot calculate the formulas that refer to
// these cells while the other file is not there. It finds them by whole addresses alone (measured with 26.8): by those of files beside the workbook only where the
// workbook's own place is known (Workbook.FileName). Excel takes the numbers and texts of its own files so as well, a text only from the attribute (measured).
sealed partial class OdsWriter
{
    void Files()
    {
        // Where a file is changed in place its own stay as they are.
        if (told != null)
            return;
        for (var i = 0; i < book.Links.Count; i++)
        {
            var link = book.Links.Books[i];
            if (link.Kind != LinkSourceKind.Workbook || book.LinkAddress((i + 1).ToString(CultureInfo.InvariantCulture)) is not { Length: > 0 } address)
                continue;
            for (var s = 0; s < link.Sheets.Count; s++)
            {
                if (link.Held(s) is not { } sheet)
                    continue;
                var cells = new List<(CellRef At, CellValue Value)>();
                for (var r = 0; r < sheet.Cells.RowCount; r++)
                {
                    if (sheet.Cells.Row(r) is not { } row)
                        continue;
                    for (var c = 0; c < row.Count; c++)
                    {
                        if (sheet[r, row.Cells[c].Column] is { IsEmpty: false } value)
                            cells.Add((new CellRef(r, row.Cells[c].Column), value));
                    }
                }
                if (cells.Count == 0)
                    continue;
                body.Start("table:table").Attr("table:name", "'" + LinkPath.Encoded(address).Replace("'", "%27", StringComparison.Ordinal) + "'#" + Clean(link.Sheets[s])).Attr("table:print", "false")
                    .Attr("table:style-name", styles.Table(null, false, null, false));
                body.Start("table:table-source").Attr("xlink:type", "simple").Attr("xlink:href", address.Contains("://", StringComparison.Ordinal) || address.StartsWith('/') ? address : "../" + address).Attr("table:table-name", Clean(link.Sheets[s])).Attr("table:mode", "copy-results-only").End();
                body.Start("table:table-column").Attr("table:number-columns-repeated", cells.Max(c => c.At.Column) + 1, 1).End();
                Filled(cells, said: true);
                body.End();
            }
        }
    }
}
