using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>How Excel 16 lays XML documents out that have no schema (questions/flattened.txt: a document and the rows of its sheet).</summary>
sealed class FlattenSteps : SmallSteps
{
    public override string Name => "flattened";

    public override void Run(string folder)
    {
        static string Plain(string text) => text.Replace("\\n", "\n").Replace("\\t", "\t").Replace("\\s", "\u00a0");
        var file = File.ReadAllText(Path.Combine(Repo.Corpus, "questions", "flattened.txt")).ReplaceLineEndings("\n");
        foreach (var part in file[file.IndexOf("\n== ")..].Split("\n== ", StringSplitOptions.RemoveEmptyEntries))
        {
            var end = part.IndexOf('\n');
            using var book = Workbook.FlattenXml(Plain(part[..end]), "a", Culture.Get("de-DE"));
            var sheet = book.Sheets[0];
            var said = new StringBuilder();
            for (var row = 0; row <= sheet.UsedRange!.Value.LastRow; row++)
            {
                for (var column = 0; column <= sheet.UsedRange!.Value.LastColumn; column++)
                {
                    var value = sheet[row, column];
                    said.Append('|');
                    if (value.IsEmpty)
                        continue;
                    said.Append(value.IsNumber ? 'n' : value.IsText ? 't' : value.IsError ? 'e' : 'b').Append(value.Kind == ValueKind.Logical ? value.Number != 0 ? "TRUE" : "FALSE" : value.IsNumber ? Round(value.Number) : value.ToString());
                    if (sheet.Style(row, column) is var style && style.NumberFormatCode != "General")
                        said.Append('{').Append(style.NumberFormatCode.Replace("\\", "")).Append('}');
                    if (style.QuotePrefix)
                        said.Append('\'');
                }
                said.Append('\n');
            }
            Is(part[..end], Plain(part[(end + 1)..].TrimEnd('\n')), said.ToString().TrimEnd('\n'));
            Is(part[..end] + ": bold", true, sheet.Style(0, 0).Font.Bold);
        }
        Refused<FormatException>("what is no XML", () => Workbook.FlattenXml("<a><b></a>"));
    }

    static string Round(double number) => number.ToString("G15", System.Globalization.CultureInfo.InvariantCulture) is var text && text.Contains('E') ? number.ToString("0", System.Globalization.CultureInfo.InvariantCulture) : text;
}
