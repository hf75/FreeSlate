using System.Runtime.Versioning;
using System.Text;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

public static partial class Truth
{
    /// <summary>Asks Excel about workbooks outside the corpus and prints its answers: each cell with its value, formula and shown text.</summary>
    [SupportedOSPlatform("windows")]
    public static int Ask(List<string> files)
    {
        Console.OutputEncoding = Encoding.UTF8;
        using var excel = new ExcelSession();
        foreach (var file in files)
        {
            var path = Path.GetFullPath(file);
            Console.WriteLine($"== {Path.GetFileName(path)}");
            byte[] json;
            try
            {
                json = excel.Step(() => Patient(excel, () => Dump(excel, path, Repo.Password(path))));
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                Console.WriteLine($"   not opened: {e.Message}");
                if (Environment.GetEnvironmentVariable("XLSXCHECK_TRACE") != null)
                    Console.WriteLine(e);
                if (excel.Broken)
                    return 1;
                continue;
            }
            var truth = TruthFile.Parse(new MemoryStream(json));
            foreach (var sheet in truth.Sheets)
            {
                Console.WriteLine($"   [{sheet.Name}] {sheet.Kind}, visible {sheet.Visible}, used {sheet.Used}");
                foreach (var cell in sheet.Cells)
                {
                    var line = new StringBuilder($"   {FreeSlate.Xlsx.CellRef.ColumnName(cell.Column)}{cell.Row + 1}\t{Show(cell.Value)}");
                    if (cell.Formula != null)
                        line.Append('\t').Append(Escape(cell.Formula));
                    if (cell.Legacy != null && cell.Legacy != cell.Formula)
                        line.Append("\t(older ").Append(Escape(cell.Legacy)).Append(')');
                    if (cell.Text != null)
                        line.Append("\ttext ").Append('"').Append(Escape(cell.Text)).Append('"');
                    Console.WriteLine(line);
                }
            }
            foreach (var (sheet, row, column, value) in truth.Recalculated)
                Console.WriteLine($"   recalculated {truth.Sheets[sheet].Name}!{FreeSlate.Xlsx.CellRef.ColumnName(column)}{row + 1}\t{Show(value)}");
        }
        return 0;
    }

    static string Show(object? value) => value switch
    {
        null => "empty",
        string text => "\"" + Escape(text) + "\"",
        double number => number.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
        TruthFile.Error error => $"error {error.Code}",
        _ => value.ToString()!,
    };

    /// <summary>Every character outside the plain ones by its number, so that whitespace can be told apart.</summary>
    static string Escape(string text)
    {
        var shown = new StringBuilder();
        foreach (var c in text)
        {
            if (c is < ' ' or '\u007F' or '\u00A0' or '\\' || char.IsSurrogate(c) || c > '\u2000' && char.IsWhiteSpace(c))
                shown.Append($"\\u{(int)c:X4}");
            else
                shown.Append(c);
        }
        return shown.ToString();
    }
}
