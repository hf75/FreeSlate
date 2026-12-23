using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Text.Json;
using XlsxCheck.Checks;
using XlsxCheck.Make;

namespace XlsxCheck.Excel;

// Excel's side of the lines that give cells a look and ask for the one they show (Range.DisplayFormat).
public static partial class Oracle
{
    /// <summary>Does a line of a script (questions/make) on the sheet; what Excel refuses is noted by the line, with its words.</summary>
    [SupportedOSPlatform("windows")]
    static void MakeStep(dynamic app, dynamic book, dynamic sheet, Step step, Dictionary<int, string> refused)
    {
        try
        {
            MakeExcel.Apply(app, book, sheet, MakeLine.Parse(step.Text, step.Line));
        }
        catch (Exception e) when (e is COMException or System.Reflection.TargetInvocationException { InnerException: COMException } && !ExcelSession.IsBusy(e))
        {
            refused[step.Line] = (e.InnerException ?? e).Message;
        }
    }

    /// <summary>How the cells of a range are shown: the fill, the font's color where it is not black, bold, italic and struck out; cells that show none of it are left out.</summary>
    [SupportedOSPlatform("windows")]
    static string Looks(Step step, dynamic sheet, Dictionary<int, string> refused)
    {
        var invariant = CultureInfo.InvariantCulture;
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            json.WriteStartObject();
            json.WriteString("q", step.Source);
            json.WriteString("at", step.Sheet + "!" + step.Target);
            json.WriteStartObject("looks");
            dynamic range = sheet.Range[step.Target];
            int rows = range.Rows.Count, columns = range.Columns.Count;
            for (var r = 1; r <= rows; r++)
            {
                for (var c = 1; c <= columns; c++)
                {
                    dynamic cell = range.Cells[r, c];
                    dynamic shown = cell.DisplayFormat;
                    var words = new List<string>();
                    if (Convert.ToInt32(shown.Interior.Pattern, invariant) != -4142)
                        words.Add("fill=" + Rgb(shown.Interior.Color));
                    if (Convert.ToInt64(shown.Font.Color, invariant) != 0)
                        words.Add("color=" + Rgb(shown.Font.Color));
                    if (shown.Font.Bold is true)
                        words.Add("bold");
                    if (shown.Font.Italic is true)
                        words.Add("italic");
                    if (shown.Font.Strikethrough is true)
                        words.Add("strike");
                    if (words.Count > 0)
                        json.WriteString((string)cell.Address(false, false), string.Join(' ', words));
                }
            }
            json.WriteEndObject();
            if (refused.Count > 0)
            {
                json.WriteStartObject("refused");
                foreach (var (number, message) in refused.OrderBy(r => r.Key))
                    json.WriteString(number.ToString(invariant), message);
                json.WriteEndObject();
            }
            json.WriteEndObject();
        }
        return Encoding.UTF8.GetString(buffer.ToArray());
    }
}
