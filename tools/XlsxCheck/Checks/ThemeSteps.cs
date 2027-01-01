using System.IO.Compression;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// Which theme a workbook is shown in that names one of Excel's own by a number (defaultThemeVersion): that one, whatever its theme part says. Measured with workbooks whose
/// part has a red accent and Arial in it, and what Excel writes once a color or a font of the theme is changed: no number any more.
/// </summary>
sealed class ThemeSteps : SmallSteps
{
    public override string Name => "themes";

    public override void Run(string folder)
    {
        foreach (var (version, accent, heading, body) in new[]
        {
            ("123820", 0x4F81BDu, "Cambria", "Calibri"), ("124226", 0x4F81BDu, "Cambria", "Calibri"), ("166925", 0x4472C4u, "Calibri Light", "Calibri"), ("202300", 0x156082u, "Aptos Display", "Aptos Narrow"),
            ("153222", 0xFF0000u, "Calibri Light", "Arial"), ("164011", 0xFF0000u, "Calibri Light", "Arial"), ("202301", 0xFF0000u, "Calibri Light", "Arial"), ("0", 0xFF0000u, "Calibri Light", "Arial"),
            ("", 0xFF0000u, "Calibri Light", "Arial"),
        })
        {
            var book = Workbook.Open(Red(version));
            Is($"the theme of {(version.Length > 0 ? version : "no version")}", (accent, heading, body), (book.Theme.Colors[4], book.Theme.HeadingFont, book.Theme.BodyFont));
            Is($"what a cell in it shows, {version}", (accent, body), (book.Sheets[0].DisplayFormat("A1").Fill?.Foreground is { } color ? book.Styles.Resolve(color) : null, book.Sheets[0].DisplayFormat("A1").Font.Name));
            Is($"its theme untouched, {version}", true, Part(book.ToArray(), "theme/theme").Contains("FF0000", StringComparison.Ordinal));
        }
        Is("without a part", (0x4F81BDu, "Calibri"), Workbook.Open(Red("124226", bare: true)) is var old ? (old.Theme.Colors[4], old.Theme.BodyFont) : default);

        var changed = Workbook.Open(Red("202300"));
        changed.History.Begin("a color");
        changed.Theme = changed.Theme with { Colors = [.. changed.Theme.Colors.Select((c, i) => i == 5 ? 0x00FF00u : c)] };
        var file = changed.ToArray();
        Is("a theme of its own names no version", false, Part(file, "xl/workbook").Contains("defaultThemeVersion", StringComparison.Ordinal));
        Is("its colors", (0x156082u, 0x00FF00u, "Aptos Narrow"), Workbook.Open(file) is var again ? (again.Theme.Colors[4], again.Theme.Colors[5], again.Theme.BodyFont) : default);
        changed.History.Undo();
        Is("as it was", (true, 0x156082u, 0xE97132u), (Part(changed.ToArray(), "xl/workbook").Contains("defaultThemeVersion=\"202300\"", StringComparison.Ordinal), changed.Theme.Colors[4], changed.Theme.Colors[5]));
        Is("as an .xls file", (0x4F81BDu, "Calibri"), Workbook.Open(Workbook.Open(Red("124226")).ToArray(WorkbookFormat.Excel97)) is var xls ? (xls.Theme.Colors[4], xls.Theme.BodyFont) : default);
    }

    /// <summary>A workbook that names a version of Excel's theme, with a red accent and Arial in its part, or without one.</summary>
    static byte[] Red(string version, bool bare = false)
    {
        var book = Workbook.Create();
        book.Sheets[0].Format("A1", new FormatChange { Fill = CellFill.Solid(StyleColor.FromTheme(4)) });
        using var stream = new MemoryStream();
        stream.Write(book.ToArray());
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            Edit("xl/workbook.xml", text =>
            {
                text = System.Text.RegularExpressions.Regex.Replace(text, " defaultThemeVersion=\"[^\"]*\"", "");
                return version.Length == 0 ? text : text.Contains("<workbookPr", StringComparison.Ordinal) ? text.Replace("<workbookPr", $"<workbookPr defaultThemeVersion=\"{version}\"", StringComparison.Ordinal)
                    : text.Replace("<sheets>", $"<workbookPr defaultThemeVersion=\"{version}\"/><sheets>", StringComparison.Ordinal);
            });
            Edit("xl/theme/theme1.xml", text => text.Replace("<a:accent1><a:srgbClr val=\"4472C4\"/>", "<a:accent1><a:srgbClr val=\"FF0000\"/>", StringComparison.Ordinal)
                .Replace("<a:latin typeface=\"Calibri\"/>", "<a:latin typeface=\"Arial\"/>", StringComparison.Ordinal));
            if (bare)
            {
                archive.GetEntry("xl/theme/theme1.xml")!.Delete();
                Edit("xl/_rels/workbook.xml.rels", text => System.Text.RegularExpressions.Regex.Replace(text, "<Relationship [^>]*theme1.xml[^>]*/>", ""));
                Edit("[Content_Types].xml", text => System.Text.RegularExpressions.Regex.Replace(text, "<Override [^>]*theme1.xml[^>]*/>", ""));
            }

            void Edit(string name, Func<string, string> change)
            {
                using var content = archive.GetEntry(name)!.Open();
                var text = change(new StreamReader(content).ReadToEnd());
                content.SetLength(0);
                content.Write(System.Text.Encoding.UTF8.GetBytes(text));
            }
        }
        return stream.ToArray();
    }

    static string Part(byte[] file, string name)
    {
        using var archive = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(archive.Entries.First(e => e.FullName.Contains(name, StringComparison.Ordinal) && !e.FullName.Contains("_rels", StringComparison.Ordinal)).Open());
        return reader.ReadToEnd();
    }
}
