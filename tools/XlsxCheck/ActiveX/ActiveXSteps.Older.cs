using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using XlsxCheck.Vba;

namespace XlsxCheck.ActiveX;

// Controls in groups as Excel 2007 kept them, and the tab key.
public sealed partial class ActiveXSteps
{
    /// <summary>
    /// A group of controls that stands in the older drawing alone, its members without an anchor, in the group's own units: each control is
    /// where Excel shows it (as those of poi's 45540_form_Header.xlsx are, whose places Excel told).
    /// </summary>
    void GroupedBefore2010()
    {
        // 200 by 100 points at 150, 300 with 400 by 200 units that begin at 10, 20; a group in it of 100 by 50 of its units.
        const string outer = "<v:group id=\"_x0000_s1100\" style='position:absolute;margin-left:150pt;margin-top:300pt;width:200pt;height:100pt;z-index:9' coordorigin=\"10,20\" coordsize=\"400,200\">",
            inner = "<v:group style='position:absolute;left:210;top:120;width:200;height:100' coordsize=\"100,50\">";
        var file = Changed(SheetFormSteps.Make().Book.ToArray(), (name, text) => name switch
        {
            _ when name.StartsWith("xl/drawings/vmlDrawing", StringComparison.Ordinal) => Vml(text),
            _ when name.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal) => Plain().Replace(text, "<control xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" shapeId=\"$1\" r:id=\"$2\" name=\"$3\"/>"),
            _ => text,
        });
        string Vml(string text)
        {
            var shapes = Shape().Matches(text).ToDictionary(m => m.Groups[1].Value, m => m.Value);
            string Member(string name, string place) => Anchored().Replace(Styled().Replace(shapes[name], $"style='position:absolute;{place}'", 1), "");
            foreach (var name in (string[])["Yes", "Choice"])
                text = text.Replace(shapes[name], "", StringComparison.Ordinal);
            return text.Replace("</xml>", outer + "<o:lock v:ext=\"edit\" text=\"t\"/>" + Member("Yes", "left:10;top:20;width:160;height:36") + inner + Member("Choice", "left:0;top:10;width:90;height:18") + "</v:group></v:group></xml>", StringComparison.Ordinal);
        }
        static string Places(Worksheet sheet) => string.Join('|', Controls(sheet).Select(c => c.Drawing).OrderBy(d => d.Name, StringComparer.Ordinal).Select(d => Text($"{d.Name} {d.Left:0.##} {d.Top:0.##} {d.Width:0.##} {d.Height:0.##}")));

        using var book = Workbook.Open(file);
        var sheet = book.Sheets[0];
        const string all = "Choice 250 360 90 18|Go 6 6 60 24|Word 6 40 78 18|Yes 150 300 80 18";
        Is("controls of a group of Excel 2007", all, Places(sheet));
        var user = new User(sheet);
        user.Click("Yes", 8, 9);
        Is("they are worked", true, Controls(sheet).First(c => c.Drawing.Name == "Yes").Value);
        foreach (var format in (WorkbookFormat[])[WorkbookFormat.OpenXml, WorkbookFormat.Binary])
        {
            using var again = Workbook.Open(book.ToArray(format));
            Is($"{format}: they stay in it", ("Choice 250 360 90 18|Yes 150 300 80 18", 2), (string.Join('|', Places(again.Sheets[0]).Split('|').Where(p => p[0] is 'C' or 'Y')), Group().Count(LegacyOf(again))));
        }
        var choice = Controls(sheet).First(c => c.Drawing.Name == "Choice").Drawing;
        book.History.Begin("Move");
        (choice.Left, choice.Top) = (201, 330);
        Is("moved in its group", "Choice 201 330 90 18", Places(sheet).Split('|')[0]);
        using (var again = Workbook.Open(book.ToArray()))
            Is("and in the file", "Choice 201 330 90 18", Places(again.Sheets[0]).Split('|')[0]);
        book.History.Undo();
        Is("moved back", all, Places(sheet));
        Controls(sheet).First(c => c.Drawing.Name == "Yes").Drawing.Delete();
        using (var again = Workbook.Open(book.ToArray()))
            Is("one of them deleted", "Choice|Go|Word", string.Join('|', Places(again.Sheets[0]).Split('|').Select(p => p.Split(' ')[0])));

        static string LegacyOf(Workbook of) => System.Text.Encoding.UTF8.GetString(of.Package.ReadBytes(of.Package.PartNames.First(n => n.Contains("vmlDrawing", StringComparison.Ordinal))));
    }

    /// <summary>The tab key leaves nothing by itself, as on Excel's sheets: a macro that hears it goes on to the next control.</summary>
    void Tabbed()
    {
        var workbook = SheetFormSteps.Make();
        var sheet = workbook.Book.Sheets[0];
        var user = new User(sheet);
        user.Click("Word", 20, 10);
        user.Key(9);
        Is("the tab key alone", "Word", user.Window.Focus?.Name);
        var module = workbook.Book.Macros![sheet.CodeName!]!;
        module.Code = module.Code.Replace("    If KeyCode = vbKeyReturn", "    If KeyCode = vbKeyTab Then Me.OLEObjects(\"Choice\").Activate\r\n    If KeyCode = vbKeyReturn", StringComparison.Ordinal);
        user = new User(sheet);
        user.Click("Word", 20, 10);
        user.Type("a");
        Is("another key", "Word", user.Window.Focus?.Name);
        user.Key(9);
        Is("a macro that hears it", ("Choice", "a"), (user.Window.Focus?.Name, sheet["D2"].ToString()));
    }

    static byte[] Changed(byte[] file, Func<string, string, string> edit)
    {
        using var stream = new MemoryStream();
        stream.Write(file);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            foreach (var entry in archive.Entries.Where(e => e.FullName.EndsWith(".xml", StringComparison.Ordinal) || e.FullName.EndsWith(".vml", StringComparison.Ordinal)).ToList())
            {
                using var content = entry.Open();
                var before = new StreamReader(content).ReadToEnd();
                if (edit(entry.FullName, before) is var after && after != before)
                {
                    content.SetLength(0);
                    content.Write(System.Text.Encoding.UTF8.GetBytes(after));
                }
            }
        }
        return stream.ToArray();
    }

    [GeneratedRegex("<v:shape id=\"(\\w+)\".*?</v:shape>", RegexOptions.Singleline)]
    private static partial Regex Shape();

    [GeneratedRegex("style=\"[^\"]*\"")]
    private static partial Regex Styled();

    [GeneratedRegex("<x:Anchor>[^<]*</x:Anchor>")]
    private static partial Regex Anchored();

    [GeneratedRegex("<v:group\\b")]
    private static partial Regex Group();

    /// <summary>The entry of a control with what Excel 2010 added to it.</summary>
    [GeneratedRegex("<control\\b[^>]*?shapeId=\"(\\d+)\"[^>]*?r:id=\"(\\w+)\"[^>]*?name=\"((?:Yes|Choice))\"[^>]*>.*?</control>", RegexOptions.Singleline)]
    private static partial Regex Plain();
}
