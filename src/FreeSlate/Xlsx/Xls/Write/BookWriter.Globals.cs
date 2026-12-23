using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

// The globals of the file: everything its sheets share, in the order Excel writes it ([MS-XLS] 2.1.7.20.3).
sealed partial class BookWriter
{
    /// <summary>Text is stored in Unicode (code page 1200), which every version since 97 reads.</summary>
    const int Unicode = 1200;

    void Globals()
    {
        var properties = Child(root, "workbookPr");
        Beginning(output, 0x0005);
        Encryption();
        if (template)
            output.Record(Rt.Template);
        output.Record(Rt.InterfaceHdr, Unicode);
        output.Record(Rt.Mms, 0);
        output.Record(Rt.InterfaceEnd);
        // Who writes the file: 112 bytes, a text padded with blanks. The engine names nobody.
        output.Begin(Rt.WriteAccess).U16(2).U8(0).Bytes(Blanks(109)).End();
        Sharing();
        output.Record(Rt.CodePage, Unicode);
        output.Record(Rt.Dsf, 0);
        output.Record(Rt.Excel9File);
        SheetNumbers();
        Macros(properties);
        // How many groups Excel's functions have; the format says it of every file.
        output.Record(Rt.BuiltInFnGroupCount, 17);
        if (Text(Child(root, "oleSize"), "ref") is { } size && RangeRef.TryParse(size, out var shown) && Within(shown) is { } object97)
            output.Begin(Rt.OleObjectSize).U16(0).U16(object97.Row).U16(object97.LastRow).U8(object97.Column).U8(object97.LastColumn).End();
        Protection();
        Windows();
        output.Record(Rt.Backup, Flag(properties, "backupFile"));
        output.Record(Rt.HideObj, Text(properties, "showObjects") switch { "placeholders" => 1, "none" => 2, _ => 0 });
        output.Record(Rt.Date1904, book.Date1904);
        output.Record(Rt.CalcPrecision, Flag(Child(root, "calcPr"), "fullPrecision", true));
        output.Record(Rt.RefreshAll, Flag(properties, "refreshAllConnections"));
        output.Record(Rt.BookBool, (Flag(properties, "saveExternalLinkValues", true) ? 0 : 1)
            | Text(properties, "updateLinks") switch { "never" => 1, "always" => 2, _ => 0 } << 5
            | (Flag(properties, "showBorderUnselectedTables", true) ? 0 : 0x0100));
        styles.Write(output);
        PivotCaches();
        Views();
        output.Record(Rt.UsesElfs, 0);
        Sheets();
        // What cells say about the members of a cube they show (MdtInfo … Mdb) would stand here. Excel writes none of it for
        // arrays that spill (measured), and the engine keeps nothing of cubes.
        Threads();
        output.Begin(Rt.Country).U16(Country()).U16(Country()).End();
        Links();
        // The number of the calculation that made the values has 18 bits; the two before them say that it knew the formulas of
        // 2018 and later, which the .xlsx says by names (measured: 191029 becomes 977461, and Excel reads it as 191029).
        var number = (Whole(Child(root, "calcPr"), "calcId") ?? 0) & 0x3FFFF;
        var spilling = Children(Child(Extension(root, "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"), "calcFeatures"), "feature").Any(f => Text(f, "name") == "microsoft.com:Single");
        output.Begin(Rt.RecalcId).U16(Rt.RecalcId).U16(0).I32(number | (spilling && number > 0 ? 0xC0000 : 0)).End();
        DrawingGroup();
        strings.Write(output, 0);
        WebPages();
        BookSettings(properties);
        ConnectionRecords();
        Theme();
        output.BeginFuture(Rt.CompressPictures).I32(Flag(properties, "autoCompressPictures", true) ? 1 : 0).End();
        // Whether the compatibility checker stays away when the workbook is saved: Excel asks for it in every file it saves so.
        output.BeginFuture(Rt.Compat12).I32(0).End();
        output.Record(Rt.Eof);
    }

    static byte[] Blanks(int count)
    {
        var blanks = new byte[count];
        blanks.AsSpan().Fill((byte)' ');
        return blanks;
    }

    /// <summary>
    /// The first record of a substream: the version (BIFF8), what the substream is of (the globals 5, a worksheet 0x10, a
    /// chart 0x20, a macro sheet 0x40), and the build, year and flags Excel 16 writes: a file of Windows, last saved by a
    /// version that knows everything the format got later.
    /// </summary>
    public static void Beginning(BiffWriter output, int kind) =>
        output.Begin(Rt.Bof).U16(0x0600).U16(kind).U16(0x4F5A).U16(0x07CD).I32(0x000200C1).I32(0x00000806).End();

    /// <summary>What part of a range the format's sheets have; null for one beyond them.</summary>
    public static RangeRef? Within(in RangeRef range) =>
        range.Row >= Rows || range.Column >= Columns ? null
        : new RangeRef(range.Row, range.Column, Math.Min(range.LastRow, Rows - 1), Math.Min(range.LastColumn, Columns - 1));

    /// <summary>The numbers the sheets keep when they change their places.</summary>
    void SheetNumbers()
    {
        // Above this many the record would not fit, and Excel leaves it out ([MS-XLS] 2.4.241).
        if (book.Sheets.Count > 4112)
            return;
        output.Begin(Rt.RrTabId);
        for (var i = 0; i < book.Sheets.Count; i++)
            output.U16(SheetId(i));
        output.End();
    }

    /// <summary>The number a sheet keeps, by its place.</summary>
    int SheetId(int index) => Whole(Children(Child(root, "sheets"), "sheet").ElementAtOrDefault(index), "sheetId", 1, 0xFFFF) ?? index + 1;

    void Windows()
    {
        var views = Children(Child(root, "bookViews"), "workbookView").ToList();
        for (var i = 0; i < Math.Max(1, views.Count); i++)
        {
            var view = views.ElementAtOrDefault(i);
            var flags = (Text(view, "visibility") switch { "hidden" => 0x01, "veryHidden" => 0x04, _ => 0 }) | (Flag(view, "minimized") ? 0x02 : 0)
                | (Flag(view, "showHorizontalScroll", true) ? 0x08 : 0) | (Flag(view, "showVerticalScroll", true) ? 0x10 : 0)
                | (Flag(view, "showSheetTabs", true) ? 0x20 : 0) | (Flag(view, "autoFilterDateGrouping", true) ? 0 : 0x40);
            output.Begin(Rt.Window1);
            output.U16(Whole(view, "xWindow", short.MinValue, short.MaxValue) ?? 0).U16(Whole(view, "yWindow", short.MinValue, short.MaxValue) ?? 0);
            output.U16(Whole(view, "windowWidth", 1, short.MaxValue) ?? 24_000).U16(Whole(view, "windowHeight", 1, short.MaxValue) ?? 12_000).U16(flags);
            var last = Math.Max(0, sheets.Count - 1);
            output.U16(Whole(view, "activeTab", 0, last) ?? 0).U16(Whole(view, "firstSheet", 0, last) ?? 0);
            output.U16(Math.Max(1, sheets.Count(s => s.IsSelected(i)))).U16(Whole(view, "tabRatio", 0, 1000) ?? 600).End();
        }
    }

    /// <summary>The list of the sheets; where each begins is filled in when the length of what stands before it is known.</summary>
    void Sheets()
    {
        for (var i = 0; i < sheets.Count; i++)
        {
            var sheet = book.Sheets[i];
            output.Begin(Rt.BoundSheet8);
            sheets[i].Listed = output.Length;
            output.I32(0).U8(sheet.Visibility switch { SheetVisibility.Hidden => 1, SheetVisibility.VeryHidden => 2, _ => 0 });
            output.U8(sheets[i].Type).ShortText(sheet.Name).End();
        }
    }

    void Threads()
    {
        var calculation = Child(root, "calcPr");
        var count = Whole(calculation, "concurrentManualCount", 1, 1024);
        output.BeginFuture(Rt.Mtrsettings).I32(Flag(calculation, "concurrentCalc", true) ? 1 : 0).I32(count == null ? 0 : 1).I32(count ?? 1).End();
        output.BeginFuture(Rt.ForceFullCalculation).I32(Flag(calculation, "forceFullCalc") ? 1 : 0).End();
    }

    /// <summary>The links to sheets and other workbooks, then the names, whose formulas may ask for more links.</summary>
    void Links()
    {
        var names = new BiffWriter();
        links.WriteNames(names, name => Encode(name));
        links.WriteLinks(output);
        output.Append(names.Written);
    }

    void BookSettings(XElement? properties)
    {
        output.BeginFuture(Rt.BookExt).I32(0x16);
        output.I32((Flag(Child(root, "fileRecoveryPr"), "autoRecover", true) ? 0 : 1) | (Flag(properties, "hidePivotFieldList") ? 2 : 0) | (Flag(properties, "filterPrivacy") ? 4 : 0));
        output.U8(Flag(properties, "showInkAnnotation", true) ? 2 : 0).U8((Flag(properties, "publishItems") ? 2 : 0) | (Flag(properties, "showPivotChartFilter") ? 4 : 0)).End();
    }

    /// <summary>Whether a theme has the colors and fonts of the one Excel 2007 gives every workbook.</summary>
    static bool IsFirstTheme(XElement? theme)
    {
        uint[] colors = [0x000000, 0xFFFFFF, 0x1F497D, 0xEEECE1, 0x4F81BD, 0xC0504D, 0x9BBB59, 0x8064A2, 0x4BACC6, 0xF79646, 0x0000FF, 0x800080];
        var elements = Child(theme, "themeElements");
        var scheme = (Child(elements, "clrScheme")?.Elements() ?? []).ToList();
        if (scheme.Count != colors.Length)
            return false;
        for (var i = 0; i < colors.Length; i++)
        {
            var color = scheme[i].Elements().FirstOrDefault();
            if (!uint.TryParse(Text(color, "lastClr") ?? Text(color, "val"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb) || rgb != colors[i])
                return false;
        }
        var fonts = Child(elements, "fontScheme");
        return Text(Child(Child(fonts, "majorFont"), "latin"), "typeface") == "Cambria" && Text(Child(Child(fonts, "minorFont"), "latin"), "typeface") == "Calibri";
    }

    /// <summary>
    /// The theme as the package within the file that holds its part ([MS-XLS] 2.4.326). The version 0 says that the theme is
    /// the workbook's own, so that every program reads the one given here instead of its own of that version.
    /// </summary>
    void Theme()
    {
        if (Related(book.Part, "theme") is not { } part)
        {
            // Without a theme part: that of Excel 2007, whose colors the format's own names stand for.
            output.BeginFuture(Rt.Theme).I32(124_226).End();
            return;
        }
        // Which of Excel's themes it is, as the .xlsx says it; the first one's data every version has. A workbook may say so
        // and have other colors: programs change the theme and leave the number.
        var version = Whole(Child(root, "workbookPr"), "defaultThemeVersion", 0, int.MaxValue) ?? 0;
        if (version == 124_226)
        {
            if (IsFirstTheme(Root(part)))
            {
                output.BeginFuture(Rt.Theme).I32(version).End();
                return;
            }
            version = 0;
        }
        if (version is not (123_820 or 166_925 or 202_300))
            version = 0;
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            const string Types = "http://schemas.openxmlformats.org/package/2006/content-types";
            const string Relations = "http://schemas.openxmlformats.org/package/2006/relationships";
            const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            const string Declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
            void Entry(string name, byte[] data)
            {
                var entry = archive.CreateEntry(name, CompressionLevel.Optimal);
                entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var stream = entry.Open();
                stream.Write(data);
            }
            void Markup(string name, string markup) => Entry(name, System.Text.Encoding.UTF8.GetBytes(Declaration + markup));
            // A picture the theme's fills use comes with it.
            var pictures = book.Package.Relationships(part).Where(r => !r.External && Exists(r.Target)).ToList();
            var kinds = string.Concat(pictures.Select(p => Path.GetExtension(p.Target).TrimStart('.').ToLowerInvariant()).Distinct()
                .Select(e => $"<Default Extension=\"{e}\" ContentType=\"{(e == "jpg" ? "image/jpeg" : "image/" + e)}\"/>"));
            Markup("[Content_Types].xml", $"<Types xmlns=\"{Types}\">{kinds}<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/theme/theme/themeManager.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.themeManager+xml\"/>"
                + "<Override PartName=\"/theme/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/></Types>");
            Markup("_rels/.rels", $"<Relationships xmlns=\"{Relations}\"><Relationship Id=\"rId1\" Type=\"{Office}/officeDocument\" Target=\"theme/theme/themeManager.xml\"/></Relationships>");
            Markup("theme/theme/themeManager.xml", "<a:themeManager xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/>");
            Entry("theme/theme/theme1.xml", Bytes(part));
            Markup("theme/theme/_rels/themeManager.xml.rels", $"<Relationships xmlns=\"{Relations}\"><Relationship Id=\"rId1\" Type=\"{Office}/theme\" Target=\"theme1.xml\"/></Relationships>");
            if (pictures.Count > 0)
            {
                Markup("theme/theme/_rels/theme1.xml.rels", $"<Relationships xmlns=\"{Relations}\">" + string.Concat(pictures.Select((p, i) =>
                    $"<Relationship Id=\"{p.Id}\" Type=\"{Office}/image\" Target=\"../media/image{(i + 1).ToString(CultureInfo.InvariantCulture)}{Path.GetExtension(p.Target).ToLowerInvariant()}\"/>")) + "</Relationships>");
                for (var i = 0; i < pictures.Count; i++)
                    Entry($"theme/media/image{(i + 1).ToString(CultureInfo.InvariantCulture)}{Path.GetExtension(pictures[i].Target).ToLowerInvariant()}", Bytes(pictures[i].Target));
            }
        }
        output.BeginFuture(Rt.Theme).I32(version).Bytes(buffer.GetBuffer().AsSpan(0, (int)buffer.Length)).End();
    }

    /// <summary>The country whose settings the workbook was made with: the international telephone prefix, as the format has it; Excel asks for it to read names of functions and formats.</summary>
    int Country()
    {
        var name = book.Culture.Name;
        var region = name.Length >= 5 && name[^3] == '-' ? name[^2..].ToUpperInvariant() : name.Length == 2 ? name.ToUpperInvariant() : "";
        return region switch
        {
            "CA" => 2, "MX" => 52, "BR" => 55, "RU" => 7, "GR" or "EL" => 30, "NL" => 31, "BE" => 32, "FR" => 33, "ES" => 34, "HU" => 36, "IT" => 39, "CH" => 41, "AT" => 43,
            "GB" => 44, "DK" or "DA" => 45, "SE" or "SV" => 46, "NO" or "NB" => 47, "PL" => 48, "DE" => 49, "AU" => 61, "NZ" => 64, "JP" or "JA" => 81, "KR" or "KO" => 82, "CN" or "ZH" => 86, "TR" => 90,
            "PT" => 351, "FI" => 358, "CZ" or "CS" => 420, "TW" => 886, "IL" or "HE" => 972, _ => 1,
        };
    }

    /// <summary>
    /// The place of the drawing group: what the drawings of all sheets share, their pictures, their colors and how many
    /// shapes each has ([MS-ODRAW] 2.2.12, in MsoDrawingGroup). It follows the drawings of the sheets, which are written
    /// before (<see cref="SheetRecords.Drawings"/>), so that what they gathered is known here.
    /// </summary>
    partial void DrawingGroup();
}
