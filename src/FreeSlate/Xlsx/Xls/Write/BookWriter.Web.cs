using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

// What was published as web pages, with the settings for it ([MS-XLS] 2.4.344 WebPub, 2.4.348 WOpt).
sealed partial class BookWriter
{
    /// <summary>Which screens the pages may be made for, by their numbers.</summary>
    internal static readonly string[] Screens =
    [
        "544x376", "640x480", "720x512", "800x600", "1024x768", "1152x882", "1152x900", "1280x1024", "1600x1200", "1800x1440", "1920x1200",
    ];

    /// <summary>The names that were published, and how pages are made.</summary>
    void WebPages()
    {
        const int Named = 8, Latin = 1252;
        foreach (var item in Children(Child(root, "webPublishObjects"), "webPublishObject"))
            WebPage(output, item, Named, null);
        if (Child(root, "webPublishing") is not { } settings)
            return;
        var marks = (Flag(settings, "css", true) ? 1 : 0) | (Flag(settings, "thicket", true) ? 2 : 0) | (Flag(settings, "longFileNames", true) ? 4 : 0)
            | (Flag(settings, "vml") ? 0x10 : 0) | (Flag(settings, "allowPng") ? 0x20 : 0);
        var screen = Array.IndexOf(Screens, Text(settings, "targetScreenSize") ?? "800x600");
        var dots = Whole(settings, "dpi") is >= 19 and <= 480 and var said ? said : 96;
        // Office refuses files without a page of characters, as Excel writes them where the workbook says none (measured).
        var page = Whole(settings, "codePage") is > 0 and var named ? named : Latin;
        output.Begin(Rt.WOpt).U16(Rt.WOpt).U16(0).U16(marks).U8(screen < 0 ? 3 : screen).U8(0).I32(dots).I32(page).U16(0).End();
    }

    /// <summary>One thing that was published, or is with every saving.</summary>
    /// <param name="to">Where the record is written.</param>
    /// <param name="item">What the workbook says of it.</param>
    /// <param name="kind">What was published, as the format numbers it.</param>
    /// <param name="range">Its cells, where it is a range.</param>
    static void WebPage(BiffWriter to, System.Xml.Linq.XElement item, int kind, RangeRef? range)
    {
        const int LastOfCells = 4, Longest = 255, Again = 2, OneFile = 8;
        var file = Text(item, "destinationFile") ?? "";
        var texts = new BiffWriter();
        // The texts are counted together with the last word, and each has an even size.
        texts.Begin(Rt.WebPub);
        if (kind > LastOfCells)
            Put(Text(item, "sourceObject"));
        Put(file);
        Put(Text(item, "divId"));
        Put(Text(item, "title"));
        texts.U16(0);
        var size = texts.Size;
        texts.End();
        var archive = file.EndsWith(".mht", StringComparison.OrdinalIgnoreCase) || file.EndsWith(".mhtml", StringComparison.OrdinalIgnoreCase);
        to.Begin(Rt.WebPub);
        if (range is { } cells)
            to.Header(Rt.WebPub, cells);
        else
            to.Header(Rt.WebPub);
        to.U8(kind).U8(0).U16((Flag(item, "autoRepublish") ? Again : 0) | (archive ? OneFile : 0)).U16(0).U16(0);
        to.I32(Whole(item, "id") ?? 0).I32(size).Bytes(texts.Written[4..]).End();

        void Put(string? text)
        {
            var said = XString.Decode(text ?? "");
            if (said.Length > Longest)
                said = said[..Longest];
            var before = texts.Size;
            texts.U16(said.Length);
            if (said.Length > 0)
                texts.Uncounted(said);
            if ((texts.Size - before) % 2 != 0)
                texts.U8(0);
        }
    }

    sealed partial class SheetRecords
    {
        /// <summary>
        /// What was published of the sheet, one kind after the other as Excel writes them. The page of a chart names the
        /// shape it is, which its drawing numbers: it is not written.
        /// </summary>
        void WebPages()
        {
            const int OfRange = 4, OfChart = 5;
            foreach (var (item, kind) in Children(Section("webPublishItems"), "webPublishItem").Select(i => (Item: i, Kind: Text(i, "sourceType") switch
            {
                "sheet" => 1, "printArea" => 2, "autoFilter" => 3, "range" => OfRange, "chart" => OfChart, "pivotTable" => 6, "query" => 7, "label" => 8, _ => 0,
            })).Where(i => i.Kind is > 0 and not OfChart).OrderBy(i => i.Kind))
            {
                var range = kind == OfRange && RangeRef.TryParse(Text(item, "sourceRef") ?? "", out var cells) ? Within(cells) : null;
                if (kind != OfRange || range != null)
                    WebPage(Output, item, kind, range);
            }
        }
    }
}
