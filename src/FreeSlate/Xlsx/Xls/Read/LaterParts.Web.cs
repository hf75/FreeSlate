using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class LaterParts
{
    /// <summary>What was published as a web page, by the numbers of the format; those behind the range are named.</summary>
    static readonly string?[] Published = [null, "sheet", "printArea", "autoFilter", "range", "chart", "pivotTable", "query", "label"];

    /// <summary>The names published as web pages, and how pages are made.</summary>
    void WebPages()
    {
        var pages = globals.Where(r => r.Type == Rt.WebPub).Select(r => WebPage(r, "webPublishObject")).OfType<XElement>().ToArray();
        if (pages.Length > 0)
            Put(Workbook, With(Element("webPublishObjects", ("count", pages.Length)), pages), WorkbookOrder);
        if (globals.FirstOrDefault(r => r.Type == Rt.WOpt && r.Length >= 16) is { } settings)
        {
            settings.Position = 4;
            var marks = settings.U16();
            var screen = settings.U8();
            settings.Skip(1);
            var (dots, page) = (settings.I32(), settings.I32());
            Put(Workbook, Element("webPublishing", ("css", Bit(marks, 1, true)), ("thicket", Bit(marks, 2, true)), ("longFileNames", Bit(marks, 4, true)), ("vml", Bit(marks, 0x10)),
                ("allowPng", Bit(marks, 0x20)), ("targetScreenSize", screen < BookWriter.Screens.Length && screen != 3 ? BookWriter.Screens[screen] : null),
                ("dpi", dots is >= 19 and <= 480 and not 96 ? dots : null), ("codePage", page > 0 ? page : null)), WorkbookOrder);
        }
        changed |= pages.Length > 0 || Workbook.Element(Main + "webPublishing") != null;
    }

    /// <summary>One thing that was published; none where the record does not say what and where to.</summary>
    static XElement? WebPage(BiffRecord record, string element)
    {
        const int OfRange = 4, OfChart = 5;
        if (record.Length < 28)
            return null;
        record.Position = 4;
        var (row, last, column, lastColumn) = (record.U16(), record.U16(), record.U16(), record.U16());
        var kind = record.U8();
        record.Skip(1);
        var marks = record.U16();
        record.Skip(4);
        var id = record.I32();
        record.Skip(4);
        if (kind >= Published.Length || Published[kind] is not { } type)
            return null;
        var source = kind > OfRange ? Read() : null;
        var (file, place, title) = (Read(), Read(), Read());
        if (file.Length == 0 || kind == OfChart && string.IsNullOrEmpty(source))
            return null;
        var range = kind == OfRange && last >= row && lastColumn >= column ? new RangeRef(row, column, last, lastColumn).ToString() : null;
        var page = Element(element, ("id", id), ("divId", place));
        if (element == "webPublishItem")
        {
            page.SetAttributeValue("sourceType", type);
            page.SetAttributeValue("sourceRef", range);
        }
        if (source != null)
            page.SetAttributeValue("sourceObject", Said(source));
        page.SetAttributeValue("destinationFile", Said(file));
        if (title.Length > 0)
            page.SetAttributeValue("title", Said(title));
        if ((marks & 2) != 0)
            page.SetAttributeValue("autoRepublish", "1");
        return page;

        // A text with the count of its characters, filled up to an even size.
        string Read()
        {
            if (record.Remaining < 2)
                return "";
            var count = record.U16();
            if (count == 0)
                return "";
            var before = record.Position;
            var text = record.XLUnicodeStringNoCch(count);
            if ((record.Position - before) % 2 != 0 && record.Remaining > 0)
                record.Skip(1);
            return text;
        }
    }

    sealed partial class SheetRecords
    {
        /// <summary>What was published of the sheet.</summary>
        void WebPages()
        {
            var pages = records.Where(r => r.Type == Rt.WebPub).Select(r => WebPage(r, "webPublishItem")).OfType<XElement>().ToArray();
            if (pages.Length > 0)
                Put(With(Element("webPublishItems", ("count", pages.Length)), pages));
        }
    }
}
