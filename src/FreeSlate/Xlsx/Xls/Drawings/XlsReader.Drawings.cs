namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsReader
{
    /// <summary>The records of a chart whose BOF was just read, to its EOF.</summary>
    /// <param name="sheet">The sheet the chart is, or null for one that stands in a sheet.</param>
    XlsChart Chart(XlsSheet? sheet = null)
    {
        var around = externs;
        if (sheet == null)
            externs = [];
        var chart = new XlsChart { Page = sheet ?? new XlsSheet() };
        new SheetReader(this, chart.Page, chart: chart).Read();
        // In a file older than BIFF8 a chart lists the sheets it refers to itself, or its sheet does.
        chart.Sheets = externs.Count > 0 ? externs : around;
        chart.FirstName = firstName;
        externs = around;
        return chart;
    }

    /// <summary>
    /// A record with data of Office Art for headers and footers ([MS-XLS] 2.4.138): the store of their pictures, or the
    /// shapes of a sheet. Its head has 14 bytes, the thirteenth of which says which of both it is.
    /// </summary>
    static (bool Store, byte[] Data)? HeaderPicture(BiffRecord record) =>
        record.Length <= 14 ? null : ((record.Span[12] & 2) != 0, record.Span[14..].ToArray());

    sealed partial class SheetReader
    {
        void HeaderPictures()
        {
            if (HeaderPicture(record) is ({ } store, { } data) && !store)
                (sheet.HeaderPictures ??= new XlsDrawing()).Data(data);
        }

        /// <summary>
        /// Takes a record that says something of the chart; how it is printed, its window and its protection are said as those of a sheet.
        /// What stands in the chart with a BOF of its own is passed over.
        /// </summary>
        bool OfChart(XlsChart chart)
        {
            var type = record.Type;
            if (IsBof(type))
            {
                owner.Skip();
                return true;
            }
            switch (type)
            {
                case Rt.MsoDrawing when !owner.Older:
                    chart.Drawing.Data(record);
                    return true;
                case Rt.Obj when !owner.Older:
                    chart.Drawing.Object(record);
                    return true;
                case Rt.TxO when !owner.Older:
                    chart.Drawing.Text(record);
                    return true;
                case >= 0x1000 and < 0x1100 or >= 0x0850 and < 0x0900 and not (Rt.HeaderFooter or Rt.Plv) or Rt.Dimensions or Rt.Number or Rt.Label or Rt.Blank or Rt.BoolErr:
                    chart.Records.Add((type, record.ToArray()));
                    return true;
                default:
                    return false;
            }
        }

        XlsObject? lastObject;

        /// <summary>A chart in the sheet: it belongs to the object before it.</summary>
        void Chart()
        {
            var chart = owner.Chart();
            if (lastObject is { ChartRecords: null } o)
                (o.ChartRecords, chart.Frame) = (chart, o.Frame);
        }

        /// <summary>An object of the drawing layer: the box of a note, a chart, a picture, a control, a shape.</summary>
        void Object()
        {
            // The objects of Excel 3 and 4 are laid out in a way of their own, which is not read.
            if (owner.Older && owner.book.Version < Biff5)
                return;
            lastObject = (owner.Older ? (olderObjects ??= new OlderObjects(sheet.Drawing, Numbered())).Add(record) : sheet.Drawing.Object(record)) ?? lastObject;
        }

        OlderObjects? olderObjects;

        /// <summary>The number of the sheet among those of an older file that have objects or notes.</summary>
        int Numbered()
        {
            if (sheet.Drawing.Number < 0)
            {
                sheet.Drawing.Number = owner.numbered++;
                sheet.Drawing.Names = (owner.externs, owner.firstName);
            }
            return sheet.Drawing.Number;
        }
    }
}
