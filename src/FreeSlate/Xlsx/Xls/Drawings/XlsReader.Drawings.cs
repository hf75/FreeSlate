namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsReader
{
    /// <summary>The records of a chart whose BOF was just read, to its EOF; what stands in it with a BOF of its own is passed over.</summary>
    XlsChart Chart()
    {
        var chart = new XlsChart();
        var depth = 1;
        while (stream.Read(record))
        {
            if (IsBof(record.Type))
                depth++;
            else if (record.Type == Rt.Eof && --depth == 0)
                break;
            else if (depth > 1)
                continue;
            else if (record.Type == Rt.MsoDrawing && !Older)
                chart.Drawing.Data(record);
            else if (record.Type == Rt.Obj && !Older)
                chart.Drawing.Object(record);
            else if (record.Type == Rt.TxO && !Older)
                chart.Drawing.Text(record);
            else
                chart.Records.Add((record.Type, record.ToArray()));
        }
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

        XlsObject? lastObject;

        /// <summary>A chart in the sheet: it belongs to the object before it.</summary>
        void Chart()
        {
            var chart = owner.Chart();
            if (lastObject is { ChartRecords: null } o)
                o.ChartRecords = chart;
        }

        /// <summary>An object of the drawing layer: the box of a note, a chart, a picture, a control, a shape.</summary>
        void Object() => lastObject = sheet.Drawing.Object(record) ?? lastObject;
    }
}
