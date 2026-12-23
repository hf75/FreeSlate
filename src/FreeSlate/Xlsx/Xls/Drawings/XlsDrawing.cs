using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The drawing layer of a sheet or a chart as its records tell it: the data of Office Art, which stand in pieces between
/// the records of the objects and texts the shapes belong to.
/// </summary>
sealed class XlsDrawing
{
    readonly MemoryStream data = new();

    public readonly List<XlsObject> Objects = [];
    public readonly List<XlsTextBox> Texts = [];

    /// <summary>The shapes of a sheet older than Excel 97, which has no data of Office Art: its objects say how they look.</summary>
    public List<ArtShape>? Own;

    /// <summary>The number of such a sheet among those with objects or notes, or -1: its shapes' numbers count on from 1,024 times the one after it.</summary>
    public int Number = -1;

    /// <summary>What the formulas of an older sheet's objects count in: its list of sheets, and how many names of the workbook stand before its own.</summary>
    public (List<XlsExternSheet>? Sheets, int FirstName) Names;

    /// <summary>The shapes from the hindmost to the foremost.</summary>
    public List<ArtShape> Shapes() => Own ?? (data.Length == 0 ? [] : ArtDrawing.Read(data.ToArray(), Objects, Texts));

    public void Data(BiffRecord record) => data.Write(record.Span);
    public void Data(byte[] piece) => data.Write(piece);

    /// <summary>
    /// An object ([MS-XLS] 2.4.181 Obj). Once a drawing has more bytes than a record holds, the pieces that follow stand in
    /// Continue records behind the objects and texts (two of the test files).
    /// </summary>
    public XlsObject? Object(BiffRecord record)
    {
        var end = record.NextBreak(0);
        // The list of a list box may itself be too long for one record.
        while (end == BiffStream.MostData && end < record.Length)
            end = record.NextBreak(end);
        var result = XlsObject.Read(record.Span[..end]);
        if (result != null)
        {
            result.Place = (int)data.Length;
            Objects.Add(result);
        }
        Rest(record, end);
        return result;
    }

    void Rest(BiffRecord record, int from)
    {
        if (from < record.Length)
            data.Write(record.Span[from..]);
    }

    /// <summary>The text of a shape ([MS-XLS] 2.4.329 TxO): its characters and what formats them stand in Continue records of their own after it.</summary>
    public void Text(BiffRecord record)
    {
        var end = record.NextBreak(0);
        if (end < 14)
            return;
        var text = new XlsTextBox { Place = (int)data.Length, Owner = Objects.LastOrDefault() };
        var options = record.U16();
        text.Horizontal = options >> 1 & 7;
        text.Vertical = options >> 4 & 7;
        text.Locked = (options & 0x200) != 0;
        text.Rotation = record.U16();
        (text.Pressed, text.Key) = (record.U16(), record.U16());
        record.Skip(2);
        var count = record.U16();
        var size = record.U16();
        text.EmptyFont = record.Position + 2 <= end ? record.U16() : 0;
        // The formula of the cell the text comes from: its size, then the size of its tokens and four bytes before them.
        if (record.Position + 8 <= end)
        {
            var rest = record.Span[record.Position..end];
            int whole = BinaryPrimitives.ReadUInt16LittleEndian(rest), tokens = BinaryPrimitives.ReadUInt16LittleEndian(rest[2..]) & 0x7FFF;
            if (whole >= 6 && tokens > 0 && 8 + tokens <= rest.Length)
                text.Formula = new XlsFormula(rest.Slice(8, tokens).ToArray(), []);
        }
        record.Position = end;
        if (count > 0 && end < record.Length)
        {
            try
            {
                text.Text = record.Chars(Math.Min(count, record.Remaining), false);
                record.Position = record.NextBreak(record.Position - 1);
                if (size >= 16)
                {
                    var runs = new List<(int, int)>();
                    for (var i = 0; i < size / 8 && record.Remaining >= 8; i++)
                    {
                        var run = (record.U16(), record.U16());
                        record.Skip(4);
                        // The last one says no more than where the text ends.
                        if (i < size / 8 - 1)
                            runs.Add(run);
                    }
                    text.Runs = [.. runs];
                    record.Position = record.NextBreak(record.Position - 1);
                }
            }
            catch (InvalidDataException)
            {
                // A text cut short: the shape stays empty.
                record.Position = record.Length;
            }
        }
        Texts.Add(text);
        Rest(record, record.Position);
    }
}
