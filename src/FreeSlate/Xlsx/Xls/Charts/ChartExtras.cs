using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// What newer versions of Excel say of a part of a chart that the older records have no room for ([MS-XLS] 2.4.70,
/// CrtMlFrt): settings under numbers, one after the other.
/// </summary>
sealed class ChartExtras
{
    public const int LogBase = 0x00, Style = 0x03, SurfaceLook = 0x1E, Symbol = 0x22, OneLevel = 0x2E, Overlay = 0x2F, BackWallThickness = 0x35, FloorThickness = 0x36, Perspective = 0x4D, RotationX = 0x4E,
        RotationY = 0x4F, RightAnglesOff = 0x50, LabelSkip = 0x51, MarkSkip = 0x52, MajorUnit = 0x53, MinorUnit = 0x54, Maximum = 0x55, Minimum = 0x56, SideWall = 0x59, LabelsOverMaximum = 0x5B, LabelsHigh = 0x5C,
        BaseUnit = 0x5F, HeightPercent = 0x65, Blanks = 0x66, MajorTimeUnit = 0x6A, MinorTimeUnit = 0x6B;

    public static readonly ChartExtras None = new();

    readonly Dictionary<int, double> values = [];
    readonly Dictionary<int, byte[]> data = [];

    public int? Number(int tag) => values.TryGetValue(tag, out var value) && value is >= int.MinValue and <= int.MaxValue ? (int)value : null;
    public double? Real(int tag) => values.TryGetValue(tag, out var value) && double.IsFinite(value) ? value : null;
    public bool? Flag(int tag) => values.TryGetValue(tag, out var value) ? value != 0 : null;
    public byte[]? Data(int tag) => data.GetValueOrDefault(tag);

    /// <summary>The settings beside the records of one part.</summary>
    public static ChartExtras Of(ChartNode node)
    {
        ChartExtras? result = null;
        foreach (var record in node.All(ChartNode.CrtMlFrt))
            (result ??= new()).Read(record.Data);
        return result ?? None;
    }

    void Read(byte[] record)
    {
        // Behind the head of 12 bytes: the length of what follows, a version, what the settings belong to.
        if (record.Length < 20)
            return;
        record = record[..(int)Math.Min(record.Length, 16L + BinaryPrimitives.ReadUInt32LittleEndian(record.AsSpan(12)))];
        var at = 20;
        int U16(int from) => from + 2 <= record.Length ? BinaryPrimitives.ReadUInt16LittleEndian(record.AsSpan(from)) : 0;
        while (at + 4 <= record.Length)
        {
            var tag = U16(at + 2);
            switch (record[at])
            {
                case 0 or 1:
                    values[tag] = 1;
                    at += 4;
                    break;
                case 2:
                    values[tag] = at + 4 < record.Length && record[at + 4] != 0 ? 1 : 0;
                    at += 6;
                    break;
                case 3:
                    if (at + 16 <= record.Length)
                        values[tag] = BinaryPrimitives.ReadDoubleLittleEndian(record.AsSpan(at + 8));
                    at += 16;
                    break;
                case 4:
                    if (at + 8 <= record.Length)
                        values[tag] = BinaryPrimitives.ReadInt32LittleEndian(record.AsSpan(at + 4));
                    at += 8;
                    break;
                case 6:
                    values[tag] = U16(at + 4);
                    at += 6;
                    break;
                case 5 or 7:
                    // A text, or data of a given length.
                    var length = at + 8 <= record.Length ? BinaryPrimitives.ReadUInt32LittleEndian(record.AsSpan(at + 4)) * (record[at] == 5 ? 2L : 1L) : record.Length;
                    if (length > record.Length - at - 8)
                        return;
                    if (record[at] == 7)
                        data[tag] = record.AsSpan(at + 8, (int)length).ToArray();
                    at += 8 + (int)length;
                    break;
                default:
                    return;
            }
        }
    }
}
