using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// An object of a sheet (an OBJ record, [MS-XLS] 2.4.181): a chart, a picture, a note's box, a control, a shape. Later
/// versions keep how it looks in the drawing; what it is and what it is tied to stands here.
/// </summary>
sealed class XlsObject
{
    /// <summary>The kinds of objects.</summary>
    public const int Group = 0, Line = 1, Rectangle = 2, Oval = 3, Arc = 4, Chart = 5, Text = 6, Button = 7, Picture = 8, Polygon = 9,
        CheckBox = 11, RadioButton = 12, EditBox = 13, Label = 14, DialogBox = 15, Spinner = 16, ScrollBar = 17, ListBox = 18, GroupBox = 19,
        DropDown = 20, Note = 25, Drawing = 30;

    /// <summary>How many bytes of the sheet's drawing stand before the record.</summary>
    public int Place;
    public int Kind, Id, Flags;

    /// <summary>The parts of the record by their numbers: a control's state, what it is tied to, a picture's source.</summary>
    public List<(int Type, byte[] Data)> Parts = [];

    /// <summary>The records of the chart the object shows.</summary>
    public XlsChart? ChartRecords;

    /// <summary>The fill, the line and the frame of a chart of Excel 5.0 or 95, ten bytes of its object's record.</summary>
    public byte[]? Frame;

    public byte[]? Part(int type) => Parts.Find(p => p.Type == type).Data;

    /// <summary>Whether the cells it stands on may be edited while the sheet is protected, whether it is printed.</summary>
    public bool Locked => (Flags & 0x0001) != 0;
    public bool Printed => (Flags & 0x0010) != 0;

    /// <summary>Whether Excel made it for its own use, as the buttons of filters and of lists of allowed values.</summary>
    public bool ForExcel => (Flags & 0x0100) != 0;

    /// <summary>Whether Excel chooses the fill and the line itself.</summary>
    public bool AutomaticFill => (Flags & 0x2000) != 0;
    public bool AutomaticLine => (Flags & 0x4000) != 0;

    /// <summary>The object of a record of BIFF8: parts of a type and a length each, the first of which says what it is.</summary>
    public static XlsObject? Read(ReadOnlySpan<byte> data)
    {
        if (data.Length < 10 || BinaryPrimitives.ReadUInt16LittleEndian(data) != 0x15)
            return null;
        var result = new XlsObject
        {
            Kind = BinaryPrimitives.ReadUInt16LittleEndian(data[4..]),
            Id = BinaryPrimitives.ReadUInt16LittleEndian(data[6..]),
            Flags = BinaryPrimitives.ReadUInt16LittleEndian(data[8..]),
        };
        var at = 4 + BinaryPrimitives.ReadUInt16LittleEndian(data[2..]);
        while (at + 4 <= data.Length)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(data[at..]);
            int length = BinaryPrimitives.ReadUInt16LittleEndian(data[(at + 2)..]);
            if (type == 0)
                break;
            // A list's own part does not say its length as the others do: it is the last one.
            if (type == 0x13)
                length = data.Length - at - 4;
            length = Math.Min(length, data.Length - at - 4);
            result.Parts.Add((type, data.Slice(at + 4, length).ToArray()));
            at += 4 + length;
        }
        return result;
    }
}

/// <summary>The text of a shape or a note (a TXO record, [MS-XLS] 2.4.329): its characters, the fonts of its parts, how it is aligned.</summary>
sealed class XlsTextBox
{
    /// <summary>How many bytes of the sheet's drawing stand before the record.</summary>
    public int Place;

    /// <summary>The object whose record stands before the text's.</summary>
    public XlsObject? Owner;
    public string Text = "";
    public (int At, int Font)[]? Runs;

    /// <summary>The font of a text without characters.</summary>
    public int EmptyFont;

    /// <summary>Stands for the font of the controls of Windows, where a file names none for them.</summary>
    public const int OfControls = -1;

    /// <summary>1 left, 2 center, 3 right, 4 justified, 7 distributed.</summary>
    public int Horizontal = 1;

    /// <summary>1 top, 2 center, 3 bottom, 4 justified, 7 distributed.</summary>
    public int Vertical = 1;

    /// <summary>0 upright, 1 letters one below the other, 2 turned to the left, 3 to the right.</summary>
    public int Rotation;
    public bool Locked;

    /// <summary>What a button is in a dialog: 1 the one Enter presses, 2 that of its help, 4 the one Escape presses, 8 one that closes it.</summary>
    public int Pressed;

    /// <summary>The character of the key that presses a button or leads to what a label names.</summary>
    public int Key;

    /// <summary>The formula of the cell the text is taken from.</summary>
    public XlsFormula? Formula;
}
