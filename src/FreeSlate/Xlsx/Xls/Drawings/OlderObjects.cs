using System.Buffers.Binary;
using System.Globalization;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The objects of a sheet of Excel 5.0 and 95. An OBJ record tells there all about one, how it looks as well as what it
/// is, and its picture, its points or its chart stand in the records after it; the data of Office Art came with Excel 97.
/// The objects become the shapes later versions would have written, so that one way leads from both to the package.
/// (The records' fields: "OBJ: Describes a Graphic Object" in Microsoft's Excel 97 Developer's Kit; what each value looks
/// like today was measured with files whose bytes were changed one by one.)
/// </summary>
/// <param name="number">The number of the drawing: its shapes count on from 1,024 times the number after it.</param>
sealed class OlderObjects(XlsDrawing drawing, int number)
{
    /// <summary>How deep groups may lie in groups.</summary>
    const int Deepest = 50;

    /// <summary>The groups that are open, each with the number of the object that comes after it.</summary>
    readonly List<(ArtShape Group, int Next)> groups = [];
    ArtShape? last;

    /// <summary>Takes an OBJ record.</summary>
    /// <returns>The object, or null where the record is cut short.</returns>
    public XlsObject? Add(BiffRecord record)
    {
        if (record.Length < 34)
            return null;
        record.Position = 4;
        int kind = record.U16(), id = record.U16(), flags = record.U16();
        var corners = new int[8];
        for (var i = 0; i < corners.Length; i++)
            corners[i] = record.U16();
        int macro = record.U16();
        record.Skip(2);
        int named = record.U8();

        var o = new XlsObject { Kind = kind, Id = id, Flags = ((flags & 0x10) != 0 ? 0x0001 : 0) | ((flags & 0x400) != 0 ? 0x0010 : 0) | ((flags & 0x8000) != 0 ? 0x0100 : 0) };
        var shape = new ArtShape
        {
            Id = (number + 1) * 1024 + id,
            Object = o,
            Anchor = new ArtAnchor((flags & 2) != 0 ? 0 : (flags & 4) != 0 ? 2 : 3, corners[0], corners[1], corners[2], corners[3], corners[4], corners[5], corners[6], corners[7]),
        };
        var reading = new Reading(record, shape, o, macro, named);
        if (!reading.Read(kind))
            return null;
        if ((flags & 0x100) != 0)
            shape.Properties.Set(0x3BF, 1, true);

        // The objects of a group stand after it and are marked; the group tells which object is the next beside it. (Excel 16 goes by that
        // number alone: a group that ends together with the one around it takes in there whatever follows.)
        var end = (flags & 0x80) == 0 ? 0 : groups.FindIndex(g => g.Next == id);
        if (end >= 0)
            groups.RemoveRange(end, groups.Count - end);
        (groups.Count > 0 ? groups[^1].Group.Shapes! : drawing.Own ??= []).Add(shape);
        if (shape.Shapes != null && groups.Count < Deepest)
            groups.Add((shape, record.Length >= 40 ? BinaryPrimitives.ReadUInt16LittleEndian(record.Span[38..]) : 0));
        last = shape;
        return o;
    }

    /// <summary>The points of the polygon whose record stands before: each across and down in parts of 16,384 of its box.</summary>
    public void Points(BiffRecord record)
    {
        if (last is not { Form: 0, Shapes: null } shape)
            return;
        var points = record.Span[..(record.Length & ~3)];
        var closed = shape.Properties[0x144] == 1;
        // The way back to the first point is one of the points of a closed one.
        var data = new byte[6 + points.Length + (closed ? 4 : 0)];
        BinaryPrimitives.WriteUInt16LittleEndian(data, (ushort)((data.Length - 6) / 4));
        BinaryPrimitives.WriteUInt16LittleEndian(data.AsSpan(4), 0xFFF0);
        points.CopyTo(data.AsSpan(6));
        if (closed && points.Length > 0)
            points[..4].CopyTo(data.AsSpan(data.Length - 4));
        shape.Properties.Put(0x145, data);
    }

    /// <summary>The picture of the object whose record stands before (IMDATA): what kind it is, for which system, its length, its bytes.</summary>
    public void Picture(BiffRecord record)
    {
        if (last is not { Form: 75, Picture: null } shape || record.Length < 8)
            return;
        int format = record.U16(), system = record.U16();
        var length = (int)Math.Min(record.U32(), record.Length - 8);
        shape.Picture = ArtGroup.Older(record.Span.Slice(8, length), format, system);
    }

    /// <summary>One record being read into a shape and an object.</summary>
    readonly struct Reading(BiffRecord record, ArtShape shape, XlsObject o, int macro, int named)
    {
        ArtProperties Look => shape.Properties;

        /// <summary>A byte of the record by its place.</summary>
        int Byte(int at) => Math.Max(record.Peek(at), 0);
        int Word(int at) => Byte(at) | Byte(at + 1) << 8;

        public bool Read(int kind)
        {
            try
            {
                switch (kind)
                {
                    case XlsObject.Group:
                        shape.Shapes = [];
                        Name(56);
                        return true;
                    case XlsObject.Line:
                        shape.Form = 20;
                        Line(34);
                        Ends();
                        Name(42);
                        break;
                    case XlsObject.Rectangle or XlsObject.Oval:
                        shape.Form = kind == XlsObject.Oval ? 3 : 1;
                        Frame();
                        Name(44);
                        break;
                    case XlsObject.Arc:
                        Frame(plain: true);
                        Arc(Byte(42) & 3);
                        Name(44);
                        break;
                    case XlsObject.Polygon:
                        Frame(plain: true);
                        Look.Set(0x1FF, 4, true);
                        Look.Put(0x142, 16384);
                        Look.Put(0x143, 16384);
                        Look.Put(0x144, Word(44) >> 8 & 1);
                        Name(66);
                        break;
                    case XlsObject.Text:
                        shape.Form = 202;
                        Frame();
                        Text(70);
                        return true;
                    case XlsObject.Picture:
                        shape.Form = 75;
                        Frame();
                        Name(60);
                        Macro(macro);
                        Source();
                        return true;
                    case XlsObject.Chart:
                        shape.Form = 201;
                        o.Frame = record.Length >= 44 ? record.Span.Slice(34, 10).ToArray() : null;
                        Name(62);
                        break;
                    case XlsObject.Button or XlsObject.Label or XlsObject.DialogBox:
                        shape.Form = 201;
                        Frame(kind);
                        Text(70);
                        return true;
                    case >= XlsObject.CheckBox and <= XlsObject.DropDown:
                        shape.Form = 201;
                        Frame(kind);
                        Control(kind);
                        return true;
                    default:
                        return false;
                }
                Macro(macro);
            }
            catch (InvalidDataException)
            {
                // What is cut short tells what it could.
            }
            return true;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Names, macros and texts

        /// <summary>The name of the object, if it has one: its length once more, then the characters, up to an even number of bytes in all.</summary>
        void Name(int at)
        {
            record.Position = Math.Min(at, record.Length);
            if (named == 0)
                return;
            var length = record.U8();
            var name = record.Chars(Math.Min(length, record.Remaining), false);
            if (name.Length > 0)
                Look.Put(0x380, name);
            Even(length + 1);
        }

        void Even(int length)
        {
            if ((length & 1) != 0 && record.Remaining > 0)
                record.Skip(1);
        }

        /// <summary>The bytes of a formula: the size of its tokens, four bytes nobody needs, the tokens.</summary>
        byte[]? Formula(int length)
        {
            if (length <= 0 || length > record.Remaining)
                return null;
            return record.Bytes(length).ToArray();
        }

        void Macro(int length)
        {
            if (Formula(length) is { } formula)
                o.Parts.Add((0x04, formula));
        }

        /// <summary>A formula behind its length, as a part of the object.</summary>
        void Counted(int part)
        {
            if (record.Remaining >= 2 && Formula(record.U16()) is { } formula)
                o.Parts.Add((part, formula));
        }

        /// <summary>The text of an object with fonts of its own: how long it and the list of its fonts are, how it stands, its name, the macro, the text, the fonts.</summary>
        void Text(int at)
        {
            int length = Word(44), size = Word(48), options = Word(54);
            var text = new XlsTextBox
            {
                Owner = o,
                Horizontal = options >> 1 & 7,
                Vertical = options >> 4 & 7,
                Locked = (options & 0x200) != 0,
                Rotation = Word(56),
                EmptyFont = Word(50),
            };
            shape.Text = text;
            if (shape.Form == 201)
                (text.Pressed, text.Key) = (Word(64), Word(66));
            if ((options & 0x80) != 0)
                Look.Set(0x0BF, 1, true);
            Name(at);
            Macro(macro);
            text.Text = record.Chars(Math.Min(length, record.Remaining), false);
            Even(length);
            // The cell the text comes from: its formula stands behind the text, how long it is before the name.
            if (shape.Form != 201 && Word(60) is > 6 and var linked && Formula(linked) is { } cell && BinaryPrimitives.ReadUInt16LittleEndian(cell) is > 0 and var tokens && 6 + tokens <= cell.Length)
                text.Formula = new XlsFormula(cell[6..(6 + tokens)], []);
            var runs = new List<(int, int)>();
            // The last one says no more than where the text ends.
            for (var i = 0; i < size / 8 - 1 && record.Remaining >= 8; i++)
            {
                int start = record.U16(), font = record.U16();
                record.Skip(4);
                if (runs.Count == 0 || runs[^1].Item2 != font)
                    runs.Add((start, font));
            }
            if (runs.Count > 0)
                text.Runs = [.. runs];
        }

        /// <summary>The text of a control: its length and its characters. How it stands is the control's affair, whatever the file says (measured).</summary>
        void Caption(int kind)
        {
            if (record.Remaining < 2)
                return;
            int length = record.U16();
            shape.Text = new XlsTextBox
            {
                Owner = o, EmptyFont = XlsTextBox.OfControls, Text = record.Chars(Math.Min(length, record.Remaining), false),
                Vertical = kind == XlsObject.GroupBox ? 1 : 2, Locked = true,
            };
            Even(length);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Looks

        static int Color(int index) => 0x08000000 | index;

        /// <summary>The patterns of fills by their numbers, from the third on, as Excel 16 has them; the first two are none and the color alone.</summary>
        static readonly string[] patterns =
            ["pct50", "pct70", "pct25", "dkHorz", "dkVert", "dkDnDiag", "dkUpDiag", "smCheck", "trellis", "ltHorz", "ltVert", "ltDnDiag", "ltUpDiag", "smGrid", "pct30", "pct20", "pct10"];

        /// <summary>
        /// The fill, the line and the frame of a shape, eight bytes and two: colors by their numbers in the palette. A fill Excel chooses
        /// itself is there whatever its pattern says, but not that of an arc.
        /// </summary>
        void Frame(bool plain = false)
        {
            int back = Byte(34), fore = Byte(35), pattern = Byte(36);
            var automatic = (Byte(37) & 1) != 0;
            Look.Put(0x181, Color(fore));
            Look.Put(0x183, Color(back));
            Look.Set(0x1BF, 4, automatic ? o.Kind != XlsObject.Arc : pattern != 0);
            if (pattern >= 2 && pattern - 2 < patterns.Length)
                Look.FillPattern = patterns[pattern - 2];
            Line(38);
            if (plain)
                return;
            var frame = Word(42);
            if ((frame & 1) != 0 && shape.Form is 1 or 202)
                shape.Form = 2;
            if ((frame & 2) != 0)
            {
                // A shadow is black, whatever the line's color.
                Look.Put(0x201, 0);
                Look.Set(0x23F, 1, true);
            }
        }

        /// <summary>A line: its color, its style (solid, four of dashes, three of points loose or close, 255 none), its weight. Excel 16 takes the weights as these (measured).</summary>
        void Line(int at)
        {
            int color = Byte(at), style = Byte(at + 1), weight = Byte(at + 2);
            var automatic = (Byte(at + 3) & 1) != 0;
            Look.Put(0x1C0, Color(color));
            Look.Set(0x1FF, 3, automatic || style < 8);
            if (automatic)
                return;
            Look.Put(0x1CB, weight switch { 0 => 1, 1 => 9525, 2 => 17145, _ => 24765 });
            if (style is >= 5 and <= 7)
                Look.LinePattern = style switch { 5 => "pct50", 6 => "pct75", _ => "pct25" };
            else if (style < 5)
            {
                Look.Put(0x1CE, style switch { 0 => 0, 1 => 7, 2 => 6, 3 => 9, _ => 10 });
                Look.Put(0x1D7, 2);
            }
        }

        /// <summary>What Excel gives the older markup of a control: room around its text of its own choice, a text that runs as its letters ask for.</summary>
        void Frame(int kind)
        {
            Look.Set(0x0BF, 3, true);
            // One with a macro is a button to Windows.
            if (macro > 0)
            {
                Look.Set(0x3BF, 3, true);
                Look.Set(0x1BF, 0, true);
            }
            if (kind != XlsObject.Button)
            {
                Frame(plain: true);
                Automatic();
                if (kind is XlsObject.Spinner or XlsObject.ScrollBar or XlsObject.ListBox or XlsObject.DropDown)
                {
                    // It has no text.
                    Look.Set(0x07F, 2, true);
                    Look.Remove(0x183);
                }
                else if (kind is not (XlsObject.Label or XlsObject.DialogBox))
                    Look.Put(0x085, 1);
                Look.Put(0x08B, 2);
                // The weight of every shape that says nothing.
                if (Look[0x1CB] == 9525)
                    Look.Remove(0x1CB);
                if (kind is XlsObject.CheckBox or XlsObject.RadioButton)
                    Look.Put(0x17F, 0);
                return;
            }
            // A button has its look from Windows.
            Look.Set(0x1BF, 0, true);
            Look.Set(0x1FF, 3, false);
            Look.Put(0x08B, 2);
        }

        /// <summary>The ends of a line and its direction: from the upper left, the upper right, the lower right or the lower left.</summary>
        void Ends()
        {
            int kind = Byte(38), length = Byte(39);
            var end = (kind & 15) switch { 1 or 3 => 5, 2 or 4 => 1, _ => 0 };
            Look.Put(0x1D1, end);
            Look.Put(0x1D4, kind >> 4 & 3);
            Look.Put(0x1D5, length & 3);
            if ((kind & 15) is 3 or 4)
            {
                Look.Put(0x1D0, end);
                Look.Put(0x1D2, kind >> 4 & 3);
                Look.Put(0x1D3, length & 3);
            }
            shape.Flags |= Byte(40) switch { 1 => 0x40, 2 => 0xC0, 3 => 0x80, _ => 0 };
        }

        /// <summary>A quarter of an oval: the upper right, the upper left, the lower left or the lower right one.</summary>
        void Arc(int quarter)
        {
            shape.Form = 19;
            shape.Flags |= quarter switch { 1 => 0x40, 2 => 0xC0, 3 => 0x80, _ => 0 };
        }

        // ------------------------------------------------------------------------------------------------------------
        // Pictures and controls

        /// <summary>
        /// What a picture shows and where it comes from: a formula that stands for an object of another program, the name of its class
        /// and the number of its storage. Later versions have the same but for a byte before the name, which tells how its characters are kept.
        /// </summary>
        void Source()
        {
            o.Parts.Add((0x07, record.Span.Slice(44, 2).ToArray()));
            // The first of the flags is none of those of later versions (measured).
            o.Parts.Add((0x08, [(byte)(Byte(54) & ~1), (byte)Byte(55)]));
            if (Formula(Word(50)) is not { Length: >= 9 } link || record.Remaining < 4)
                return;
            var name = 9 + (BinaryPrimitives.ReadUInt16LittleEndian(link) & 0x7FFF);
            if (name > link.Length)
                return;
            o.Parts.Add((0x09, [(byte)(link.Length + 1), (byte)(link.Length + 1 >> 8), .. link.AsSpan(0, name), 0, .. link.AsSpan(name), .. record.Bytes(4)]));
            shape.Flags |= 0x10;
            Automatic();
            Look.Set(0x0BF, 3, true);
            if (!Look.Has(0x380))
                Look.Put(0x380, "Picture " + o.Id.ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>Whether Excel chooses the fill and the line itself, as the object of a control or of another program tells it.</summary>
        void Automatic()
        {
            o.Flags |= ((Byte(37) & 1) != 0 ? 0x2000 : 0) | ((Byte(41) & 1) != 0 ? 0x4000 : 0);
            if ((Byte(41) & 1) != 0)
                Look.Put(0x1CE, 0);
        }

        /// <summary>The state of a control as parts of its object, which later versions have in the same order.</summary>
        void Control(int kind)
        {
            switch (kind)
            {
                case XlsObject.CheckBox or XlsObject.RadioButton:
                    Name(kind == XlsObject.CheckBox ? 76 : 88);
                    Counted(0x04);
                    Counted(0x14);
                    Caption(kind);
                    // The state, two keys, the look; a radio button says after them which one comes next and whether it is the first of its group.
                    if (record.Remaining >= 8)
                        o.Parts.Add((0x12, record.Bytes(8).ToArray()));
                    if (kind == XlsObject.RadioButton && record.Remaining >= 4)
                        o.Parts.Add((0x11, record.Bytes(4).ToArray()));
                    break;
                case XlsObject.EditBox:
                    Name(70);
                    Counted(0x04);
                    Caption(kind);
                    if (record.Remaining >= 8)
                        o.Parts.Add((0x10, record.Bytes(8).ToArray()));
                    break;
                case XlsObject.GroupBox:
                    Name(82);
                    Counted(0x04);
                    Caption(kind);
                    if (record.Remaining >= 6)
                        o.Parts.Add((0x0F, record.Bytes(6).ToArray()));
                    break;
                default:
                    var bar = record.Length >= 64 ? record.Span.Slice(44, 20).ToArray() : [];
                    Name(kind switch { XlsObject.ListBox => 88, XlsObject.DropDown => 110, _ => 64 });
                    Counted(0x04);
                    Counted(0x0E);
                    if (bar.Length > 0)
                        o.Parts.Add((0x0C, bar));
                    if (kind is XlsObject.ListBox or XlsObject.DropDown && record.Remaining >= 2)
                        o.Parts.Add((0x13, record.Bytes(record.Remaining).ToArray()));
                    break;
            }
        }
    }
}
