using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Reads the workbook stream of a BIFF8 file ([MS-XLS] 2.1.7): the globals substream (fonts, formats, cell formats,
/// styles, the palette, the sheets, the shared strings, the external references and names, the settings) and each
/// sheet's substream (its cells, rows and columns, merged cells, hyperlinks, notes, conditional formats, validations,
/// the window and the printing). A damaged file ends in an <see cref="InvalidDataException"/>; every count read is
/// held to what the stream has room for.
/// </summary>
sealed class XlsReader
{
    readonly BiffStream stream;
    readonly XlsBook book = new();
    readonly BiffRecord record = new();

    XlsReader(byte[] data) => stream = new BiffStream(data);

    /// <summary>The workbook of a workbook stream (decrypted where it was encrypted).</summary>
    public static XlsBook Read(byte[] data)
    {
        var reader = new XlsReader(data);
        reader.Globals();
        foreach (var sheet in reader.book.Sheets)
            reader.Sheet(sheet);
        return reader.book;
    }

    InvalidDataException Damaged(string what) => new($"The workbook stream is damaged: {what}.");

    // ------------------------------------------------------------------------------------------------------------
    // Globals

    void Globals()
    {
        if (!stream.Read(record) || record.Type != Rt.Bof)
            throw Damaged("it does not begin with a BOF record");
        var version = record.U16();
        var kind = record.U16();
        if (kind != 0x0005)
            throw Damaged("its first substream is not the workbook's globals");
        if (version != 0x0600)
            throw new InvalidDataException("The file is no Excel 97-2003 workbook (BIFF8): its version is not 0x0600.");
        book.Version = version;
        XlsString? last = null;
        _ = last;
        while (stream.Read(record))
        {
            switch (record.Type)
            {
                case Rt.Eof:
                    return;
                case Rt.FilePass:
                    // An encrypted file was decrypted before (see XlsFile): the record stays, the data after it is plain.
                    break;
                case Rt.CodePage:
                    book.CodePage = record.U16();
                    break;
                case Rt.Date1904:
                    book.Date1904 = record.U16() == 1;
                    break;
                case Rt.CalcPrecision:
                    book.PrecisionAsDisplayed = record.U16() == 0;
                    break;
                case Rt.BookBool:
                    book.NoSaveExternalValues = (record.U16() & 1) != 0;
                    break;
                case Rt.Backup:
                    book.Backup = record.U16() == 1;
                    break;
                case Rt.HideObj:
                    book.HideObjects = record.U16();
                    break;
                case Rt.Template:
                    book.Template = true;
                    break;
                case Rt.Country:
                    book.Country = record.U16();
                    book.CountrySettings = record.U16();
                    break;
                case Rt.Window1:
                    if (book.Sheets.Count == 0 && record.Length >= 18)
                    {
                        book.WindowX = record.I16();
                        book.WindowY = record.I16();
                        book.WindowWidth = record.U16();
                        book.WindowHeight = record.U16();
                        book.WindowFlags = record.U16();
                        book.ActiveSheet = record.U16();
                        book.FirstSheet = record.U16();
                        book.SelectedSheets = record.U16();
                        book.TabRatio = record.U16();
                    }
                    break;
                case Rt.Protect:
                    book.StructureProtected = record.U16() == 1;
                    break;
                case Rt.WinProtect:
                    book.WindowsProtected = record.U16() == 1;
                    break;
                case Rt.Password:
                    book.BookPasswordHash = record.U16();
                    break;
                case Rt.Prot4Rev:
                    book.RevisionsProtected = record.U16() == 1;
                    break;
                case Rt.Prot4RevPass:
                    book.RevisionPasswordHash = record.U16();
                    break;
                case Rt.Font:
                    book.Fonts.Add(Font());
                    break;
                case Rt.Format:
                    {
                        var index = record.U16();
                        var code = record.XLUnicodeString();
                        if (!book.Formats.ContainsKey(index))
                            book.FormatOrder.Add(index);
                        book.Formats[index] = code;
                        break;
                    }
                case Rt.Xf:
                    book.Xfs.Add(Xf());
                    break;
                case Rt.XfExt:
                    XfExt();
                    break;
                case Rt.Style:
                    book.Styles.Add(Style());
                    break;
                case Rt.StyleExt:
                    StyleExt();
                    break;
                case Rt.Palette:
                    {
                        var count = Math.Min((int)record.U16(), record.Remaining / 4);
                        book.Palette = new uint[count];
                        for (var i = 0; i < count; i++)
                        {
                            var bytes = record.Bytes(4);
                            book.Palette[i] = (uint)(bytes[0] << 16 | bytes[1] << 8 | bytes[2]);
                        }
                        break;
                    }
                case Rt.Theme:
                    Theme();
                    break;
                case Rt.Dxf:
                    book.Dxfs.Add(record.ToArray());
                    break;
                case Rt.TableStyles:
                    book.TableStyles = record.ToArray();
                    break;
                case Rt.TableStyle or Rt.TableStyleElement:
                    book.CustomTableStyles.Add(record.ToArray());
                    break;
                case Rt.BoundSheet8:
                    {
                        var sheet = new XlsSheet { Offset = record.I32() };
                        sheet.State = record.U8() & 3;
                        sheet.Type = record.U8();
                        sheet.Name = record.ShortXLUnicodeString();
                        book.Sheets.Add(sheet);
                        break;
                    }
                case Rt.Sst:
                    Sst();
                    break;
                case Rt.SupBook:
                    SupBook();
                    break;
                case Rt.ExternName:
                    ExternName();
                    break;
                case Rt.Xct:
                    Xct();
                    break;
                case Rt.ExternSheet:
                    {
                        var count = Math.Min((int)record.U16(), record.Remaining / 6);
                        for (var i = 0; i < count; i++)
                            book.ExternSheets.Add((record.U16(), record.I16(), record.I16()));
                        break;
                    }
                case Rt.Lbl:
                    Name();
                    break;
                case Rt.NameCmt:
                    NameComment();
                    break;
                case Rt.CodeName:
                    book.CodeName = record.XLUnicodeString();
                    break;
                case 0x00D3: // ObProj: the workbook has a VBA project
                    book.HasVba = true;
                    break;
                case Rt.RecalcId:
                    if (record.Length >= 8)
                    {
                        record.Skip(4);
                        book.RecalcId = record.I32();
                    }
                    break;
                case Rt.Uncalced:
                    book.Uncalced = true;
                    break;
                case Rt.BookExt:
                    BookExt();
                    break;
                case Rt.ForceFullCalculation:
                    if (record.Length >= 16)
                    {
                        record.Skip(12);
                        book.ForceFullCalculation = record.U32() != 0;
                    }
                    break;
                case Rt.Mtrsettings:
                    if (record.Length >= 24)
                    {
                        record.Skip(12);
                        book.MultiThreaded = record.U32() != 0;
                        var manual = record.U32() != 0;
                        var count = record.I32();
                        book.ThreadCount = manual ? count : null;
                    }
                    break;
                case Rt.MsoDrawingGroup:
                    book.DrawingGroup = Join(book.DrawingGroup, record.ToArray());
                    break;
                case Rt.FileSharing:
                    if (record.Length >= 4)
                    {
                        book.FileSharingReadOnly = record.U16();
                    }
                    break;
                case Rt.RefreshAll:
                    book.RefreshAll = record.U16() == 1;
                    break;
            }
        }
        throw Damaged("the globals substream has no end");
    }

    static byte[] Join(byte[]? first, byte[] second)
    {
        if (first == null)
            return second;
        var joined = new byte[first.Length + second.Length];
        first.CopyTo(joined, 0);
        second.CopyTo(joined, first.Length);
        return joined;
    }

    XlsFont Font()
    {
        var font = new XlsFont { Height = record.U16() };
        var flags = record.U16();
        font.Italic = (flags & 0x02) != 0;
        font.Strike = (flags & 0x08) != 0;
        font.Outline = (flags & 0x10) != 0;
        font.Shadow = (flags & 0x20) != 0;
        font.Condense = (flags & 0x40) != 0;
        font.Extend = (flags & 0x80) != 0;
        font.Color = record.U16();
        font.Weight = record.U16();
        font.Script = record.U16();
        font.Underline = record.U8();
        font.Family = record.U8();
        font.Charset = record.U8();
        record.Skip(1);
        font.Name = record.ShortXLUnicodeString();
        return font;
    }

    XlsXf Xf()
    {
        var xf = new XlsXf { Font = record.U16(), Format = record.U16() };
        var flags = record.U16();
        xf.Locked = (flags & 1) != 0;
        xf.Hidden = (flags & 2) != 0;
        xf.Style = (flags & 4) != 0;
        xf.Prefix = (flags & 8) != 0;
        xf.Parent = flags >> 4;
        var align = record.U8();
        xf.Horizontal = align & 7;
        xf.Wrap = (align & 8) != 0;
        xf.Vertical = (align >> 4) & 7;
        xf.JustifyLast = (align & 0x80) != 0;
        xf.Rotation = record.U8();
        var indent = record.U8();
        xf.Indent = indent & 0x0F;
        xf.Shrink = (indent & 0x10) != 0;
        xf.ReadingOrder = (indent >> 6) & 3;
        var used = record.U8();
        xf.UsedNumber = (used & 0x04) != 0;
        xf.UsedFont = (used & 0x08) != 0;
        xf.UsedAlignment = (used & 0x10) != 0;
        xf.UsedBorder = (used & 0x20) != 0;
        xf.UsedFill = (used & 0x40) != 0;
        xf.UsedProtection = (used & 0x80) != 0;
        var borders = record.U32();
        xf.LeftStyle = (int)(borders & 0x0F);
        xf.RightStyle = (int)((borders >> 4) & 0x0F);
        xf.TopStyle = (int)((borders >> 8) & 0x0F);
        xf.BottomStyle = (int)((borders >> 12) & 0x0F);
        xf.LeftColor = (int)((borders >> 16) & 0x7F);
        xf.RightColor = (int)((borders >> 23) & 0x7F);
        xf.DiagonalDown = (borders & 0x40000000) != 0;
        xf.DiagonalUp = (borders & 0x80000000) != 0;
        var more = record.U32();
        xf.TopColor = (int)(more & 0x7F);
        xf.BottomColor = (int)((more >> 7) & 0x7F);
        xf.DiagonalColor = (int)((more >> 14) & 0x7F);
        xf.DiagonalStyle = (int)((more >> 21) & 0x0F);
        xf.Pattern = (int)((more >> 26) & 0x3F);
        var fill = record.U16();
        xf.PatternColor = fill & 0x7F;
        xf.BackgroundColor = (fill >> 7) & 0x7F;
        return xf;
    }

    /// <summary>A color in full ([MS-XLS] 2.5.155 FullColorExt): its kind, tint and value.</summary>
    XlsColor FullColor()
    {
        var kind = record.U16();
        var tint = record.I16() / 32767.0;
        var value = record.U32();
        record.Skip(8);
        if (kind == XlsColor.Rgb)
            value = (value & 0xFF) << 16 | (value & 0xFF00) | (value >> 16) & 0xFF;
        return new XlsColor(kind, value, tint);
    }

    void XfExt()
    {
        record.Skip(12 + 2);
        var index = record.U16();
        record.Skip(2);
        var count = record.U16();
        if (index >= book.Xfs.Count)
            return;
        var xf = book.Xfs[index];
        for (var i = 0; i < count && record.Remaining >= 4; i++)
        {
            var start = record.Position;
            var type = record.U16();
            var size = record.U16();
            if (size < 4 || start + size > record.Length)
                break;
            switch (type)
            {
                case 4 or 5 or 7 or 8 or 9 or 10 or 11 or 13 when size >= 20:
                    (xf.Full ??= [])[type] = FullColor();
                    break;
                case 6:
                    xf.Gradient = Gradient();
                    break;
                case 14 when size >= 6:
                    xf.FontScheme = record.U16();
                    break;
                case 15 when size >= 6:
                    xf.FullIndent = record.U16();
                    break;
            }
            record.Position = start + size;
        }
    }

    /// <summary>A gradient ([MS-XLS] 2.5.284 XFExtGradient: XFPropGradient and its stops).</summary>
    XlsGradient Gradient()
    {
        var gradient = new XlsGradient
        {
            Path = record.U32() == 1,
            Degree = record.F64(),
            Left = record.F64(),
            Right = record.F64(),
            Top = record.F64(),
            Bottom = record.F64(),
        };
        var stops = Math.Min(record.U32(), 256u);
        for (var i = 0; i < stops && record.Remaining >= 22; i++)
        {
            var kind = record.U16();
            var value = record.U32();
            var position = record.F64();
            var tint = record.F64();
            if (kind == XlsColor.Rgb)
                value = (value & 0xFF) << 16 | (value & 0xFF00) | (value >> 16) & 0xFF;
            gradient.Stops.Add((position, new XlsColor(kind, value, tint)));
        }
        return gradient;
    }

    XlsStyle Style()
    {
        var value = record.U16();
        var style = new XlsStyle { Xf = value & 0x0FFF, BuiltIn = (value & 0x8000) != 0 };
        if (style.BuiltIn)
        {
            style.BuiltInId = record.U8();
            style.Level = record.U8();
        }
        else
            style.Name = record.XLUnicodeString();
        return style;
    }

    /// <summary>What Excel 2007 adds to a style ([MS-XLS] 2.4.270 StyleExt): its name for the built-in ones, hidden, custom.</summary>
    void StyleExt()
    {
        if (book.Styles.Count == 0 || record.Length < 20)
            return;
        record.Skip(12);
        var flags = record.U8();
        record.Skip(1); // category
        var builtIn = record.U8();
        var level = record.U8();
        var name = record.XLUnicodeStringNoCchCounted();
        var style = book.Styles[^1];
        style.Hidden = (flags & 2) != 0;
        style.Custom = (flags & 4) != 0;
        if ((flags & 1) != 0)
        {
            style.BuiltIn = true;
            style.BuiltInId = builtIn;
            style.Level = level;
        }
        if (name.Length > 0)
            style.Name = name;
    }

    /// <summary>The theme ([MS-XLS] 2.4.326): the theme part of a package, zipped, after the record's header and a version.</summary>
    void Theme()
    {
        if (record.Length < 16)
            return;
        record.Skip(12);
        var version = record.U32();
        book.Theme = version == 0 && record.Remaining > 0 ? record.Bytes(record.Remaining).ToArray() : null;
    }

    void BookExt()
    {
        // The flags of Excel 2007 and 2010 workbooks: none the conversion needs yet.
    }

    // ------------------------------------------------------------------------------------------------------------
    // Shared strings

    void Sst()
    {
        record.Skip(4);
        var unique = record.U32();
        // Each string takes three bytes at least: the count can be no more than the data has room for.
        var most = Math.Min(unique, (uint)(record.Length / 3 + 1));
        book.Strings.Capacity = (int)Math.Min(most, 1u << 20);
        for (var i = 0; i < most && record.Remaining >= 3; i++)
            book.Strings.Add(RichString());
    }

    /// <summary>An XLUnicodeRichExtendedString ([MS-XLS] 2.5.293).</summary>
    XlsString RichString()
    {
        var count = record.U16();
        var flags = record.U8();
        var runs = (flags & 8) != 0 ? record.U16() : 0;
        var phonetic = (flags & 4) != 0 ? record.I32() : 0;
        var text = record.Chars(count, (flags & 1) != 0);
        (int, int)[]? formatting = null;
        if (runs > 0)
        {
            runs = Math.Min(runs, record.Remaining / 4);
            formatting = new (int, int)[runs];
            for (var i = 0; i < runs; i++)
                formatting[i] = (record.U16(), record.U16());
        }
        byte[]? ext = null;
        if (phonetic > 0)
        {
            phonetic = Math.Min(phonetic, record.Remaining);
            ext = record.Bytes(phonetic).ToArray();
        }
        return new XlsString(text, formatting, ext);
    }

    // ------------------------------------------------------------------------------------------------------------
    // External references and names

    void SupBook()
    {
        var supBook = new XlsSupBook();
        var sheets = record.U16();
        var marker = record.U16();
        if (marker == 0x0401)
        {
            supBook.Kind = 1;
            book.SupBooks.Add(supBook);
            return;
        }
        if (marker == 0x3A01)
        {
            supBook.Kind = 2;
            book.SupBooks.Add(supBook);
            return;
        }
        if (marker is >= 1 and <= 255)
        {
            supBook.Path = record.XLUnicodeStringNoCch(marker);
            for (var i = 0; i < sheets && record.Remaining >= 3; i++)
                supBook.Sheets.Add(record.XLUnicodeString());
        }
        book.SupBooks.Add(supBook);
    }

    void ExternName()
    {
        if (book.SupBooks.Count == 0)
            return;
        var supBook = book.SupBooks[^1];
        var name = new XlsExternName { Flags = record.U16() };
        var builtIn = (name.Flags & 1) != 0;
        var ole = (name.Flags & 0x10) != 0;
        var oleLink = (name.Flags & 0x08) != 0;
        if (supBook.Kind == 2)
        {
            // An add-in function: reserved bytes, the name, a formula of #REF!.
            name.IsAddIn = true;
            record.Skip(4);
            var count = record.U8();
            name.Name = record.XLUnicodeStringNoCch(count);
        }
        else if (ole || oleLink && (name.Flags & 0x02) == 0 && supBook.Kind == 0 && LooksDde(supBook.Path))
        {
            name.IsOle = ole;
            name.IsDde = !ole;
            record.Skip(4);
            var count = record.U8();
            name.Name = record.XLUnicodeStringNoCch(count);
        }
        else
        {
            name.Sheet = record.U16();
            record.Skip(2);
            var count = record.U8();
            name.Name = record.XLUnicodeStringNoCch(count);
            if (record.Remaining >= 2)
            {
                var size = record.U16();
                if (size <= record.Remaining)
                    name.Formula = record.Bytes(size).ToArray();
            }
        }
        _ = builtIn;
        supBook.Names.Add(name);
    }

    /// <summary>Whether a supporting link names a DDE server ("app" + char 3 + "topic"): its names are DDE items.</summary>
    static bool LooksDde(string path) => path.Contains('\u0003');

    /// <summary>The cached values of an external sheet ([MS-XLS] 2.4.352 XCT, then CRN records).</summary>
    void Xct()
    {
        if (book.SupBooks.Count == 0)
            return;
        var supBook = book.SupBooks[^1];
        var count = record.I16();
        var sheet = record.Remaining >= 2 ? record.U16() : 0;
        if (count < 0)
            count = (short)-count;
        var cells = new List<(int, int, object?)>();
        for (var i = 0; i < count && stream.PeekType() == Rt.Crn; i++)
        {
            stream.Read(record);
            var last = record.U8();
            var first = record.U8();
            var row = record.U16();
            for (var column = first; column <= last && record.Remaining >= 1; column++)
                cells.Add((row, column, SerValue()));
        }
        supBook.Cache[sheet] = cells;
    }

    /// <summary>A value of a cache or an array constant ([MS-XLS] 2.5.192 SerAr): nothing, a number, a text, a logical, an error.</summary>
    object? SerValue()
    {
        var kind = record.U8();
        switch (kind)
        {
            case 0x01:
                return record.F64();
            case 0x02:
                return record.XLUnicodeString();
            case 0x04:
                {
                    var value = record.U8();
                    record.Skip(7);
                    return value != 0;
                }
            case 0x10:
                {
                    var code = record.U8();
                    record.Skip(7);
                    return new XlsError(code);
                }
            default:
                record.Skip(Math.Min(8, record.Remaining));
                return null;
        }
    }

    void Name()
    {
        var name = new XlsName();
        var flags = record.U16();
        name.Hidden = (flags & 0x0001) != 0;
        name.Function = (flags & 0x0002) != 0;
        name.Macro = (flags & 0x0004) != 0 || (flags & 0x0008) != 0;
        name.BuiltIn = (flags & 0x0020) != 0;
        name.Group = (flags >> 6) & 0x3F;
        name.Published = (flags & 0x2000) != 0;
        name.WorkbookParameter = (flags & 0x4000) != 0;
        name.Future = (flags & 0x1000) != 0;
        name.KeyboardShortcut = record.U8();
        var length = record.U8();
        var size = record.U16();
        record.Skip(2);
        name.Sheet = record.U16();
        record.Skip(4);
        if (name.BuiltIn)
        {
            // The name of a built-in name is a single character: its number.
            var flagByte = length > 0 ? record.U8() : 0;
            var code = length > 0 ? (flagByte & 1) != 0 ? record.U16() : record.U8() : 0;
            name.Name = code < BuiltInNames.Length ? BuiltInNames[code] : "_xlnm." + code;
            // A built-in name of more characters (a few files write the name out).
            if (length > 1)
                record.Skip(Math.Min(record.Remaining, ((flagByte & 1) != 0 ? 2 : 1) * (length - 1)));
        }
        else
            name.Name = record.XLUnicodeStringNoCch(length);
        size = (ushort)Math.Min(size, record.Remaining);
        name.Formula = record.Bytes(size).ToArray();
        name.Extra = record.Remaining > 0 ? record.Bytes(record.Remaining).ToArray() : [];
        book.Names.Add(name);
    }

    /// <summary>The names of the built-in names by the number the file gives them ([MS-XLS] 2.4.150).</summary>
    public static readonly string[] BuiltInNames =
    [
        "_xlnm.Consolidate_Area", "_xlnm.Auto_Open", "_xlnm.Auto_Close", "_xlnm.Extract", "_xlnm.Database", "_xlnm.Criteria",
        "_xlnm.Print_Area", "_xlnm.Print_Titles", "_xlnm.Recorder", "_xlnm.Data_Form", "_xlnm.Auto_Activate",
        "_xlnm.Auto_Deactivate", "_xlnm.Sheet_Title", "_xlnm._FilterDatabase",
    ];

    /// <summary>A name's comment ([MS-XLS] 2.4.176 NameCmt): found by the name's text.</summary>
    void NameComment()
    {
        if (record.Length < 16)
            return;
        record.Skip(12);
        var nameLength = record.U16();
        var commentLength = record.U16();
        var name = record.XLUnicodeStringNoCch(nameLength);
        var comment = record.XLUnicodeStringNoCch(commentLength);
        foreach (var defined in book.Names)
        {
            if (defined.Name == name)
            {
                defined.Comment = comment;
                break;
            }
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // Sheets

    void Sheet(XlsSheet sheet)
    {
        if (sheet.Offset < 0 || sheet.Offset >= stream.Length)
            throw Damaged($"the sheet {sheet.Name} lies outside the stream");
        stream.Position = sheet.Offset;
        if (!stream.Read(record) || record.Type != Rt.Bof)
            throw Damaged($"the sheet {sheet.Name} does not begin with a BOF record");
        record.U16();
        sheet.Substream = record.U16();
        if (sheet.Substream is not (0x0010 or 0x0040))
        {
            // A chart sheet or a module: its records are not read into cells.
            Skip();
            return;
        }
        var reader = new SheetReader(this, sheet);
        reader.Read();
    }

    /// <summary>Passes over a substream whose BOF was just read, the substreams it holds (charts) with it.</summary>
    void Skip()
    {
        var depth = 1;
        while (depth > 0 && stream.Read(record, join: false))
        {
            if (record.Type == Rt.Bof)
                depth++;
            else if (record.Type == Rt.Eof)
                depth--;
        }
    }

    /// <summary>The records of one worksheet or macro sheet.</summary>
    sealed class SheetReader(XlsReader owner, XlsSheet sheet)
    {
        readonly BiffStream stream = owner.stream;
        readonly BiffRecord record = owner.record;
        readonly XlsBook book = owner.book;

        /// <summary>The cell whose formula's text result the next String record gives.</summary>
        int pendingString = -1;
        XlsConditionalFormat? format;
        XlsNote? lastNote;
        int lastObject = -1;

        public void Read()
        {
            while (stream.Read(record))
            {
                switch (record.Type)
                {
                    case Rt.Eof:
                        Finish();
                        return;
                    case Rt.Bof:
                        // An embedded chart's substream.
                        owner.Skip();
                        break;
                    case Rt.Number:
                        {
                            var cell = Cell();
                            cell.Kind = XlsValue.Number;
                            cell.Number = record.F64();
                            sheet.Cells.Add(cell);
                            break;
                        }
                    case Rt.Rk:
                        {
                            var cell = Cell();
                            cell.Kind = XlsValue.Number;
                            cell.Number = Rk(record.U32());
                            sheet.Cells.Add(cell);
                            break;
                        }
                    case Rt.MulRk:
                        {
                            var row = record.U16();
                            var column = record.U16();
                            var count = (record.Length - 6) / 6;
                            for (var i = 0; i < count; i++)
                            {
                                var xf = record.U16();
                                var number = Rk(record.U32());
                                if (column + i > 255)
                                    break;
                                sheet.Cells.Add(new XlsCell { Row = row, Column = column + i, Xf = xf, Kind = XlsValue.Number, Number = number });
                            }
                            break;
                        }
                    case Rt.LabelSst:
                        {
                            var cell = Cell();
                            cell.Kind = XlsValue.Text;
                            cell.Index = record.I32();
                            if ((uint)cell.Index >= (uint)book.Strings.Count)
                            {
                                cell.Index = -1;
                                cell.Text = "";
                            }
                            sheet.Cells.Add(cell);
                            break;
                        }
                    case Rt.Label:
                        {
                            var cell = Cell();
                            cell.Kind = XlsValue.Text;
                            cell.Index = -1;
                            cell.Text = record.XLUnicodeString();
                            sheet.Cells.Add(cell);
                            break;
                        }
                    case Rt.Rstring:
                        {
                            var cell = Cell();
                            cell.Kind = XlsValue.Text;
                            cell.Index = -1;
                            cell.Text = record.XLUnicodeString();
                            sheet.Cells.Add(cell);
                            break;
                        }
                    case Rt.BoolErr:
                        {
                            var cell = Cell();
                            var value = record.U8();
                            var error = record.U8();
                            cell.Kind = error != 0 ? XlsValue.Error : XlsValue.Logical;
                            cell.Index = value;
                            sheet.Cells.Add(cell);
                            break;
                        }
                    case Rt.Blank:
                        {
                            var cell = Cell();
                            cell.Kind = XlsValue.Blank;
                            sheet.Cells.Add(cell);
                            break;
                        }
                    case Rt.MulBlank:
                        {
                            var row = record.U16();
                            var column = record.U16();
                            var count = (record.Length - 6) / 2;
                            for (var i = 0; i < count; i++)
                            {
                                var xf = record.U16();
                                if (column + i > 255)
                                    break;
                                sheet.Cells.Add(new XlsCell { Row = row, Column = column + i, Xf = xf, Kind = XlsValue.Blank });
                            }
                            break;
                        }
                    case Rt.Formula:
                        Formula();
                        break;
                    case Rt.String:
                        if (pendingString >= 0)
                        {
                            sheet.Cells[pendingString].Formula!.Text = record.XLUnicodeString();
                            pendingString = -1;
                        }
                        break;
                    case Rt.ShrFmla:
                        {
                            var shared = RangeU();
                            record.Skip(2);
                            shared.Parsed = Parsed();
                            sheet.SharedFormulas.Add(shared);
                            break;
                        }
                    case Rt.Array:
                        {
                            var array = RangeU();
                            var flags = record.U16();
                            array.AlwaysCalc = (flags & 1) != 0;
                            record.Skip(4);
                            array.Parsed = Parsed();
                            sheet.ArrayFormulas.Add(array);
                            break;
                        }
                    case Rt.Table:
                        {
                            var table = RangeU();
                            var flags = record.U16();
                            table.Table = true;
                            table.AlwaysCalc = (flags & 1) != 0;
                            table.RowInput = (flags & 4) != 0;
                            table.TwoInputs = (flags & 8) != 0;
                            table.Deleted1 = (flags & 0x10) != 0;
                            table.Deleted2 = (flags & 0x20) != 0;
                            table.RowInputRow = record.U16();
                            table.RowInputColumn = record.U16();
                            table.ColumnInputRow = record.U16();
                            table.ColumnInputColumn = record.U16();
                            sheet.Tables.Add(table);
                            break;
                        }
                    case Rt.Row:
                        Row();
                        break;
                    case Rt.ColInfo:
                        {
                            var column = new XlsColumn { First = record.U16(), Last = record.U16(), Width = record.U16(), Xf = record.U16() };
                            var flags = record.U16();
                            column.Hidden = (flags & 1) != 0;
                            column.Custom = (flags & 2) != 0;
                            column.BestFit = (flags & 4) != 0;
                            column.Phonetic = (flags & 8) != 0;
                            column.Level = (flags >> 8) & 7;
                            column.Collapsed = (flags & 0x1000) != 0;
                            if (column.First <= column.Last && column.First < 256)
                                sheet.Columns.Add(column);
                            break;
                        }
                    case Rt.DefColWidth:
                        sheet.DefaultColumnWidth = record.U16();
                        break;
                    case Rt.DefaultRowHeight:
                        {
                            var flags = record.U16();
                            sheet.DefaultRowCustom = (flags & 1) != 0;
                            sheet.DefaultRowHidden = (flags & 2) != 0;
                            sheet.DefaultThickTop = (flags & 4) != 0;
                            sheet.DefaultThickBottom = (flags & 8) != 0;
                            sheet.DefaultRowHeight = record.U16();
                            break;
                        }
                    case 0x0099: // DxGCol: the standard width of columns in 1/256 of a character
                        sheet.BaseColumnWidth = record.U16() / 256.0;
                        break;
                    case Rt.MergeCells:
                        {
                            var count = Math.Min((int)record.U16(), record.Remaining / 8);
                            for (var i = 0; i < count; i++)
                            {
                                var (row1, row2, column1, column2) = (record.U16(), record.U16(), record.U16(), record.U16());
                                if (row1 <= row2 && column1 <= column2 && column2 < 256)
                                    sheet.Merged.Add((row1, column1, row2, column2));
                            }
                            break;
                        }
                    case Rt.HLink:
                        Hyperlink();
                        break;
                    case Rt.HLinkTooltip:
                        Tooltip();
                        break;
                    case Rt.Note:
                        Note();
                        break;
                    case Rt.Obj:
                        Object();
                        break;
                    case Rt.TxO:
                        Text();
                        break;
                    case Rt.MsoDrawing:
                        sheet.Drawing.Add(record.ToArray());
                        break;
                    case Rt.CondFmt:
                        format = new XlsConditionalFormat();
                        record.Skip(2);
                        format.Id = record.U16() >> 1;
                        record.Skip(8);
                        format.Ranges = SqRef();
                        sheet.ConditionalFormats.Add(format);
                        break;
                    case Rt.Cf:
                        if (format != null)
                            format.Rules.Add(Rule());
                        break;
                    case Rt.CondFmt12:
                        format = new XlsConditionalFormat { Twelve = true };
                        record.Skip(12);
                        record.Skip(2);
                        record.Skip(2);
                        format.Id = record.U16() >> 1;
                        record.Skip(8);
                        format.Ranges = SqRef();
                        sheet.ConditionalFormats.Add(format);
                        break;
                    case Rt.Cf12:
                        if (format is { Twelve: true })
                            format.Rules.Add(Rule12());
                        break;
                    case Rt.DVal:
                        {
                            var flags = record.U16();
                            sheet.ValidationsPresent = true;
                            sheet.ValidationFlags = flags;
                            break;
                        }
                    case Rt.Dv:
                        Validation();
                        break;
                    case Rt.Window2:
                        Window();
                        break;
                    case Rt.Plv:
                        if (record.Length >= 18)
                        {
                            record.Skip(12);
                            var zoom = record.U16();
                            var flags = record.U16();
                            sheet.PageLayoutView = (flags & 1) != 0;
                            sheet.RulerHidden = (flags & 2) == 0;
                            sheet.WhitespaceHidden = (flags & 4) != 0;
                            sheet.PageLayoutZoom = zoom;
                        }
                        break;
                    case Rt.Scl:
                        {
                            var numerator = record.U16();
                            var denominator = record.U16();
                            if (denominator != 0)
                                sheet.Zoom = (int)Math.Round(100.0 * numerator / denominator);
                            break;
                        }
                    case Rt.Pane:
                        sheet.Pane = (record.U16(), record.U16(), record.U16(), record.U16(), record.U8());
                        break;
                    case Rt.Selection:
                        {
                            var pane = record.U8();
                            var row = record.U16();
                            var column = record.U16();
                            var index = record.U16();
                            var count = Math.Min((int)record.U16(), record.Remaining / 6);
                            var ranges = new List<(int, int, int, int)>();
                            for (var i = 0; i < count; i++)
                                ranges.Add((record.U16(), record.U16(), record.U8(), record.U8()));
                            sheet.Selections.Add((pane, row, column, index, ranges));
                            break;
                        }
                    case Rt.WsBool:
                        sheet.WsBool = record.U16();
                        sheet.Dialog = (sheet.WsBool & 0x0010) != 0;
                        break;
                    case Rt.Guts:
                        sheet.Gutters = true;
                        break;
                    case Rt.Header:
                        sheet.Header = record.Length > 0 ? record.XLUnicodeString() : null;
                        break;
                    case Rt.Footer:
                        sheet.Footer = record.Length > 0 ? record.XLUnicodeString() : null;
                        break;
                    case Rt.HCenter:
                        sheet.HCenter = record.U16() == 1;
                        break;
                    case Rt.VCenter:
                        sheet.VCenter = record.U16() == 1;
                        break;
                    case Rt.PrintRowCol:
                        sheet.PrintHeadings = record.U16() == 1;
                        break;
                    case Rt.PrintGrid:
                        sheet.PrintGridlines = record.U16() == 1;
                        break;
                    case Rt.GridSet:
                        sheet.GridSet = record.U16() == 1;
                        break;
                    case Rt.LeftMargin:
                        sheet.LeftMargin = record.F64();
                        break;
                    case Rt.RightMargin:
                        sheet.RightMargin = record.F64();
                        break;
                    case Rt.TopMargin:
                        sheet.TopMargin = record.F64();
                        break;
                    case Rt.BottomMargin:
                        sheet.BottomMargin = record.F64();
                        break;
                    case Rt.Setup:
                        sheet.Setup = record.ToArray();
                        break;
                    case Rt.HeaderFooter:
                        sheet.HeaderFooter = record.ToArray();
                        break;
                    case Rt.Pls:
                        sheet.PrinterSettings = record.Length > 2 ? record.ToArray()[2..] : null;
                        break;
                    case Rt.HorizontalPageBreaks:
                        {
                            var count = Math.Min((int)record.U16(), record.Remaining / 6);
                            for (var i = 0; i < count; i++)
                            {
                                sheet.RowBreaks.Add(record.U16());
                                record.Skip(4);
                            }
                            break;
                        }
                    case Rt.VerticalPageBreaks:
                        {
                            var count = Math.Min((int)record.U16(), record.Remaining / 6);
                            for (var i = 0; i < count; i++)
                            {
                                sheet.ColumnBreaks.Add(record.U16());
                                record.Skip(4);
                            }
                            break;
                        }
                    case Rt.Protect:
                        sheet.Protected = record.U16() == 1;
                        break;
                    case Rt.ObjProtect:
                        sheet.ObjectsProtected = record.U16() == 1;
                        break;
                    case Rt.ScenarioProtect:
                        sheet.ScenariosProtected = record.U16() == 1;
                        break;
                    case Rt.Password:
                        sheet.PasswordHash = record.U16();
                        break;
                    case Rt.FeatHdr:
                        if (record.Length >= 19)
                        {
                            record.Skip(12);
                            var feature = record.U16();
                            if (feature == 2)
                            {
                                // Enhanced protection: which operations the protected sheet allows.
                                record.Skip(1);
                                var size = record.I32();
                                if (size == 4 && record.Remaining >= 4)
                                    sheet.ProtectionOptions = record.Bytes(4).ToArray();
                            }
                        }
                        break;
                    case Rt.Feat:
                        if (record.Length >= 14)
                        {
                            var data = record.ToArray();
                            if (BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(12)) == 2)
                                sheet.ProtectedRanges.Add(data);
                        }
                        break;
                    case Rt.Feature11 or Rt.Feature12 or Rt.List12:
                        sheet.TableRecords.Add(record.ToArray());
                        break;
                    case Rt.SheetExt:
                        SheetExt();
                        break;
                    case Rt.CodeName:
                        sheet.CodeName = record.XLUnicodeString();
                        break;
                    case Rt.FilterMode:
                        sheet.FilterMode = true;
                        break;
                    case Rt.AutoFilterInfo:
                        sheet.AutoFilterCount = record.U16();
                        break;
                    case Rt.AutoFilter:
                        sheet.AutoFilters.Add(record.ToArray());
                        break;
                    case Rt.AutoFilter12:
                        sheet.AutoFilters12.Add(record.ToArray());
                        break;
                    case Rt.CalcMode:
                        sheet.CalcMode = record.I16();
                        break;
                    case Rt.CalcCount:
                        sheet.CalcCount = record.U16();
                        break;
                    case Rt.CalcRefMode:
                        sheet.CalcRefMode = record.U16();
                        break;
                    case Rt.CalcIter:
                        sheet.CalcIterate = record.U16();
                        break;
                    case Rt.CalcDelta:
                        sheet.CalcDelta = record.F64();
                        break;
                    case Rt.CalcSaveRecalc:
                        sheet.CalcSaveRecalc = record.U16();
                        break;
                }
            }
            Finish();
        }

        void Finish()
        {
            if (lastNote != null && lastNote.Text.Length == 0)
                AttachText();
        }

        XlsCell Cell()
        {
            var row = record.U16();
            var column = record.U16();
            var xf = record.U16();
            if (column > 255)
                column = 255;
            return new XlsCell { Row = row, Column = column, Xf = xf };
        }

        /// <summary>An RK number ([MS-XLS] 2.5.217): 30 bits of an integer or of a double's high half, divided by 100 where the lowest bit says so.</summary>
        static double Rk(uint rk)
        {
            double value = (rk & 2) != 0 ? (int)rk >> 2 : BitConverter.Int64BitsToDouble((long)(rk & 0xFFFFFFFC) << 32);
            return (rk & 1) != 0 ? value / 100 : value;
        }

        XlsRangeFormula RangeU()
        {
            var range = new XlsRangeFormula { Row1 = record.U16(), Row2 = record.U16(), Column1 = record.U8(), Column2 = record.U8() };
            return range;
        }

        /// <summary>A formula's tokens and the data after them: their size, the tokens, then the rest of the record.</summary>
        XlsFormula Parsed()
        {
            var size = record.U16();
            if (size > record.Remaining)
                throw owner.Damaged($"a formula of sheet {sheet.Name} is longer than its record");
            var tokens = record.Bytes(size).ToArray();
            var extra = record.Remaining > 0 ? record.Bytes(record.Remaining).ToArray() : [];
            return new XlsFormula(tokens, extra);
        }

        void Formula()
        {
            var cell = Cell();
            var value = record.Bytes(8);
            var flags = record.U16();
            record.Skip(4);
            var formula = new XlsCellFormula { AlwaysCalc = (flags & 1) != 0, Shared = (flags & 8) != 0 };
            if (value[6] == 0xFF && value[7] == 0xFF)
            {
                switch (value[0])
                {
                    case 0:
                        formula.ValueKind = 1;
                        formula.Text = "";
                        break;
                    case 1:
                        formula.ValueKind = 2;
                        formula.Code = value[2];
                        break;
                    case 2:
                        formula.ValueKind = 3;
                        formula.Code = value[2];
                        break;
                    default:
                        formula.ValueKind = 4;
                        formula.Text = "";
                        break;
                }
            }
            else
            {
                formula.ValueKind = 0;
                formula.Number = BinaryPrimitives.ReadDoubleLittleEndian(value);
            }
            formula.Parsed = Parsed();
            cell.Kind = XlsValue.Formula;
            cell.Formula = formula;
            sheet.Cells.Add(cell);
            pendingString = formula.ValueKind == 1 ? sheet.Cells.Count - 1 : -1;
        }

        void Row()
        {
            var number = record.U16();
            record.Skip(4);
            var height = record.U16();
            record.Skip(4);
            var flags = record.U16();
            var more = record.Remaining >= 2 ? record.U16() : 0;
            var row = new XlsRow
            {
                Height = height & 0x7FFF,
                Level = flags & 7,
                Collapsed = (flags & 0x10) != 0,
                Hidden = (flags & 0x20) != 0,
                CustomHeight = (flags & 0x40) != 0,
                HasFormat = (flags & 0x80) != 0,
                Xf = more & 0x0FFF,
                ThickTop = (more & 0x1000) != 0,
                ThickBottom = (more & 0x2000) != 0,
                Phonetic = (more & 0x4000) != 0,
            };
            sheet.Rows[number] = row;
        }

        List<(int, int, int, int)> SqRef()
        {
            var count = Math.Min((int)record.U16(), record.Remaining / 8);
            var ranges = new List<(int, int, int, int)>(count);
            for (var i = 0; i < count; i++)
            {
                var (row1, row2, column1, column2) = (record.U16(), record.U16(), record.U16(), record.U16());
                ranges.Add((row1, column1, row2, column2));
            }
            return ranges;
        }

        /// <summary>A rule of a conditional format of Excel 97 ([MS-XLS] 2.4.42 CF).</summary>
        XlsRule Rule()
        {
            var rule = new XlsRule { Type = record.U8(), Operator = record.U8() };
            var size1 = record.U16();
            var size2 = record.U16();
            var length = Dxfn.Length(record.Span[record.Position..]);
            rule.Dxf = record.Bytes(length).ToArray();
            if (size1 > 0 && size1 <= record.Remaining)
                rule.Formula1 = new XlsFormula(record.Bytes(size1).ToArray(), []);
            if (size2 > 0 && size2 <= record.Remaining)
                rule.Formula2 = new XlsFormula(record.Bytes(size2).ToArray(), []);
            return rule;
        }

        /// <summary>A rule of a conditional format of Excel 2007 ([MS-XLS] 2.4.43 CF12), with what it has beyond the formulas kept raw.</summary>
        XlsRule Rule12()
        {
            record.Skip(12 + 2 + 8 + 1); // FrtRefHeader (12) … the header with its ref8 (12 + 2 + 8 hold ref and flags)
            record.Position = 0;
            record.Skip(12); // FrtRefHeader: rt, grbitFrt, ref8
            var rule = new XlsRule { Twelve = true, Type = record.U8(), Operator = record.U8() };
            var size1 = record.U16();
            var size2 = record.U16();
            var dxfSize = record.I32();
            if (dxfSize > 0)
            {
                var start = record.Position;
                var length = Math.Min(dxfSize, record.Remaining);
                rule.Dxf = record.Bytes(length).ToArray();
                record.Position = start + length;
            }
            else
                record.Skip(Math.Min(2, record.Remaining));
            if (size1 > 0 && size1 <= record.Remaining)
                rule.Formula1 = new XlsFormula(record.Bytes(size1).ToArray(), []);
            if (size2 > 0 && size2 <= record.Remaining)
                rule.Formula2 = new XlsFormula(record.Bytes(size2).ToArray(), []);
            rule.TwelfthAt = record.Position;
            rule.Twelfth = record.ToArray();
            return rule;
        }

        void Validation()
        {
            var validation = new XlsValidation { Flags = record.U32() };
            validation.PromptTitle = DvString();
            validation.ErrorTitle = DvString();
            validation.Prompt = DvString();
            validation.Error = DvString();
            validation.Formula1 = DvFormula();
            validation.Formula2 = DvFormula();
            validation.Ranges = SqRef();
            sheet.Validations.Add(validation);
        }

        /// <summary>A text of a validation: an empty one is written as the one character zero.</summary>
        string DvString()
        {
            var text = record.XLUnicodeString();
            return text == "\0" ? "" : text;
        }

        XlsFormula? DvFormula()
        {
            var size = record.U16();
            record.Skip(2);
            if (size == 0)
                return null;
            if (size > record.Remaining)
                throw owner.Damaged($"a validation formula of sheet {sheet.Name} is longer than its record");
            return new XlsFormula(record.Bytes(size).ToArray(), []);
        }

        void Window()
        {
            sheet.WindowFlags = record.U16();
            sheet.TopRow = record.U16();
            sheet.LeftColumn = record.U16();
            if (record.Remaining >= 4)
            {
                sheet.GridColor = record.U16();
                record.Skip(2);
            }
            if (record.Remaining >= 4)
            {
                sheet.ZoomPageBreak = record.U16();
                sheet.ZoomNormal = record.U16();
            }
        }

        void SheetExt()
        {
            if (record.Length < 20)
                return;
            record.Skip(12);
            var size = record.U32();
            var flags = record.U32();
            sheet.TabColorIndex = (int)(flags & 0x7F);
            if (size > 0x28 && record.Remaining >= 4 + 16)
            {
                // SheetExtOptional: the flags again, then the tab color in full.
                record.Skip(4);
                var color = FullColorOf(record);
                if (color.Kind == XlsColor.Rgb)
                    sheet.TabColor = color.Value;
            }
        }

        static XlsColor FullColorOf(BiffRecord record)
        {
            // CFColor ([MS-XLS] 2.5.11): kind (4), value (4), tint (8).
            var kind = (int)record.U32();
            var value = record.U32();
            var tint = record.F64();
            if (kind == XlsColor.Rgb)
                value = (value & 0xFF) << 16 | (value & 0xFF00) | (value >> 16) & 0xFF;
            return new XlsColor(kind, value, tint);
        }

        void Note()
        {
            var note = new XlsNote { Row = record.U16(), Column = record.U16() };
            var flags = record.U16();
            note.Shown = (flags & 2) != 0;
            note.ObjectId = record.U16();
            note.Author = record.Remaining >= 3 ? record.XLUnicodeString() : "";
            sheet.Notes.Add(note);
        }

        /// <summary>An object of the drawing layer ([MS-XLS] 2.4.181 Obj): its kind and number (the text box of a note, a chart, a picture, a control).</summary>
        void Object()
        {
            var data = record.ToArray();
            // FtCmo first: ft (2), cb (2), ot (2), id (2), flags (2) …
            if (data.Length < 8 || BinaryPrimitives.ReadUInt16LittleEndian(data) != 0x15)
                return;
            var kind = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(4));
            var id = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(6));
            sheet.Objects.Add((id, kind, data, null, null));
            lastObject = sheet.Objects.Count - 1;
        }

        /// <summary>The text of a text box ([MS-XLS] 2.4.329 TxO): its characters and formatting runs in the Continue records after it.</summary>
        void Text()
        {
            if (record.Length < 14)
                return;
            record.Skip(10);
            var count = record.U16();
            var runsSize = record.U16();
            record.Skip(Math.Min(4, record.Remaining)); // the formula of the text: unused bytes
            // The characters start with a Continue record of their own, whose first byte says how they are stored.
            var text = "";
            if (count > 0)
            {
                while (record.Position < record.Length && !AtBreak())
                    record.Skip(1);
                if (record.Position < record.Length)
                {
                    try
                    {
                        text = record.Chars(Math.Min(count, record.Remaining), false);
                    }
                    catch (InvalidDataException)
                    {
                        // A text cut short: the box stays empty.
                        record.Position = record.Length;
                    }
                }
            }
            (int, int)[]? runs = null;
            if (runsSize >= 16 && record.Remaining >= 8)
            {
                var number = Math.Min(runsSize / 8 - 1, record.Remaining / 8);
                runs = new (int, int)[number];
                for (var i = 0; i < number; i++)
                {
                    runs[i] = (record.U16(), record.U16());
                    record.Skip(4);
                }
            }
            if (lastObject >= 0)
            {
                var o = sheet.Objects[lastObject];
                sheet.Objects[lastObject] = (o.Id, o.Kind, o.Data, text, runs);
            }
        }

        bool AtBreak() => record.IsBreakAt(record.Position);

        void AttachText()
        {
        }

        void Hyperlink()
        {
            var link = new XlsHyperlink { Row1 = record.U16(), Row2 = record.U16(), Column1 = record.U16(), Column2 = record.U16() };
            try
            {
                Hyperlinks.Read(record, link);
                sheet.Hyperlinks.Add(link);
            }
            catch (InvalidDataException)
            {
            }
        }

        void Tooltip()
        {
            if (record.Length < 12)
                return;
            record.Skip(2);
            var (row1, row2, column1, column2) = (record.U16(), record.U16(), record.U16(), record.U16());
            var text = new StringBuilder();
            while (record.Remaining >= 2)
            {
                var c = (char)record.U16();
                if (c == '\0')
                    break;
                text.Append(c);
            }
            for (var i = sheet.Hyperlinks.Count - 1; i >= 0; i--)
            {
                var link = sheet.Hyperlinks[i];
                if (link.Row1 == row1 && link.Column1 == column1 && link.Row2 == row2 && link.Column2 == column2)
                {
                    link.Tooltip = text.ToString();
                    break;
                }
            }
        }
    }
}

/// <summary>An error value by its code ([MS-XLS] 2.5.11 BErr).</summary>
readonly record struct XlsError(int Code);
