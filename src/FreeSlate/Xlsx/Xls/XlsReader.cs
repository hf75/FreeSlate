using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Reads the workbook stream of a BIFF8 file ([MS-XLS] 2.1.7): the globals substream (fonts, formats, cell formats,
/// styles, the palette, the sheets, the shared strings, the external references and names, the settings) and each
/// sheet's substream (its cells, rows and columns, merged cells, hyperlinks, notes, conditional formats, validations,
/// the window and the printing). What the versions before it lay out otherwise stands in XlsReader.Older.cs. A damaged
/// file ends in an <see cref="InvalidDataException"/>; every count read is held to what the stream has room for.
/// </summary>
sealed partial class XlsReader
{
    readonly BiffStream stream;
    readonly XlsBook book = new();
    readonly BiffRecord record = new();

    XlsReader(byte[] data) => stream = new BiffStream(data);

    /// <summary>The workbook of a workbook stream (decrypted where it was encrypted).</summary>
    /// <param name="sheetName">The name of the sheet of a file that is a single sheet (Excel 2, 3 and 4), which the file does not say.</param>
    public static XlsBook Read(byte[] data, string sheetName = "Sheet1")
    {
        var reader = new XlsReader(data);
        reader.Book(sheetName);
        return reader.book;
    }

    void Book(string sheetName)
    {
        if (!stream.Read(record) || !IsBof(record.Type))
            throw Damaged("it does not begin with a BOF record");
        var (version, kind) = Bof();
        // Versions that are none Excel has written (measured: it opens neither 0x0580 nor what comes after 0x0600).
        if (version is > Biff5 and < Biff8 or > Biff8)
            throw new InvalidDataException($"The file is no Excel workbook the reader knows: its version is 0x{version:X4}.");
        book.Version = version is < Biff5 && record.Type == Rt.Bof ? Biff5 : version;
        book.ByExcel = ByExcel();
        if (Older)
            record.CodePage = book.Characters = Characters(1252);
        if (kind == GlobalsKind)
        {
            Globals();
            for (var i = 0; i < book.Sheets.Count; i++)
                Sheet(book.Sheets[i], i);
        }
        else if (kind == WorkspaceKind && version == Biff4)
            Workspace();
        else if (Older)
            Single(kind, sheetName);
        else
            throw Damaged("its first substream is not the workbook's globals");
        SettleNames();
        // The Normal style has the first font, whatever its format says (measured: twice of twice where the two are not the same).
        if (book.Xfs is [{ Style: true } normal, ..])
            normal.Font = 0;
        if (Older)
            book.Palette = book.Palette is { } own ? [.. own, .. XlsColors.Older.Skip(own.Length)] : XlsColors.Older;
    }

    InvalidDataException Damaged(string what) => new($"The workbook stream is damaged: {what}.");

    // ------------------------------------------------------------------------------------------------------------
    // Globals

    void Globals()
    {
        while (stream.Read(record))
        {
            if (record.Type == Rt.Eof)
                return;
            Global(Known(record.Type));
        }
        throw Damaged("the globals substream has no end");
    }

    /// <summary>
    /// Reads a record of the workbook's globals: its settings, fonts, formats, styles, sheets, strings, references and
    /// names. In a file that is a single sheet (before Excel 5.0) they stand among the sheet's records.
    /// </summary>
    void Global(ushort type)
    {
        switch (type)
        {
            case Rt.FilePass:
                // An encrypted file was decrypted before (see XlsFile): the record stays, the data after it is plain.
                break;
            case Rt.CodePage:
                book.CodePage = record.U16();
                if (Older)
                    record.CodePage = book.Characters = Characters(book.CodePage);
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
                if (book.Version < Biff5 && record.Length >= 9)
                {
                    // The window of one sheet: its place, its size, whether it is hidden.
                    if (windows++ == 0)
                        book.Windows = [new XlsWindow { X = record.I16(), Y = record.I16(), Width = record.U16(), Height = record.U16(), Flags = 0x38 | record.U8() & 1 }];
                }
                else if (book.Sheets.Count == 0 && record.Length >= 18 && windows < 64)
                {
                    var window = new XlsWindow { X = record.I16(), Y = record.I16(), Width = record.U16(), Height = record.U16(), Flags = record.U16(), ActiveSheet = record.U16(), FirstSheet = record.U16() };
                    record.Skip(2);
                    window.TabRatio = record.U16();
                    if (windows++ == 0)
                        book.Windows.Clear();
                    book.Windows.Add(window);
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
                OwnFonts();
                book.Fonts.Add(Font());
                break;
            case Rt.Format when book.Version < Biff5:
                OlderFormat();
                break;
            case Rt.Format:
                {
                    var index = record.U16();
                    var code = record.XLUnicodeStringOnceShort();
                    if (!book.Formats.ContainsKey(index))
                        book.FormatOrder.Add(index);
                    book.Formats[index] = code;
                    break;
                }
            case Rt.Xf:
                OwnXfs();
                book.Xfs.Add(Older ? OlderXf() : Xf());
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
                    sheet.Name = SheetName(record.ShortXLUnicodeString());
                    book.Sheets.Add(sheet);
                    break;
                }
            case Rt.Sst:
                Sst();
                break;
            case Rt.SupBook:
                SupBook();
                break;
            case Rt.ExternName when Older:
                OlderExternName();
                break;
            case Rt.ExternName:
                ExternName();
                break;
            case Rt.Xct:
                Xct();
                break;
            case Rt.ExternSheet when Older:
                externs.Add(OlderExternSheet());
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
                book.CodeName = record.XLUnicodeStringOnceShort();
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

    static byte[] Join(byte[]? first, byte[] second)
    {
        if (first == null)
            return second;
        var joined = new byte[first.Length + second.Length];
        first.CopyTo(joined, 0);
        second.CopyTo(joined, first.Length);
        return joined;
    }

    /// <summary>A sheet's name as Excel takes it: the first 31 characters of a longer one (measured); one that is taken gets a number.</summary>
    string SheetName(string name)
    {
        const int longest = 31;
        if (name.Length <= longest)
            return name;
        var cut = name[..longest];
        for (var number = 2; book.Sheets.Exists(s => string.Equals(s.Name, cut, StringComparison.OrdinalIgnoreCase)); number++)
        {
            var end = $" ({number})";
            cut = name[..(longest - end.Length)] + end;
        }
        return cut;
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
        if (book.Version < Biff5)
        {
            OlderFont(font, flags);
            return font;
        }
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
                case 14 when size >= 5:
                    xf.FontScheme = record.U8();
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
        var style = new XlsStyle { Xf = firstXf + (value & 0x0FFF), BuiltIn = (value & 0x8000) != 0 };
        if (style.BuiltIn)
        {
            style.BuiltInId = record.U8();
            style.Level = record.U8();
        }
        else
            style.Name = record.XLUnicodeStringOnceShort();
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
        if ((uint)style.Xf < (uint)book.Xfs.Count)
            StyleProperties(book.Xfs[style.Xf]);
    }

    /// <summary>
    /// The properties of a style in full ([MS-XLS] 2.5.288 XFProps): those the format's own record cannot hold, colors of the
    /// theme or by red, green and blue, a gradient, the font's part in the theme. An XFExt record of the format says
    /// the same and goes before; a file of Excel 5.0/95 that a newer Excel wrote has these alone (measured).
    /// </summary>
    void StyleProperties(XlsXf xf)
    {
        if (record.Remaining < 4)
            return;
        record.Skip(2);
        var count = record.U16();
        for (var i = 0; i < count && record.Remaining >= 4; i++)
        {
            var start = record.Position;
            var type = record.U16();
            var size = record.U16();
            if (size < 4 || start + size > record.Length)
                break;
            // The numbers XFExt gives the same colors: a fill's two, the sides of the border, the text's.
            var full = type switch { 1 => 4, 2 => 5, 5 => 13, 6 => 7, 7 => 8, 8 => 9, 9 => 10, 0x0A => 11, _ => 0 };
            if (full > 0 && size >= 12)
            {
                var color = PropertyColor(out var rgb);
                var index = full switch
                {
                    4 => xf.PatternColor,
                    5 => xf.BackgroundColor,
                    7 => xf.TopColor,
                    8 => xf.BottomColor,
                    9 => xf.LeftColor,
                    10 => xf.RightColor,
                    11 => xf.DiagonalColor,
                    _ => XlsxStyles.Font(book, xf.Font)?.Color ?? 0,
                };
                if (IsColorOf(rgb, index))
                    (xf.Full ??= []).TryAdd(full, color);
            }
            else if (type == 3 && size >= 48)
            {
                xf.Gradient ??= new XlsGradient
                {
                    Path = record.U32() == 1,
                    Degree = record.F64(),
                    Left = record.F64(),
                    Right = record.F64(),
                    Top = record.F64(),
                    Bottom = record.F64(),
                };
            }
            else if (type == 4 && size >= 22 && xf.Gradient is { } gradient)
            {
                record.Skip(2);
                var position = record.F64();
                gradient.Stops.Add((position, PropertyColor(out _)));
            }
            else if (type == 0x25 && size >= 5)
                xf.FontScheme ??= record.U8();
            record.Position = start + size;
        }
    }

    /// <summary>A color of a style's property ([MS-XLS] 2.5.285 XFPropColor): its kind beside a bit, its number, its tint, its value.</summary>
    XlsColor PropertyColor(out uint rgb)
    {
        var kind = record.U8() >> 1;
        var number = record.U8();
        var tint = record.I16() / 32767.0;
        var value = record.U32();
        rgb = (value & 0xFF) << 16 | value & 0xFF00 | value >> 16 & 0xFF;
        return new XlsColor(kind, kind == XlsColor.Rgb ? rgb : number, tint);
    }

    /// <summary>The theme ([MS-XLS] 2.4.326): the theme part of a package, zipped, after the record's header and a version.</summary>
    void Theme()
    {
        if (record.Length < 16)
            return;
        record.Skip(12);
        // The version names the default theme of the Excel that wrote the file (124226 for Excel 2007, newer numbers
        // for later ones) or 0 for a theme of the workbook's own; either way the theme's package may follow (measured).
        book.ThemeVersion = record.U32();
        book.Theme = record.Remaining > 0 ? record.Bytes(record.Remaining).ToArray() : null;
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
        if (Older)
        {
            // Before BIFF8 the values follow the sheet they are of, and every list that names the sheet may have some.
            if (externs.Count == 0 || externs[^1] is not { SupBook: >= 0, SheetIndex: >= 0 } entry)
                return;
            (supBook, sheet) = (book.SupBooks[entry.SupBook], entry.SheetIndex);
            if (supBook.Cache.TryGetValue(sheet, out var known))
                cells = known;
        }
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
                return record.XLUnicodeStringOnceShort();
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
        if (book.Version < Biff5)
        {
            OlderName(name, flags);
            book.Names.Add(name);
            return;
        }
        name.KeyboardShortcut = record.U8();
        var length = record.U8();
        var size = record.U16();
        var entry = record.U16();
        name.Sheet = record.U16();
        if (Older && name.Sheet > 0 && entry > 0 && entry <= externs.Count)
            name.Owner = externs[entry - 1];
        record.Skip(4);
        if (name.BuiltIn)
        {
            // The name of a built-in name is a single character: its number.
            var flagByte = length > 0 && !Older ? record.U8() : 0;
            var code = length > 0 ? (flagByte & 1) != 0 ? record.U16() : record.U8() : 0;
            name.Name = code < BuiltInNames.Length ? BuiltInNames[code] : "_xlnm." + code;
            // A built-in name of more characters (a few files write the name out).
            if (length > 1)
                record.Skip(Math.Min(record.Remaining, ((flagByte & 1) != 0 ? 2 : 1) * (length - 1)));
        }
        else
            name.Name = record.XLUnicodeStringNoCch(length);
        size = (ushort)Math.Min(size, record.Remaining);
        var tokens = record.Bytes(size).ToArray();
        name.Formula = Counted(new XlsFormula(tokens, record.Remaining > 0 ? record.Bytes(record.Remaining).ToArray() : []));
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

    void Sheet(XlsSheet sheet, int index)
    {
        if (sheet.Offset < 0 || sheet.Offset >= stream.Length)
            throw Damaged($"the sheet {sheet.Name} lies outside the stream");
        stream.Position = sheet.Offset;
        if (!stream.Read(record) || !IsBof(record.Type))
            throw Damaged($"the sheet {sheet.Name} does not begin with a BOF record");
        sheet.Substream = Bof().Kind;
        if (Older)
            BeginLists(index);
        if (sheet.Substream is not (SheetKind or MacroKind))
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
            if (IsBof(record.Type))
                depth++;
            else if (record.Type == Rt.Eof)
                depth--;
        }
    }

    /// <summary>The records of one worksheet or macro sheet; of a file that is a single sheet, with the workbook's records among them.</summary>
    sealed partial class SheetReader(XlsReader owner, XlsSheet sheet, bool whole = false)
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
                if (owner.Older && Oldest(record.Type))
                    continue;
                switch (owner.Known(record.Type))
                {
                    case Rt.Eof:
                        Finish();
                        return;
                    case Rt.Bof or Rt.Biff4Bof or Rt.Biff3Bof or Rt.Biff2Bof:
                        // An embedded chart's substream.
                        owner.Skip();
                        break;
                    case Rt.UserSViewBegin:
                        // A user's own view of the sheet: its window and page setup are not the sheet's.
                        while (stream.PeekType() != Rt.Eof && stream.Read(record, join: false))
                        {
                            if (record.Type == Rt.UserSViewEnd)
                                break;
                        }
                        break;
                    case Rt.ExternSheet or Rt.ExternName or Rt.Xct when owner.Older:
                        owner.Global(owner.Known(record.Type));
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
                            // A text with the fonts of its parts: where each begins and its font, a byte each before BIFF8.
                            var cell = Cell();
                            cell.Kind = XlsValue.Text;
                            var text = record.XLUnicodeString();
                            var size = owner.Older ? 1 : 2;
                            var count = record.Remaining < size ? 0 : Math.Min(owner.Older ? record.U8() : record.U16(), record.Remaining / (2 * size));
                            var runs = new (int, int)[count];
                            for (var i = 0; i < count; i++)
                                runs[i] = owner.Older ? (record.U8(), record.U8()) : (record.U16(), record.U16());
                            cell.Index = book.Strings.Count;
                            book.Strings.Add(new XlsString(text, count > 0 ? runs : null, null));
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
                            ResultText(record.XLUnicodeString());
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
                            if (book.Version >= Biff5)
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
                            var column = new XlsColumn { First = record.U16(), Last = record.U16(), Width = record.U16(), Xf = owner.firstXf + record.U16() };
                            var flags = record.U16();
                            column.Hidden = (flags & 1) != 0 || column.Width == 0;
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
                    case Rt.Note when owner.Older:
                        OlderNote();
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
                            Rule(format);
                        break;
                    case Rt.CondFmt12:
                        // FrtRefHeaderU (12), then CondFmtStructure: the count of rules, the id, the bounds, the ranges.
                        format = new XlsConditionalFormat { Twelve = true };
                        record.Skip(12);
                        record.Skip(2);
                        format.Id = record.U16() >> 1;
                        record.Skip(8);
                        format.Ranges = SqRef();
                        sheet.ConditionalFormats.Add(format);
                        break;
                    case Rt.Cf12:
                        if (format != null)
                            Rule12(format);
                        break;
                    case Rt.CfEx:
                        RuleExtension();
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
                        // FrtHeader (12), the zoom, the flags ([MS-XLS] 2.4.200).
                        if (record.Length >= 16)
                        {
                            record.Skip(12);
                            View.PageLayoutZoom = record.U16();
                            var flags = record.U16();
                            View.PageLayoutView = (flags & 1) != 0;
                            View.RulerHidden = (flags & 2) == 0;
                            View.WhitespaceHidden = (flags & 4) != 0;
                        }
                        break;
                    case Rt.Scl:
                        {
                            var numerator = record.U16();
                            var denominator = record.U16();
                            if (denominator != 0)
                                View.Zoom = (int)Math.Round(100.0 * numerator / denominator);
                            break;
                        }
                    case Rt.Pane:
                        View.Pane = (record.U16(), record.U16(), record.U16(), record.U16(), record.U8());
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
                            View.Selections.Add((pane, row, column, index, ranges));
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
                        sheet.Header = record.Length > 0 ? record.XLUnicodeStringOnceShort() : "";
                        break;
                    case Rt.Footer:
                        sheet.Footer = record.Length > 0 ? record.XLUnicodeStringOnceShort() : "";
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
                        // Those of Windows begin with a zero; other numbers stand before what Macs or old drivers keep, which Excel drops (measured).
                        sheet.PrinterSettings = record.Length > 2 && record.U16() == 0 ? record.ToArray()[2..] : null;
                        break;
                    case Rt.HorizontalPageBreaks:
                        PageBreaks(sheet.RowBreaks);
                        break;
                    case Rt.VerticalPageBreaks:
                        PageBreaks(sheet.ColumnBreaks);
                        break;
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
                                var told = record.I32() != 0;
                                if (told && record.Remaining >= 4)
                                    sheet.ProtectionOptions = record.Bytes(4).ToArray();
                            }
                        }
                        break;
                    case Rt.Feat:
                        Feature();
                        break;
                    case Rt.PhoneticInfo:
                        sheet.Phonetic = (record.U16(), record.U16());
                        break;
                    case Rt.Uncalced:
                        sheet.Uncalculated = true;
                        break;
                    case Rt.SortData:
                        SortData();
                        break;
                    case Rt.Feature11 or Rt.Feature12 or Rt.List12:
                        sheet.TableRecords.Add(record.ToArray());
                        break;
                    case Rt.SheetExt:
                        SheetExt();
                        break;
                    case Rt.CodeName:
                        sheet.CodeName = record.XLUnicodeStringOnceShort();
                        break;
                    case Rt.FilterMode:
                        sheet.FilterMode = true;
                        break;
                    case Rt.Qsi when record.Length >= 13:
                        // Data fetched from elsewhere into a table: the name of its cells. That of data without a table has formats of its own to apply.
                        record.Skip(4);
                        if (record.U16() == 0)
                        {
                            record.Skip(4);
                            sheet.Queries.Add(record.XLUnicodeString());
                        }
                        break;
                    case Rt.AutoFilterInfo:
                        sheet.AutoFilterCount = record.U16();
                        break;
                    case Rt.AutoFilter:
                        AutoFilter();
                        break;
                    case Rt.AutoFilter12:
                        AutoFilter12();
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
                    default:
                        // The fonts, formats, names and settings of a file that is this one sheet.
                        if (whole)
                            owner.Global(owner.Known(record.Type));
                        break;
                }
            }
            Finish();
        }

        void Finish()
        {
            OldestColumns();
        }

        /// <summary>The rows or columns a page begins at: from BIFF8 on each with the columns or rows it goes through.</summary>
        void PageBreaks(List<(int, int, int)> breaks)
        {
            var size = owner.Older ? 2 : 6;
            var count = Math.Min((int)record.U16(), record.Remaining / size);
            for (var i = 0; i < count; i++)
                breaks.Add(owner.Older ? (record.U16(), 0, 65535) : (record.U16(), record.U16(), record.U16()));
        }

        XlsCell Cell()
        {
            var row = record.U16();
            var column = record.U16();
            var xf = owner.firstXf + record.U16();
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
            return owner.Counted(new XlsFormula(tokens, extra));
        }

        void Formula()
        {
            var cell = Cell();
            var formula = Result(record.Bytes(8));
            var flags = record.U16();
            (formula.AlwaysCalc, formula.Shared) = ((flags & 1) != 0, (flags & 8) != 0);
            if (book.Version >= Biff5)
                record.Skip(4);
            formula.Parsed = Parsed();
            cell.Kind = XlsValue.Formula;
            cell.Formula = formula;
            sheet.Cells.Add(cell);
            pendingString = formula.ValueKind == 1 ? sheet.Cells.Count - 1 : -1;
        }

        /// <summary>The text of the last formula's result, in the record after it.</summary>
        void ResultText(string text)
        {
            var formula = sheet.Cells[pendingString].Formula!;
            (formula.ValueKind, formula.Text) = (1, text);
            pendingString = -1;
        }

        /// <summary>What a formula calculated to ([MS-XLS] 2.5.133 FormulaValue): a number, or where the last two bytes say so a text (which follows), a logical, an error or an empty text.</summary>
        static XlsCellFormula Result(ReadOnlySpan<byte> value)
        {
            var formula = new XlsCellFormula();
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
            return formula;
        }

        void Row()
        {
            var number = record.U16();
            record.Skip(4);
            // The highest bit says that the row is as high as the sheet's others.
            var height = record.U16();
            record.Skip(4);
            var flags = record.U16();
            var more = record.Remaining >= 2 ? record.U16() : 0;
            var row = new XlsRow
            {
                Height = height < 0x8000 ? height : -1,
                Level = flags & 7,
                Collapsed = (flags & 0x10) != 0,
                Hidden = (flags & 0x20) != 0,
                CustomHeight = (flags & 0x40) != 0,
                HasFormat = (flags & 0x80) != 0,
                Xf = owner.firstXf + (more & 0x0FFF),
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

        /// <summary>How the window shows the sheet that the records before told of last.</summary>
        XlsView View
        {
            get
            {
                if (sheet.Views.Count == 0)
                    sheet.Views.Add(new XlsView());
                return sheet.Views[^1];
            }
        }

        /// <summary>Each window of the workbook begins with a record of its own.</summary>
        XlsView NextView()
        {
            if (sheet.Views.Count < 64)
                sheet.Views.Add(new XlsView());
            return sheet.Views[^1];
        }

        void Window()
        {
            var view = NextView();
            view.Flags = record.U16();
            view.TopRow = record.U16();
            view.LeftColumn = record.U16();
            if (owner.Older)
            {
                if ((view.Flags & 0x20) == 0 && record.Remaining >= 4)
                    view.GridColor = GridColor();
                return;
            }
            if (record.Remaining >= 4)
            {
                view.GridColor = record.U16();
                record.Skip(2);
            }
            if (record.Remaining >= 4)
            {
                view.ZoomPageBreak = record.U16();
                view.ZoomNormal = record.U16();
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
            if (size >= 0x28 && record.Remaining >= 4 + 16)
            {
                // SheetExtOptional: the flags again, then the tab color in full, which Excel takes (measured).
                record.Skip(4);
                var color = FullColorOf(record);
                if (color.Kind is XlsColor.Rgb or XlsColor.Theme or XlsColor.Indexed)
                    sheet.TabColor = color;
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
