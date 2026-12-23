using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

// What the versions before BIFF8 lay out in ways of their own. Excel 5.0 and 95 (BIFF5) write a workbook's stream much as
// BIFF8 does, with strings of bytes in the workbook's code page, 16,384 rows and formats of fewer bytes. A file of Excel 2,
// 3 or 4 (BIFF2, BIFF3, BIFF4) is a single sheet, whose stream holds the globals' records among its own, and a workbook of
// Excel 4 a row of such streams with a table before them. The layouts are those of Microsoft's descriptions of the file
// format in the Excel developer's kits and the MSDN library, held against what Excel 16 writes in these versions and
// against files the older versions wrote; where only the description was at hand, the comment says so.
sealed partial class XlsReader
{
    /// <summary>The versions of the records, as the field of the BOF record gives them from BIFF5 on.</summary>
    public const int Biff2 = 0x0200, Biff3 = 0x0300, Biff4 = 0x0400, Biff5 = 0x0500, Biff8 = 0x0600;

    /// <summary>Whether the file is older than BIFF8.</summary>
    bool Older => book.Version < Biff8;

    /// <summary>How many sheets with objects or notes have been read of an older file.</summary>
    int numbered;

    /// <summary>The kinds of substreams a BOF record tells.</summary>
    const int GlobalsKind = 0x0005, SheetKind = 0x0010, ChartKind = 0x0020, MacroKind = 0x0040, WorkspaceKind = 0x0100;

    /// <summary>
    /// The numbers of the lists of a substream that has lists of its own: how many fonts, formats, cell formats and names
    /// stand before its first. A sheet of BIFF4 and older has its own; from BIFF5 on they are the workbook's.
    /// </summary>
    int firstFont, firstXf, firstName;

    /// <summary>How many windows the records have told of.</summary>
    int windows;

    /// <summary>The number formats of the substream by their place, as numbers of the workbook's formats (BIFF4 and older).</summary>
    readonly List<int> formatIds = [];

    /// <summary>The sheets the formulas of the substream name by numbers (files older than BIFF8).</summary>
    List<XlsExternSheet> externs = [];

    /// <summary>The sheet whose substream is read, from zero; -1 for the globals'.</summary>
    int current = -1;

    /// <summary>Whether a record begins a substream.</summary>
    static bool IsBof(int type) => type is Rt.Bof or Rt.Biff4Bof or Rt.Biff3Bof or Rt.Biff2Bof;

    /// <summary>
    /// Reads the version and the kind of substream a BOF record gives: before BIFF5 its number tells the version.
    /// </summary>
    (int Version, int Kind) Bof()
    {
        var version = record.U16();
        var kind = record.Remaining >= 2 ? record.U16() : SheetKind;
        return (record.Type switch
        {
            Rt.Biff2Bof => Biff2,
            Rt.Biff3Bof => Biff3,
            Rt.Biff4Bof => Biff4,
            _ => version,
        }, kind);
    }

    /// <summary>Whether Excel for Windows wrote the file last: from BIFF8 on a flag of the BOF record tells it, behind the build and its year; older versions do not say who did.</summary>
    bool ByExcel()
    {
        if (book.Version < Biff8)
            return true;
        if (record.Remaining < 8)
            return false;
        record.Skip(4);
        return (record.U32() & 1) != 0;
    }

    /// <summary>
    /// The number BIFF8 gives a record. Before BIFF5 the upper byte of some numbers tells the version their layout is of
    /// (a font is 0x0031, 0x0231 in BIFF3 and 4, and 0x0031 again): that the reader knows by the file's version. In BIFF8
    /// Excel takes a formula with an older number for one as well (measured with files other programs wrote).
    /// </summary>
    ushort Known(ushort type) => !Older ? type is 0x0206 or 0x0406 ? Rt.Formula : type : type switch
    {
        0x0206 or 0x0406 => Rt.Formula,
        0x0218 => Rt.Lbl,
        0x0223 => Rt.ExternName,
        0x0231 => Rt.Font,
        0x0043 or 0x0243 or 0x0443 => Rt.Xf,
        0x001E => Rt.Format,
        _ => type,
    };

    /// <summary>The characters of a code page by its number in a CODEPAGE record; Windows' Western one where the number is none.</summary>
    static Encoding Characters(int codePage)
    {
        var provider = CodePagesEncodingProvider.Instance;
        // Apple's and Windows' Western sets have numbers of their own besides the code pages'.
        var number = codePage switch { 0x8000 => 10000, 0x8001 => 1252, _ => codePage };
        return number == 1200 ? provider.GetEncoding(1252)! : provider.GetEncoding(number) ?? provider.GetEncoding(1252)!;
    }

    /// <summary>
    /// The settings of a printer (Windows' DEVMODE) of a file before BIFF8, whose names of the device and of the paper are
    /// 32 bytes each, with names of 32 characters of 16 bits, as Excel keeps them since: it refuses to open a package with
    /// the small ones (measured). Null for settings that do not say their own size.
    /// </summary>
    byte[]? LargerSettings(byte[] settings)
    {
        const int name = 32, form = 70;
        if (settings.Length < 40)
            return null;
        var (size, more) = (BinaryPrimitives.ReadUInt16LittleEndian(settings.AsSpan(36)), BinaryPrimitives.ReadUInt16LittleEndian(settings.AsSpan(38)));
        if (size < 40 || size is > form and < form + name || size + more > settings.Length)
            return null;
        var paper = size >= form + name;
        var larger = new byte[size + more + (paper ? 2 : 1) * name];
        Name(0, 0);
        settings.AsSpan(name, Math.Min((int)size, form) - name).CopyTo(larger.AsSpan(2 * name));
        BinaryPrimitives.WriteUInt16LittleEndian(larger.AsSpan(name + 36), (ushort)(size + (paper ? 2 : 1) * name));
        if (paper)
            Name(form, name + form);
        var rest = paper ? form + name : Math.Min((int)size, form);
        settings.AsSpan(rest, size + more - rest).CopyTo(larger.AsSpan(rest + (paper ? 2 : 1) * name));
        return larger;

        void Name(int from, int to)
        {
            var bytes = settings.AsSpan(from, name);
            var end = bytes.IndexOf((byte)0);
            var text = (book.Characters ?? Encoding.Latin1).GetString(end < 0 ? bytes : bytes[..end]);
            Encoding.Unicode.GetBytes(text.AsSpan(0, Math.Min(text.Length, name - 1)), larger.AsSpan(to, 2 * name));
        }
    }

    /// <summary>Begins the lists of a substream that may have its own.</summary>
    void BeginLists(int sheet)
    {
        current = sheet;
        externs = [];
        if (book.Version >= Biff5)
            return;
        (firstFont, firstXf, firstName) = (book.Fonts.Count, book.Xfs.Count, book.Names.Count);
        formatIds.Clear();
    }

    // ------------------------------------------------------------------------------------------------------------
    // Single sheets and workbooks of Excel 4

    /// <summary>A file that is a single sheet: its stream holds the fonts, formats, names and settings among the sheet's records.</summary>
    void Single(int kind, string name)
    {
        var sheet = new XlsSheet { Name = name, Type = kind == MacroKind ? 1 : kind == ChartKind ? 2 : 0, Substream = kind };
        book.Sheets.Add(sheet);
        BeginLists(0);
        if (kind == ChartKind)
            Skip();
        else
            new SheetReader(this, sheet, whole: true).Read();
    }

    /// <summary>
    /// A workbook of Excel 4 (BIFF4W): the globals, then each sheet's stream behind a SHEETHDR record with its length and
    /// name. None of the files at hand is one: this follows the description alone.
    /// </summary>
    void Workspace()
    {
        BeginLists(-1);
        while (stream.Read(record))
        {
            switch (record.Type)
            {
                case Rt.Eof:
                    if (book.Sheets.Count > 0)
                        return;
                    // The globals may end before the sheets' streams.
                    break;
                case Rt.BoundSheet8:
                    // The sheets' names alone, which stand before each sheet's stream as well.
                    break;
                case Rt.SheetHeader:
                    {
                        var length = record.I32();
                        var name = record.ShortXLUnicodeString();
                        var start = stream.Position;
                        if (!stream.Read(record) || !IsBof(record.Type))
                            throw Damaged($"the sheet {name} does not begin with a BOF record");
                        var (globalFonts, globalXfs, globalFormats) = (firstFont, firstXf, formatIds.ToArray());
                        var kind = Bof().Kind;
                        var sheet = new XlsSheet { Name = name, Offset = start, Type = kind == MacroKind ? 1 : kind == ChartKind ? 2 : 0, Substream = kind };
                        book.Sheets.Add(sheet);
                        var (fonts, xfs, names) = (book.Fonts.Count, book.Xfs.Count, book.Names.Count);
                        (current, externs, firstName) = (book.Sheets.Count - 1, [], names);
                        workspaceLists = (fonts, xfs);
                        if (kind == ChartKind)
                            Skip();
                        else
                            new SheetReader(this, sheet, whole: true).Read();
                        workspaceLists = null;
                        (firstFont, firstXf) = (globalFonts, globalXfs);
                        formatIds.Clear();
                        formatIds.AddRange(globalFormats);
                        if (length > 0 && start + (long)length <= stream.Length)
                            stream.Position = start + length;
                        break;
                    }
                default:
                    Global(Known(record.Type));
                    break;
            }
        }
        if (book.Sheets.Count == 0)
            throw Damaged("the workbook has no sheets");
    }

    /// <summary>How many fonts and cell formats stood before a sheet of an Excel 4 workbook: with the first of its own its lists begin there, without any it counts in the workbook's.</summary>
    (int Fonts, int Xfs)? workspaceLists;

    void OwnFonts()
    {
        if (workspaceLists is { } lists && book.Fonts.Count == lists.Fonts)
            firstFont = lists.Fonts;
    }

    void OwnXfs()
    {
        if (workspaceLists is { } lists && book.Xfs.Count == lists.Xfs)
            firstXf = lists.Xfs;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Fonts, number formats, cell formats

    /// <summary>A font of BIFF4 and older after its height and flags: its color in BIFF3 and 4 (BIFF2 gives it in a record of its own), its name.</summary>
    void OlderFont(XlsFont font, int flags)
    {
        font.Weight = (flags & 0x01) != 0 ? 700 : 400;
        font.Underline = (flags & 0x04) != 0 ? 1 : 0;
        font.Condense = font.Extend = false;
        if (book.Version >= Biff3)
            font.Color = record.U16() switch { 24 => 64, 25 => 65, var index => index };
        // What Excel 16 writes behind the name is nothing of the font's.
        font.Name = record.ShortXLUnicodeString();
    }

    /// <summary>
    /// A number format of BIFF4 and older: its code alone, its number is its place in the list. The first are the
    /// built-in ones, in an order each version has of its own (measured with what Excel 16 writes): those of BIFF3 as
    /// today, BIFF2 without the two fractions, BIFF4 with four formats more after the fourth.
    /// </summary>
    void OlderFormat()
    {
        if (book.Version >= Biff4)
            record.Skip(2);
        var code = record.ShortXLUnicodeString();
        var place = formatIds.Count;
        int? known = book.Version switch
        {
            Biff2 => place <= 11 ? place : place <= 20 ? place + 2 : null,
            Biff3 => place <= 22 ? place : null,
            _ => place <= 4 ? place : place <= 8 ? place + 32 : place <= 26 ? place - 4 : null,
        };
        var id = known ?? Formats.NumberFormat.BuiltInId(code);
        if (known == null && id <= 0)
        {
            foreach (var (number, other) in book.Formats)
            {
                if (number >= 164 && other == code)
                    id = number;
            }
            if (id <= 0)
                id = 164 + book.FormatOrder.Count(n => n >= 164);
        }
        if (book.Formats.TryAdd(id, code))
            book.FormatOrder.Add(id);
        formatIds.Add(id);
    }

    int FormatId(int place) => place < formatIds.Count ? formatIds[place] : 0;

    /// <summary>The number of a font in the workbook's list by the number a format of the substream gives it (4 stands for none, as in every version).</summary>
    int FontNumber(int number)
    {
        if (firstFont == 0 || number == 4)
            return number;
        var place = firstFont + (number > 4 ? number - 1 : number);
        return place >= 4 ? place + 1 : place;
    }

    /// <summary>A color of BIFF3 and 4, five bits: the window's text and background color have the numbers 24 and 25 there.</summary>
    static int FiveBits(int color) => (color & 0x1F) switch { 24 => 64, 25 => 65, var index => index };

    /// <summary>What the bits of a BIFF2 cell or format say of alignment, borders and shading.</summary>
    static void Look(XlsXf xf, int bits)
    {
        xf.Horizontal = (bits & 7) is var horizontal && horizontal == 7 ? 0 : horizontal;
        xf.LeftStyle = (bits & 0x08) != 0 ? 1 : 0;
        xf.RightStyle = (bits & 0x10) != 0 ? 1 : 0;
        xf.TopStyle = (bits & 0x20) != 0 ? 1 : 0;
        xf.BottomStyle = (bits & 0x40) != 0 ? 1 : 0;
        xf.LeftColor = xf.RightColor = xf.TopColor = xf.BottomColor = 64;
        xf.Pattern = (bits & 0x80) != 0 ? 17 : 0;
        xf.UsedAlignment = xf.Horizontal != 0;
        xf.UsedBorder = (bits & 0x78) != 0;
        xf.UsedFill = xf.Pattern != 0;
    }

    /// <summary>A cell format of a file older than BIFF8.</summary>
    XlsXf OlderXf()
    {
        var xf = new XlsXf { Vertical = 2 };
        if (book.Version >= Biff5)
        {
            // BIFF5: 16 bytes; the attributes used in the upper bits of the alignment, the lines three bits each.
            xf.Font = record.U16();
            xf.Format = record.U16();
            Protected(record.U16());
            Aligned(record.U16());
            var colors = record.U16();
            xf.PatternColor = SevenBits(colors);
            xf.BackgroundColor = SevenBits(colors >> 7);
            var bottom = record.U16();
            xf.Pattern = bottom & 0x3F;
            xf.BottomStyle = bottom >> 6 & 7;
            xf.BottomColor = SevenBits(bottom >> 9);
            var lines = record.U16();
            xf.TopStyle = lines & 7;
            xf.LeftStyle = lines >> 3 & 7;
            xf.RightStyle = lines >> 6 & 7;
            xf.TopColor = SevenBits(lines >> 9);
            var sides = record.U16();
            xf.LeftColor = SevenBits(sides);
            xf.RightColor = SevenBits(sides >> 7);
            return xf;
        }
        xf.Font = FontNumber(record.U8());
        if (book.Version < Biff3)
        {
            record.Skip(1);
            var format = record.U8();
            xf.Format = FormatId(format & 0x3F);
            xf.Locked = (format & 0x40) != 0;
            xf.Hidden = (format & 0x80) != 0;
            Look(xf, record.U8());
            xf.UsedNumber = xf.Format != 0;
            xf.UsedFont = xf.Font != 0;
            xf.UsedProtection = !xf.Locked || xf.Hidden;
            return xf;
        }
        // BIFF3 and 4: 12 bytes. BIFF3 has the attributes used beside the protection and the parent beside the alignment.
        xf.Format = FormatId(record.U8());
        var flags = record.U16();
        Protected(flags);
        if (book.Version < Biff4)
        {
            var aligned = record.U16();
            xf.Parent = aligned >> 4;
            Aligned(aligned & 0x0F | 2 << 4 | flags & 0xFC00);
        }
        else
        {
            var aligned = record.U8();
            // Two bits each for the vertical alignment and the orientation.
            Aligned(aligned & 0x3F | (aligned & 0xC0) << 2 | record.U8() << 8 & 0xFC00);
        }
        var fill = record.U16();
        xf.Pattern = fill & 0x3F;
        xf.PatternColor = FiveBits(fill >> 6);
        xf.BackgroundColor = FiveBits(fill >> 11);
        (xf.TopStyle, xf.TopColor) = Line(record.U8());
        (xf.LeftStyle, xf.LeftColor) = Line(record.U8());
        (xf.BottomStyle, xf.BottomColor) = Line(record.U8());
        (xf.RightStyle, xf.RightColor) = Line(record.U8());
        if (xf.Parent < 0xFFF)
            xf.Parent += firstXf;
        return xf;

        void Protected(int bits)
        {
            xf.Locked = (bits & 1) != 0;
            xf.Hidden = (bits & 2) != 0;
            xf.Style = (bits & 4) != 0;
            xf.Prefix = book.Version >= Biff5 && (bits & 8) != 0;
            xf.Parent = bits >> 4;
        }

        // Three bits of the horizontal alignment, the wrapping, three of the vertical one, the last line justified, two of
        // the orientation; from the tenth on the attributes used.
        void Aligned(int bits)
        {
            xf.Horizontal = bits & 7;
            xf.Wrap = (bits & 8) != 0;
            xf.Vertical = bits >> 4 & 7;
            xf.JustifyLast = book.Version >= Biff5 && (bits & 0x80) != 0;
            xf.Rotation = (bits >> 8 & 3) switch { 1 => 255, 2 => 90, 3 => 180, _ => 0 };
            xf.UsedNumber = (bits & 0x0400) != 0;
            xf.UsedFont = (bits & 0x0800) != 0;
            xf.UsedAlignment = (bits & 0x1000) != 0;
            xf.UsedBorder = (bits & 0x2000) != 0;
            xf.UsedFill = (bits & 0x4000) != 0;
            xf.UsedProtection = (bits & 0x8000) != 0;
        }

        // Excel 97 gave the light gray of the older palette (47) another color; Excel reads it as the gray 22, whatever
        // the file's own palette has in the two places (measured).
        static int SevenBits(int bits) => (bits & 0x7F) is var index && index == 47 ? 22 : index;

        static (int Style, int Color) Line(int bits) => (bits & 7, FiveBits(bits >> 3));
    }

    /// <summary>
    /// Whether a color a style's properties give in full is the format's: Excel takes it only where its own search among
    /// the colors of the older palette finds the number the format has (measured: of the style Calculation the lines'
    /// 7F7F7F with the number 23, not the text's FA7D00 with the number 52).
    /// </summary>
    bool IsColorOf(uint full, int index) => !Older || XlsColors.Nearest(full, XlsColors.Older) == index;

    /// <summary>The cell formats made of the attributes that cells of a BIFF2 file without formats hold themselves.</summary>
    readonly Dictionary<(int, int, int), int> attributeXfs = [];

    /// <summary>The number of the cell format for the three bytes of attributes of a cell of BIFF2: protection, number format and font, look.</summary>
    int AttributeXf(int protection, int format, int look)
    {
        var key = (protection & 0xC0, format, look);
        if (attributeXfs.TryGetValue(key, out var index))
            return index;
        if (book.Xfs.Count == 0 && key != (0x40, 0, 0))
            AttributeXf(0x40, 0, 0);
        var xf = new XlsXf
        {
            Locked = (protection & 0x40) != 0,
            Hidden = (protection & 0x80) != 0,
            Format = FormatId(format & 0x3F),
            Font = format >> 6,
            Vertical = 2,
        };
        Look(xf, look);
        xf.UsedNumber = xf.Format != 0;
        xf.UsedFont = xf.Font != 0;
        xf.UsedProtection = !xf.Locked || xf.Hidden;
        book.Xfs.Add(xf);
        return attributeXfs[key] = book.Xfs.Count - 1;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Names and other sheets

    /// <summary>
    /// An EXTERNSHEET record of a file older than BIFF8, one for each sheet the formulas of the substream name: a count
    /// of characters and the characters, the first of which says what they are (measured): 2 the sheet itself, 3 a
    /// sheet of this workbook, a colon the functions of add-ins, else another file's sheet: its path, encoded as in BIFF8
    /// where the first character is 1, with the workbook's name in brackets before the sheet's.
    /// </summary>
    XlsExternSheet OlderExternSheet()
    {
        var entry = new XlsExternSheet();
        if (record.Remaining < 2)
            return entry;
        var count = record.U8();
        var first = record.Peek(record.Position);
        if (count == 0 || first == 0)
            return entry;
        if (first == 2)
        {
            entry.Kind = 2;
            return entry;
        }
        if (first == 3)
        {
            // The count leaves out the byte that says so.
            record.Skip(1);
            entry.Kind = 1;
            entry.Sheet = record.Chars(Math.Min(count, record.Remaining), false);
            return entry;
        }
        var text = record.Chars(Math.Min(count, record.Remaining), false);
        if (text is ":" or "\u0001:")
        {
            entry.Kind = 4;
            entry.SupBook = SupBookOf(2, "");
            return entry;
        }
        entry.Kind = 3;
        var (path, sheet) = (text, "");
        var close = text.LastIndexOf(']');
        if (close > 0 && text.LastIndexOf('[', close) is var open and >= 0)
            (path, sheet) = (text[..open] + text[(open + 1)..close], text[(close + 1)..]);
        else if (!text.Contains('\u0003') || book.Version < Biff5)
        {
            // A file that is a sheet: the sheet has the file's name, without what follows its last point.
            sheet = text[(text.LastIndexOfAny(['\u0001', '\u0002', '\u0003', '\u0004', '\u0005', '\u0006', '\u0007', '\u0008']) + 1)..];
            var point = sheet.LastIndexOf('.');
            if (point > 0)
                sheet = sheet[..point];
        }
        entry.Sheet = sheet;
        entry.SupBook = SupBookOf(0, path);
        if (sheet.Length > 0)
        {
            var sheets = book.SupBooks[entry.SupBook].Sheets;
            entry.SheetIndex = sheets.FindIndex(s => s.Equals(sheet, StringComparison.OrdinalIgnoreCase));
            if (entry.SheetIndex < 0)
            {
                sheets.Add(sheet);
                entry.SheetIndex = sheets.Count - 1;
            }
        }
        return entry;
    }

    /// <summary>The place of a workbook the formulas refer to, by its path: one for all sheets of all lists that name it.</summary>
    int SupBookOf(int kind, string path)
    {
        var index = book.SupBooks.FindIndex(s => s.Kind == kind && s.Path.Equals(path, StringComparison.OrdinalIgnoreCase));
        if (index >= 0)
            return index;
        book.SupBooks.Add(new XlsSupBook { Kind = kind, Path = path });
        return book.SupBooks.Count - 1;
    }

    /// <summary>
    /// A name of another workbook, of an add-in or of a DDE server's item, which follows the EXTERNSHEET record it
    /// belongs to: flags, from BIFF5 on four bytes, the name, its formula. BIFF2 may go without the flags.
    /// </summary>
    void OlderExternName()
    {
        if (externs.Count == 0)
            return;
        var entry = externs[^1];
        var name = new XlsExternName { IsAddIn = entry.Kind == 4 };
        if (record.Type != 0x0023 || book.Version >= Biff5)
            name.Flags = record.U16();
        if (book.Version >= Biff5)
            record.Skip(4);
        name.Name = record.ShortXLUnicodeString();
        name.IsOle = (name.Flags & 0x10) != 0;
        name.IsDde = !name.IsOle && entry.Kind == 3 && book.SupBooks[entry.SupBook] is { Sheets.Count: 0 } server && LooksDde(server.Path);
        if (!name.IsOle && !name.IsDde && record.Remaining >= 2)
        {
            var size = record.U16();
            if (size <= record.Remaining)
                name.Formula = record.Bytes(size).ToArray();
        }
        entry.Names.Add(name);
        if (entry.SupBook >= 0)
            book.SupBooks[entry.SupBook].Names.Add(name);
    }

    /// <summary>A defined name of BIFF4 and older after its flags; BIFF5 lays names out as BIFF8 does.</summary>
    void OlderName(XlsName name, int flags)
    {
        int length, size;
        if (book.Version >= Biff3)
        {
            name.KeyboardShortcut = record.U8();
            length = record.U8();
            size = record.U16();
        }
        else
        {
            // BIFF2: the second byte of the flags is one of its own (1 a function, 2 a command) and the size one byte.
            name.Hidden = name.BuiltIn = name.Published = name.WorkbookParameter = name.Future = false;
            name.Group = 0;
            name.Function = (flags & 0x02) != 0;
            name.Macro = false;
            name.KeyboardShortcut = record.U8();
            length = record.U8();
            size = record.U8();
            if ((flags & 0x02) == 0)
                name.KeyboardShortcut = 0;
        }
        if (name.BuiltIn && length > 0)
        {
            var code = record.U8();
            name.Name = code < BuiltInNames.Length ? BuiltInNames[code] : "_xlnm." + code;
            record.Skip(Math.Min(record.Remaining, length - 1));
        }
        else
        {
            name.Name = record.Chars(Math.Min(length, record.Remaining), false);
            if (book.Version < Biff3)
                name.Name = SpelledBuiltIn(name.Name);
        }
        size = Math.Min(size, record.Remaining);
        var tokens = record.Bytes(size).ToArray();
        name.Formula = Counted(new XlsFormula(tokens, record.Remaining > 0 ? record.Bytes(record.Remaining).ToArray() : []));
        // A name of a sheet's own list belongs to the sheet in a workbook of Excel 4. In a file of one sheet it is the
        // workbook's, but for those that a package keeps with a sheet.
        if (current >= 0 && (book.Version == Biff4 && workspaceLists != null || name.Name.StartsWith("_xlnm.", StringComparison.Ordinal)))
            name.Sheet = current + 1;
    }

    /// <summary>The names Excel 2 gave its built-in names, in the languages the engine knows (measured for the German ones), as packages write them.</summary>
    static string SpelledBuiltIn(string name) => name.ToUpperInvariant() switch
    {
        "PRINT_AREA" or "DRUCKBEREICH" => "_xlnm.Print_Area",
        "PRINT_TITLES" or "DRUCKTITEL" => "_xlnm.Print_Titles",
        "DATABASE" or "DATENBANK" => "_xlnm.Database",
        "CRITERIA" or "SUCHKRITERIEN" => "_xlnm.Criteria",
        "EXTRACT" or "ZIELBEREICH" => "_xlnm.Extract",
        "_FILTERDATABASE" or "_FILTERDATENBANK" => "_xlnm._FilterDatabase",
        _ => name,
    };

    /// <summary>A formula with the lists its numbers count in, which a file older than BIFF8 needs.</summary>
    XlsFormula Counted(XlsFormula formula)
    {
        if (Older)
            (formula.Sheets, formula.FirstName) = (externs, firstName);
        return formula;
    }


    sealed partial class SheetReader
    {
        /// <summary>
        /// The number of the cell format of cells where BIFF2's six bits do not hold it: an IXFE record before the first of
        /// them gives it, and stands until the next one (measured with what Excel 16 writes).
        /// </summary>
        int nextXf = -1;

        /// <summary>The widths and formats BIFF2 gives columns apart from each other, by column.</summary>
        Dictionary<int, int>? widths, columnXfs;

        /// <summary>The attributes of a cell of BIFF2: the number of its format, or in files without formats what it looks like.</summary>
        int Attributes()
        {
            var (protection, format, look) = (record.U8(), record.U8(), record.U8());
            if (book.Xfs.Count == 0 || owner.attributeXfs.Count > 0)
                return owner.AttributeXf(protection, format, look);
            var number = protection & 0x3F;
            return owner.firstXf + (number == 0x3F && nextXf >= 0 ? nextXf : number);
        }

        XlsCell OldestCell()
        {
            var (row, column) = (record.U16(), record.U16());
            return new XlsCell { Row = row, Column = Math.Min((int)column, 255), Xf = Attributes() };
        }

        /// <summary>
        /// Reads a record that BIFF2 numbers or lays out in its own way: its cells hold three bytes of attributes in place
        /// of a format's number. Newer files may hold some of them, too. False for a record all versions share.
        /// </summary>
        bool Oldest(ushort type)
        {
            switch (type)
            {
                case 0x0001:
                    {
                        var cell = OldestCell();
                        cell.Kind = XlsValue.Blank;
                        sheet.Cells.Add(cell);
                        return true;
                    }
                case 0x0002:
                    {
                        // A whole number from 0 to 65,535.
                        var cell = OldestCell();
                        cell.Kind = XlsValue.Number;
                        cell.Number = record.U16();
                        sheet.Cells.Add(cell);
                        return true;
                    }
                case 0x0003:
                    {
                        var cell = OldestCell();
                        cell.Kind = XlsValue.Number;
                        cell.Number = record.F64();
                        sheet.Cells.Add(cell);
                        return true;
                    }
                case 0x0004:
                    {
                        var cell = OldestCell();
                        cell.Kind = XlsValue.Text;
                        cell.Index = -1;
                        cell.Text = record.ShortXLUnicodeString();
                        sheet.Cells.Add(cell);
                        return true;
                    }
                case 0x0005:
                    {
                        var cell = OldestCell();
                        var value = record.U8();
                        cell.Kind = record.U8() != 0 ? XlsValue.Error : XlsValue.Logical;
                        cell.Index = value;
                        sheet.Cells.Add(cell);
                        return true;
                    }
                case 0x0006 when book.Version < Biff3:
                    {
                        var cell = OldestCell();
                        var value = record.Bytes(8);
                        var formula = Result(value);
                        // Today's Excel, which still hands out sheets in this format, writes the bare number of an error, and 1
                        // for TRUE, in the place of the number: none that a formula gives (measured; FALSE is a 0 there).
                        if (BinaryPrimitives.ReadInt64LittleEndian(value) is 1 or 0x07 or 0x0F or 0x17 or 0x1D or 0x24 or 0x2A)
                            (formula.ValueKind, formula.Number, formula.Code) = (value[0] == 1 ? 2 : 3, 0, value[0]);
                        formula.AlwaysCalc = record.U8() == 1;
                        formula.Parsed = OldestParsed();
                        cell.Kind = XlsValue.Formula;
                        cell.Formula = formula;
                        sheet.Cells.Add(cell);
                        pendingString = sheet.Cells.Count - 1;
                        return true;
                    }
                case 0x0007:
                    if (pendingString >= 0)
                        ResultText(record.ShortXLUnicodeString());
                    return true;
                case 0x0008:
                    {
                        var number = record.U16();
                        record.Skip(4);
                        var height = record.U16();
                        // A row without a height is hidden; the uppermost bit says its contents give it (measured).
                        var row = new XlsRow { Height = height & 0x7FFF, Hidden = (height & 0x7FFF) == 0, CustomHeight = height is > 0 and < 0x8000 };
                        if (row.Hidden)
                            row.Height = -1;
                        if (record.Remaining >= 6 && record.U8() != 0)
                        {
                            record.Skip(2);
                            row.HasFormat = true;
                            row.Xf = Attributes();
                            if (record.Remaining >= 2 && owner.attributeXfs.Count == 0)
                                row.Xf = owner.firstXf + record.U16();
                        }
                        sheet.Rows[number] = row;
                        return true;
                    }
                case 0x0020:
                    {
                        // The formats of columns: the first, the one after the last, the attributes of each.
                        var (first, end) = (record.U16(), record.U16());
                        for (var column = (int)first; column < Math.Min((int)end, 256) && record.Remaining >= 3; column++)
                            (columnXfs ??= [])[column] = Attributes();
                        return true;
                    }
                case 0x0021:
                    {
                        var array = RangeU();
                        array.AlwaysCalc = (record.U8() & 1) != 0;
                        array.Parsed = OldestParsed();
                        sheet.ArrayFormulas.Add(array);
                        return true;
                    }
                case 0x0024:
                    {
                        var (first, last) = (record.U8(), record.U8());
                        var width = record.U16();
                        for (var column = (int)first; column <= last; column++)
                            (widths ??= [])[column] = width;
                        return true;
                    }
                case 0x0025:
                    sheet.DefaultRowHeight = record.U16() & 0x7FFF;
                    return true;
                case 0x0036 or 0x0037:
                    {
                        // A data table: with one input, down a row's or a column's cells, or with two.
                        var table = RangeU();
                        table.Table = true;
                        table.AlwaysCalc = (record.U8() & 1) != 0;
                        table.RowInput = record.U8() != 0 || type == 0x0037;
                        table.TwoInputs = type == 0x0037;
                        (table.RowInputRow, table.RowInputColumn) = (record.U16(), record.U16());
                        if (table.TwoInputs)
                            (table.ColumnInputRow, table.ColumnInputColumn) = (record.U16(), record.U16());
                        sheet.Tables.Add(table);
                        return true;
                    }
                case 0x003E:
                    {
                        // The window's settings, a byte each.
                        var view = NextView();
                        view.Flags = 0x0080;
                        foreach (var flag in new[] { 0x01, 0x02, 0x04, 0x08, 0x10 })
                            view.Flags |= record.U8() != 0 ? flag : 0;
                        (view.TopRow, view.LeftColumn) = (record.U16(), record.U16());
                        if (record.U8() != 0)
                            view.Flags |= 0x20;
                        else if (record.Remaining >= 4)
                            view.GridColor = GridColor();
                        return true;
                    }
                case 0x0044:
                    nextXf = record.U16();
                    return true;
                case 0x0045:
                    // The color of the font before it.
                    if (book.Fonts.Count > 0)
                        book.Fonts[^1].Color = record.U16();
                    return true;
            }
            return false;
        }

        /// <summary>A formula of BIFF2: its size in one byte; what stands for another cell's formula with the column in two bytes, as later versions write it.</summary>
        XlsFormula OldestParsed()
        {
            var size = record.U8();
            if (size > record.Remaining)
                throw owner.Damaged($"a formula of sheet {sheet.Name} is longer than its record");
            var tokens = record.Bytes(size).ToArray();
            if (tokens is [0x01 or 0x02, _, _, _])
                tokens = [.. tokens, 0];
            return owner.Counted(new XlsFormula(tokens, record.Remaining > 0 ? record.Bytes(record.Remaining).ToArray() : []));
        }

        /// <summary>The columns of BIFF2: those with a width or a format of their own; one without a width is hidden.</summary>
        void OldestColumns()
        {
            if (widths == null && columnXfs == null)
                return;
            foreach (var column in (widths?.Keys ?? Enumerable.Empty<int>()).Union(columnXfs?.Keys ?? Enumerable.Empty<int>()).Order())
            {
                var width = widths != null && widths.TryGetValue(column, out var given) ? given : -1;
                var xf = columnXfs != null && columnXfs.TryGetValue(column, out var format) ? format : 0;
                var entry = new XlsColumn { First = column, Last = column, Width = width, Xf = xf, Custom = width >= 0, Hidden = width == 0 };
                if (sheet.Columns.Count > 0 && sheet.Columns[^1] is var before && before.Last == column - 1 && before.Width == entry.Width && before.Xf == entry.Xf)
                    before.Last = column;
                else
                    sheet.Columns.Add(entry);
            }
        }

        /// <summary>The gridlines' color as BIFF5 and older give it, red, green and blue, by its place in the palette.</summary>
        int GridColor()
        {
            var bytes = record.Bytes(4);
            return XlsColors.Nearest((uint)(bytes[0] << 16 | bytes[1] << 8 | bytes[2]), book.Palette ?? XlsColors.Older);
        }

        /// <summary>
        /// A note of BIFF5 and older: its text in the record itself, 2,048 bytes of it at most; what is longer goes on in
        /// further records with the row 0xFFFF.
        /// </summary>
        void OlderNote()
        {
            var (row, column, length) = (record.U16(), record.U16(), record.U16());
            var text = record.Chars(Math.Min(length, record.Remaining), false);
            if (row == 0xFFFF)
            {
                if (lastNote != null)
                    lastNote.Text += text;
                return;
            }
            lastNote = new XlsNote { Row = row, Column = column, Text = text, Own = true };
            sheet.Notes.Add(lastNote);
            Numbered();
        }
    }
}
