using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Xls;

// What a BIFF file holds, as read from its records: the workbook's globals and each sheet's records, before they are
// written as the parts of a package (see XlsxParts).

/// <summary>A font of the workbook ([MS-XLS] 2.4.122).</summary>
sealed class XlsFont
{
    /// <summary>The height in twentieths of a point.</summary>
    public int Height = 200;
    public bool Italic, Strike, Outline, Shadow, Condense, Extend;
    public int Color = 0x7FFF;
    public int Weight = 400;
    /// <summary>0 none, 1 superscript, 2 subscript.</summary>
    public int Script;
    /// <summary>0 none, 1 single, 2 double, 0x21 single accounting, 0x22 double accounting.</summary>
    public int Underline;
    public int Family;
    public int Charset;
    public string Name = "Arial";

    /// <summary>The font's color in full where an extension gives it (FontScheme and color of XFExt are per cell format).</summary>
    public XlsColor? FullColor;
    public int Scheme;
}

/// <summary>A color as BIFF gives it: a palette index, or in full by an extension (theme, RGB, tint).</summary>
readonly record struct XlsColor(int Kind, uint Value, double Tint)
{
    public const int Auto = 0, Indexed = 1, Rgb = 2, Theme = 3, Unset = 4;
}

/// <summary>A cell format or a cell style's format ([MS-XLS] 2.4.353), with what XFExt extends it by.</summary>
sealed class XlsXf
{
    public int Font, Format;
    public bool Locked, Hidden, Style, Prefix;

    /// <summary>Whether its cells hold a button of a pivot table.</summary>
    public bool Button;
    public int Parent;
    public int Horizontal, Vertical, Rotation, Indent, ReadingOrder;
    public bool Wrap, JustifyLast, Shrink;

    /// <summary>The attribute groups the format sets itself (number, font, alignment, border, fill, protection), as the file says.</summary>
    public bool UsedNumber, UsedFont, UsedAlignment, UsedBorder, UsedFill, UsedProtection;
    public int LeftStyle, RightStyle, TopStyle, BottomStyle, DiagonalStyle;
    public int LeftColor, RightColor, TopColor, BottomColor, DiagonalColor;
    public bool DiagonalDown, DiagonalUp;
    public int Pattern;
    public int PatternColor = 64, BackgroundColor = 65;

    /// <summary>The colors in full (theme, RGB, tint) by the XFExt record, by extType; null where none.</summary>
    public Dictionary<int, XlsColor>? Full;
    public XlsGradient? Gradient;
    public int? FontScheme;
    public int? FullIndent;
}

/// <summary>A gradient fill of an XFExt or DXF.</summary>
sealed class XlsGradient
{
    public bool Path;
    public double Degree, Left, Right, Top, Bottom;
    public List<(double Position, XlsColor Color)> Stops = [];
}

/// <summary>A cell style: its format, built in (by number and outline level) or named by the user.</summary>
sealed class XlsStyle
{
    public int Xf;
    public bool BuiltIn;
    public int BuiltInId, Level;
    public string? Name;
    public bool Hidden, Custom;
}

/// <summary>A text of the shared string table with its formatting runs (character index, font index).</summary>
sealed class XlsString(string text, (int At, int Font)[]? runs, byte[]? phonetic)
{
    public readonly string Text = text;
    public readonly (int At, int Font)[]? Runs = runs;
    public readonly byte[]? Phonetic = phonetic;
}

/// <summary>A workbook the formulas refer to ([MS-XLS] 2.4.271): this one, the functions of add-ins, or another file.</summary>
sealed class XlsSupBook
{
    /// <summary>0 another workbook (or a DDE/OLE link), 1 this workbook, 2 the add-in functions, 3 the active sheet of this workbook.</summary>
    public int Kind;
    public string Path = "";
    public List<string> Sheets = [];
    public List<XlsExternName> Names = [];

    /// <summary>The cached values of each sheet (by its index): row, column, value.</summary>
    public Dictionary<int, List<(int Row, int Column, object? Value)>> Cache = [];
}

/// <summary>A name of another workbook, an add-in function or a DDE/OLE item ([MS-XLS] 2.4.105).</summary>
sealed class XlsExternName
{
    public string Name = "";
    public int Flags;
    /// <summary>The sheet (1-based) a name of another workbook belongs to; 0 for the workbook's.</summary>
    public int Sheet;
    public byte[]? Formula;
    public bool IsAddIn, IsDde, IsOle;
}

/// <summary>A defined name ([MS-XLS] 2.4.150).</summary>
sealed class XlsName
{
    public string Name = "";
    public bool Hidden, Function, Macro, VisualBasic, BuiltIn, Future, Published, WorkbookParameter;
    public int Group;
    public int KeyboardShortcut;
    /// <summary>The sheet the name belongs to, from one; 0 for the workbook's.</summary>
    public int Sheet;

    /// <summary>The entry of the list of sheets that says whose a local name of BIFF5 is.</summary>
    public XlsExternSheet? Owner;

    /// <summary>Whether the name is none of the workbook's: formulas may name it, the workbook does not list it.</summary>
    public bool Dropped;
    public XlsFormula Formula = new([], []);
    public string? Comment, Description, Help, Status;
}

/// <summary>
/// An entry of the lists by which the formulas of files older than BIFF8 name sheets other than their own: an
/// EXTERNSHEET record. The globals have such a list and each sheet one of its own.
/// </summary>
sealed class XlsExternSheet
{
    /// <summary>What it names: nothing (0), a sheet of this workbook (1), the sheet the list belongs to (2), another workbook's sheet (3), the functions of add-ins (4).</summary>
    public int Kind;

    /// <summary>The sheet's name.</summary>
    public string Sheet = "";

    /// <summary>Another workbook's place among the workbooks the formulas refer to, and the sheet's among its sheets.</summary>
    public int SupBook = -1, SheetIndex = -1;

    /// <summary>The names that follow it (EXTERNNAME records): the other workbook's, a DDE server's items, the add-ins' functions.</summary>
    public List<XlsExternName> Names = [];
}

/// <summary>A formula of a cell, a shared formula or an array formula: its tokens and the data after them.</summary>
sealed class XlsFormula(byte[] tokens, byte[] extra)
{
    public readonly byte[] Tokens = tokens;
    public readonly byte[] Extra = extra;

    /// <summary>The list its numbers of sheets count in, in a file older than BIFF8; and how many names stand before the first its numbers of names count from.</summary>
    public List<XlsExternSheet>? Sheets;
    public int FirstName;
}

enum XlsValue : byte { Blank, Number, Text, Logical, Error, Formula }

/// <summary>A cell as its record gave it.</summary>
struct XlsCell
{
    public int Row, Column, Xf;
    public XlsValue Kind;
    public double Number;
    /// <summary>The text (a string of the table or given in place), the logical or the error by its code.</summary>
    public int Index;
    public string? Text;
    /// <summary>The cell's formula and what it calculated to.</summary>
    public XlsCellFormula? Formula;
}

/// <summary>A cell's formula: its tokens, its cached value and its flags.</summary>
sealed class XlsCellFormula
{
    public XlsFormula Parsed = null!;
    /// <summary>0 number, 1 text, 2 logical, 3 error, 4 empty text.</summary>
    public int ValueKind;
    public double Number;
    public int Code;
    public string? Text;
    public bool AlwaysCalc, Shared;
}

/// <summary>A shared formula's or array formula's range and tokens, or a data table.</summary>
sealed class XlsRangeFormula
{
    public int Row1, Row2, Column1, Column2;
    public XlsFormula Parsed = null!;
    public bool AlwaysCalc;

    // A data table (TABLE record).
    public bool Table, RowInput, TwoInputs, Deleted1, Deleted2;
    public int RowInputRow, RowInputColumn, ColumnInputRow, ColumnInputColumn;
}

sealed class XlsRow
{
    public int Height = -1;
    public bool Hidden, CustomHeight, Collapsed, HasFormat, ThickTop, ThickBottom, Phonetic;
    public int Level, Xf;
}

sealed class XlsColumn
{
    public int First, Last, Width, Xf, Level;
    public bool Hidden, Custom, BestFit, Phonetic, Collapsed;
}

sealed class XlsHyperlink
{
    public int Row1, Row2, Column1, Column2;
    public string? Target, Location, Display, Tooltip, Frame;
    public bool External;
}

sealed class XlsNote
{
    public int Row, Column, ObjectId;
    public bool Shown;

    /// <summary>Whether the row or the column of its cell was hidden when the workbook was saved.</summary>
    public bool RowHidden, ColumnHidden;

    public string Author = "";

    /// <summary>The text of a note of BIFF5 and older, which holds it itself (<see cref="Own"/>); later ones have it in a box of the drawing.</summary>
    public string Text = "";
    public bool Own;
}

/// <summary>
/// A rule of a conditional format: one of a CF record ([MS-XLS] 2.4.42) with what a CFEx record adds to it, or one of a
/// CF12 record (2.4.43).
/// </summary>
sealed class XlsRule
{
    /// <summary>The kind (ct): 1 cell value, 2 formula, 3 color scale, 4 data bar, 5 top N, 6 icon set; the comparison of a cell value (cp).</summary>
    public int Type, Operator;
    public XlsFormula? Formula1, Formula2;

    /// <summary>The formatting (DXFN), and the colors in full its extension gives by extType.</summary>
    public byte[]? Dxf;
    public Dictionary<int, XlsColor>? DxfColors;
    public XlsGradient? DxfGradient;

    /// <summary>Which font of the theme the format's font is: 1 that of headings, 2 that of the text.</summary>
    public int DxfScheme;

    /// <summary>The priority the file gives, 0 where it gives none.</summary>
    public int Priority;
    public bool StopIfTrue;

    /// <summary>The template the rule was made from (icfTemplate), -1 where the file names none; its 16 bytes of parameters.</summary>
    public int Template = -1;
    public byte[]? TemplateParams;

    /// <summary>The value objects of a color scale, data bar or icon set, and the colors of a color scale or data bar.</summary>
    public List<XlsCfvo> Values = [];
    public List<XlsColor> Colors = [];

    /// <summary>Flags of a data bar (2: the value hidden) or an icon set (1: icons only, 4: reversed); its icon set.</summary>
    public int Flags, IconSet;

    /// <summary>The shortest and longest bar of a data bar, in percent of the cell's width.</summary>
    public int Shortest = 10, Longest = 90;

    /// <summary>Whether the rule is one of Excel 2007 (a CF12 record) rather than of Excel 97 (a CF record).</summary>
    public bool Twelve;

    /// <summary>Top N: the top (not the bottom) items, in percent, how many.</summary>
    public bool Top, Percent;
    public int Rank;
}

/// <summary>A value object of a conditional format ([MS-XLS] 2.5.39 CFVO): its kind, its formula or number.</summary>
sealed class XlsCfvo
{
    /// <summary>1 number, 2 lowest, 3 highest, 4 percent, 5 percentile, 7 formula.</summary>
    public int Type;
    public XlsFormula? Formula;
    public double? Value;

    /// <summary>For an icon set: whether a value equal to the threshold passes it.</summary>
    public bool Equal = true;
}

sealed class XlsConditionalFormat
{
    public List<(int Row1, int Column1, int Row2, int Column2)> Ranges = [];
    public List<XlsRule> Rules = [];
    public int Id;
    public bool Twelve;
}

sealed class XlsValidation
{
    public uint Flags;
    public string PromptTitle = "", ErrorTitle = "", Prompt = "", Error = "";
    public XlsFormula? Formula1, Formula2;
    public List<(int Row1, int Column1, int Row2, int Column2)> Ranges = [];
}

/// <summary>A window of a workbook: its place and size, which parts of its frame it shows, and the sheet it shows.</summary>
sealed class XlsWindow
{
    public int X, Y, Width = 0x3000, Height = 0x2000, Flags = 0x38, ActiveSheet, FirstSheet, TabRatio = 600;
}

/// <summary>How a window shows a sheet: from which cell on, in which panes, with what selected and at which zoom.</summary>
sealed class XlsView
{
    public int Flags = 0x06B6;
    public int TopRow, LeftColumn, GridColor = 64;
    public int ZoomPageBreak, ZoomNormal;
    public int? Zoom, PageLayoutZoom;
    public (int X, int Y, int TopRow, int LeftColumn, int Active)? Pane;

    /// <summary>What is selected in each pane: its cell, which of its ranges the cell belongs to, the ranges.</summary>
    public List<(int Pane, int Row, int Column, int Index, List<(int Row1, int Row2, int Column1, int Column2)> Ranges)> Selections = [];
    public bool PageLayoutView, RulerHidden, WhitespaceHidden;
}

/// <summary>A sheet: its name and kind as the workbook lists it, and what its own records say.</summary>
sealed class XlsSheet
{
    public string Name = "";
    public int State;
    /// <summary>0 worksheet or dialog, 1 macro sheet, 2 chart, 6 VBA module.</summary>
    public int Type;
    public int Offset;
    /// <summary>The kind its BOF gives: 0x10 worksheet (a dialog sheet by WsBool), 0x20 chart, 0x40 macro sheet.</summary>
    public int Substream;
    public bool Dialog;

    public List<XlsCell> Cells = [];
    public Dictionary<int, XlsRow> Rows = [];
    public List<XlsColumn> Columns = [];
    /// <summary>How many digits columns have that say nothing of theirs; null where the file does not say it.</summary>
    public int? DefaultColumnWidth;
    /// <summary>The height of rows that say nothing of theirs, in twentieths of a point; -1 where the file does not say it.</summary>
    public int DefaultRowHeight = -1;
    public bool DefaultRowCustom, DefaultRowHidden, DefaultThickTop, DefaultThickBottom;
    public double? BaseColumnWidth;
    public List<(int Row1, int Column1, int Row2, int Column2)> Merged = [];
    public List<XlsHyperlink> Hyperlinks = [];
    public List<XlsNote> Notes = [];
    public List<XlsConditionalFormat> ConditionalFormats = [];
    public List<XlsValidation> Validations = [];
    public uint ValidationFlags;
    public bool ValidationsPresent;
    public List<XlsRangeFormula> SharedFormulas = [];
    public List<XlsRangeFormula> ArrayFormulas = [];
    public List<XlsRangeFormula> Tables = [];

    /// <summary>How the workbook's windows show the sheet, in their order.</summary>
    public List<XlsView> Views = [];

    // What WsBool says.
    public int WsBool = 0x04C1;
    public bool Gutters;

    // Printing.
    public string? Header, Footer;
    public bool HCenter, VCenter, PrintHeadings, PrintGridlines, GridSet = true;
    public double? LeftMargin, RightMargin, TopMargin, BottomMargin;
    public byte[]? Setup;
    public byte[]? HeaderFooter;
    /// <summary>The breaks between pages: the row or column a page begins at, the first and last column or row it goes through (-1 for all).</summary>
    public List<(int At, int First, int Last)> RowBreaks = [], ColumnBreaks = [];
    public byte[]? PrinterSettings;

    // Protection.
    public bool Protected, ObjectsProtected, ScenariosProtected;
    public int PasswordHash;
    public byte[]? ProtectionOptions;

    /// <summary>The ranges a password or a right opens for changes: the name, the hash of the password, who may (a security descriptor).</summary>
    public List<(string Name, int Hash, byte[]? Rights, List<(int Row1, int Column1, int Row2, int Column2)> Ranges)> ProtectedRanges = [];

    public XlsColor? TabColor;
    public int? TabColorIndex;
    public string? CodeName;
    public bool FilterMode;
    /// <summary>The names of the cells of tables that hold data fetched from elsewhere.</summary>
    public List<string> Queries = [];
    public int? AutoFilterCount;
    public List<XlsFilterColumn> Filter = [];
    public List<XlsSort> Sorts = [];

    /// <summary>Whether the sheet was saved without calculating it first.</summary>
    public bool Uncalculated;

    /// <summary>The font, the characters and the alignment of phonetic guides new texts get.</summary>
    public (int Font, int Flags)? Phonetic;

    /// <summary>Which warnings of Excel's are not shown in which cells: a bit each.</summary>
    public List<(uint Errors, List<(int Row1, int Column1, int Row2, int Column2)> Ranges)> IgnoredErrors = [];

    // Calculation settings (the first sheet's are the workbook's).
    public int? CalcMode, CalcCount, CalcRefMode, CalcIterate, CalcSaveRecalc;
    public double? CalcDelta;

    /// <summary>The pictures, charts, shapes, controls and the boxes of notes.</summary>
    public readonly XlsDrawing Drawing = new();

    /// <summary>The chart of a sheet that is one.</summary>
    public XlsChart? Chart;

    /// <summary>The pictures of the header and the footer; the record of the picture behind the cells.</summary>
    public XlsDrawing? HeaderPictures;
    public byte[]? Background;

    /// <summary>The tables of the sheet (Feature11/Feature12 records), as their records gave them.</summary>
    public List<byte[]> TableRecords = [];
}

/// <summary>A workbook as its BIFF records give it.</summary>
sealed class XlsBook
{
    /// <summary>The stream the workbook was read from, decrypted, and the file it stands in, of files of Excel 97 and later: what is not kept here is read from them later (see LaterParts).</summary>
    public byte[]? Records;
    public Opc.CompoundStorage? File;

    /// <summary>The version of the records: 0x0600 for BIFF8 (Excel 97 and later), 0x0500 for BIFF5 (Excel 5.0 and 95), 0x0400, 0x0300 and 0x0200 for those of Excel 4, 3 and 2.</summary>
    public int Version = 0x0600;
    public int CodePage = 1200;

    /// <summary>Whether Excel for Windows wrote the file last, as far as it says.</summary>
    public bool ByExcel;
    public bool Date1904, PrecisionAsDisplayed, NoSaveExternalValues, Backup, Template;
    public int HideObjects;
    public int Country = 1, CountrySettings;

    /// <summary>The windows of the workbook: one at least.</summary>
    public List<XlsWindow> Windows = [new()];

    public bool StructureProtected, WindowsProtected, RevisionsProtected;
    public int BookPasswordHash, RevisionPasswordHash;

    public List<XlsFont> Fonts = [];
    public Dictionary<int, string> Formats = [];
    public List<int> FormatOrder = [];
    public List<XlsXf> Xfs = [];
    public List<XlsStyle> Styles = [];
    public uint[]? Palette;
    /// <summary>The package of the workbook's theme, as the Theme record holds it; and the version of the theme.</summary>
    public byte[]? Theme;
    public uint ThemeVersion;
    public List<byte[]> Dxfs = [];
    public byte[]? TableStyles;
    public List<byte[]> CustomTableStyles = [];
    public List<XlsSheet> Sheets = [];
    public List<XlsString> Strings = [];
    public List<XlsSupBook> SupBooks = [];
    public List<(int SupBook, int First, int Last)> ExternSheets = [];
    public List<XlsName> Names = [];
    public string? CodeName;
    public bool HasVba, Uncalced;

    /// <summary>The project of its macros, as the file of its own it is in newer workbooks (vbaProject.bin), and the signatures of it as these have them.</summary>
    public byte[]? Project;
    public IReadOnlyList<(VbaSignatureKind Kind, byte[] Bytes)> ProjectSignatures = [];
    public int? RecalcId;
    public bool ForceFullCalculation;
    public bool? MultiThreaded;
    public int? ThreadCount;
    public byte[]? DrawingGroup;

    /// <summary>The same for the pictures of headers and footers.</summary>
    public byte[]? HeaderPictures;

    /// <summary>Finds a storage beside the workbook's stream by its name: an object of another program kept in the file.</summary>
    public Func<string, Opc.CompoundStorage?>? Storage;

    /// <summary>Finds a stream beside the workbook's by its name: that of the ActiveX controls (Ctls).</summary>
    public Func<string, byte[]?>? Stream;
    public int? FileSharingReadOnly;
    public bool RefreshAll;

    /// <summary>The characters of the byte strings of a file older than BIFF8, in formulas as elsewhere; null for BIFF8.</summary>
    public System.Text.Encoding? Characters;
}
