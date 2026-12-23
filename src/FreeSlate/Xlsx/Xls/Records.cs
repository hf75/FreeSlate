namespace FreeSlate.Xlsx.Xls;

/// <summary>The numbers of the records of a BIFF8 stream ([MS-XLS] 2.3) the reader and the writer know by name.</summary>
static partial class Rt
{
    public const ushort Formula = 0x0006, Eof = 0x000A, CalcCount = 0x000C, CalcMode = 0x000D, CalcPrecision = 0x000E, CalcRefMode = 0x000F,
        CalcDelta = 0x0010, CalcIter = 0x0011, Protect = 0x0012, Password = 0x0013, Header = 0x0014, Footer = 0x0015,
        ExternSheet = 0x0017, Lbl = 0x0018, WinProtect = 0x0019, VerticalPageBreaks = 0x001A, HorizontalPageBreaks = 0x001B,
        Note = 0x001C, Selection = 0x001D, Date1904 = 0x0022, ExternName = 0x0023, LeftMargin = 0x0026, RightMargin = 0x0027,
        TopMargin = 0x0028, BottomMargin = 0x0029, PrintRowCol = 0x002A, PrintGrid = 0x002B, FilePass = 0x002F, Font = 0x0031,
        Continue = 0x003C, Window1 = 0x003D, Backup = 0x0040, Pane = 0x0041, CodePage = 0x0042, Pls = 0x004D,
        DefColWidth = 0x0055, Xct = 0x0059, Crn = 0x005A, FileSharing = 0x005B, WriteAccess = 0x005C, Obj = 0x005D,
        Uncalced = 0x005E, CalcSaveRecalc = 0x005F, Template = 0x0060, Intl = 0x0061, ObjProtect = 0x0063, ColInfo = 0x007D,
        Guts = 0x0080, WsBool = 0x0081, GridSet = 0x0082, HCenter = 0x0083, VCenter = 0x0084, BoundSheet8 = 0x0085,
        WriteProtect = 0x0086, Country = 0x008C, HideObj = 0x008D, Sort = 0x0090, Palette = 0x0092, Sync = 0x0097, Lpr = 0x0098,
        DxGCol = 0x0099, FnGroupName = 0x009A, FilterMode = 0x009B, BuiltInFnGroupCount = 0x009C, AutoFilterInfo = 0x009D,
        AutoFilter = 0x009E, Scl = 0x00A0, Setup = 0x00A1, ScenMan = 0x00AE, Scenario = 0x00AF, SxView = 0x00B0, MulRk = 0x00BD,
        MulBlank = 0x00BE, Mms = 0x00C1, DbCell = 0x00D7, BookBool = 0x00DA, ScenarioProtect = 0x00DD, Xf = 0x00E0,
        InterfaceHdr = 0x00E1, InterfaceEnd = 0x00E2, MergeCells = 0x00E5, BkHim = 0x00E9, MsoDrawingGroup = 0x00EB,
        MsoDrawing = 0x00EC, MsoDrawingSelection = 0x00ED, PhoneticInfo = 0x00EF, Sst = 0x00FC, LabelSst = 0x00FD,
        ExtSst = 0x00FF, UsesElfs = 0x0160, Dsf = 0x0161, UserBView = 0x01A9, UserSViewBegin = 0x01AA, UserSViewEnd = 0x01AB,
        Qsi = 0x01AD, SupBook = 0x01AE, Prot4Rev = 0x01AF, CondFmt = 0x01B0, Cf = 0x01B1, DVal = 0x01B2, TxO = 0x01B6,
        RefreshAll = 0x01B7, HLink = 0x01B8, CodeName = 0x01BA, Prot4RevPass = 0x01BC, Dv = 0x01BE, Excel9File = 0x01C0,
        RecalcId = 0x01C1, Dimensions = 0x0200, Blank = 0x0201, Number = 0x0203, Label = 0x0204, BoolErr = 0x0205,
        String = 0x0207, Row = 0x0208, Index = 0x020B, Array = 0x0221, DefaultRowHeight = 0x0225, Table = 0x0236,
        Window2 = 0x023E, Rk = 0x027E, Style = 0x0293, Format = 0x041E, ShrFmla = 0x04BC, Rstring = 0x00D6,
        HLinkTooltip = 0x0800, WebPub = 0x0801, Bof = 0x0809, WOpt = 0x080B, BookExt = 0x0863, SheetExt = 0x0862,
        CrErr = 0x0865, HfPicture = 0x0866, FeatHdr = 0x0867, Feat = 0x0868, FeatHdr11 = 0x0871, Feature11 = 0x0872,
        DropDownObjIds = 0x0874, DConn = 0x0876, List12 = 0x0877, Feature12 = 0x0878, CondFmt12 = 0x0879, Cf12 = 0x087A,
        CfEx = 0x087B, XfCrc = 0x087C, XfExt = 0x087D, AutoFilter12 = 0x087E, Mtrsettings = 0x089A, Compat12 = 0x088C,
        Dxf = 0x088D, TableStyles = 0x088E, TableStyle = 0x088F, TableStyleElement = 0x0890, StyleExt = 0x0892,
        NamePublish = 0x0893, NameCmt = 0x0894, SortData = 0x0895, Theme = 0x0896, ForceFullCalculation = 0x08A3,
        HeaderFooter = 0x089C, Plv = 0x088B, ClrtClient = 0x105C, Chart = 0x1002, Biff5Lbl = 0x0018,
        // BIFF5 and older cells and names that BIFF8 writes otherwise.
        Biff4Bof = 0x0409, Biff3Bof = 0x0209, Biff2Bof = 0x0009, BoundSheet5 = 0x0085, Biff5ExternSheet = 0x0017;

    /// <summary>Whether a record of a sheet is one of a cell: what a row's cells are and what the reader takes as cells.</summary>
    public static bool IsCell(ushort type) =>
        type is Formula or Number or Label or BoolErr or Blank or Rk or MulRk or MulBlank or LabelSst or Rstring or 0x0003 or 0x0004 or 0x0006;
}
