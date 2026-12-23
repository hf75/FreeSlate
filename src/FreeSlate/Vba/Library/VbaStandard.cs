using System.Globalization;

namespace FreeSlate.Vba.Library;

/// <summary>
/// The library every program sees: the functions of VBA, its constants and classes; and the way to the other libraries that come with the
/// machine, which programs reach by CreateObject or a reference.
/// </summary>
static partial class VbaStandard
{
    public static readonly VbaLibrary Library = new("VBA", Describe, "Visual Basic For Applications");

    static void Describe(VbaLibrary l)
    {
        l.Add(VbaType.Module("Strings", DescribeStrings), VbaType.Module("Conversion", DescribeConversion), VbaType.Module("DateTime", DescribeDateTime), VbaType.Module("Information", DescribeInformation),
            VbaType.Module("Interaction", DescribeInteraction), VbaType.Module("Math", DescribeMath), VbaType.Module("Financial", DescribeFinancial), VbaType.Module("FileSystem", DescribeFileSystem), VbaType.Module("_HiddenModule", DescribeHidden),
            VbaType.Module("Global", DescribeForms), VbaType.Module("Constants", DescribeConstants), VbaType.Module("KeyCodeConstants", DescribeKeys), VbaType.Module("ColorConstants", DescribeColors), VbaType.Module("SystemColorConstants", DescribeSystemColors),
            CollectionObject.Described, ErrObject.Described,
            // Since 2025 Office has these in its own library (measured), as Windows is to lose the library they came with. CreateObject("VBScript.RegExp") gives one of them too.
            RegExpObject.Described, MatchListObject.Described, MatchObject.Described, SubMatchesObject.Described);
        l.Alias("LONG_PTR", "LongPtr");
        l.Enum("VbVarType",
            "vbEmpty = 0, vbNull, vbInteger, vbLong, vbLongLong = 20, vbSingle = 4, vbDouble, vbCurrency, vbDate, vbString, vbObject, vbError, vbBoolean, vbVariant, vbDataObject, vbDecimal, vbByte = 17, " +
            "vbUserDefinedType = 36, vbArray = 8192");
        l.Enum("VbMsgBoxStyle",
            "vbOKOnly = 0, vbOKCancel, vbAbortRetryIgnore, vbYesNoCancel, vbYesNo, vbRetryCancel, vbCritical = 16, vbQuestion = 32, vbExclamation = 48, vbInformation = 64, vbDefaultButton1 = 0, " +
            "vbDefaultButton2 = 256, vbDefaultButton3 = 512, vbDefaultButton4 = 768, vbApplicationModal = 0, vbSystemModal = 4096, vbMsgBoxHelpButton = 16384, vbMsgBoxRight = 524288, " +
            "vbMsgBoxRtlReading = 1048576, vbMsgBoxSetForeground = 65536");
        l.Enum("VbMsgBoxResult", "vbOK = 1, vbCancel, vbAbort, vbRetry, vbIgnore, vbYes, vbNo");
        l.Enum("VbFileAttribute", "vbNormal = 0, vbReadOnly, vbHidden, vbSystem = 4, vbVolume = 8, vbDirectory = 16, vbArchive = 32, vbAlias = 64");
        l.Enum("VbStrConv", "vbUpperCase = 1, vbLowerCase, vbProperCase, vbWide, vbNarrow = 8, vbKatakana = 16, vbHiragana = 32, vbUnicode = 64, vbFromUnicode = 128");
        l.Enum("VbDayOfWeek", "vbUseSystemDayOfWeek = 0, vbSunday, vbMonday, vbTuesday, vbWednesday, vbThursday, vbFriday, vbSaturday");
        l.Enum("VbFirstWeekOfYear", "vbUseSystem = 0, vbFirstJan1, vbFirstFourDays, vbFirstFullWeek");
        l.Enum("VbIMEStatus",
            "vbIMENoOp = 0, vbIMEModeNoControl = 0, vbIMEOn, vbIMEModeOn = 1, vbIMEOff, vbIMEModeOff = 2, vbIMEDisable, vbIMEModeDisable = 3, vbIMEHiragana, vbIMEModeHiragana = 4, vbIMEKatakanaDbl, " +
            "vbIMEModeKatakana = 5, vbIMEKatakanaSng, vbIMEModeKatakanaHalf = 6, vbIMEAlphaDbl, vbIMEModeAlphaFull = 7, vbIMEAlphaSng, vbIMEModeAlpha = 8, vbIMEModeHangulFull, vbIMEModeHangul");
        l.Enum("VbAppWinStyle", "vbHide = 0, vbNormalFocus, vbMinimizedFocus, vbMaximizedFocus, vbNormalNoFocus, vbMinimizedNoFocus = 6");
        l.Enum("VbCompareMethod", "vbBinaryCompare = 0, vbTextCompare, vbDatabaseCompare");
        l.Enum("VbCalendar", "vbCalGreg = 0, vbCalHijri");
        l.Enum("VbDateTimeFormat", "vbGeneralDate = 0, vbLongDate, vbShortDate, vbLongTime, vbShortTime");
        l.Enum("VbTriState", "vbUseDefault = -2, vbTrue, vbFalse");
        l.Enum("VbCallType", "VbMethod = 1, VbGet, VbLet = 4, VbSet = 8");
        l.Enum("VbQueryClose", "vbAppWindows = 2, vbFormMDIForm = 4, vbFormCode = 1, vbFormControlMenu = 0, vbAppTaskManager = 3");
        l.Enum("FormShowConstants", "vbModeless = 0, vbModal");
    }

    static void DescribeConstants(VbaModuleBuilder m)
    {
        m.Constant("vbNullString", VbaValue.Text(null));
        m.Constant("vbNullChar", "\0");
        m.Constant("vbCrLf", "\r\n");
        m.Constant("vbNewLine", "\r\n");
        m.Constant("vbCr", "\r");
        m.Constant("vbLf", "\n");
        m.Constant("vbBack", "\b");
        m.Constant("vbFormFeed", "\f");
        m.Constant("vbTab", "\t");
        m.Constant("vbVerticalTab", "\v");
        m.Constant("vbObjectError", unchecked((int)0x80040000));
    }

    static void DescribeKeys(VbaModuleBuilder m) => m.Constants(
        "vbKeyLButton = 1, vbKeyRButton, vbKeyCancel, vbKeyMButton, vbKeyBack = 8, vbKeyTab, vbKeyClear = 12, vbKeyReturn, vbKeyShift = 16, vbKeyControl, vbKeyMenu, vbKeyPause, vbKeyCapital, " +
        "vbKeyEscape = 27, vbKeySpace = 32, vbKeyPageUp, vbKeyPageDown, vbKeyEnd, vbKeyHome, vbKeyLeft, vbKeyUp, vbKeyRight, vbKeyDown, vbKeySelect, vbKeyPrint, vbKeyExecute, vbKeySnapshot, " +
        "vbKeyInsert, vbKeyDelete, vbKeyHelp, vbKeyNumlock = 144, vbKeyA = 65, vbKeyB, vbKeyC, vbKeyD, vbKeyE, vbKeyF, vbKeyG, vbKeyH, vbKeyI, vbKeyJ, vbKeyK, vbKeyL, vbKeyM, vbKeyN, vbKeyO, vbKeyP, " +
        "vbKeyQ, vbKeyR, vbKeyS, vbKeyT, vbKeyU, vbKeyV, vbKeyW, vbKeyX, vbKeyY, vbKeyZ, vbKey0 = 48, vbKey1, vbKey2, vbKey3, vbKey4, vbKey5, vbKey6, vbKey7, vbKey8, vbKey9, vbKeyNumpad0 = 96, " +
        "vbKeyNumpad1, vbKeyNumpad2, vbKeyNumpad3, vbKeyNumpad4, vbKeyNumpad5, vbKeyNumpad6, vbKeyNumpad7, vbKeyNumpad8, vbKeyNumpad9, vbKeyMultiply, vbKeyAdd, vbKeySeparator, vbKeySubtract, " +
        "vbKeyDecimal, vbKeyDivide, vbKeyF1, vbKeyF2, vbKeyF3, vbKeyF4, vbKeyF5, vbKeyF6, vbKeyF7, vbKeyF8, vbKeyF9, vbKeyF10, vbKeyF11, vbKeyF12, vbKeyF13, vbKeyF14, vbKeyF15, vbKeyF16");

    static void DescribeColors(VbaModuleBuilder m) => m.Constants(
        "vbBlack = 0, vbRed = 255, vbGreen = 65280, vbYellow = 65535, vbBlue = 16711680, vbMagenta = 16711935, vbCyan = 16776960, vbWhite = 16777215");

    static void DescribeSystemColors(VbaModuleBuilder m) => m.Constants(
        "vbScrollBars = -2147483648, vbDesktop, vbActiveTitleBar, vbInactiveTitleBar, vbMenuBar, vbWindowBackground, vbWindowFrame, vbMenuText, vbWindowText, vbTitleBarText, vbActiveBorder, " +
        "vbInactiveBorder, vbApplicationWorkspace, vbHighlight, vbHighlightText, vbButtonFace, vbButtonShadow, vbGrayText, vbButtonText, vbInactiveCaptionText, vb3DHighlight, vb3DFace = -2147483633, " +
        "vbMsgBox = -2147483625, vbMsgBoxText, vb3DShadow = -2147483632, vb3DDKShadow = -2147483627, vb3DLight, vbInfoText, vbInfoBackground");

    /// <summary>A library a project refers to by its name, where the machine brings one of its own; null for any other.</summary>
    public static VbaLibrary? FindReferenced(string name) => name.ToUpperInvariant() switch
    {
        "STDOLE" => StandardOle.Library,
        "SCRIPTING" => ScriptingLibrary.Library,
        "VBSCRIPT_REGEXP_55" or "VBSCRIPT_REGEXP_10" => RegExpLibrary.Library,
        "ADODB" => StreamLibrary.Library,
        "MSCORLIB" => ListLibrary.Library,
        "MSFORMS" => Dialogs.FormsLibrary.Library,
        "REFEDIT" => Dialogs.FormsLibrary.Edits,
        _ => null,
    };

    /// <summary>
    /// CreateObject for the classes that come with the machine, whether the project refers to their library or not; null for any other.
    /// </summary>
    public static VbaObject? Create(string className, VbaMachine machine)
    {
        var type = className.ToUpperInvariant() switch
        {
            "SCRIPTING.DICTIONARY" => ScriptingLibrary.Library.FindType("Dictionary"),
            "SCRIPTING.FILESYSTEMOBJECT" => ScriptingLibrary.Library.FindType("FileSystemObject"),
            "VBSCRIPT.REGEXP" => RegExpLibrary.Library.FindType("RegExp"),
            "ADODB.STREAM" => StreamLibrary.Library.FindType("Stream"),
            // What programs without a reference to MSForms write to get to the clipboard.
            "FORMS.DATAOBJECT" or "NEW:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}" => Dialogs.FormsLibrary.Library.FindType("DataObject"),
            "SYSTEM.COLLECTIONS.ARRAYLIST" => ListLibrary.Library.FindType("ArrayList"),
            "SYSTEM.COLLECTIONS.SORTEDLIST" => ListLibrary.Library.FindType("SortedList"),
            "SYSTEM.COLLECTIONS.HASHTABLE" => ListLibrary.Library.FindType("Hashtable"),
            "SYSTEM.COLLECTIONS.QUEUE" => ListLibrary.Library.FindType("Queue"),
            "SYSTEM.COLLECTIONS.STACK" => ListLibrary.Library.FindType("Stack"),
            "SYSTEM.TEXT.STRINGBUILDER" => ListLibrary.Library.FindType("StringBuilder"),
            "STDFONT" => StandardOle.Library.FindType("StdFont"),
            "STDPICTURE" => StandardOle.Library.FindType("StdPicture"),
            _ => null,
        };
        if (type is not VbaType found)
            return null;
        found.Describe();
        return found.create!(machine);
    }

    // ---- What the functions share

    /// <summary>An argument as a text.</summary>
    static string Text(in VbaArguments a, int index) => a[index] is var value && value.kind == VbaKind.String ? value.Characters : a.Region.ToText(value);

    /// <summary>An argument as a whole number, or another where it was left out.</summary>
    static int Long(in VbaArguments a, int index, int omitted = 0) => a.Has(index) ? a.Region.ToLong(a[index]) : omitted;

    static double Double(in VbaArguments a, int index, double omitted = 0) => a.Has(index) ? a.Region.ToDouble(a[index]) : omitted;

    /// <summary>
    /// Two functions of one name: "Left" takes and gives Variants, and Null where it is given Null; "Left$" takes and gives texts.
    /// </summary>
    static void Pair(VbaModuleBuilder m, string name, string rest, Func<VbaArguments, VbaValue> call, string description)
    {
        m.Function(name + "(String" + rest + ")", a => a[0].kind == VbaKind.Null ? VbaValue.Null : call(a), description);
        m.Function(name + "$(String As String" + rest + ") As String", call, description);
    }

    /// <summary>Two functions of one name that differ only in what they give: a Variant or a String.</summary>
    static void Same(VbaModuleBuilder m, string name, string parameters, Func<VbaArguments, VbaValue> call, string description)
    {
        m.Function(name + "(" + parameters + ")", call, description);
        m.Function(name + "$(" + parameters + ") As String", call, description);
    }

    static string Invariant(int number) => number.ToString(CultureInfo.InvariantCulture);
}
