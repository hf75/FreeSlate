using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// The options of the application that have objects of their own. Most are kept and change nothing here; a program reads them where they matter to it. Their first values were measured.

/// <summary>AutoCorrect: what is corrected while the user types.</summary>
sealed class AutoCorrectObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<AutoCorrectObject>("AutoCorrect", t =>
    {
        t.Kept("CapitalizeNamesOfDays, CorrectCapsLock, CorrectSentenceCap, DisplayAutoCorrectOptions, ReplaceText, TwoInitialCapitals, TruncateLeadingZeros, TruncateLargeNumbers, ConvertNumbersWithECharacter", "Boolean", true);
        t.Property("AutoExpandListRange As Boolean", o => o.Excel.ExtendsTables, (o, value) => o.Excel.ExtendsTables = value);
        t.Property("AutoFillFormulasInLists As Boolean", o => o.Excel.FillsTables, (o, value) => o.Excel.FillsTables = value);
        t.Method("AddReplacement(What As String, Replacement As String) As Variant", (o, a) =>
        {
            o.Excel.Corrections[a[0].ToText()] = a[1].ToText();
            return true;
        });
        t.Method("DeleteReplacement(What As String) As Variant", (o, a) => o.Excel.Corrections.Remove(a[0].ToText()) ? true : throw ExcelErrors.MethodFailed("DeleteReplacement", "AutoCorrect"));
        t.Get("ReplacementList([Index])", (o, a) => o.List(a.Has(0) ? a[0].ToInt32() : null));
        t.Let("ReplacementList([Index])", (o, _, _) => throw ExcelErrors.CannotSet("ReplacementList", "AutoCorrect"));
        t.Inherits(Shared);
    });

    /// <summary>The list in two columns, or one line of it.</summary>
    VbaValue List(int? line)
    {
        var all = Excel.Corrections.ToArray();
        if (line is { } number)
            return number >= 1 && number <= all.Length ? CellValues.List([all[number - 1].Key, all[number - 1].Value]) : throw ExcelErrors.CannotGet("ReplacementList", "AutoCorrect");
        var array = new VbaArray(VbaKind.Variant, (1, all.Length), (1, 2));
        for (var i = 0; i < all.Length; i++)
            (array[i + 1, 1], array[i + 1, 2]) = (all[i].Key, all[i].Value);
        return array;
    }

    public override VbaType Type => Described;
}

/// <summary>ErrorCheckingOptions: which of the things that look like mistakes are marked in cells.</summary>
sealed class ErrorCheckingOptionsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<ErrorCheckingOptionsObject>("ErrorCheckingOptions", t =>
    {
        t.Kept("BackgroundChecking, EvaluateToError, InconsistentFormula, InconsistentTableFormula, ListDataValidation, MisleadingNumberFormats, NumberAsText, OmittedCells, TextDate, UnlockedFormulaCells, OutdatedLinkedDataType", "Boolean", true);
        t.Kept("EmptyCellReferences As Boolean", false);
        t.Kept("IndicatorColorIndex As XlColorIndex", -4105);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>SpellingOptions: there is no dictionary here.</summary>
sealed class SpellingOptionsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<SpellingOptionsObject>("SpellingOptions", t =>
    {
        t.Kept("IgnoreCaps, IgnoreFileNames, IgnoreMixedDigits, GermanPostReform, KoreanCombineAux, KoreanProcessCompound, KoreanUseAutoChangeList, ArabicStrictFinalYaa, ArabicStrictTaaMarboota", "Boolean", true);
        t.Kept("SuggestMainOnly, ArabicStrictAlefHamza, RussianStrictE", "Boolean", false);
        t.Property("DictLang As Long", o => o.Kept("DictLang", LanguageSettingsObject.LanguageOf(o.Excel.Culture)), (o, value) => o.Keep("DictLang", value.ToInt32()));
        t.Harmless("DictLang");
        t.Kept("UserDict As String", "CUSTOM.DIC");
        t.Kept("ArabicModes As XlArabicModes", 2);
        t.Kept("HebrewModes As XlHebrewModes", 0);
        t.Kept("SpanishModes As XlSpanishModes", 0);
        t.Kept("PortugalReform As XlPortugueseReform", 2);
        t.Kept("BrazilReform As XlPortugueseReform", 2);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

sealed class AutoRecoverObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<AutoRecoverObject>("AutoRecover", t =>
    {
        t.Kept("Enabled As Boolean", true);
        t.Property("Time As Long", o => o.Kept("Time", 10), (o, value) => o.Keep("Time", value.ToInt32() is >= 1 and <= 120 and var minutes ? minutes : throw ExcelErrors.CannotSet("Time", "AutoRecover")));
        t.Property("Path As String", o => o.Kept("Path", o.Excel.SettingsFolder + @"\Excel\"), (o, value) => o.Keep("Path", value.ToText()));
        t.Harmless("Time, Path");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>MultiThreadedCalculation: the engine calculates in one thread; what is set changes nothing.</summary>
sealed class MultiThreadedCalculationObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<MultiThreadedCalculationObject>("MultiThreadedCalculation", t =>
    {
        t.Kept("Enabled As Boolean", true);
        t.Kept("ThreadMode As XlThreadMode", 0);
        t.Kept("ThreadCount As Long", 1);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>DefaultWebOptions: how web pages are saved, which nobody does here.</summary>
sealed class DefaultWebOptionsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<DefaultWebOptionsObject>("DefaultWebOptions", t =>
    {
        Describe(t);
        t.Kept("CheckIfOfficeIsHTMLEditor, LoadPictures, SaveHiddenData, SaveNewWebPagesAsWebArchives, UpdateLinksOnSave", "Boolean", true);
        t.Kept("AlwaysSaveInDefaultEncoding As Boolean", false);
        t.Get("Fonts As WebPageFonts", o => new WebPageFontsObject(o.Excel));
        t.Inherits(Shared);
    });

    /// <summary>What the options of the application and those of a workbook have alike.</summary>
    public static void Describe<T>(VbaTypeBuilder<T> t) where T : ExcelObject
    {
        t.Kept("AllowPNG, OrganizeInFolder, RelyOnCSS, UseLongFileNames", "Boolean", true);
        t.Kept("DownloadComponents, RelyOnVML", "Boolean", false);
        t.Kept("Encoding As MsoEncoding", 1252);
        t.Kept("LocationOfComponents As String", "");
        t.Kept("PixelsPerInch As Long", 96);
        t.Kept("ScreenSize As MsoScreenSize", 4);
        t.Kept("TargetBrowser As MsoTargetBrowser", 4);
        t.Get("FolderSuffix As String", o => o.Excel.Culture.Language.Name == "de" ? "-Dateien" : "_files");
    }

    public override VbaType Type => Described;
}

/// <summary>WebOptions: the same for one workbook.</summary>
sealed class WebOptionsObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<WebOptionsObject>("WebOptions", t =>
    {
        DefaultWebOptionsObject.Describe(t);
        t.Method("UseDefaultFolderSuffix", _ => { });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object KeptBy => (Origin, "WebOptions");
}

sealed class WebPageFontsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<WebPageFontsObject>("WebPageFonts", t =>
    {
        t.Get("Count As Long", _ => 4);
        t.Get("Item(Index As MsoCharacterSet) As WebPageFont", (o, a) => a[0].ToInt32() is >= 1 and <= 12 and var set ? new WebPageFontObject(o.Excel, set) : throw ExcelErrors.Invalid());
        t.Default("Item");
        t.Each(o => Enumerable.Range(1, 4).Select(i => (VbaValue)new WebPageFontObject(o.Excel, i)).ToArray());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

sealed class WebPageFontObject(ExcelApplication excel, int set) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<WebPageFontObject>("WebPageFont", t =>
    {
        t.Kept("ProportionalFont As String", "Arial");
        t.Kept("FixedWidthFont As String", "Courier New");
        t.Kept("ProportionalFontSize, FixedWidthFontSize", "Single", VbaValue.Single(10));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object KeptBy => ("WebPageFont", set);
}

/// <summary>DefaultPivotTableLayoutOptions: what new pivot tables look like; the engine makes them its own way.</summary>
sealed class PivotLayoutOptionsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<PivotLayoutOptionsObject>("DefaultPivotTableLayoutOptions", t =>
    {
        t.Kept("DisplayFieldCaptions, FieldListSortAscending, ViewCalculatedMembers, DisplayContextTooltips, ShowDrillIndicators, DisplayMemberPropertyTooltips, DisplayNullString, HasAutoFormat, PageFieldOrder, PreserveFormatting, RepeatItemsOnEachPrintedPage, CalculatedMembersInFilters, VisualTotalsForSets, TotalsAnnotation, RowGrand, ColumnGrand, SubtotalHiddenPageItems, SortUsingCustomLists, EnableDrilldown, Subtotals, SubtotalLocation, DisplayImmediateItems", "Boolean", true);
        t.Kept("InGridDropZones, DisplayEmptyColumn, DisplayEmptyRow, ShowValuesRow, DisplayErrorString, MergeLabels, PrintDrillIndicators, PrintTitles, AllowMultipleFilters, VisualTotals, SaveData, RefreshOnFileOpen, LayoutBlankLine, EnableWriteback", "Boolean", false);
        t.Kept("NullString, ErrorString", "String", "");
        t.Kept("PageFieldWrapCount As Long", 0);
        t.Kept("CompactRowIndent As Long", 1);
        t.Kept("xlMissingItemsNone As Long", -1);
        t.Kept("RowAxisLayout As XlLayoutRowType", 0);
        t.Kept("RepeatAllLabels As XlPivotFieldRepeatLabels", 1);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>RTD: servers of values that change by themselves. What stands for them is the source of each workbook's live values (<see cref="LiveValues"/>).</summary>
sealed class RealTimeObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<RealTimeObject>("RTD", t =>
    {
        t.Kept("ThrottleInterval As Long", 2000);
        t.Method("RefreshData", o => o.Excel.RenewLive(anew: false));
        t.Method("RestartServers", o => o.Excel.RenewLive(anew: true));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>Speech: a macro may speak, and nobody hears it.</summary>
sealed class SpeechObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<SpeechObject>("Speech", t =>
    {
        t.Method("Speak(Text As String, [SpeakAsync], [SpeakXML], [Purge])", (_, _) => { });
        t.Harmless("Speak");
        t.Kept("Direction As XlSpeakDirection", 0);
        t.Kept("SpeakCellOnEnter As Boolean", false);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>LanguageSettings: the language of the application, by the number Windows gives it (1031 for German).</summary>
sealed class LanguageSettingsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<LanguageSettingsObject>("LanguageSettings", t =>
    {
        // What was installed with, what is shown, the help, the earlier version, that of the program file.
        t.Get("LanguageID(Id As MsoAppLanguageID) As Long", (o, a) => a[0].ToInt32() is >= 1 and <= 5 ? LanguageOf(o.Excel.Culture) : throw ExcelErrors.Invalid());
        t.Get("LanguagePreferredForEditing(lid As MsoLanguageID) As Boolean", (o, a) => a[0].ToInt32() == LanguageOf(o.Excel.Culture));
        t.Inherits(Shared);
    });

    public static int LanguageOf(Culture culture) => Region.Of(culture.Name)?.Number ?? 1033;

    public override VbaType Type => Described;
}

/// <summary>DataPrivacyOptions: nothing is told to anybody here.</summary>
sealed class DataPrivacyObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<DataPrivacyObject>("DataPrivacyOptions", t =>
    {
        t.Method("GetPrivacyOptionSetting(PrivacyOption As MsoPrivacyOptionSetting) As Boolean", (_, _) => false);
        t.Get("SendTelemetryOption As MsoTelemetryConsentLevel", _ => 0);
        t.Harmless("GetPrivacyOptionSetting, SendTelemetryOption");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}
