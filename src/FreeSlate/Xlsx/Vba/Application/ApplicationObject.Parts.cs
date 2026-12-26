using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// What the application tells of itself, its lists and options, and the functions of worksheets, which macros also call on the application itself.
sealed partial class ApplicationObject
{
    /// <summary>What Application.Version and Application.OperatingSystem say: macros compare them to know what they may use.</summary>
    internal const string VersionName = "16.0", SystemName = "Windows (64-bit) NT 10.00";

    static void AddParts(VbaTypeBuilder<ApplicationObject> t)
    {
        AddFacts(t);

        t.Get("AutoCorrect As AutoCorrect", o => new AutoCorrectObject(o.Excel));
        t.Get("AutoRecover As AutoRecover", o => new AutoRecoverObject(o.Excel));
        t.Get("ErrorCheckingOptions As ErrorCheckingOptions", o => new ErrorCheckingOptionsObject(o.Excel));
        t.Get("SpellingOptions As SpellingOptions", o => new SpellingOptionsObject(o.Excel));
        t.Get("MultiThreadedCalculation As MultiThreadedCalculation", o => new MultiThreadedCalculationObject(o.Excel));
        t.Get("DefaultWebOptions As DefaultWebOptions", o => new DefaultWebOptionsObject(o.Excel));
        t.Get("DefaultPivotTableLayoutOptions As DefaultPivotTableLayoutOptions", o => new PivotLayoutOptionsObject(o.Excel));
        t.Get("DataPrivacyOptions As DataPrivacyOptions", o => new DataPrivacyObject(o.Excel));
        t.Get("LanguageSettings As LanguageSettings", o => new LanguageSettingsObject(o.Excel));
        t.Get("Speech As Speech", o => new SpeechObject(o.Excel));
        t.Get("RTD As RTD", o => new RealTimeObject(o.Excel));

        t.Get("AddIns2 As AddIns2", o => new AddInsObject(o.Excel, true));
        t.Get("COMAddIns As COMAddIns", o => new ComAddInsObject(o.Excel));
        t.Get("RecentFiles As RecentFiles", o => new RecentFilesObject(o.Excel));
        t.Get("Watches As Watches", o => new WatchesObject(o.Excel));
        t.Get("UsedObjects As UsedObjects", o => new UsedObjectsObject(o.Excel));
        t.Get("ODBCErrors As ODBCErrors", o => new OdbcErrorsObject(o.Excel));
        t.Get("OLEDBErrors As OLEDBErrors", o => new OledbErrorsObject(o.Excel));
        t.Get("ProtectedViewWindows As ProtectedViewWindows", o => new ProtectedViewWindowsObject(o.Excel));
        t.Get("ActiveProtectedViewWindow As ProtectedViewWindow", _ => VbaValue.Nothing);
        t.Get("FileExportConverters As FileExportConverters", o => new FileExportConvertersObject(o.Excel));
        t.Get("SmartTagRecognizers As SmartTagRecognizers", o => new SmartTagRecognizersObject(o.Excel));
        t.Get("QuickAnalysis As QuickAnalysis", o => new QuickAnalysisObject(o.Excel));
        t.Get("NewWorkbook As NewFile", o => new NewFileObject(o.Excel));
        t.Get("Assistance As IAssistance", o => new AssistanceObject(o.Excel));

        t.Method("CheckSpelling(Word As String, [CustomDictionary], [IgnoreUppercase]) As Boolean", (_, _) => true);
        t.Method("GetPhonetic([Text]) As String", (_, _) => "");
        t.Method("RegisterXLL(Filename As String) As Boolean", (_, _) => false);
        t.Method("Help([HelpFile], [HelpContextID])", (_, _) => { });
        t.Method("DoubleClick", _ => { });
        t.Method("RecordMacro([BasicCode], [XlmCode])", (_, _) => { });
        t.Method("ResetTipWizard", _ => { });
        t.Method("DisplayXMLSourcePane([XmlMap])", (_, _) => { });
        t.Harmless("CheckSpelling, GetPhonetic, RegisterXLL, Help, DoubleClick, RecordMacro, ResetTipWizard, DisplayXMLSourcePane, ActiveProtectedViewWindow");

        // Excel has these no more, or raises the same error where the option for macros' access to projects is off (measured).
        t.Get("AnswerWizard As AnswerWizard", _ => throw ExcelErrors.ObjectFailed("AnswerWizard", "Application"));
        t.Get("Dummy101 As Object", _ => throw ExcelErrors.ObjectFailed("Dummy101", "Application"));
        t.Get("VBE As VBE", o => o.Excel.Editor);
        t.Get("SensitivityLabelPolicy As SensitivityLabelPolicy", _ => throw new VbaException(-2147220725));
        t.Fails("FileSearch, FileFind", () => new VbaException(445));
        t.Refused("Dummy22, Dummy23", "Excel has it no more");
        t.Refused("MailLogon, MailLogoff, NextLetter", "there is no mail here");
        t.Refused("ActivateMicrosoftApp, SharePointVersion", "there are no other programs here");
        t.Method("AddChartAutoFormat(Chart, Name As String, [Description])", (o, a) => o.Excel.ChartTemplates[a[1].ToText()] = (a[0].AsObject as ChartObject ?? throw ExcelErrors.Mismatch()).Template("AddChartAutoFormat"));
        t.Method("DeleteChartAutoFormat(Name As String)", (o, a) =>
        {
            if (!o.Excel.ChartTemplates.Remove(a[0].ToText()))
                throw ExcelErrors.MethodFailed("DeleteChartAutoFormat", "Application");
        });
        t.Method("SetDefaultChart([FormatName], [Gallery])", (o, a) => o.Excel.SetDefaultChart(a, a.Has(0) ? a[0] : 21));
        t.Refused("SaveWorkspace, Support, _WSFunction, Dummy1, Dummy2, Dummy3, Dummy4, Dummy5, Dummy6, Dummy7, Dummy8, Dummy9, Dummy10, Dummy11, Dummy12, Dummy13, Dummy14, Dummy20",
            "it is not done here");

        foreach (var function in SheetFunction.All)
        {
            if (function.Waits)
                t.Method(function.Loose, (o, a) => o.Excel.WorkAsync(function, a, isTyped: false));
            else
                t.Method(function.Loose, (o, a) => o.Excel.Work(function, a, isTyped: false));
            t.Hide(function.Name);
        }

        t.Raises("NewWorkbook, SheetSelectionChange, SheetBeforeDoubleClick, SheetBeforeRightClick, SheetActivate, SheetDeactivate, SheetCalculate, SheetChange, WorkbookOpen, WorkbookActivate, WorkbookDeactivate, "
            + "WorkbookBeforeClose, WorkbookBeforeSave, WorkbookBeforePrint, WorkbookNewSheet, WorkbookAddinInstall, WorkbookAddinUninstall, WindowResize, WindowActivate, WindowDeactivate, SheetFollowHyperlink, AfterCalculate, "
            + "WorkbookAfterSave, WorkbookNewChart, SheetBeforeDelete");
        t.Refused("ProtectedViewWindowOpen, ProtectedViewWindowBeforeEdit, ProtectedViewWindowBeforeClose, ProtectedViewWindowResize, ProtectedViewWindowActivate, ProtectedViewWindowDeactivate, WorkbookSync, "
            + "WorkbookBeforeRemoteChange, WorkbookAfterRemoteChange, RemoteSheetChange, RemoteWorkbookNewSheet, RemoteWorkbookNewChart, RemoteSheetBeforeDelete, RemoteSheetPivotTableUpdate, SheetLensGalleryRenderComplete",
            "it never happens here");
    }

    /// <summary>
    /// What it says of itself, of the machine and of the user: as the Excel says that was measured, but for what would tell of the machine a program runs on. That is what is usual.
    /// </summary>
    static void AddFacts(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Get("Version As String", _ => VersionName);
        t.Get("Build As Long", _ => 20625);
        t.Get("CalculationVersion As Long", _ => 191029);
        t.Get("ProductCode As String", _ => "{90160000-000F-0000-1000-0000000FF1CE}");
        t.Get("OperatingSystem As String", _ => SystemName);
        t.Get("OrganizationName As String", _ => "");
        t.Get("PathSeparator As String", _ => "\\");
        t.Get("Path As String", o => o.Excel.ProgramFolder);
        t.Get("LibraryPath As String", o => o.Excel.ProgramFolder + "\\LIBRARY");
        t.Get("StartupPath As String", o => o.Excel.SettingsFolder + "\\Excel\\XLSTART");
        t.Get("TemplatesPath As String", o => o.Excel.SettingsFolder + "\\Templates\\");
        t.Get("UserLibraryPath As String", o => o.Excel.SettingsFolder + "\\AddIns\\");
        t.Get("NetworkTemplatesPath As String", _ => "");

        // The window: there is none, but macros give its number to functions of Windows, which are not there either, and ask whether there is one.
        t.Get("Hwnd As Long", _ => 1);
        t.Get("Hinstance As Long", _ => throw new VbaException(-2147418113));
        // A handle of eight bytes is a type VBA does not know here (measured, in a program of 64 bits).
        t.Get("HinstancePtr", _ => throw new VbaException(458, "Variable uses an Automation type not supported in Visual Basic"));

        // Of the memory Excel tells no more (measured: error 13).
        foreach (var name in (string[])["MemoryFree", "MemoryTotal", "MemoryUsed"])
            t.Get(name + " As Long", _ => throw ExcelErrors.Mismatch());
        t.Hide("MemoryFree, MemoryTotal, MemoryUsed");
        foreach (var name in (string[])["Ready", "MouseAvailable", "MathCoprocessorAvailable", "CanPlaySounds", "CanRecordSounds", "ArbitraryXMLSupportAvailable"])
            t.Get(name + " As Boolean", _ => true);
        foreach (var name in (string[])["WindowsForPens", "IsSandboxed", "RecordRelative"])
            t.Get(name + " As Boolean", _ => false);
        t.Get("ActiveEncryptionSession As Long", _ => throw ExcelErrors.Invalid());
        t.Get("MaxSupportedCompatibilityVersion As Long", _ => 2);

        // No mail (Excel says MAPI, 1), no converters of files, no functions of libraries; nothing on the clipboard.
        t.Get("MailSystem As XlMailSystem", _ => 0);
        t.Get("MailSession", _ => VbaValue.Null);
        t.Get("FileConverters([Index1], [Index2])", (_, _) => VbaValue.Null);
        t.Get("RegisteredFunctions([Index1], [Index2])", (_, _) => VbaValue.Null);
        t.Get("ClipboardFormats([Index])", (_, a) => a.Has(0) ? VbaValue.Double(-1) : CellValues.List([VbaValue.Double(-1)]));
        t.Harmless("OrganizationName, Hwnd, Hinstance, HinstancePtr, MailSystem, MailSession, FileConverters, RegisteredFunctions, ClipboardFormats, NetworkTemplatesPath");
    }
}
