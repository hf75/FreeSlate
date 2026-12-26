using FreeSlate.Opc;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A workbook.</summary>
sealed partial class WorkbookObject(Workbook book) : BookPart(book)
{
    const string Saving = "[Filename], [FileFormat], [Password], [WriteResPassword], [ReadOnlyRecommended], [CreateBackup], [AccessMode As XlSaveAsAccessMode = 1], [ConflictResolution], [AddToMru], [TextCodepage], [TextVisualLayout]";

    const string Exporting = "Type As XlFixedFormatType, [Filename], [Quality], [IncludeDocProperties], [IgnorePrintAreas], [From], [To], [OpenAfterPublish], [FixedFormatExtClassPtr]";

    const string NoServer = "needs a server that holds the workbook", NoMail = "needs a program for mail";

    /// <summary>What another window of the workbook is refused with.</summary>

    public static readonly VbaType Described = VbaType.Of<WorkbookObject>("Workbook", t =>
    {
        t.Get("Name As String", o => o.Excel.NameOf(o.Book));
        t.Get("_Default As String", o => o.Excel.NameOf(o.Book));
        t.Default("_Default");
        t.Get("FullName As String", o => o.Book.FileName ?? o.Excel.NameOf(o.Book));
        t.Get("FullNameURLEncoded As String", o => o.Book.FileName ?? o.Excel.NameOf(o.Book));
        t.Get("Path As String", o => o.Book.FileName is { } path && path.LastIndexOfAny(['\\', '/']) is >= 0 and var end ? path[..end] : "");
        t.Property("CodeName As String", o => o.Book.CodeName ?? "", (_, _) => throw new VbaException(VbaErrors.CannotSetProperty));
        t.Property("_CodeName As String", o => o.Book.CodeName ?? "", (o, value) => o.Rename(value.ToText()));
        t.Hide("_CodeName");
        t.Get("Container As Object", _ => throw ExcelErrors.CannotGet("Container", "Workbook"));

        // The file.
        t.Get("FileFormat As XlFileFormat", o => o.Excel.FormatOf(o.Book));
        t.Property("Saved As Boolean", o => o.Book.Saved, (o, value) => o.Book.Saved = value.ToBoolean());
        t.Get("ReadOnly As Boolean", o => o.Excel.IsReadOnly(o.Book));
        t.Property("ReadOnlyRecommended As Boolean", o => o.Book.ReadOnlyRecommended, (o, value) => o.Book.ReadOnlyRecommended = value.ToBoolean());
        t.Get("_ReadOnlyRecommended As Boolean", o => o.Book.ReadOnlyRecommended);
        t.Get("HasPassword As Boolean", o => o.Excel.HasPassword(o.Book));
        t.Property("Password As String", _ => "********", (o, value) => o.Excel.SetPassword(o.Book, value.ToText()));
        t.Property("WritePassword As String", _ => "********", (o, value) => ExcelApplication.SetWritePassword(o.Book, value.ToText()));
        t.Get("WriteReserved As Boolean", o => o.Book.IsWriteReserved);
        // Whoever may write into the file: the user, but where he opened it to read (measured).
        t.Get("WriteReservedBy As String", o => o.Book.IsWriteReserved ? o.Book.WriteReservedBy ?? "" : o.Excel.IsReadOnly(o.Book) ? throw ExcelErrors.CannotGet("WriteReservedBy", "Workbook") : o.Excel.UserName);
        t.Method("Save", async (o, a) => await o.Excel.SaveAsync(a, o.Book));
        t.Method($"SaveAs({Saving}, [Local], [WorkIdentity])", async (o, a) => await o.Excel.SaveAsAsync(a, o.Book));
        t.Method($"_SaveAs({Saving}, [Local])", async (o, a) => await o.Excel.SaveAsAsync(a, o.Book));
        t.Method($"__SaveAs({Saving})", async (o, a) => await o.Excel.SaveAsAsync(a, o.Book));
        t.Method("SaveCopyAs([Filename])", (o, a) => o.Excel.SaveCopy(a, o.Book));
        t.Method("Close([SaveChanges], [Filename], [RouteWorkbook])", async (o, a) => { await o.Excel.CloseAsync(o.Book, a.Has(0) ? a.Flag(0, false) : null, a.Text(1) is { } name ? ExcelApplication.PathOf(a, name) : null); });
        // Procedures called Auto_Activate and Auto_Deactivate are not run (measured): only old macro sheets have them.
        t.Method("RunAutoMacros(Which As XlRunAutoMacro)", async (o, a) =>
        {
            if (a[0].ToInt32() is not (>= 1 and <= 4 and var which))
                throw ExcelErrors.MethodFailed("RunAutoMacros", "Workbook");
            if (which <= 2)
                await o.Excel.RunAutoAsync(o.Book, which == 1 ? "Auto_Open" : "Auto_Close");
        });
        t.Method("ChangeFileAccess(Mode As XlFileAccess, [WritePassword], [Notify])", (o, a) => o.Excel.SetReadOnly(o.Book, a[0].ToInt32() == 3));
        t.Get("IsInplace As Boolean", _ => false);
        t.Method("UpdateFromFile", _ => { });
        t.Harmless("IsInplace, UpdateFromFile");

        // Its sheets and windows.
        t.Method("Activate", async (o, _) => await o.Excel.ActivateAsync(o.Book));
        t.Get("ActiveSheet As Object", o => o.Excel.ObjectOf(o.Book.ActiveSheet));
        t.Get("ActiveChart As Chart", o => o.Excel.ChartInFront(o.Book));
        t.Get("Sheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.All));
        t.Get("Worksheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.Worksheets));
        t.Get("Charts As Sheets", o => new SheetsObject(o.Book, SheetGroup.Charts));
        t.Get("Excel4MacroSheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.Macros));
        t.Get("Excel4IntlMacroSheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.InternationalMacros));
        t.Get("DialogSheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.Dialogs));
        t.Get("Modules As Sheets", o => new SheetsObject(o.Book, SheetGroup.Modules));
        t.Get("Windows As Windows", o => new WindowsObject(o.Excel, o.Book));
        t.Method("NewWindow() As Window", async (o, _) => (VbaValue)await WindowObject.AnotherAsync(o.Book));
        t.Get("Names As Names", o => new NamesObject(o.Book));
        t.Get("CustomViews As CustomViews", o => new CustomViewsObject(o.Book));

        // What is protected.
        t.Get("ProtectStructure As Boolean", o => o.Book.IsProtected);
        t.Get("ProtectWindows As Boolean", _ => false);
        t.Method("Protect([Password], [Structure], [Windows])", (o, a) => o.Protect(a));
        t.Method("_Protect([Password], [Structure], [Windows])", (o, a) => o.Protect(a));
        t.Method("Unprotect([Password])", (o, a) => o.Unprotect(a.Text(0)));

        // What the file says about itself.
        t.Get("CustomXMLParts As CustomXMLParts", o => new XmlPartsObject(o.Book));
        t.Get("BuiltinDocumentProperties As Object", o => new DocumentPropertiesObject(o.Book, true));
        t.Get("CustomDocumentProperties As Object", o => new DocumentPropertiesObject(o.Book, false));
        Told(t, "Title", p => p.Title, (p, text) => p with { Title = text });
        Told(t, "Subject", p => p.Subject, (p, text) => p with { Subject = text });
        Told(t, "Author", p => p.Author, (p, text) => p with { Author = text });
        Told(t, "Keywords", p => p.Keywords, (p, text) => p with { Keywords = text });
        Told(t, "Comments", p => p.Comments, (p, text) => p with { Comments = text });

        // Colors.
        t.Property("Colors([Index])", (o, a) => o.Color(a), (o, a, value) => o.SetColor(a, value));
        t.Method("ResetColors", o => o.Book.Styles.ResetIndexedColors());

        // Printing.
        t.Method($"PrintOut({WindowObject.PrintParameters}, [IgnorePrintAreas])", async (o, a) => { await o.Excel.PrintAsync(o.Printed, a); });
        t.Method($"_PrintOut({WindowObject.PrintParameters})", async (o, a) => { await o.Excel.PrintAsync(o.Printed, a); });
        t.Method("__PrintOut([From], [To], [Copies], [Preview], [ActivePrinter], [PrintToFile], [Collate])", async (o, a) => { await o.Excel.PrintAsync(o.Printed, a); });
        t.Method("PrintPreview([EnableChanges])", async (o, _) => { await o.Excel.PreviewAsync(o.Printed); });
        t.Method($"ExportAsFixedFormat({Exporting}, [WorkIdentity])", async (o, a) => await o.Excel.ExportAsync(o.Printed, a));
        t.Method($"_ExportAsFixedFormat({Exporting})", async (o, a) => await o.Excel.ExportAsync(o.Printed, a));

        // Macros.
        t.Get("HasVBProject As Boolean", o => o.Book.Macros != null);
        t.Get("VBASigned As Boolean", o => o.Book.Macros is { Signatures.Count: > 0 });
        t.Get("VBProject As VBProject", o => o.Excel.ProjectOf(o.Book));
        foreach (var name in new[] { "OnSave", "OnSheetActivate", "OnSheetDeactivate" })
            t.Let(name + " As String", (o, a, value) => o.Excel.SetMacroFor(o.Origin, name, value.ToText(), o.Excel.BookOf(a.Caller)));
        t.Get("OnSave As String", o => o.Excel.MacroFor(o.Origin, "OnSave"));
        t.Get("OnSheetActivate As String", o => o.Excel.MacroFor(o.Origin, "OnSheetActivate"));
        t.Get("OnSheetDeactivate As String", o => o.Excel.MacroFor(o.Origin, "OnSheetDeactivate"));

        t.Method("FollowHyperlink(Address As String, [SubAddress], [NewWindow], [AddHistory], [ExtraInfo], [Method], [HeaderInfo])", async (o, a) => await o.Excel.FollowAsync(o.Book, a[0].ToText(), a.Text(1) ?? "", a.Flag(2, false)));
        t.Get("CommandBars As CommandBars", _ => VbaValue.Nothing);
        t.Get("SharedWorkspace As SharedWorkspace", _ => VbaValue.Nothing);
        t.Get("SmartTagOptions As SmartTagOptions", _ => VbaValue.Nothing);
        t.Get("WebOptions As WebOptions", o => new WebOptionsObject(o.Book));

        // What says what the file has, and changes nothing here.
        t.Kept("AutoUpdateFrequency As Long", 0);
        t.Property("AutoUpdateSaveChanges As Boolean", _ => throw ExcelErrors.CannotGet("AutoUpdateSaveChanges", "Workbook"), (_, _) => throw ExcelErrors.CannotSet("AutoUpdateSaveChanges", "Workbook"));
        t.Kept("AutoSaveOn As Boolean", false);
        t.Kept("ConflictResolution As XlSaveConflictResolution", 1);
        t.Kept("DoNotPromptForConvert As Boolean", true);
        t.Kept("DisplayInkComments As Boolean", true);
        t.Kept("EncryptionProvider As String", "");
        t.Kept("EnvelopeVisible As Boolean", false);
        t.Kept("HasRoutingSlip As Boolean", false);
        t.Kept("HasMailer As Boolean", false);
        t.Kept("PersonalViewListSettings As Boolean", true);
        t.Kept("PersonalViewPrintSettings As Boolean", true);
        t.Kept("ShowConflictHistory As Boolean", false);
        t.Kept("TemplateRemoveExtData As Boolean", false);
        t.Kept("UpdateRemoteReferences As Boolean", true);
        // Formulas that name columns by their headings went with Excel 2007.
        t.Property("AcceptLabelsInFormulas As Boolean", _ => false, (_, value) =>
        {
            if (value.ToBoolean())
                throw ExcelErrors.CannotSet("AcceptLabelsInFormulas", "Workbook");
        });
        t.Kept("AccuracyVersion As Long", 0);
        t.Property("CompatibilityVersion As Long", o => o.Book.CompatibilityVersion, (o, value) =>
            o.Book.CompatibilityVersion = value.ToInt32() is >= 1 and <= 2 and var version ? version : throw new VbaException(5));
        t.Kept("ExternalCodeServiceTimeout As Long", 0);
        t.Kept("WorkIdentity As String", "");
        t.Property("Final As Boolean", o => o.Book.IsFinal, (o, value) => o.Book.IsFinal = value.ToBoolean());
        t.Property("UserControl As Boolean", _ => throw ExcelErrors.NoSuchMember(), (_, _) => throw ExcelErrors.NoSuchMember());
        t.Get("CaseSensitive As Boolean", _ => false);
        t.Get("UseWholeCellCriteria As Boolean", _ => true);
        t.Get("UseWildcards As Boolean", _ => true);
        t.Get("ConnectionsDisabled As Boolean", _ => false);
        t.Method("EnableConnections", _ => { });
        t.Get("Excel8CompatibilityMode As Boolean", o => o.Excel.FormatOf(o.Book) is 56 or 17 or 18);
        t.Get("PasswordEncryptionProvider As String", _ => "");
        t.Get("PasswordEncryptionAlgorithm As String", _ => "");
        t.Get("PasswordEncryptionKeyLength As Long", _ => 0);
        t.Get("PasswordEncryptionFileProperties As Boolean", _ => true);
        t.Method("SetPasswordEncryptionOptions([PasswordEncryptionProvider], [PasswordEncryptionAlgorithm], [PasswordEncryptionKeyLength], [PasswordEncryptionFileProperties])", (_, _) => { });
        t.Get("Routed As Boolean", _ => false);
        t.Method("CanCheckIn() As Boolean", _ => false);
        t.Method("AddToFavorites", _ => { });
        t.Method("ToggleFormsDesign", _ => { });
        t.Method("RecheckSmartTags", _ => { });
        t.Harmless("UserControl, CaseSensitive, UseWholeCellCriteria, UseWildcards, ConnectionsDisabled, EnableConnections, PasswordEncryptionProvider, PasswordEncryptionAlgorithm, PasswordEncryptionKeyLength, "
            + "PasswordEncryptionFileProperties, SetPasswordEncryptionOptions, Routed, CanCheckIn, AddToFavorites, ToggleFormsDesign, RecheckSmartTags, AutoUpdateSaveChanges, CommandBars, SharedWorkspace, SmartTagOptions");
        t.Get("DocumentInspectors As DocumentInspectors", o => new DocumentInspectorsObject(o.Book));
        t.Get("Signatures As SignatureSet", o => new SignatureSetObject(o.Book));
        t.Get("Permission As Permission", o => new PermissionObject(o.Book));
        t.Get("Research As Research", o => new ResearchObject(o.Book));
        t.Get("PublishObjects As PublishObjects", o => new PublishObjectsObject(o.Book));
        t.Method("ConvertComments", o => o.Book.ConvertNotes());
        t.Method("RemoveDocumentInformation(RemoveDocInfoType As XlRemoveDocInfoType)", (o, a) => o.Forget(a[0].ToInt32()));

        t.Refused("CheckIn, CheckInWithVersion, LockServerFile, GetWorkflowTasks, GetWorkflowTemplates, Sync, SensitivityLabel, "
            + "PublishToDocs, LookUpInDocs, PublishToPBI, SmartDocument, Post", NoServer);
        t.Refused("ForwardMailer, Mailer, Reply, ReplyAll, NextLetter, Route, RoutingSlip, SendMail, SendMailer, SendFaxOverInternet, SendForReview, ReplyWithChanges, EndReview", NoMail);
        t.Method("CreateForecastSheet(Timeline As Range, Values As Range, [ForecastStart], [ForecastEnd], [ConfInt], [Seasonality], [DataCompletion As XlForecastDataCompletion = 1], "
            + "[Aggregation As XlForecastAggregation = 1], [ChartType As XlForecastChartType = 0], [ShowStatsTable])", async (o, a) =>
        {
            var (times, values) = (a.Range(0), a.Range(1));
            if (values.Sheet != times.Sheet || times.Sheet.Workbook != o.Book || a.Whole(7, 1) is not (>= 1 and <= 7 and var joined))
                throw ExcelErrors.MethodFailed("CreateForecastSheet", "Workbook");
            try
            {
                var made = o.Book.AddForecastSheet(times.Sheet, times.Area, values.Area, new()
                {
                    Start = a.Has(2) ? a[2].ToDouble() : null, End = a.Has(3) ? a[3].ToDouble() : null, Confidence = a.Has(4) ? a[4].ToDouble() : 0.95, Seasonality = a.Whole(5, 1),
                    MissingAsZero = a.Whole(6, 1) == 0, Aggregation = (ForecastAggregation)joined, Columns = a.Whole(8, 0) == 1, Statistics = a.Flag(9, false),
                });
                await o.Excel.ActivateAsync(made);
            }
            catch (Exception e) when (e is ArgumentException or InvalidOperationException)
            {
                throw ExcelErrors.MethodFailed("CreateForecastSheet", "Workbook");
            }
        });
        // Only a workbook that was opened as a web page is read again in another encoding; none is here.
        t.Method("ReloadAs(Encoding As MsoEncoding)", (_, _) => throw ExcelErrors.ObjectFailed("ReloadAs", "Workbook"));
        // What Excel itself refuses for a workbook that lies on no server (measured).
        t.Fails("ServerViewableItems, HTMLProject", () => ExcelErrors.Failed());
        t.Fails("ServerPolicy", () => new VbaException(-2147023728));
        t.Fails("DocumentLibraryVersions", () => new VbaException(-2147217328));
        t.Fails("ContentTypeProperties", () => new VbaException(-2147216381));
        t.Refused("WebPagePreview, SetLinkOnData, Dummy16, Dummy17, Dummy26, Dummy27, sblt, PythonRuntime", "is not done here");
        AddSettings(t);
        AddSharing(t);
        AddCells(t);
        AddDrawings(t);
        AddCharts(t);
        AddPivotTables(t);
        AddQueries(t);
        AddControls(t);

        t.Raises("Open, Activate, Deactivate, BeforeClose, BeforeSave, BeforePrint, NewSheet, WindowActivate, WindowDeactivate, WindowResize, SheetSelectionChange, SheetBeforeDoubleClick, SheetBeforeRightClick, SheetActivate, "
            + "SheetDeactivate, SheetCalculate, SheetChange, SheetFollowHyperlink, AfterSave, SheetBeforeDelete");
        t.Inherits(Shared);
    });

    // Members other groups of objects describe, each in a file of its own beside its classes.

    /// <summary>How the workbook is calculated, its links, what it is shown with.</summary>
    static partial void AddSettings(VbaTypeBuilder<WorkbookObject> t);

    /// <summary>Shared workbooks and the list of their changes.</summary>
    static partial void AddSharing(VbaTypeBuilder<WorkbookObject> t);

    /// <summary>Styles, table styles, icon sets.</summary>
    static partial void AddCells(VbaTypeBuilder<WorkbookObject> t);

    static partial void AddDrawings(VbaTypeBuilder<WorkbookObject> t);

    static partial void AddCharts(VbaTypeBuilder<WorkbookObject> t);

    /// <summary>Pivot tables, their caches, slicers.</summary>
    static partial void AddPivotTables(VbaTypeBuilder<WorkbookObject> t);

    /// <summary>Queries, connections, the model, XML maps.</summary>
    static partial void AddQueries(VbaTypeBuilder<WorkbookObject> t);

    static partial void AddControls(VbaTypeBuilder<WorkbookObject> t);

    public override VbaType Type => Described;

    public override object Identity => Origin;

    public override VbaObject? Parent => Excel.Object;

    /// <summary>The sheets PrintOut of the workbook prints: all that show.</summary>
    IReadOnlyList<Worksheet> Printed => [.. Book.Sheets.Where(s => s.Visibility == SheetVisibility.Visible)];

    static void Told(VbaTypeBuilder<WorkbookObject> t, string name, Func<DocumentProperties, string?> read, Func<DocumentProperties, string, DocumentProperties> change) =>
        t.Property(name + " As String", o => read(o.Book.Properties) ?? "", (o, value) => o.Book.SetProperties(change(new DocumentProperties(), value.ToText())));

    /// <summary>The module behind the workbook gets another name.</summary>
    void Rename(string name)
    {
        if (Book.CodeName is { } code && Book.Macros?[code] is { } module)
            module.Name = name;
    }

    void Protect(VbaArguments a)
    {
        // The windows of a workbook are its own now: only the structure is protected.
        if (!a.Flag(1, true) || Book.IsProtected)
            return;
        Book.Protect(a.Text(0) is { Length: > 0 } password ? password : null);
    }

    void Unprotect(string? password)
    {
        if (!Book.IsProtected)
            return;
        try
        {
            Book.Unprotect(password);
        }
        catch (Exception e) when (e is PasswordException or UnauthorizedAccessException)
        {
            throw ExcelErrors.Failed("The password is not the one the workbook is protected with.");
        }
    }

    VbaValue Color(VbaArguments a)
    {
        if (a.Has(0))
            return a[0].ToInt32() is >= 1 and <= Colors.Count and var index ? (VbaValue)(double)Colors.OfIndex(Book, index) : throw ExcelErrors.CannotGet("Colors", "Workbook");
        var all = new VbaArray(VbaKind.Variant, (1, Colors.Count));
        for (var i = 1; i <= Colors.Count; i++)
            all[i] = (double)Colors.OfIndex(Book, i);
        return all;
    }

    void SetColor(VbaArguments a, VbaValue value)
    {
        if (a.Has(0))
        {
            if (a[0].ToInt32() is not (>= 1 and <= Colors.Count and var index))
                throw ExcelErrors.CannotSet("Colors", "Workbook");
            Book.Styles.SetIndexedColor(index + 7, (uint)Colors.Turned((uint)value.ToInt32()));
            return;
        }
        // All of them, as Colors gives them or another workbook's.
        if (value.AsArray is not { } many)
            throw ExcelErrors.CannotSet("Colors", "Workbook");
        for (var i = 0; i < Math.Min(many.Length, Colors.Count); i++)
            Book.Styles.SetIndexedColor(i + 8, (uint)Colors.Turned((uint)many.ElementAt(i).ToInt32()));
    }

    /// <summary>RemoveDocumentInformation: takes away what the file says about its author, or notes, or names.</summary>
    void Forget(int kind)
    {
        const int All = 99, Notes = 1, Properties = 8;
        if (kind is All or Properties)
        {
            Book.SetProperties(new DocumentProperties { Title = "", Subject = "", Author = "", Keywords = "", Comments = "", Category = "", Status = "", Company = "", Manager = "" });
            foreach (var name in Book.CustomProperties.Keys.ToArray())
                Book.SetCustomProperty(name, null);
        }
        if (kind is not (All or Notes))
            return;
        foreach (var sheet in Book.Sheets)
        {
            foreach (var note in sheet.Notes.ToArray())
                sheet.RemoveNote(note.Cell.Row, note.Cell.Column);
        }
    }
}
