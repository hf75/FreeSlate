using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

static partial class OfficeLibrary
{
    static partial void AddApplication(VbaLibrary l)
    {
        l.Add(DocumentPropertiesObject.Described, DocumentPropertyObject.Described);
        l.Add(FileDialogObject.Described, FileDialogFiltersObject.Described, FileDialogFilterObject.Described, FileDialogSelectedItemsObject.Described);
        l.Add(CommandBarsObject.Described, CommandBarObject.Described, CommandBarControlsObject.Described, CommandBarControlObject.Described, CommandBarControlObject.Button, CommandBarControlObject.ComboBox, CommandBarControlObject.Popup);
        // Types whose objects nobody gets here: programs that name them compile.
        l.Refuses("AnswerWizard, AnswerWizardFiles, Balloon, BalloonCheckbox, BalloonCheckboxes, BalloonLabel, BalloonLabels, DocumentLibraryVersion, DocumentLibraryVersions, FileSearch, FileTypes, FoundFiles, HTMLProject, HTMLProjectItem, "
            + "HTMLProjectItems, PropertyTest, PropertyTests, ScopeFolder, ScopeFolders, Script, Scripts, SearchFolders, SearchScope, SearchScopes, WebComponent, WebComponentFormat, WebComponentProperties, WebComponentWindowExternal, "
            + "MsoEnvelope, SharedWorkspace, SharedWorkspaceFile, SharedWorkspaceFiles, SharedWorkspaceFolder, SharedWorkspaceFolders, SharedWorkspaceLink, SharedWorkspaceLinks, SharedWorkspaceMember, SharedWorkspaceMembers, "
            + "SharedWorkspaceTask, SharedWorkspaceTasks, SmartDocument, Sync", "belongs to older versions of Office");
        l.Refuses("COMAddIn, ContactCard, CustomTaskPane, DataPrivacyOptions, EncryptionProvider, LabelInfo, MetaProperties, MetaProperty, ODSOColumn, ODSOColumns, ODSOFilter, ODSOFilters, OfficeDataSourceObject, Permission, PickerDialog, "
            + "PickerField, PickerFields, PickerProperties, PickerProperty, PickerResult, PickerResults, PolicyItem, SensitivityLabel, SensitivityLabelInitInfo, SensitivityLabelPolicy, ServerPolicy, UserPermission, WorkflowTask, "
            + "WorkflowTasks, WorkflowTemplate, WorkflowTemplates", "needs a server or a program beside Excel");
        l.Refuses("SignatureProvider, UserPermission", "is not done here");
        l.Add(DocumentInspectorsObject.Described, DocumentInspectorObject.Described, PermissionObject.Described, SignatureSetObject.Described, SignatureObject.Described, SignatureSetupObject.Described,
            SignatureInfoObject.Described);
        l.Add(XmlPartsObject.Described, XmlPartObject.Described, XmlNodesObject.Described, XmlNodeObject.Described, XmlPrefixesObject.Described, XmlPrefixObject.Described, XmlErrorsObject.Described, XmlErrorObject.Described,
            CustomXmlSchemasObject.Described, CustomXmlSchemaObject.Described);
        l.Add(ComAddInsObject.Described, LanguageSettingsObject.Described, WebPageFontsObject.Described, WebPageFontObject.Described, NewFileObject.Described, AssistanceObject.Described, AssistantObject.Described);
    }
}

static partial class ExcelLibrary
{
    static partial void AddApplication(VbaLibrary l)
    {
        l.Add(ApplicationObject.Described, GlobalObject.Described, WorkbooksObject.Described, WorkbookObject.Described, SheetsObject.Described, WorksheetObject.Described);
        l.Add(WindowsObject.Described, WindowObject.Described, PanesObject.Described, PaneObject.Described, SheetViewsObject.Described, WorksheetViewObject.Described, ChartViewObject.Described);
        l.Add(NamesObject.Described, NameObject.Described, TabObject.Described, OutlineObject.Described, ProtectionObject.Described, CustomPropertiesObject.Described, CustomPropertyObject.Described);
        l.Add(WorksheetFunctionObject.Described, DialogsObject.Described, DialogObject.Described, AddInsObject.Described, AddInsObject.DescribedToo, AddInObject.Described);
        l.Add(AutoCorrectObject.Described, AutoRecoverObject.Described, ErrorCheckingOptionsObject.Described, SpellingOptionsObject.Described, MultiThreadedCalculationObject.Described, DefaultWebOptionsObject.Described,
            WebOptionsObject.Described, PivotLayoutOptionsObject.Described, DataPrivacyObject.Described, SpeechObject.Described, RealTimeObject.Described);
        l.Add(RecentFilesObject.Described, RecentFileObject.Described, WatchesObject.Described, WatchObject.Described, UsedObjectsObject.Described, OdbcErrorsObject.Described, OledbErrorsObject.Described,
            ProtectedViewWindowsObject.Described, FileExportConvertersObject.Described, SmartTagRecognizersObject.Described, QuickAnalysisObject.Described);
        l.Add(MenuBarsObject.Described, MenuBarObject.Described, MenusObject.Described, MenuObject.Described, MenuItemsObject.Described, MenuItemObject.Described, ToolbarsObject.Described, ToolbarObject.Described,
            ToolbarButtonsObject.Described, ToolbarButtonObject.Described);
        l.Add(DialogSheetObject.Described, DialogFrameObject.Described, ModuleObject.Described);
        l.Refuses("DialogSheets, DialogSheetView, FileExportConverter, Mailer, Modules, ModuleView, ODBCError, OLEDBError, ProtectedViewWindow, RoutingSlip, SmartTag, SmartTagAction, SmartTagActions, "
            + "SmartTagRecognizer, SmartTagOptions, TreeviewControl, UserAccess", "belongs to older versions of Excel");
        l.Refuses("PublishedDoc, PublishedDocs, ServerViewableItems", "is not done here");
        l.Add(ResearchObject.Described, SmartTagsObject.Described, SoundNoteObject.Described);
        l.Add(AllowEditRangesObject.Described, AllowEditRangeObject.Described, UserAccessListObject.Described, PublishObjectsObject.Described, PublishObjectObject.Described, CustomViewsObject.Described, CustomViewObject.Described);
    }
}
