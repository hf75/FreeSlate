using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The elements of the workbook's own part and the records that stand for them ([MS-XLSB] 2.1.7.61): file version,
/// properties, protection, windows, how it is calculated, the caches of pivot tables, and what newer versions added.
/// </summary>
static class WorkbookShapes
{
    public static readonly Shape FileVersion = new("fileVersion", Brt.FileVersion, 0, x =>
    {
        x.Guid("codeName");
        foreach (var name in (ReadOnlySpan<string>)["appName", "lastEdited", "lowestEdited", "rupBuild"])
            x.Text(name);
    });

    // A hash of the newer kind stands in a record of its own before the one all versions read.
    static readonly Shape FileSharingIso = new("", Brt.FileSharingIso, 0, x =>
    {
        x.U32("spinCount");
        x.Flags(2, "readOnlyRecommended -15");
        x.NullableText("userName");
        x.Hash("algorithmName", "hashValue", "saltValue");
    })
    { Ahead = SheetShapes.Secret };

    public static readonly Shape FileSharing = new("fileSharing", Brt.FileSharing, 0, x =>
    {
        x.Flags(2, "readOnlyRecommended -15");
        x.Password("reservationPassword");
        x.NullableText("userName");
    })
    {
        Before = x =>
        {
            if (x.Attribute("algorithmName") != null)
                FileSharingIso.Write(x.Records, x.Element, x.Context);
        },
    };

    public static readonly Shape Properties = new("workbookPr", Brt.WbProp, 0, x =>
    {
        x.Flags(4, "date1904 - ^!showBorderUnselectedTables filterPrivacy promptedSolutions !showInkAnnotation backupFile ^!saveExternalLinkValues updateLinks/2=userSet|never|always hidePivotFieldList "
            + "publishItems checkCompatibility showObjects/2=all|placeholders|none showPivotChartFilter !autoCompressPictures - refreshAllConnections -13");
        x.U32("defaultThemeVersion");
        x.Text("codeName", "");
    });

    /// <summary>The folder the workbook was saved in, which only versions that know it are to read.</summary>
    public static readonly Shape Path = new("x15ac:absPath", Brt.AbsPath15, 0, x => x.Text("url"))
    {
        Alone = 0xF03,
        Reading = (reader, markup, _) =>
        {
            var path = reader.Data;
            markup.Start("mc:AlternateContent").Attr("xmlns:mc", Exchange.Namespace("mc")).Start("mc:Choice").Attr("Requires", "x15")
                .Start("x15ac:absPath").Escaped("url", path.Text()).Attr("xmlns:x15ac", Exchange.Namespace("x15ac")).End().End().End();
        },
    };

    public static readonly Shape Revision = new("xr:revisionPtr", Brt.RevisionPtr, 0, x =>
    {
        x.U32("revIDLastSave", null);
        x.Skip(4);
        x.Text("documentId");
        x.U32("xr6:coauthVersionLast", null);
        x.U32("xr6:coauthVersionMax", null);
        x.Guid("xr10:uidLastSave", always: true);
    })
    { Alone = 0x1000 };

    const string Locks = "lockStructure lockWindows lockRevision -13";

    static readonly Shape ProtectionIso = new("", Brt.BookProtectionIso, 0, x =>
    {
        x.U32("workbookSpinCount");
        x.U32("revisionsSpinCount");
        x.Flags(2, Locks);
        x.Hash("workbookAlgorithmName", "workbookHashValue", "workbookSaltValue");
        x.Hash("revisionsAlgorithmName", "revisionsHashValue", "revisionsSaltValue");
    })
    { Ahead = ["workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount", "revisionsAlgorithmName", "revisionsHashValue", "revisionsSaltValue", "revisionsSpinCount"] };

    public static readonly Shape Protection = new("workbookProtection", Brt.BookProtection, 0, x =>
    {
        x.Password("workbookPassword");
        x.Password("revisionsPassword");
        x.Flags(2, Locks);
    })
    {
        Before = x =>
        {
            if (x.Attribute("workbookAlgorithmName") != null || x.Attribute("revisionsAlgorithmName") != null)
                ProtectionIso.Write(x.Records, x.Element, x.Context);
        },
    };

    public static readonly Shape Windows = new("bookViews", Brt.BeginBookViews, Brt.EndBookViews, null, new Shape("workbookView", Brt.BookView, 0, x =>
    {
        x.I32("xWindow", null);
        x.I32("yWindow", null);
        x.I32("windowWidth", null);
        x.I32("windowHeight", null);
        x.U32("tabRatio", 600);
        x.U32("firstSheet");
        x.U32("activeTab");
        x.Flags(1, "visibility/2=visible|hidden||veryHidden minimized !showHorizontalScroll !showVerticalScroll !showSheetTabs !autoFilterDateGrouping -");
    })
    { Marked = 0x1002, Mark = "xr2:uid" });

    /// <summary>The categories of functions the user made. Excel reads and forgets them (it keeps neither a count nor a category of an .xlsx file); here they stay.</summary>
    public static readonly Shape FunctionGroups = new("functionGroups", Brt.BeginFnGroup, Brt.EndFnGroup, x => x.U8("builtInGroupCount", 16), new Shape("functionGroup", Brt.FnGroup, 0, x => x.Text("name", "")));

    public static readonly Shape Calculation = new("calcPr", Brt.CalcProp, 0, x =>
    {
        x.U32("calcId", null);
        x.Flags(4, "calcMode/32,1=manual|auto|autoNoTable");
        x.U32("iterateCount", 100);
        x.F64("iterateDelta", 0.001);
        // The number of threads stands in every workbook: Excel's own unless a bit says that a user gave it.
        const string flags = "fullCalcOnLoad refMode/1,1=R1C1|A1 iterate !fullPrecision ^!calcCompleted !calcOnSave !concurrentCalc ?concurrentManualCount forceFullCalc -7";
        if (x.Writes)
        {
            x.I32("concurrentManualCount");
            x.Flags(2, flags);
            return;
        }
        var threads = x.I32(null);
        x.Flags(2, flags);
        if (x.Has("concurrentManualCount"))
            x.Markup.Attr("concurrentManualCount", threads);
    });

    public static readonly Shape VisibleObject = new("oleSize", Brt.OleSize, 0, x => x.Area("ref"));

    const string ViewFlags = "minimized !showHorizontalScroll !showVerticalScroll !showSheetTabs maximized !showFormulaBar !showStatusbar showComments/2,1=commNone|commIndicator|commIndAndComment "
        + "showObjects/2=all|placeholders|none !includePrintSettings !includeHiddenRowCol autoUpdate changesSavedWin onlySync personalView -15";

    /// <summary>The views of the workbook users named.</summary>
    public static readonly Shape CustomViews = new("customWorkbookViews", 0, 0, null, new Shape("customWorkbookView", Brt.UserBookView, 0, x =>
    {
        if (x.Writes)
        {
            var (left, top) = ((int)x.Whole("xWindow"), (int)x.Whole("yWindow"));
            x.Records.I32(left).I32(left + (int)x.Whole("windowWidth")).I32(top).I32(top + (int)x.Whole("windowHeight"));
            x.U32("activeSheetId", null);
            x.U32("tabRatio", 600);
            x.Guid("guid");
            // One that does not say how often it is brought up to date has -1 (measured).
            x.U16("mergeInterval", ushort.MaxValue);
            x.Flags(4, ViewFlags);
            x.Text("name");
            return;
        }
        var (x1, x2, y1, y2) = (x.I32(null), x.I32(null), x.I32(null), x.I32(null));
        var (sheet, ratio) = (x.U32(null), x.U32(null));
        var guid = new Guid(x.Bytes(16)).ToString("B").ToUpperInvariant();
        var merge = x.U16(null);
        var flags = x.U32(null);
        x.Text("name");
        x.Markup.Attr("guid", guid).Flag("autoUpdate", (flags & 0x2000) != 0).Attr("mergeInterval", merge, ushort.MaxValue).Flag("changesSavedWin", (flags & 0x4000) != 0).Flag("onlySync", (flags & 0x8000) != 0)
            .Flag("personalView", (flags & 0x10000) != 0).Flag("includePrintSettings", (flags & 0x800) != 0, true).Flag("includeHiddenRowCol", (flags & 0x1000) != 0, true)
            .Flag("maximized", (flags & 0x10) != 0).Flag("minimized", (flags & 1) != 0)
            .Flag("showHorizontalScroll", (flags & 2) != 0, true).Flag("showVerticalScroll", (flags & 4) != 0, true).Flag("showSheetTabs", (flags & 8) != 0, true)
            .Attr("xWindow", x1, 0).Attr("yWindow", y1, 0).Attr("windowWidth", x2 - x1).Attr("windowHeight", y2 - y1).Attr("tabRatio", ratio, 600u).Attr("activeSheetId", sheet)
            .Flag("showFormulaBar", (flags & 0x20) != 0, true).Flag("showStatusbar", (flags & 0x40) != 0, true)
            .Attr("showComments", (flags >> 7 & 3) switch { 0 => "commNone", 2 => "commIndAndComment", _ => null }).Attr("showObjects", (flags >> 9 & 3) switch { 1 => "placeholders", 2 => "none", _ => null });
    }));

    /// <summary>A cache of a pivot table, by its number and its part.</summary>
    static readonly Shape Cache = new("pivotCache", Brt.BeginPivotCacheID, Brt.EndPivotCacheID, x =>
    {
        x.U32("cacheId", null);
        x.NullableText("r:id");
    });

    public static readonly Shape Caches = new("pivotCaches", Brt.BeginPivotCacheIDs, Brt.EndPivotCacheIDs, null, Cache);

    public static readonly Shape SmartTags = new("smartTagPr", Brt.WbFactoid, 0, x => x.Flags(1, "embed show/2=all|none|noIndicator -5"));

    public static readonly Shape SmartTagTypes = new("smartTagTypes", Brt.BeginSmartTagTypes, Brt.EndSmartTagTypes, null, new Shape("smartTagType", Brt.SmartTagType, 0, x =>
    {
        x.Text("namespaceUri", "");
        x.Text("name", "");
        x.NullableText("url");
    }));

    public static readonly Shape WebPublishing = new("webPublishing", Brt.WebOpt, 0, x =>
    {
        x.Flags(2, "!css !thicket !longFileNames - vml allowPng -10");
        x.Flags(1, "targetScreenSize/8,3=544x376|640x480|720x512|800x600|1024x768|1152x882|1152x900|1280x1024|1600x1200|1800x1440|1920x1200");
        x.U32("dpi", 96);
        x.U32("codePage", null);
    });

    public static readonly Shape Recovery = new("fileRecoveryPr", Brt.FileRecover, 0, x => x.Flags(1, "^!autoRecover crashSave dataExtractLoad repairLoad -4")) { Quiet = true };

    /// <summary>The sheets in their order.</summary>
    public static readonly Shape Sheets = new("sheets", Brt.BeginBundleShs, Brt.EndBundleShs, null, new Shape("sheet", Brt.BundleSh, 0, x =>
    {
        x.Flags(4, "state/32=visible|hidden|veryHidden");
        x.U32("sheetId", null);
        x.NullableText("r:id");
        x.Text("name");
    }));

    /// <summary>What formulas refer to: of markup only the other workbooks, the rest is in the formulas' texts.</summary>
    static readonly Shape Links = new("externalReferences", Brt.BeginExternals, Brt.EndExternals, null, new Shape("externalReference", Brt.SupBookSrc, 0, x => x.NullableText("r:id")),
        new Shape("", Brt.SupSelf), new Shape("", Brt.SupSame), new Shape("", Brt.SupAddin), new Shape("", Brt.PlaceholderName), new Shape("", Brt.ExternSheet))
    { Quiet = true };

    static readonly Shape Names = new("definedNames", Brt.Name) { Reading = WorkbookPart.ReadNames };

    // ----------------------------------------------------------------------------------------------------------------
    // What newer versions added

    /// <summary>A part named by its relationship in a record's header.</summary>
    static Action<Exchange> Linked(int spare = 0, bool numbered = false) => x =>
    {
        if (x.Writes)
            x.PutHeader(relationship: x.Attribute("r:id") ?? "");
        else
        {
            var id = x.ReadHeader().Relationship;
            if (!numbered)
            {
                x.Markup.Attr("r:id", id);
                return;
            }
            x.U32("cacheId", null);
            x.Markup.Attr("r:id", id);
            return;
        }
        if (numbered)
            x.U32("cacheId", null);
        x.Skip(spare);
    };

    static readonly Shape PivotReference = new("x15:pivotTableReference", Brt.PivotTableRef, 0, Linked());

    static readonly Shape ModelTable = new("x15:modelTable", Brt.ModelTable, 0, x =>
    {
        x.Header();
        x.Text("id");
        x.Text("name");
        x.Text("connection");
    });

    static readonly Shape ModelRelationship = new("x15:modelRelationship", Brt.ModelRelationship, 0, x =>
    {
        x.Header();
        x.Text("fromTable");
        x.Text("fromColumn");
        x.Text("toTable");
        x.Text("toColumn");
    });

    static readonly Shape TimeColumn = new("x16:calculatedTimeColumn", Brt.ModelTimeGroupingCalcCol, 0, x =>
    {
        x.Header();
        // [MS-XLSB] has one byte, Excel writes two.
        x.Flags(2, "isSelected contentType/5,*=years|quarters|monthsindex|months|daysindex|days|hours|minutes|seconds -10");
        x.Text("columnName");
        x.Text("columnId");
    });

    static readonly Shape TimeGrouping = new("x16:modelTimeGrouping", Brt.BeginModelTimeGrouping, Brt.EndModelTimeGrouping, x =>
    {
        x.Header();
        x.Text("tableName");
        x.Text("columnName");
        x.Text("columnId");
    }, TimeColumn);

    static readonly Shape Model = new Shape("x15:dataModel", Brt.BeginDataModel, Brt.EndDataModel, x => x.U8("minVersionLoad", 5),
        new Shape("x15:modelTables", Brt.BeginModelTables, Brt.EndModelTables, null, ModelTable),
        new Shape("x15:modelRelationships", Brt.BeginModelRelationships, Brt.EndModelRelationships, null, ModelRelationship),
        new Shape("x16:modelTimeGroupings", Brt.BeginModelTimeGroupings, Brt.EndModelTimeGroupings, null, TimeGrouping).Of(0x1000, "{9835A34E-60A6-4A7C-AAB8-D5F71C897F49}"))
        .Of(0xF03, "{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}");

    /// <summary>The extensions of a workbook, in the order of the format.</summary>
    public static readonly Shape Extensions = new("workbook", 0, 0, null,
        new Shape("x14:pivotCaches", Brt.BeginSlicerCachesPivotCacheIDs, Brt.EndSlicerCachesPivotCacheIDs, null,
            new Shape("pivotCache", Brt.BeginSlicerCachesPivotCacheID, Brt.EndSlicerCachesPivotCacheID, Linked(numbered: true))).Of(0xE02, "{876F7934-8845-4945-9796-88D515C7AA90}"),
        new Shape("x14:slicerCaches", Brt.BeginSlicerCacheIDs, Brt.EndSlicerCacheIDs, null,
            new Shape("x14:slicerCache", Brt.BeginSlicerCacheID, Brt.EndSlicerCacheID, Linked())).Of(0xE02, "{BBE1A952-AA13-448e-AADC-164F8A28A991}"),
        new Shape("x14:workbookPr", Brt.WbProp14, 0, x =>
        {
            x.Header();
            x.Flags(1, "discardImageEditData -7");
            x.U32("defaultImageDpi", 220);
            x.U32("accuracyVersion");
        }).Of(0xE02, "{79F54976-1DA5-4618-B147-4CDE4B953A38}"),
        new Shape("x15:pivotCaches", Brt.BeginDecoupledPivotCacheIDs, Brt.EndDecoupledPivotCacheIDs, null,
            new Shape("pivotCache", Brt.DecoupledPivotCacheID, 0, Linked(numbered: true))).Of(0xF03, "{841E416B-1EF1-43b6-AB56-02D37102CBD5}"),
        new Shape("x15:pivotTableReferences", Brt.BeginPivotTableRefs, Brt.EndPivotTableRefs, null, PivotReference).Of(0xF03, "{983426D0-5260-488c-9760-48F4B6AC55F4}"),
        new Shape("x15:timelineCachePivotCaches", Brt.BeginTimelineCachePivotCacheIDs, Brt.EndTimelineCachePivotCacheIDs, null,
            new Shape("pivotCache", Brt.TimelineCachePivotCacheID, 0, Linked(numbered: true))).Of(0xF03, "{A2CB5862-8E78-49c6-8D9D-AF26E26ADB89}"),
        new Shape("x15:timelineCacheRefs", Brt.BeginTimelineCacheIDs, Brt.EndTimelineCacheIDs, null,
            new Shape("x15:timelineCacheRef", Brt.BeginTimelineCacheID, Brt.EndTimelineCacheID, Linked())).Of(0xF03, "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}"),
        new Shape("x15:slicerCaches", Brt.TableSlicerCacheIDs, Brt.FRTEnd, null,
            new Shape("x14:slicerCache", Brt.TableSlicerCacheID, 0, Linked())) { Uses = "x14" }.Of(0xF03, "{46BE6895-7355-4a93-B00E-2C351335B9C9}"),
        // Of the records newer versions added this one has no header (measured: one byte, 01).
        new Shape("x15:workbookPr", Brt.WorkBookPr15, 0, x => x.Flags(1, "chartTrackingRefBase -7")).Of(0xF03, "{140A7094-0E35-4892-8432-C4D2E57EDEB5}"),
        Model,
        new Shape("xcalcf:calcFeatures", Brt.BeginCalcFeatures, Brt.EndCalcFeatures, null, new Shape("xcalcf:feature", Brt.CalcFeature, 0, x =>
        {
            x.Header();
            x.Text("name");
        })).Of(0x1100, "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"),
        new Shape("xxlnp:externalLinksPr", Brt.ExternalLinksPr, 0, x =>
        {
            x.Header();
            x.Flags(1, "autoRefresh -7");
        }).Of(0x20000, "{FCE6A71B-6B00-49CD-AB44-F6B1AE7CDE65}"),
        new Shape("xlecs:externalCodeService", Brt.ExternalCodeService, 0, x =>
        {
            x.Header();
            x.U32("autoShow", 1);
            x.U32("timeout");
        }).Of(0x20000, "{FA53438D-04C0-449E-B49E-183307DE486D}"),
        new Shape("xlwcv:version", Brt.WorkbookCompatibilityVersion, 0, x =>
        {
            x.Header();
            x.U32("warnBelowVersion");
            x.U32("setVersion", null);
        }).Of(0x2004D, "{D14903EA-33C4-47F7-8F05-3474C54BE107}"));

    /// <summary>The whole part, for reading it.</summary>
    public static readonly Shape Part = new("workbook", Brt.BeginBook, Brt.EndBook, null,
    [
        FileVersion, FileSharingIso, FileSharing, Properties, Path, Revision, ProtectionIso, Protection, Windows, Sheets, FunctionGroups, Links, Names, Calculation, VisibleObject, CustomViews, Caches,
        SmartTags, SmartTagTypes, WebPublishing, Recovery, SheetShapes.WebObjects, .. Extensions.Children,
    ])
    { Declares = "r | x15 xr xr6 xr10 xr2" };
}
