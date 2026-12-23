using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The elements of a sheet beside its cells and the records that stand for them ([MS-XLSB] 2.1.7.62): views, protection,
/// scenarios, filters, sorting, consolidation, custom views, links, page setup, breaks, and what refers to other parts.
/// </summary>
static class SheetShapes
{
    const string PaneNames = "/32,3=bottomRight|topRight|bottomLeft|topLeft";

    /// <summary>An element that only names a relationship.</summary>
    static Shape Related(string element, int record) => new(element, record, 0, x => x.Text("r:id"));

    // ----------------------------------------------------------------------------------------------------------------
    // Properties and views

    public static readonly Shape Properties = new("sheetPr", Brt.WsProp, 0, x =>
    {
        // The flags come from three elements, and what kind of sheet it is.
        x.Put(3, Exchange.Gather(x.Child("pageSetUpPr"), "!autoPageBreaks -7 fitToPage") | Exchange.Gather(x.Child("outlinePr"), "-5 applyStyles !summaryBelow !summaryRight -2 !showOutlineSymbols")
            | Exchange.Gather(x.Element, "-3 !published -8 syncHorizontal syncVertical transitionEvaluation transitionEntry filterMode !enableFormatConditionsCalculation") | (x.Context.Dialog ? 0x10u : 0));
        x.Color("tabColor", Exchange.NoColor);
        if (x.Attribute("syncRef") is { } sync && CellRef.TryParse(sync, out var cell))
            x.Records.I32(cell.Row).I32(cell.Column);
        else
            x.Records.I32(-1).I32(-1);
        x.Text("codeName");
    });

    static void SelectionFields(Exchange x)
    {
        x.Flags(4, "pane" + PaneNames);
        x.Cell("activeCell");
        x.I32("activeCellId");
        if (x.Writes && Exchange.Listed(x.Attribute("sqref")).Count == 0)
            Exchange.Put(x.Records, [x.Attribute("activeCell") is { } active && CellRef.TryParse(active, out var cell) ? new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column) : default]);
        else
            x.Areas("sqref");
    }

    static readonly Shape Pane = new("pane", Brt.Pane, 0, x =>
    {
        x.F64("xSplit");
        x.F64("ySplit");
        x.Cell("topLeftCell");
        x.Flags(4, "activePane" + PaneNames);
        x.Flags(1, "state/2=split|frozenSplit||frozen");
    });

    static readonly Shape Selection = new("selection", Brt.Sel, 0, SelectionFields);

    /// <summary>A selection inside a report, by the lines and fields it covers.</summary>
    static readonly Shape PivotSelection = new("pivotSelection", Brt.BeginSxSelect, Brt.EndSxSelect, x =>
    {
        x.Flags(4, "pane" + PaneNames);
        x.Flags(1, "showHeader label data extendable -4");
        x.Flags(1, "axis/8=|axisRow|axisCol||axisPage||||axisValues");
        x.I32("dimension");
        x.I32("start");
        x.I32("min");
        x.I32("max");
        x.I32("activeRow");
        x.I32("activeCol");
        x.I32("previousRow");
        x.I32("previousCol");
        x.U16("click");
        x.NullableText("r:id");
    });

    static readonly Shape View = new("sheetView", Brt.BeginWsView, Brt.EndWsView, x =>
    {
        x.Flags(2, "windowProtection showFormulas !showGridLines !showRowColHeaders !showZeros rightToLeft tabSelected !showRuler !showOutlineSymbols !defaultGridColor ^!showWhiteSpace -5");
        x.Flags(4, "view/32=normal|pageBreakPreview|pageLayout");
        x.Cell("topLeftCell");
        x.U8("colorId", 64);
        x.Skip(3);
        x.U16("zoomScale", 100);
        x.U16("zoomScaleNormal");
        x.U16("zoomScaleSheetLayoutView");
        x.U16("zoomScalePageLayoutView");
        x.U32("workbookViewId", null);
    }, Pane, Selection, PivotSelection)
    {
        Marked = 0x1002, Mark = "xr2:uid", Complete = Selected,
    };

    /// <summary>A view with a selection, which Excel writes into every one: without one in markup it is the first cell, in the pane that is active.</summary>
    static XElement Selected(XElement view)
    {
        if (view.Elements().Any(e => e.Name.LocalName == "selection"))
            return view;
        var copy = new XElement(view);
        var pane = copy.Elements().FirstOrDefault(e => e.Name.LocalName == "pane");
        var selection = new XElement("selection", pane?.Attribute("activePane") is { } active ? new XAttribute("pane", active.Value) : null);
        if (pane != null)
            pane.AddAfterSelf(selection);
        else
            copy.AddFirst(selection);
        return copy;
    }

    public static readonly Shape Views = new("sheetViews", Brt.BeginWsViews, Brt.EndWsViews, null, View);

    // ----------------------------------------------------------------------------------------------------------------
    // Protection

    /// <summary>What a sheet's protection locks; the record says of most what it allows.</summary>
    static void Locks(Exchange x)
    {
        x.Bool32("sheet");
        x.Bool32("objects", opposite: true);
        x.Bool32("scenarios", opposite: true);
        foreach (var name in (ReadOnlySpan<string>)["formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows"])
            x.Bool32(name, true, opposite: true);
        x.Bool32("selectLockedCells", opposite: true);
        foreach (var name in (ReadOnlySpan<string>)["sort", "autoFilter", "pivotTables"])
            x.Bool32(name, true, opposite: true);
        x.Bool32("selectUnlockedCells", opposite: true);
    }

    /// <summary>A sheet's protection. One with a hash of the newer kind has it in a record before, and no password in this one.</summary>
    public static readonly Shape Protection = new("sheetProtection", Brt.SheetProtection, 0, x =>
    {
        x.Password("password");
        Locks(x);
    });

    public static readonly Shape ProtectionIso = new("sheetProtection", Brt.SheetProtectionIso, 0, x =>
    {
        x.U32("spinCount");
        Locks(x);
        x.Hash("algorithmName", "hashValue", "saltValue");
    });

    /// <summary>Who may edit a range without its password: a security descriptor, as text in markup.</summary>
    static void Descriptor(Exchange x)
    {
        if (x.Writes)
        {
            var text = x.Attribute("securityDescriptor") ?? x.Child("securityDescriptor")?.Value;
            var bytes = text == null ? [] : Xls.SecurityText.Read(text) ?? [];
            x.Records.I32(bytes.Length).Bytes(bytes);
            return;
        }
        if (x.Left < 4)
            return;
        var size = x.I32(null);
        if (size > 0 && Xls.SecurityText.Write(x.Bytes(Math.Min(size, x.Left))) is { } descriptor)
            x.Markup.Attr("securityDescriptor", descriptor);
    }

    static readonly Shape ProtectedRange = new("protectedRange", Brt.RangeProtection, 0, x =>
    {
        x.Password("password");
        x.Areas("sqref");
        x.Text("name");
        Descriptor(x);
    })
    {
        // The newer hash of its password stands before it.
        Before = x =>
        {
            if (x.Attribute("algorithmName") != null)
                ProtectedRangeIso!.Write(x.Records, x.Element, x.Context);
        },
    };

    public static readonly Shape ProtectedRanges = new("protectedRanges", 0, 0, null, ProtectedRange);

    static readonly Shape ProtectedRangeIso = new("protectedRange", Brt.RangeProtectionIso, 0, x =>
    {
        x.U32("spinCount");
        x.Areas("sqref");
        x.Text("name");
        Descriptor(x);
        x.Hash("algorithmName", "hashValue", "saltValue");
    });

    // ----------------------------------------------------------------------------------------------------------------
    // Scenarios, consolidation

    static readonly Shape InputCell = new("inputCells", Brt.Slc, 0, x =>
    {
        x.Cell("r", always: true);
        x.Bool32("deleted");
        x.Bool32("undone");
        x.U16("numFmtId");
        x.Text("val");
    });

    static readonly Shape Scenario = new("scenario", Brt.BeginSct, Brt.EndSct, x =>
    {
        if (x.Writes)
            x.Records.U16(Exchange.Children(x.Element).Count(e => e.Name.LocalName == "inputCells"));
        else
            x.U16("count");
        x.Bool32("locked");
        x.Bool32("hidden");
        x.Text("name");
        x.Text("comment", "");
        x.Text("user", "");
    }, InputCell);

    public static readonly Shape Scenarios = new("scenarios", Brt.BeginScenMan, Brt.EndScenMan, x =>
    {
        x.U16("current");
        x.U16("show");
        if (!x.Writes)
        {
            if (x.Left > 4)
                x.Areas("sqref");
        }
        else if (x.Attribute("sqref") != null)
            x.Areas("sqref");
        else
            x.Records.U32(uint.MaxValue);
    }, Scenario);

    static readonly Shape DataReference = new("dataRef", Brt.DRef, 0, x =>
    {
        if (!x.Writes)
        {
            var named = x.U8(null) != 0;
            x.Skip(1);
            if (named)
                x.Skip(16);
            else
                x.Area("ref");
        }
        else if (x.Attribute("ref") != null)
        {
            x.Records.U16(0);
            x.Area("ref");
        }
        else
            // A name instead of cells, with the numbers the format wants in their place.
            x.Records.U16(1).I32(Grid.Rows).I32(Grid.Rows).I32(Grid.Columns).I32(Grid.Columns);
        x.Text("name", "");
        x.Text("sheet", "");
        x.Text("r:id", "");
    });

    static readonly Shape DataReferences = new("dataRefs", Brt.BeginDRefs, Brt.EndDRefs, x => x.Count("dataRef"), DataReference);

    public static readonly Shape Consolidation = new("dataConsolidate", Brt.BeginDCon, Brt.EndDCon, x =>
    {
        x.Flags(1, "function/8,8=average|count|countNums|max|min|product|stdDev|stdDevp|sum|var|varp");
        x.Flags(1, "leftLabels topLabels link -5");
    }, DataReferences);

    // ----------------------------------------------------------------------------------------------------------------
    // Filters and sorting

    const string Calendars = "calendarType/32=none|gregorian|gregorianUs|japan|taiwan|korea|hijri|thai|hebrew|gregorianMeFrench|gregorianArabic|gregorianXlitEnglish|gregorianXlitFrench";

    static readonly Shape FilterValue = new("filter", Brt.Filter, 0, x => x.Text("val"));

    static readonly Shape FilterDate = new("dateGroupItem", Brt.AFilterDateGroupItem, 0, x =>
    {
        x.U16("year");
        x.U16("month", 1);
        x.U32("day", 1);
        x.U16("hour");
        x.U16("minute");
        x.U16("second");
        x.Skip(6);
        x.Flags(4, "dateTimeGrouping/32,*=year|month|day|hour|minute|second");
    });

    static readonly Shape Values = new("filters", Brt.BeginFilters, Brt.EndFilters, x =>
    {
        x.Bool32("blank");
        x.Flags(4, Calendars);
    }, FilterValue, FilterDate);

    static readonly string[] Signs = ["", "lessThan", "equal", "lessThanOrEqual", "greaterThan", "notEqual", "greaterThanOrEqual"];

    /// <summary>A comparison of a filter: with a number, a truth, a text, or whether there is anything at all.</summary>
    static void Compared(Exchange x)
    {
        var sign = Math.Max(1, Array.IndexOf(Signs, x.Attribute("operator") ?? "equal"));
        var value = x.Attribute("val") ?? "";
        if (value.Length == 0 || value == " " && sign == 5)
            x.Records.U8(value.Length == 0 ? 0x0C : 0x0E).U8(sign).Zeros(8);
        else if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number))
            x.Records.U8(4).U8(sign).F64(number);
        else
            x.Records.U8(6).U8(sign).Zeros(8).Text(XString.Decode(value));
    }

    static readonly Shape Comparison = new("customFilter", Brt.CustomFilter, 0, Compared);

    static readonly Shape Comparisons = new("customFilters", Brt.BeginCustomFilters, Brt.EndCustomFilters, x => x.Bool32("and"), Comparison);

    static readonly Shape Top = new("top10", Brt.Top10Filter, 0, x =>
    {
        x.Put(1, Exchange.Gather(x.Element, "!top percent - +5") | (x.Attribute("filterVal") != null ? 4u : 0));
        x.F64("val");
        x.F64("filterVal");
    });

    static readonly Shape Moving = new("dynamicFilter", Brt.DynamicFilter, 0, x =>
    {
        x.Records.I32(Math.Max(0, Array.IndexOf(SheetPart.DynamicFilters, x.Attribute("type") ?? "null"))).U8(x.Attribute("val") != null ? 1 : 0);
        x.F64("val");
        x.F64("maxVal");
    });

    static readonly Shape Colored = new("colorFilter", Brt.ColorFilter, 0, x =>
    {
        x.U32("dxfId");
        x.Bool32("cellColor", true);
    });

    static readonly Shape Iconed = new("iconFilter", Brt.IconFilter, 0, x =>
    {
        x.Flags(4, "iconSet/32" + SheetPart.IconValues);
        x.I32("iconId", -1);
    });

    static readonly Shape FilterColumn = new("filterColumn", Brt.BeginFilterColumn, Brt.EndFilterColumn, x =>
    {
        x.U32("colId", null);
        x.Flags(2, "hiddenButton ^!showButton -14");
    }, Values, Comparisons, Top, Moving, Colored, Iconed);

    static readonly Shape SortCondition = new("sortCondition", Brt.BeginSortCond, Brt.EndSortCond, x =>
    {
        x.Flags(2, "descending sortBy/4=value|cellColor|fontColor|icon -11");
        x.Area("ref");
        switch (x.Attribute("sortBy"))
        {
            case "cellColor" or "fontColor":
                x.U32("dxfId");
                x.Skip(4);
                break;
            case "icon":
                x.Flags(4, "iconSet/32" + SheetPart.IconValues);
                x.I32("iconId", -1);
                break;
            default:
                x.Skip(8);
                break;
        }
        x.NullableText("customList");
    });

    public static readonly Shape SortState = new("sortState", Brt.BeginSortState, Brt.EndSortState, x =>
    {
        x.Flags(2, "columnSort caseSensitive sortMethod/1=|stroke -13");
        x.Area("ref");
    }, SortCondition);

    /// <summary>The filter of a sheet or a table; that of a sheet holds how its rows are sorted.</summary>
    public static readonly Shape Filter = new("autoFilter", Brt.BeginAFilter, Brt.EndAFilter, x => x.Area("ref"), FilterColumn, SortState) { Marked = 0x1000 };

    /// <summary>The filter of a table, which has its sorting behind it.</summary>
    public static readonly Shape TableFilter = new("autoFilter", Brt.BeginAFilter, Brt.EndAFilter, x => x.Area("ref"), FilterColumn) { Marked = 0x1000 };

    // ----------------------------------------------------------------------------------------------------------------
    // Merged cells, links, small things

    public static readonly Shape MergedCells = new("mergeCells", Brt.BeginMergeCells, Brt.EndMergeCells, x => x.Count("mergeCell"), new Shape("mergeCell", Brt.MergeCell, 0, x => x.Area("ref")));

    public static readonly Shape Phonetic = new("phoneticPr", Brt.PhoneticInfo, 0, x =>
    {
        x.U16("fontId", null);
        x.Flags(4, "type/32,1=halfwidthKatakana|fullwidthKatakana|Hiragana|noConversion");
        x.Flags(4, "alignment/32,1=noControl|left|center|distributed");
    });

    static readonly Shape Link = new("hyperlink", Brt.HLink, 0, x =>
    {
        x.Area("ref");
        x.Text("r:id", "");
        x.Text("location", "");
        x.Text("tooltip", "");
        x.Text("display", "");
    }) { Marked = 0x1000 };

    public static readonly Shape Links = new("hyperlinks", 0, 0, null, Link);

    public static readonly Shape FullCalculation = new("sheetCalcPr", Brt.SheetCalcProp, 0, x => x.Flags(1, "fullCalcOnLoad"));

    public static readonly Shape Watches = new("cellWatches", Brt.BeginCellWatches, Brt.EndCellWatches, null, new Shape("cellWatch", Brt.CellWatch, 0, x => x.Cell("r", always: true)));

    internal const string Ignored = "evalError emptyCellReference numberStoredAsText formulaRange formula twoDigitTextYear unlockedFormula listDataValidation calculatedColumn -23";

    public static readonly Shape IgnoredErrors = new("ignoredErrors", Brt.BeginCellIgnoreECs, Brt.EndCellIgnoreECs, null, new Shape("ignoredError", Brt.CellIgnoreEC, 0, x =>
    {
        x.Flags(4, Ignored);
        x.Areas("sqref");
    }));

    // ----------------------------------------------------------------------------------------------------------------
    // Printing

    public static readonly Shape PrintOptions = new("printOptions", Brt.PrintOptions, 0, x => x.Flags(2, "horizontalCentered verticalCentered headings gridLines !gridLinesSet -11"));

    public static readonly Shape Margins = new("pageMargins", Brt.Margins, 0, x =>
    {
        x.F64("left", 0.7);
        x.F64("right", 0.7);
        x.F64("top", 0.75);
        x.F64("bottom", 0.75);
        x.F64("header", 0.3);
        x.F64("footer", 0.3);
    });

    public static readonly Shape PageSetup = new("pageSetup", Brt.PageSetup, 0, x =>
    {
        x.U32("paperSize", 1);
        x.U32("scale", 100);
        x.U32("horizontalDpi", 600);
        x.U32("verticalDpi", 600);
        x.U32("copies", 1);
        x.I32("firstPageNumber", 1);
        x.U32("fitToWidth", 1);
        x.U32("fitToHeight", 1);
        var notes = x.Attribute("cellComments");
        x.Put(2, Exchange.Gather(x.Element, "pageOrder/1=downThenOver|overThenDown orientation/1=portrait|landscape ^!usePrinterDefaults blackAndWhite draft -2 useFirstPageNumber - errors/2=displayed|blank|dash|NA -5")
            | (notes is "asDisplayed" or "atEnd" ? 0x20u : 0) | (notes == "atEnd" ? 0x100u : 0) | (x.Attribute("orientation") is "portrait" or "landscape" ? 0u : 0x40));
        x.NullableText("r:id");
    });

    static readonly string[] Banners = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"];

    public static readonly Shape HeaderFooter = new("headerFooter", Brt.BeginHeaderFooter, Brt.EndHeaderFooter, x =>
    {
        x.Flags(2, "differentOddEven differentFirst !scaleWithDoc !alignWithMargins -12");
        foreach (var name in Banners)
        {
            if (x.Writes)
                x.Records.NullableText(x.Child(name) is { } text ? XString.Decode(text.Value) : null);
            else if (x.Left >= 4 && x.NullableText(null) is { Length: > 0 } read)
                x.Later(markup => markup.TextElement(name, read));
        }
    });

    static Shape Breaks(string element, int begin, int end) => new(element, begin, end, x =>
    {
        x.Count("brk");
        if (x.Writes)
            x.Records.I32(Exchange.Children(x.Element).Count(e => (string?)e.Attribute("man") is { } manual && Exchange.Truth(manual)));
        else
            x.I32("manualBreakCount", null);
    }, new Shape("brk", Brt.Brk, 0, x =>
    {
        x.U32("id");
        x.U32("min");
        x.U32("max");
        x.Bool32("man");
        x.Bool32("pt");
    }));

    public static readonly Shape RowBreaks = Breaks("rowBreaks", Brt.BeginRwBrk, Brt.EndRwBrk), ColumnBreaks = Breaks("colBreaks", Brt.BeginColBrk, Brt.EndColBrk);

    // ----------------------------------------------------------------------------------------------------------------
    // Custom views

    /// <summary>What a workbook's view of a user keeps of a sheet.</summary>
    static readonly Shape CustomView = new("customSheetView", Brt.BeginUserShView, Brt.EndUserShView, x =>
    {
        x.Guid("guid");
        x.Records.I32(x.Context.SheetId);
        x.U32("scale", 100);
        x.U32("colorId", 64);
        var options = Exchange.Gather(x.Child("printOptions"), "-6 horizontalCentered verticalCentered headings gridLines");
        var splits = x.Child("pane");
        var view = x.Attribute("view");
        x.Put(4, Exchange.Gather(x.Element, "showPageBreaks showFormulas !showGridLines !showRowCol !outlineSymbols !zeroValues -4 fitToPage printArea - filter showAutoFilter -4 hiddenRows - hiddenColumns state/2=visible|hidden|veryHidden - filterUnique -3 !showRuler -2")
            | options | (view == "pageBreakPreview" ? 1u << 26 : 0) | (view == "pageLayout" ? 1u << 27 : 0)
            | ((string?)splits?.Attribute("ySplit") is not (null or "0") ? 1u << 17 : 0) | ((string?)splits?.Attribute("xSplit") is not (null or "0") ? 1u << 18 : 0));
        var corner = x.Attribute("topLeftCell") is { } text && CellRef.TryParse(text, out var cell) ? cell : default;
        Exchange.Put(x.Records, new RangeRef(corner.Row, corner.Column, corner.Row, corner.Column));
    }, Pane, Selection, RowBreaks, ColumnBreaks, Margins, PrintOptions, PageSetup, HeaderFooter, TableFilter)
    {
        Complete = view =>
        {
            // Excel writes how the sheet is printed into each of these views, too.
            var copy = new XElement(Selected(view));
            if (copy.Elements().Any(e => e.Name.LocalName == "printOptions"))
                return copy;
            var options = new XElement("printOptions");
            if (copy.Elements().LastOrDefault(e => e.Name.LocalName is "pane" or "selection" or "rowBreaks" or "colBreaks" or "pageMargins") is { } before)
                before.AddAfterSelf(options);
            else
                copy.AddFirst(options);
            return copy;
        },
    };

    public static readonly Shape CustomViews = new("customSheetViews", Brt.BeginUserShViews, Brt.EndUserShViews, null, CustomView);

    // ----------------------------------------------------------------------------------------------------------------
    // Other parts

    public static readonly Shape Drawing = Related("drawing", Brt.Drawing), LegacyDrawing = Related("legacyDrawing", Brt.LegacyDrawing), LegacyDrawingHF = Related("legacyDrawingHF", Brt.LegacyDrawingHF),
        Picture = Related("picture", Brt.BkHim);

    public static readonly Shape TableParts = new("tableParts", Brt.BeginListParts, Brt.EndListParts, x => x.Count("tablePart"), Related("tablePart", Brt.ListPart));

    /// <summary>The binary parts programs keep with the sheet under names.</summary>
    public static readonly Shape CustomProperties = new("customProperties", 0, 0, null, new Shape("customPr", Brt.BigName, 0, x =>
    {
        x.Text("name");
        x.Text("r:id");
    }));

    public static readonly Shape Objects = new("oleObjects", Brt.BeginOleObjects, Brt.EndOleObjects, null, new Shape("oleObject", Brt.OleObject, 0, x =>
    {
        x.Records.I32(x.Attribute("dvAspect") == "DVASPECT_ICON" ? 4 : 1).I32(x.Attribute("oleUpdate") switch { "OLEUPDATE_ALWAYS" => 1, "OLEUPDATE_ONCALL" => 3, _ => 0 });
        x.U32("shapeId", null);
        var link = x.Attribute("link");
        x.Records.U16((link != null ? 1 : 0) | (x.Truth("autoLoad", false) ? 2 : 0));
        x.Text("progId", "");
        if (link != null)
            x.Context.Put(x.Records, XString.Decode(link), TokenPlace.Name, 0, 0);
        x.Text("r:id", "");
    }));

    /// <summary>Form controls and ActiveX controls.</summary>
    public static readonly Shape Controls = new("controls", Brt.BeginActiveXControls, Brt.EndActiveXControls, null, new Shape("control", Brt.ActiveX, 0, x =>
    {
        x.U32("shapeId", null);
        x.Text("r:id", "");
        x.Text("name", "");
    }));

    const string Published = "sheet|printArea|autoFilter|range|chart|pivotTable|query|label";

    public static readonly Shape WebItems = new("webPublishItems", Brt.BeginWebPubItems, Brt.EndWebPubItems, x => x.Count("webPublishItem"), new Shape("webPublishItem", Brt.BeginWebPubItem, Brt.EndWebPubItem, x =>
    {
        // The kinds of content are numbered from one, with a gap at none of them but the workbook's own, which a sheet has not.
        var kind = Array.IndexOf(Published.Split('|'), x.Attribute("sourceType") ?? "sheet") + 1;
        x.Records.U8(kind).U16((x.Truth("autoRepublish", false) ? 2 : 0)).U16(0);
        x.U32("id", null);
        if (kind == 4 && x.Attribute("sourceRef") != null)
            x.Area("sourceRef");
        else
            x.Records.I32(Grid.Rows).I32(Grid.Rows).I32(Grid.Columns).I32(Grid.Columns);
        var (name, title) = (x.Attribute("sourceObject"), x.Attribute("title"));
        x.Records.U8(5 | (name != null && kind >= 5 ? 2 : 0) | (title != null ? 8 : 0));
        x.Text("divId");
        if (name != null && kind >= 5)
            x.Text("sourceObject");
        x.Text("destinationFile");
        if (title != null)
            x.Text("title");
    }));

    // ----------------------------------------------------------------------------------------------------------------
    // What newer versions added

    static Shape NewLink(string element, int begin, int end) => new(element, begin, end, x =>
    {
        if (x.Writes)
            x.PutHeader(relationship: x.Attribute("r:id") ?? "");
        else
            x.Markup.Attr("r:id", x.ReadHeader().Relationship);
    });

    static readonly Shape NewProtectedRange = new("x14:protectedRange", Brt.RangeProtection14, 0, x =>
    {
        if (x.Writes)
            x.PutHeader(areas: Exchange.Listed(x.Child("sqref")?.Value));
        else if (x.ReadHeader().Areas is { } areas)
            x.Later(markup => markup.TextElement("xm:sqref", areas));
        x.Password("password");
        x.Text("name");
        Descriptor(x);
    })
    {
        Before = x =>
        {
            if (x.Attribute("algorithmName") == null)
                return;
            x.Records.Begin(Brt.RangeProtectionIso14);
            var iso = new Exchange(x.Records, x.Element, x.Context);
            iso.PutHeader(areas: Exchange.Listed(x.Child("sqref")?.Value));
            iso.U32("spinCount");
            iso.Text("name");
            Descriptor(iso);
            iso.Hash("algorithmName", "hashValue", "saltValue");
            x.Records.End();
        },
    };

    static readonly Shape NewIgnoredError = new("x14:ignoredError", Brt.CellIgnoreEC14, 0, x =>
    {
        if (x.Writes)
            x.PutHeader(areas: Exchange.Listed(x.Child("sqref")?.Value));
        else if (x.ReadHeader().Areas is { } areas)
            x.Later(markup => markup.TextElement("xm:sqref", areas));
        x.Flags(4, Ignored);
    });

    static readonly Shape WebExtension = new("x15:webExtension", Brt.WebExtension, 0, x =>
    {
        if (x.Writes)
            x.PutHeader(formulas: x.Child("f")?.Value is { Length: > 0 } range ? [(XString.Decode(range), TokenPlace.Name)] : null);
        else if (x.ReadHeader().Formulas is [var formula, ..])
        {
            var text = x.Context.Read(formula.Tokens, formula.Extra, TokenPlace.Name, 0, 0);
            x.Later(markup => markup.TextElement("xm:f", text));
        }
        x.Text("appRef");
    });

    /// <summary>The extensions of a sheet, in the order of the format.</summary>
    public static readonly Shape Extensions = new("worksheet", 0, 0, null,
        RuleShapes.NewFormattings, RuleShapes.NewValidations, RuleShapes.Sparklines,
        new Shape("x14:slicerList", Brt.BeginSlicersEx, Brt.EndSlicersEx, null, NewLink("x14:slicer", Brt.BeginSlicerEx, Brt.EndSlicerEx)).Of(0xE02, "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"),
        new Shape("x14:protectedRanges", 0, 0, null, NewProtectedRange).Of(0xE02, "{FC87AEE6-9EDD-4A0A-B7FB-166176984837}"),
        new Shape("x14:ignoredErrors", Brt.BeginCellIgnoreECs14, Brt.EndCellIgnoreECs14, null, NewIgnoredError).Of(0xE02, "{01252117-D84E-4E92-8308-4BE1C098FCBB}"),
        new Shape("x15:webExtensions", Brt.BeginWebExtensions, Brt.EndWebExtensions, null, WebExtension).Of(0xF03, "{F7C9EE02-42E1-4005-9D12-6889AFFD525C}"),
        new Shape("x14:slicerList", Brt.BeginSlicersEx, Brt.EndSlicersEx, null, NewLink("x14:slicer", Brt.BeginSlicerEx, Brt.EndSlicerEx)).Of(0xF03, "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}"),
        new Shape("x15:timelineRefs", Brt.BeginTimelinesEx, Brt.EndTimelinesEx, null, NewLink("x15:timelineRef", Brt.BeginTimelineEx, Brt.EndTimelineEx)).Of(0xF03, "{7E03D99C-DC04-49d9-9315-930204A7B6E9}"));
}
