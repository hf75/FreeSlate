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

    // The flags of a sheet come from three elements, and what kind of sheet it is.
    const string Flags = "-3 !published -8 syncHorizontal syncVertical transitionEvaluation transitionEntry filterMode !enableFormatConditionsCalculation",
        OutlineFlags = "-5 applyStyles !summaryBelow !summaryRight -2 !showOutlineSymbols", PageFlags = "!autoPageBreaks -7 fitToPage";

    public static readonly Shape Properties = new("sheetPr", Brt.WsProp, 0, x =>
    {
        if (x.Writes)
        {
            x.Put(3, Exchange.Gather(x.Child("pageSetUpPr"), PageFlags) | Exchange.Gather(x.Child("outlinePr"), OutlineFlags) | Exchange.Gather(x.Element, Flags) | (x.Context.Dialog ? 0x10u : 0));
            x.Color("tabColor", Exchange.NoColor);
            if (x.Attribute("syncRef") is { } sync && CellRef.TryParse(sync, out var cell))
                x.Records.I32(cell.Row).I32(cell.Column);
            else
                x.Records.I32(-1).I32(-1);
            x.Text("codeName");
            return;
        }
        var flags = x.Bits(3);
        Exchange.Say(x.Markup, flags, Flags);
        x.Color("tabColor", Exchange.NoColor);
        var (row, column) = (x.I32(null), x.I32(null));
        if ((flags & 0x3000) != 0 && row >= 0 && column >= 0)
            x.Markup.Attr("syncRef", Exchange.Place(row, column).ToString());
        if (x.More(4))
            x.Text("codeName", "");
        x.Later(markup =>
        {
            foreach (var (element, fields) in (ReadOnlySpan<(string, string)>)[("outlinePr", OutlineFlags), ("pageSetUpPr", PageFlags)])
            {
                markup.Start(element, quiet: true);
                Exchange.Say(markup, flags, fields);
                markup.End();
            }
        });
    })
    { Quiet = true };

    static void SelectionFields(Exchange x)
    {
        x.Flags(4, "pane" + PaneNames);
        x.Cell("activeCell");
        x.I32("activeCellId");
        if (!x.Writes)
            x.Markup.Attr("sqref", x.ReadAreas().Text is var areas && areas == "A1" ? null : areas);
        else if (Exchange.Listed(x.Attribute("sqref")).Count == 0)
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

    static readonly Shape Selection = new("selection", Brt.Sel, 0, SelectionFields) { Quiet = true };

    /// <summary>A selection inside a report, by the lines and fields it covers.</summary>
    static readonly Shape PivotSelection = new("pivotSelection", Brt.BeginSxSelect, Brt.EndSxSelect, x =>
    {
        x.Flags(4, "pane" + PaneNames);
        x.Flags(1, "label data showHeader extendable -4");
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
    }, PivotAreas.Area);

    /// <summary>
    /// Whether a view shows the icons of data types beside the texts of entities. Excel writes the one byte alone, without
    /// the four bytes the specification has before it (measured).
    /// </summary>
    static readonly Shape Icons = new Shape("xlsdti:showDataTypeIcons", Brt.ShowDataTypeIcons, 0, x => x.U8("visible", 1)).Of(0x20045, "{77bfe23e-c014-4d31-8a63-9c772dbf06b6}");

    static readonly Shape View = new("sheetView", Brt.BeginWsView, Brt.EndWsView, x =>
    {
        x.Flags(2, "windowProtection showFormulas !showGridLines !showRowColHeaders !showZeros rightToLeft tabSelected !showRuler !showOutlineSymbols !defaultGridColor ^!showWhiteSpace -5");
        x.Flags(4, "view/32=normal|pageBreakPreview|pageLayout");
        x.Cell("topLeftCell");
        x.U8("colorId", 64);
        x.Skip(3);
        // A view of pages has its zoom as the one that is shown and as its own, one of page breaks where it is not 100 (measured).
        var zoom = x.U16("zoomScale", 100);
        x.U16("zoomScaleNormal");
        x.U16("zoomScaleSheetLayoutView", x.Attribute("view") == "pageBreakPreview" && zoom != 100 ? zoom : 0);
        x.U16("zoomScalePageLayoutView", x.Attribute("view") == "pageLayout" ? zoom : 0);
        x.U32("workbookViewId", null);
    }, Pane, Selection, PivotSelection, Icons)
    {
        Marked = 0x1002, Mark = "xr2:uid", Complete = Selected,
    };

    /// <summary>
    /// A view with a selection, which Excel writes into every one: without one in markup it is the first cell, in the
    /// pane that is active. Of a window that is divided markup leaves out the selection of the first pane where that is
    /// the first cell, too.
    /// </summary>
    static XElement Selected(XElement view)
    {
        var selections = view.Elements().Where(e => e.Name.LocalName == "selection").ToList();
        var divided = view.Elements().Any(e => e.Name.LocalName == "pane");
        if (selections.Count > 0 && (!divided || selections.Any(s => (string?)s.Attribute("pane") is null or "topLeft")))
            return view;
        var copy = new XElement(view);
        var pane = copy.Elements().FirstOrDefault(e => e.Name.LocalName == "pane");
        var selection = new XElement("selection", selections.Count == 0 && pane?.Attribute("activePane") is { } active ? new XAttribute("pane", active.Value) : null);
        if (pane != null)
            pane.AddAfterSelf(selection);
        else
            copy.AddFirst(selection);
        return copy;
    }

    public static readonly Shape Views = new("sheetViews", Brt.BeginWsViews, Brt.EndWsViews, null, View);

    // ----------------------------------------------------------------------------------------------------------------
    // Protection

    /// <summary>What the record of a hash of the newer kind adds to the element whose own record follows it.</summary>
    internal static readonly string[] Secret = ["algorithmName", "hashValue", "saltValue", "spinCount"];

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

    /// <summary>
    /// A sheet's protection, which every sheet has in its records and markup only where it says something. One with a
    /// hash of the newer kind has it in a record before, and no password in this one.
    /// </summary>
    public static readonly Shape Protection = new("sheetProtection", Brt.SheetProtection, 0, x =>
    {
        x.Password("password");
        Locks(x);
    })
    { Quiet = true };

    public static readonly Shape ProtectionIso = new("", Brt.SheetProtectionIso, 0, x =>
    {
        x.U32("spinCount");
        Locks(x);
        x.Hash("algorithmName", "hashValue", "saltValue");
    })
    { Ahead = Secret };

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

    static readonly Shape ProtectedRangeIso = new("", Brt.RangeProtectionIso, 0, x =>
    {
        x.U32("spinCount");
        x.Areas("sqref");
        x.Text("name");
        Descriptor(x);
        x.Hash("algorithmName", "hashValue", "saltValue");
    })
    { Ahead = Secret };

    public static readonly Shape ProtectedRanges = new("protectedRanges", 0, 0, null, ProtectedRangeIso, ProtectedRange);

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
        x.NullableText("comment");
        x.Text("user", "");
    }, InputCell);

    public static readonly Shape Scenarios = new("scenarios", Brt.BeginScenMan, Brt.EndScenMan, x =>
    {
        x.U16("current", 0xFFFF);
        x.U16("show", 0xFFFF);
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
        if (!x.Writes)
        {
            // Excel writes leftLabels into an .xlsx and reads startLabels: both stand there, as in what the engine writes itself.
            var bits = x.U8(null);
            foreach (var (name, bit) in ((string, int)[])[("startLabels", 1), ("leftLabels", 1), ("topLabels", 2), ("link", 4)])
            {
                if ((bits & bit) != 0)
                    x.Markup.Attr(name, 1);
            }
            return;
        }
        x.Records.U8((x.Truth("leftLabels", false) || x.Truth("startLabels", false) ? 1 : 0) | (x.Truth("topLabels", false) ? 2 : 0) | (x.Truth("link", false) ? 4 : 0));
    }, DataReferences);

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

    const string ignored = "evalError emptyCellReference numberStoredAsText formulaRange formula twoDigitTextYear unlockedFormula listDataValidation calculatedColumn";

    /// <summary>The checks a range is spared, the newest (a format that misleads) in a namespace of its own that Excel declares where it stands.</summary>
    static void Ignored(Exchange x)
    {
        if (x.Writes)
        {
            x.Flags(4, ignored + " x16r3:misleadingFormat -22");
            return;
        }
        var bits = x.U32(null);
        foreach (var (at, name) in ignored.Split(' ').Index())
        {
            if ((bits >> at & 1) != 0)
                x.Markup.Attr(name, 1);
        }
        if ((bits & 0x200) != 0)
            x.Markup.Attr("xmlns:x16r3", Exchange.Namespace("x16r3")).Attr("x16r3:misleadingFormat", 1);
    }

    public static readonly Shape IgnoredErrors = new("ignoredErrors", Brt.BeginCellIgnoreECs, Brt.EndCellIgnoreECs, null, new Shape("ignoredError", Brt.CellIgnoreEC, 0, x =>
    {
        Ignored(x);
        x.Areas("sqref");
    }));

    // ----------------------------------------------------------------------------------------------------------------
    // Printing

    public static readonly Shape PrintOptions = new("printOptions", Brt.PrintOptions, 0, x => x.Flags(2, "horizontalCentered verticalCentered headings gridLines !gridLinesSet -11")) { Quiet = true };

    public static readonly Shape Margins = new("pageMargins", Brt.Margins, 0, x =>
    {
        x.Margin("left", 0.7);
        x.Margin("right", 0.7);
        x.Margin("top", 0.75);
        x.Margin("bottom", 0.75);
        x.Margin("header", 0.3);
        x.Margin("footer", 0.3);
    });

    const string PageSetupFlags = "pageOrder/1=downThenOver|overThenDown - ^!usePrinterDefaults blackAndWhite draft -2 useFirstPageNumber - errors/2=displayed|blank|dash|NA -5";

    public static readonly Shape PageSetup = new("pageSetup", Brt.PageSetup, 0, x =>
    {
        x.U32("paperSize", 1);
        x.U32("scale", 100);
        x.U32("horizontalDpi", 600);
        x.U32("verticalDpi", 600);
        x.U32("copies", 1);
        x.U32("firstPageNumber", 1);
        x.U32("fitToWidth", 1);
        x.U32("fitToHeight", 1);
        // How the page stands is said by two bits: whether it is known, and whether it lies.
        if (x.Writes)
        {
            var (notes, stands) = (x.Attribute("cellComments"), x.Attribute("orientation"));
            x.Put(2, Exchange.Gather(x.Element, PageSetupFlags) | (stands switch { "portrait" => 0u, "landscape" => 2u, _ => 0x40 }) | (notes switch { "asDisplayed" => 0x20u, "atEnd" => 0x120u, _ => 0 }));
        }
        else
        {
            var flags = x.Flags(2, PageSetupFlags);
            x.Markup.Attr("orientation", (flags & 0x40) != 0 ? null : (flags & 2) != 0 ? "landscape" : "portrait")
                .Attr("cellComments", (flags & 0x20) == 0 ? null : (flags & 0x100) != 0 ? "atEnd" : "asDisplayed");
        }
        if (x.More(4))
            x.NullableText("r:id");
    })
    { Quiet = true };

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

    const string CustomFlags = "showPageBreaks showFormulas !showGridLines !showRowCol !outlineSymbols !zeroValues -4 fitToPage printArea - filter showAutoFilter -4 hiddenRows - hiddenColumns state/2=visible|hidden|veryHidden - "
        + "filterUnique -3 !showRuler -2";

    /// <summary>What a workbook's view of a user keeps of a sheet.</summary>
    static readonly Shape CustomView = new("customSheetView", Brt.BeginUserShView, Brt.EndUserShView, x =>
    {
        x.Guid("guid");
        if (x.Writes)
            x.Records.I32(x.Context.SheetId);
        else
            x.Skip(4);
        x.U32("scale", 100);
        x.U32("colorId", 64);
        if (!x.Writes)
        {
            var flags = x.Flags(4, CustomFlags);
            x.Markup.Attr("view", (flags & 1u << 26) != 0 ? "pageBreakPreview" : (flags & 1u << 27) != 0 ? "pageLayout" : null);
            var first = x.Area(null);
            if (first.Row > 0 || first.Column > 0)
                x.Markup.Attr("topLeftCell", Exchange.Place(first.Row, first.Column).ToString());
            return;
        }
        var options = Exchange.Gather(x.Child("printOptions"), "-6 horizontalCentered verticalCentered headings gridLines");
        var splits = x.Child("pane");
        var view = x.Attribute("view");
        x.Put(4, Exchange.Gather(x.Element, CustomFlags)
            | options | (view == "pageBreakPreview" ? 1u << 26 : 0) | (view == "pageLayout" ? 1u << 27 : 0)
            // Measured: the first of the two bits is that of the columns.
            | ((string?)splits?.Attribute("xSplit") is not (null or "0") ? 1u << 17 : 0) | ((string?)splits?.Attribute("ySplit") is not (null or "0") ? 1u << 18 : 0));
        var corner = x.Attribute("topLeftCell") is { } text && CellRef.TryParse(text, out var cell) ? cell : default;
        Exchange.Put(x.Records, new RangeRef(corner.Row, corner.Column, corner.Row, corner.Column));
    }, Pane, Selection, RowBreaks, ColumnBreaks, Margins, PrintOptions, PageSetup, HeaderFooter, FilterShapes.TableFilter)
    {
        Complete = view =>
        {
            // Excel writes how the sheet is printed into each of these views, too; the selections stay as they are given.
            var copy = new XElement(view);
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
        if (!x.Writes)
        {
            var (aspect, updates) = (x.I32(null), x.I32(null));
            x.Markup.Attr("dvAspect", aspect == 4 ? "DVASPECT_ICON" : null).Attr("oleUpdate", updates switch { 1 => "OLEUPDATE_ALWAYS", 3 => "OLEUPDATE_ONCALL", _ => null });
            x.U32("shapeId", null);
            var linked = (x.Flags(2, "- autoLoad -14") & 1) != 0;
            x.Text("progId", "");
            if (linked)
                x.Formula("@link", TokenPlace.Name, 0, 0);
            x.Text("r:id", "");
            return;
        }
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

    static readonly string[] Published = ["", "sheet", "printArea", "autoFilter", "range", "chart", "pivotTable", "query", "label"];

    /// <summary>What is published of a workbook or a sheet as a web page. The kinds of a sheet's content are numbered from one; the workbook's own has zero.</summary>
    static Shape WebItem(string element, bool sheet) => new(element, Brt.BeginWebPubItem, Brt.EndWebPubItem, x =>
    {
        if (!x.Writes)
        {
            var read = x.U8(null);
            if (sheet)
                x.Markup.Attr("sourceType", Published[read is > 0 and < 9 ? read : 1]);
            x.Flags(2, "- autoRepublish -14");
            x.Skip(2);
            x.U32("id", null);
            if (read == 4)
                x.Area("sourceRef");
            else
                x.Skip(16);
            var there = x.U8(null);
            x.Text("divId");
            if ((there & 2) != 0)
                x.Text("sourceObject");
            x.Text("destinationFile");
            if ((there & 8) != 0)
                x.Text("title");
            return;
        }
        var kind = sheet ? Math.Max(1, Array.IndexOf(Published, x.Attribute("sourceType") ?? "sheet")) : 0;
        x.Records.U8(kind).U16(x.Truth("autoRepublish", false) ? 2 : 0).U16(0);
        x.U32("id", null);
        if (kind == 4 && x.Attribute("sourceRef") != null)
            x.Area("sourceRef");
        else
            x.Records.I32(Grid.Rows).I32(Grid.Rows).I32(Grid.Columns).I32(Grid.Columns);
        var (name, title) = (x.Attribute("sourceObject"), x.Attribute("title"));
        var named = name != null && kind is 0 or >= 5;
        x.Records.U8(5 | (named ? 2 : 0) | (title != null ? 8 : 0));
        x.Text("divId");
        if (named)
            x.Text("sourceObject");
        x.Text("destinationFile");
        if (title != null)
            x.Text("title");
    });

    public static readonly Shape WebItems = new("webPublishItems", Brt.BeginWebPubItems, Brt.EndWebPubItems, x => x.Count("webPublishItem"), WebItem("webPublishItem", sheet: true)),
        WebObjects = new("webPublishObjects", Brt.BeginWebPubItems, Brt.EndWebPubItems, x => x.Count("webPublishObject"), WebItem("webPublishObject", sheet: false));

    // ----------------------------------------------------------------------------------------------------------------
    // What newer versions added

    static Shape NewLink(string element, int begin, int end) => new(element, begin, end, x =>
    {
        if (x.Writes)
            x.PutHeader(relationship: x.Attribute("r:id") ?? "");
        else
            x.Markup.Attr("r:id", x.ReadHeader().Relationship);
    });

    /// <summary>The cells an element is for, which stand in the header of its record and in an element in markup.</summary>
    static void Cells(Exchange x)
    {
        if (x.Writes)
        {
            x.PutHeader(areas: Exchange.Listed(x.Child("sqref")?.Value));
            return;
        }
        if (x.ReadHeader().Areas is not { } areas)
            return;
        x.Markup.Attr("xmlns:xm", Exchange.Namespace("xm"));
        x.Later(markup => markup.TextElement("xm:sqref", areas));
    }

    static readonly Shape NewProtectedRangeIso = new("", Brt.RangeProtectionIso14, 0, x =>
    {
        Cells(x);
        x.U32("spinCount");
        x.Text("name");
        Descriptor(x);
        x.Hash("algorithmName", "hashValue", "saltValue");
    })
    { Ahead = Secret };

    static readonly Shape NewProtectedRange = new("x14:protectedRange", Brt.RangeProtection14, 0, x =>
    {
        Cells(x);
        x.Password("password");
        x.Text("name");
        Descriptor(x);
    })
    {
        Before = x =>
        {
            if (x.Attribute("algorithmName") != null)
                NewProtectedRangeIso.Write(x.Records, x.Element, x.Context);
        },
    };

    static readonly Shape NewIgnoredError = new("x14:ignoredError", Brt.CellIgnoreEC14, 0, x =>
    {
        Cells(x);
        Ignored(x);
    });

    static readonly Shape WebExtension = new("x15:webExtension", Brt.WebExtension, 0, x =>
    {
        if (x.Writes)
            x.PutHeader(formulas: x.Child("f")?.Value is { Length: > 0 } range ? [(XString.Decode(range), TokenPlace.Name)] : null);
        else if (x.ReadHeader().Formulas is [var formula, ..])
        {
            var text = x.Context.Read(formula.Tokens, formula.Extra, TokenPlace.Name, 0, 0);
            x.Markup.Attr("xmlns:xm", Exchange.Namespace("xm"));
            x.Later(markup => markup.Formula("xm:f", text));
        }
        x.Text("appRef");
    });

    /// <summary>The extensions of a sheet, in the order of the format.</summary>
    public static readonly Shape Extensions = new("worksheet", 0, 0, null,
        RuleShapes.NewFormattings, RuleShapes.NewValidations, RuleShapes.Sparklines,
        new Shape("x14:slicerList", Brt.BeginSlicersEx, Brt.EndSlicersEx, null, NewLink("x14:slicer", Brt.BeginSlicerEx, Brt.EndSlicerEx)).Of(0xE02, "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"),
        new Shape("x14:protectedRanges", 0, 0, null, NewProtectedRangeIso, NewProtectedRange).Of(0xE02, "{FC87AEE6-9EDD-4A0A-B7FB-166176984837}"),
        new Shape("x14:ignoredErrors", Brt.BeginCellIgnoreECs14, Brt.EndCellIgnoreECs14, null, NewIgnoredError).Of(0xE02, "{01252117-D84E-4E92-8308-4BE1C098FCBB}"),
        new Shape("x15:webExtensions", Brt.BeginWebExtensions, Brt.EndWebExtensions, null, WebExtension).Of(0xF03, "{F7C9EE02-42E1-4005-9D12-6889AFFD525C}"),
        new Shape("x14:slicerList", Brt.BeginSlicersEx, Brt.EndSlicersEx, null, NewLink("x14:slicer", Brt.BeginSlicerEx, Brt.EndSlicerEx)).Of(0xF03, "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}"),
        new Shape("x15:timelineRefs", Brt.BeginTimelinesEx, Brt.EndTimelinesEx, null, NewLink("x15:timelineRef", Brt.BeginTimelineEx, Brt.EndTimelineEx)).Of(0xF03, "{7E03D99C-DC04-49d9-9315-930204A7B6E9}"));
}
