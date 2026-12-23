namespace FreeSlate.Xlsx.Xlsb;

/// <summary>The elements of a sheet that is a chart and the records that stand for them ([MS-XLSB] 2.1.7.7).</summary>
static class ChartSheetShapes
{
    public static readonly Shape Properties = new("sheetPr", Brt.CsProp, 0, x =>
    {
        x.Flags(2, "!published -15");
        x.Color("tabColor", Exchange.NoColor);
        x.Text("codeName", "");
    });

    public static readonly Shape Views = new("sheetViews", Brt.BeginCsViews, Brt.EndCsViews, null, new Shape("sheetView", Brt.BeginCsView, Brt.EndCsView, x =>
    {
        x.Flags(2, "tabSelected zoomToFit -14");
        x.U32("zoomScale", 100);
        x.U32("workbookViewId", null);
    })
    { Marked = 0x1002, Mark = "xr2:uid" });

    /// <summary>What is locked; a sheet nothing is said of has no lock on its objects either.</summary>
    static void Locks(Exchange x)
    {
        x.Bool32("content");
        x.Bool32("objects");
    }

    public static readonly Shape Protection = new("sheetProtection", Brt.CsProtection, 0, x =>
    {
        x.Password("password");
        Locks(x);
    })
    { Quiet = true };

    public static readonly Shape ProtectionIso = new("", Brt.CsProtectionIso, 0, x =>
    {
        x.U32("spinCount");
        Locks(x);
        x.Hash("algorithmName", "hashValue", "saltValue");
    })
    { Ahead = SheetShapes.Secret };

    const string PageSetupFlags = "-2 blackAndWhite - useFirstPageNumber draft -10";

    public static readonly Shape PageSetup = new("pageSetup", Brt.CsPageSetup, 0, x =>
    {
        x.U32("paperSize", 1);
        x.U32("horizontalDpi", 600);
        x.U32("verticalDpi", 600);
        x.U32("copies", 1);
        x.I16("firstPageNumber", 1);
        if (x.Writes)
            x.Put(2, Exchange.Gather(x.Element, PageSetupFlags) | (x.Attribute("orientation") switch { "portrait" => 0u, "landscape" => 1u, _ => 8 }));
        else
        {
            var flags = x.Flags(2, PageSetupFlags);
            x.Markup.Attr("orientation", (flags & 8) != 0 ? null : (flags & 1) != 0 ? "landscape" : "portrait");
        }
        if (x.More(4))
            x.NullableText("r:id");
    })
    { Quiet = true };

    public static readonly Shape CustomViews = new("customSheetViews", Brt.BeginUserCsViews, Brt.EndUserCsViews, null, new Shape("customSheetView", Brt.BeginUserCsView, Brt.EndUserCsView, x =>
    {
        x.Guid("guid");
        if (x.Writes)
            x.Records.I32(x.Context.SheetId);
        else
            x.Skip(4);
        x.U32("scale", 100);
        x.Flags(4, "state/2=visible|hidden|veryHidden zoomToFit -29");
    }, SheetShapes.Margins, PageSetup, SheetShapes.HeaderFooter));

    /// <summary>The whole part, for reading it.</summary>
    public static readonly Shape Part = new("chartsheet", Brt.BeginSheet, Brt.EndSheet, SheetPart.Identity("xr:uid"),
        Properties, Views, ProtectionIso, Protection, CustomViews, SheetShapes.Margins, PageSetup, SheetShapes.HeaderFooter, SheetShapes.Drawing, SheetShapes.LegacyDrawing, SheetShapes.LegacyDrawingHF, SheetShapes.Picture,
        SheetShapes.WebItems)
    { Declares = "r | xr xr3" };
}
