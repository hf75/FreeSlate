using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Objects;

/// <summary>What the copies of a new object are written from.</summary>
sealed record ObjectDraft(int Id, string Name, Corner From, Corner To, DrawingPlacement Placement)
{
    /// <summary>The kind of a form control; null for an object of another program.</summary>
    public ControlKind? Kind { get; init; }

    public bool Prints { get; init; } = true;

    public bool Locked { get; init; } = true;

    public string Description { get; init; } = "";

    /// <summary>Whether it has a white ground and a black line, as an embedded file has.</summary>
    public bool Framed { get; init; }

    /// <summary>Whether it has neither a ground nor a line, as an ActiveX control has.</summary>
    public bool Bare { get; init; }

    /// <summary>The text of a control that has one.</summary>
    public IReadOnlyList<RichTextRun>? Text { get; init; }

    /// <summary>Whether a scroll bar lies: one that is made wider than high.</summary>
    public bool Horizontal { get; init; }

    /// <summary>Whether it stands on a dialog sheet, whose controls have edges as of plates and are written into the VML alone.</summary>
    public bool InDialog { get; init; }

    /// <summary>What x:ClientData says of a button of a dialog: whether it ends it.</summary>
    public string Role { get; init; } = "";
}

/// <summary>
/// The markup of a control in the four places Excel writes it (see SheetObjects), as Excel 16 writes a new one of each
/// kind (measured with the fourteen Shapes.AddFormControl can make).
/// </summary>
static class ControlMarkup
{
    const string A14 = "http://schemas.microsoft.com/office/drawing/2010/main", Main = "http://schemas.openxmlformats.org/drawingml/2006/main", Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    static string Int(long value) => value.ToString(CultureInfo.InvariantCulture);

    static string Escape(string text) => LegacyDrawing.Escaped(text, true).Replace("&nbsp;", "\u00A0", StringComparison.Ordinal);

    // ---------------------------------------------------------------- the drawing

    const string Arrows = "<a:headEnd/><a:tailEnd type=\"none\" w=\"med\" len=\"med\"/>";
    const string Shadow = "<a:ext uri=\"{AF507438-7753-43E0-B8FC-AC1667EBCBE1}\"><a14:hiddenEffects><a:effectLst><a:outerShdw dist=\"35921\" dir=\"2700000\" algn=\"ctr\" rotWithShape=\"0\"><a:srgbClr val=\"808080\"/></a:outerShdw></a:effectLst></a14:hiddenEffects></a:ext>";
    const string NoFill = "<a:ext uri=\"{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}\"><a14:hiddenFill><a:noFill/></a14:hiddenFill></a:ext>";

    /// <summary>What the drawing says of an embedded file.</summary>
    const string Frame = "<a:solidFill><a:srgbClr val=\"FFFFFF\" mc:Ignorable=\"a14\" a14:legacySpreadsheetColorIndex=\"65\"/></a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\" mc:Ignorable=\"a14\" a14:legacySpreadsheetColorIndex=\"64\"/></a:solidFill>"
        + $"<a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/>{Arrows}</a:ln><a:effectLst/><a:extLst>{Shadow}</a:extLst>";

    /// <summary>What the drawing says of an ActiveX control.</summary>
    const string Nothing = "<a:noFill/><a:ln><a:noFill/></a:ln><a:extLst><a:ext uri=\"{91240B29-F687-4F45-9708-019B960494DF}\"><a14:hiddenLine w=\"9525\"><a:noFill/><a:miter lim=\"800000\"/><a:headEnd/><a:tailEnd/></a14:hiddenLine></a:ext></a:extLst>";

    /// <summary>What the drawing says a kind of control looks like: Excel gives those with a frame of their own a line, a check box none, nor a fill.</summary>
    static string Look(ControlKind? kind) => kind switch
    {
        ControlKind.CheckBox or ControlKind.OptionButton => "<a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/><a:extLst><a:ext uri=\"{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}\"><a14:hiddenFill><a:solidFill><a:srgbClr val=\"000000\" mc:Ignorable=\"a14\" a14:legacySpreadsheetColorIndex=\"64\"/>"
            + "</a:solidFill></a14:hiddenFill></a:ext><a:ext uri=\"{91240B29-F687-4F45-9708-019B960494DF}\"><a14:hiddenLine w=\"1\"><a:solidFill><a:srgbClr val=\"FFFFFF\" mc:Ignorable=\"a14\" a14:legacySpreadsheetColorIndex=\"65\"/></a:solidFill><a:miter lim=\"800000\"/>"
            + Arrows + "</a14:hiddenLine></a:ext>" + Shadow + "</a:extLst>",
        ControlKind.GroupBox or ControlKind.ListBox => $"<a:noFill/><a:ln w=\"9525\"><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/>{Arrows}</a:ln><a:effectLst/><a:extLst>{Shadow}</a:extLst>",
        ControlKind.DropDown or ControlKind.Label => $"<a:noFill/><a:ln w=\"9525\"><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/>{Arrows}</a:ln><a:effectLst/><a:extLst>{NoFill}{Shadow}</a:extLst>",
        _ => "<a:noFill/><a:ln w=\"9525\"><a:miter lim=\"800000\"/><a:headEnd/><a:tailEnd/></a:ln>",
    };

    /// <summary>The margins and the place of a control's text: a button's in its middle, a group box's at its top without a break.</summary>
    static string Body(ControlKind kind) => kind switch
    {
        ControlKind.Button => "wrap=\"square\" lIns=\"27432\" tIns=\"27432\" rIns=\"27432\" bIns=\"27432\" anchor=\"ctr\"",
        ControlKind.GroupBox => "wrap=\"none\" lIns=\"27432\" tIns=\"18288\" rIns=\"0\" bIns=\"0\" anchor=\"t\"",
        ControlKind.Label or ControlKind.EditBox => "wrap=\"square\" lIns=\"27432\" tIns=\"18288\" rIns=\"0\" bIns=\"0\" anchor=\"t\"",
        _ => "wrap=\"square\" lIns=\"27432\" tIns=\"18288\" rIns=\"0\" bIns=\"18288\" anchor=\"ctr\"",
    };

    /// <summary>The body of a control's text in the drawing, still without the text.</summary>
    public static XElement Text(ControlKind kind)
    {
        var made = XElement.Parse($"<xdr:txBody xmlns:xdr=\"{DrawingMarkup.DrawingNamespace}\" xmlns:a=\"{Main}\"><a:bodyPr vertOverflow=\"clip\" {Body(kind)} upright=\"1\"/><a:lstStyle/><a:p><a:pPr algn=\"{(kind == ControlKind.Button ? "ctr" : "l")}\" rtl=\"0\"><a:defRPr sz=\"1000\"/></a:pPr></a:p></xdr:txBody>");
        made.Attributes().Where(a => a.IsNamespaceDeclaration).Remove();
        return made;
    }

    /// <summary>The hidden shape that keeps an object's place among those of the drawing, in the alternative it stands in.</summary>
    public static XElement Place(ObjectDraft draft, Workbook book)
    {
        static string Markers(string name, Corner corner) => $"<xdr:{name}><xdr:col>{Int(corner.Column)}</xdr:col><xdr:colOff>{Int(corner.ColumnOffset)}</xdr:colOff><xdr:row>{Int(corner.Row)}</xdr:row><xdr:rowOff>{Int(corner.RowOffset)}</xdr:rowOff></xdr:{name}>";
        var markup = $"<mc:AlternateContent xmlns:mc=\"{Mc}\" xmlns:xdr=\"{DrawingMarkup.DrawingNamespace}\" xmlns:a=\"{Main}\"><mc:Choice xmlns:a14=\"{A14}\" Requires=\"a14\">"
            + $"<xdr:twoCellAnchor{draft.Placement switch { DrawingPlacement.Move => " editAs=\"oneCell\"", DrawingPlacement.Fixed => " editAs=\"absolute\"", _ => "" }}>{Markers("from", draft.From)}{Markers("to", draft.To)}<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr>"
            + $"<xdr:cNvPr id=\"{Int(draft.Id)}\" name=\"{Escape(draft.Name)}\"{(draft.Description.Length > 0 ? $" descr=\"{Escape(draft.Description)}\"" : "")} hidden=\"1\"><a:extLst><a:ext uri=\"{{63B3BB69-23CF-44E3-9099-C40C66FF867C}}\"><a14:compatExt spid=\"_x0000_s{Int(draft.Id)}\"/></a:ext></a:extLst></xdr:cNvPr>"
            + $"<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr bwMode=\"auto\"><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{(draft.Framed ? Frame : draft.Bare ? Nothing : Look(draft.Kind))}</xdr:spPr></xdr:sp>"
            + $"<xdr:clientData{(draft.Locked ? "" : " fLocksWithSheet=\"0\"")}{(draft.Prints ? "" : " fPrintsWithSheet=\"0\"")}/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>";
        var made = XElement.Parse(markup, LoadOptions.PreserveWhitespace);
        // The drawing declares these at its root.
        made.Attributes().Where(a => a.IsNamespaceDeclaration && a.Name.LocalName is "xdr" or "a").Remove();
        if (draft is { Kind: { } kind, Text: { } text })
            ControlText.Write(DrawingAnchors.Of(new XElement("r", made)).First(), text, book, kind);
        return made;
    }

    /// <summary>The shape in the drawing for an object the drawing does not have, made of what its other copies say.</summary>
    public static XElement Stand(KeptObject kept)
    {
        var (from, to, placement) = kept.Corners() ?? default;
        var kind = kept.ControlKind;
        var name = (string?)kept.Entry?.Attribute("name") is { Length: > 0 } given ? given : kept.Shape?.Name ?? $"{(kind is { } known ? ObjectNames.Control(known) : kept.Kind == KeptKind.Picture ? "Picture" : "Object")} {Int(kept.Id % 1024)}";
        var place = Place(new ObjectDraft(kept.Id, name, from, to, placement)
        {
            Kind = kind, Bare = kept.Kind == KeptKind.ActiveX, Prints = kept.Prints, Locked = kept.Locked, Description = (string?)kept.Properties?.Attribute("altText") ?? (string?)kept.Shape?.Element?.Attribute("alt") ?? "",
            Text = kept.Shape is { } shape && kind is { } control && ObjectNames.HasText(control) ? ControlText.Read(shape, kept.Sheet.Workbook) : null,
        }, kept.Sheet.Workbook);
        var root = new XElement("r", place);
        var anchor = DrawingAnchors.Of(root).First();
        if (kept.Shape is { } said)
            ControlText.Align(anchor, Enum.TryParse<HorizontalAlignment>(said.Field("TextHAlign"), out var across) ? across : HorizontalAlignment.Left, Enum.TryParse<VerticalAlignment>(said.Field("TextVAlign"), out var down) ? down : VerticalAlignment.Top);
        if (kept.Shape?.Element is { } drawn && kind is ControlKind.CheckBox or ControlKind.OptionButton)
            LegacyColors.Look(anchor, drawn);
        return anchor;
    }

    // ---------------------------------------------------------------- the sheet

    /// <summary>A control's entry among those of the sheet, in the alternative it stands in.</summary>
    public static XElement Entry(ObjectDraft draft, string relationship, string main)
    {
        // What Excel says of each kind besides: that none has the size it began with, and what of its look is not Excel's to choose.
        var says = draft.Kind switch
        {
            ControlKind.CheckBox or ControlKind.OptionButton => " autoFill=\"0\" autoLine=\"0\" autoPict=\"0\"",
            ControlKind.Button or ControlKind.DropDown or ControlKind.Label => " autoFill=\"0\" autoPict=\"0\"",
            _ => " autoPict=\"0\"",
        };
        static string Markers(string name, Corner corner) => $"<{name}><xdr:col>{Int(corner.Column)}</xdr:col><xdr:colOff>{Int(corner.ColumnOffset)}</xdr:colOff><xdr:row>{Int(corner.Row)}</xdr:row><xdr:rowOff>{Int(corner.RowOffset)}</xdr:rowOff></{name}>";
        return XElement.Parse($"<mc:AlternateContent xmlns:mc=\"{Mc}\" xmlns=\"{main}\" xmlns:r=\"{Relationships}\" xmlns:xdr=\"{DrawingMarkup.DrawingNamespace}\"><mc:Choice Requires=\"x14\"><control shapeId=\"{Int(draft.Id)}\" r:id=\"{relationship}\" name=\"{Escape(draft.Name)}\">"
            + $"<controlPr{(draft.Locked ? "" : " locked=\"0\"")} defaultSize=\"0\"{(draft.Prints ? "" : " print=\"0\"")}{says}{(draft.Description.Length > 0 ? $" altText=\"{Escape(draft.Description)}\"" : "")}>"
            + $"<anchor{(draft.Placement == DrawingPlacement.Fixed ? "" : " moveWithCells=\"1\"")}{(draft.Placement == DrawingPlacement.MoveAndSize ? " sizeWithCells=\"1\"" : "")}>{Markers("from", draft.From)}{Markers("to", draft.To)}</anchor></controlPr></control></mc:Choice></mc:AlternateContent>");
    }

    /// <summary>Puts an entry into the sheet's list, which is made where the sheet has none.</summary>
    public static void Enter(Worksheet sheet, string list, XElement entry)
    {
        if (SheetObjects.Section(sheet, list) is { } section && SheetMarkup.Parse(section.Markup!) is { } root && SheetObjects.List(root, list) is { } known)
        {
            known.Add(entry);
            section.Markup = root.ToString(SaveOptions.DisableFormatting);
        }
        else
        {
            Declare(sheet, "xdr", DrawingMarkup.DrawingNamespace);
            Declare(sheet, "x14", SheetSections.X14);
            // An entry that older versions read too stands in a list of the sheet itself.
            if (list == "controls" && !entry.Elements(XName.Get("Fallback", Mc)).Any())
            {
                var made = XElement.Parse($"<mc:AlternateContent xmlns:mc=\"{Mc}\"><mc:Choice Requires=\"x14\"><{list} xmlns=\"{sheet.MainNamespace}\"/></mc:Choice></mc:AlternateContent>");
                made.Descendants().Last().Add(entry);
                // It stands where the list would: before the pages for the web, the tables and the extensions.
                RangeEditor.Insert(sheet, list, made.ToString(SaveOptions.DisableFormatting)).Name = "";
            }
            else
                RangeEditor.Insert(sheet, list, new XElement(XName.Get(list, sheet.MainNamespace), entry).ToString(SaveOptions.DisableFormatting));
        }
        sheet.MarkupChanged();
        sheet.Touch();
    }

    /// <summary>Declares a prefix at the sheet's root, by which the conditions of alternatives are named.</summary>
    public static void Declare(Worksheet sheet, string prefix, string space)
    {
        if (!sheet.RootStart.Contains($"xmlns:{prefix}=", StringComparison.Ordinal) && sheet.RootStart.LastIndexOf('>') is > 0 and var end)
            sheet.RootStart = sheet.RootStart.Insert(end, $" xmlns:{prefix}=\"{space}\"");
    }

    /// <summary>A control's settings as Excel writes those of a new one.</summary>
    public static XDocument Settings(ControlKind kind, bool horizontal)
    {
        var says = kind switch
        {
            ControlKind.Button or ControlKind.Label => " lockText=\"1\"",
            ControlKind.CheckBox or ControlKind.OptionButton => " lockText=\"1\" noThreeD=\"1\"",
            ControlKind.GroupBox => " noThreeD=\"1\"",
            ControlKind.ListBox => " dx=\"22\" noThreeD=\"1\" sel=\"0\" val=\"0\"",
            ControlKind.DropDown => " dropStyle=\"combo\" dx=\"22\" noThreeD=\"1\" sel=\"0\" val=\"0\"",
            ControlKind.ScrollBar => $" dx=\"22\"{(horizontal ? " horiz=\"1\"" : "")} max=\"100\" page=\"10\" val=\"0\"",
            ControlKind.Spinner => " dx=\"22\" max=\"30000\" page=\"10\" val=\"0\"",
            _ => "",
        };
        return XDocument.Parse($"<formControlPr xmlns=\"{SheetSections.X14}\" objectType=\"{ControlProperties.Name(kind)}\"{says}/>");
    }

    // ---------------------------------------------------------------- the VML

    public const string LegacyType = "_x0000_t201";

    /// <summary>The type the shapes of controls name.</summary>
    public const string LegacyTypeMarkup = "<v:shapetype id=\"_x0000_t201\" coordsize=\"21600,21600\" o:spt=\"201\"\r\n  path=\"m,l,21600r21600,l21600,xe\">\r\n  <v:stroke joinstyle=\"miter\"/>\r\n  <v:path shadowok=\"f\" o:extrusionok=\"f\" strokeok=\"f\" fillok=\"f\"\r\n   o:connecttype=\"rect\"/>\r\n"
        + "  <o:lock v:ext=\"edit\" shapetype=\"t\"/>\r\n </v:shapetype>";

    /// <summary>A control's shape in the VML drawing.</summary>
    public static string Legacy(ObjectDraft draft, DrawingEdits.Geometry geometry, int order)
    {
        const long Pixel = 9525;
        var kind = draft.Kind!.Value;
        static string Number(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);
        var ((left, top), (right, bottom)) = (geometry.Place(draft.From.Marker), geometry.Place(draft.To.Marker));
        var text = draft.Text != null;
        var (look, fill) = kind switch
        {
            ControlKind.Button => (" fillcolor=\"buttonFace [67]\"", "<v:fill color2=\"buttonFace [67]\" o:detectmouseclick=\"t\"/>"),
            ControlKind.CheckBox or ControlKind.OptionButton => (" filled=\"f\" fillcolor=\"windowText [64]\" stroked=\"f\" strokecolor=\"window [65]\" strokeweight=\"3e-5mm\"", "<v:fill color2=\"window [65]\"/>" + (draft.InDialog ? "" : "\r\n  <v:path shadowok=\"t\" strokeok=\"t\" fillok=\"t\"/>")),
            ControlKind.GroupBox or ControlKind.ListBox or ControlKind.EditBox or ControlKind.Dialog => (" fillcolor=\"window [65]\" strokecolor=\"windowText [64]\"", "<v:fill color2=\"window [65]\"/>"),
            ControlKind.DropDown or ControlKind.Label => (" filled=\"f\" fillcolor=\"windowText [64]\" strokecolor=\"windowText [64]\"", "<v:fill color2=\"window [65]\"/>"),
            _ => ("", ""),
        };
        var client = new List<string>();
        if (draft.Placement == DrawingPlacement.Fixed)
            client.Add("<x:MoveWithCells/>");
        if (draft.Placement != DrawingPlacement.MoveAndSize)
            client.Add("<x:SizeWithCells/>");
        client.Add($"<x:Anchor>{string.Join(", ", new[] { draft.From, draft.To }.SelectMany(c => new[] { c.Column, c.ColumnOffset / Pixel, c.Row, c.RowOffset / Pixel }).Select(Int))}</x:Anchor>");
        if (!draft.Locked)
            client.Add("<x:Locked>False</x:Locked>");
        if (!draft.Prints)
            client.Add("<x:PrintObject>False</x:PrintObject>");
        if (kind is ControlKind.Button or ControlKind.CheckBox or ControlKind.OptionButton or ControlKind.DropDown or ControlKind.Label)
            client.Add("<x:AutoFill>False</x:AutoFill>");
        client.AddRange(kind switch
        {
            ControlKind.Button => ["<x:TextHAlign>Center</x:TextHAlign>", "<x:TextVAlign>Center</x:TextVAlign>"],
            ControlKind.CheckBox or ControlKind.OptionButton => ["<x:AutoLine>False</x:AutoLine>", "<x:TextVAlign>Center</x:TextVAlign>", "<x:NoThreeD/>"],
            ControlKind.GroupBox => ["<x:NoThreeD/>"],
            ControlKind.ListBox => ["<x:Val>0</x:Val>", "<x:Min>0</x:Min>", "<x:Max>0</x:Max>", "<x:Inc>1</x:Inc>", $"<x:Page>{Int(ControlSizes.Lines((bottom - top) / (double)Pixel))}</x:Page>", "<x:Dx>22</x:Dx>", "<x:Sel>0</x:Sel>", "<x:NoThreeD2/>", "<x:SelType>Single</x:SelType>", "<x:LCT>Normal</x:LCT>"],
            // The bar of a drop-down list is that of any scroll bar until the list has entries.
            ControlKind.DropDown => ["<x:Val>0</x:Val>", "<x:Min>0</x:Min>", "<x:Max>100</x:Max>", "<x:Inc>1</x:Inc>", "<x:Page>10</x:Page>", "<x:Dx>22</x:Dx>", "<x:Sel>0</x:Sel>", "<x:NoThreeD2/>", "<x:SelType>Single</x:SelType>", "<x:LCT>Normal</x:LCT>", "<x:DropStyle>Combo</x:DropStyle>", "<x:DropLines>8</x:DropLines>"],
            ControlKind.ScrollBar => ["<x:Val>0</x:Val>", "<x:Min>0</x:Min>", "<x:Max>100</x:Max>", "<x:Inc>1</x:Inc>", "<x:Page>10</x:Page>", .. draft.Horizontal ? ["<x:Horiz/>"] : Array.Empty<string>(), "<x:Dx>22</x:Dx>"],
            ControlKind.Spinner => ["<x:Val>0</x:Val>", "<x:Min>0</x:Min>", "<x:Max>30000</x:Max>", "<x:Inc>1</x:Inc>", "<x:Page>10</x:Page>", "<x:Dx>22</x:Dx>"],
            _ => Array.Empty<string>(),
        });
        if (draft.InDialog)
            client.RemoveAll(c => c is "<x:NoThreeD/>" or "<x:NoThreeD2/>");
        if (draft.Role.Length > 0)
            client.Add(draft.Role);
        return $"<v:shape id=\"_x0000_s{Int(draft.Id)}\" type=\"#{LegacyType}\"{(draft.Description.Length > 0 ? $" alt=\"{Escape(draft.Description)}\"" : "")} style='position:absolute;margin-left:{Number(left / 12700.0)}pt;margin-top:{Number(top / 12700.0)}pt;"
            + $"width:{Number((right - left) / 12700.0)}pt;height:{Number((bottom - top) / 12700.0)}pt;z-index:{Int(order)}{(text ? ";mso-wrap-style:tight" : "")}'{look} o:insetmode=\"auto\">"
            + $"{(fill.Length > 0 ? "\r\n  " + fill : "")}\r\n  <o:lock v:ext=\"edit\" rotation=\"t\"{(text ? "" : " text=\"t\"")}/>"
            + $"{(text ? "\r\n  <v:textbox style='mso-direction-alt:auto' o:singleclick=\"f\">\r\n   " + ControlText.Legacy(draft.Text!, kind == ControlKind.Button ? "center" : "left", kind == ControlKind.Button && !draft.InDialog) + "\r\n  </v:textbox>" : "")}"
            + $"\r\n  <x:ClientData ObjectType=\"{ControlProperties.Legacy(kind)}\">\r\n   {string.Join("\r\n   ", client)}\r\n  </x:ClientData>\r\n </v:shape>";
    }
}
