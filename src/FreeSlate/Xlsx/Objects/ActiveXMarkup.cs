using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The markup of an ActiveX control in the places files of Excel have it (read from those of the collections): a part that names its class, with one beside it
/// that holds its properties; an entry of the sheet's controls that names that part, the picture and the cells the control lies over, with one for older versions
/// beside it; a picture of the VML drawing; and a hidden shape of the drawing that keeps its place among the other objects.
/// </summary>
static class ActiveXMarkup
{
    const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006", Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>The controls Excel's own menu offers for sheets; those that hold others stand in dialogs alone.</summary>
    static readonly VbaControlKind[] kinds =
    [
        VbaControlKind.CommandButton, VbaControlKind.ComboBox, VbaControlKind.CheckBox, VbaControlKind.ListBox, VbaControlKind.TextBox, VbaControlKind.ScrollBar,
        VbaControlKind.SpinButton, VbaControlKind.OptionButton, VbaControlKind.Label, VbaControlKind.Image, VbaControlKind.ToggleButton,
    ];

    public static bool Fits(VbaControlKind kind) => kinds.Contains(kind);

    /// <summary>The control a program names by the id of its class, "Forms.CommandButton.1", with or without the version; null for another class.</summary>
    public static VbaControlKind? KindOf(string program)
    {
        var words = program.Trim().Split('.');
        if (words.Length is not (2 or 3) || !words[0].Equals("Forms", StringComparison.OrdinalIgnoreCase) || words.Length == 3 && words[2] != "1")
            return null;
        foreach (var kind in kinds)
        {
            if (kind.ToString().Equals(words[1], StringComparison.OrdinalIgnoreCase))
                return kind;
        }
        return null;
    }

    static string Int(long value) => value.ToString(CultureInfo.InvariantCulture);

    /// <summary>
    /// What a new control says of itself on a sheet. It is what the designer of dialogs gives one, but for what the controls in the workbooks of the collections have
    /// otherwise: the font is that of the workbook's cells in whole pixels, labels, check boxes and option buttons have the colors of a window, and the last two belong to
    /// a group named as the sheet.
    /// </summary>
    public static VbaControl Design(Worksheet sheet, VbaControlKind kind, string name)
    {
        var made = VbaControl.NewPart(kind, name);
        if (made.Font != null)
        {
            var font = sheet.Workbook.Styles.DefaultFont;
            made.Font = new VbaControlFont(font.Name, Math.Max(1, Math.Round(font.Size / 0.75, MidpointRounding.AwayFromZero)) * 0.75) { Bold = font.Bold, Italic = font.Italic };
        }
        if (kind is VbaControlKind.Label or VbaControlKind.CheckBox or VbaControlKind.OptionButton)
            (made["BackColor"], made["ForeColor"]) = (unchecked((int)0x80000005), unchecked((int)0x80000008));
        if (kind is VbaControlKind.CheckBox or VbaControlKind.OptionButton)
            made["GroupName"] = sheet.Name;
        return made;
    }

    /// <summary>Puts a control on a sheet, in a box in EMU.</summary>
    public static SheetDrawing Add(Worksheet sheet, VbaControl design, string name, (long X, long Y, long Width, long Height) box)
    {
        var book = sheet.Workbook;
        var package = book.Package;
        var geometry = new DrawingEdits.Geometry(sheet);
        var (from, to) = (new Corner(geometry.Marker(box.X, box.Y)), new Corner(geometry.Marker(box.X + box.Width, box.Y + box.Height)));
        // The parts first: a drawing of its own takes the block of ids the object is numbered in.
        var drawing = sheet.MadeDrawing();
        var legacy = LegacyDrawing.Make(sheet);
        var draft = new ObjectDraft(legacy.NextId(), name, from, to, DrawingPlacement.Move) { Bare = true };
        var image = ControlPictures.Of(sheet, design, box.Width / 12700.0, box.Height / 12700.0, "");
        var part = SheetParts.Free(package, "/xl/activeX/activeX", ".xml");
        var held = SheetParts.Add(package, sheet.Part!, part, Own(design, "rId1"), Relationships + "/control", "application/vnd.ms-office.activeX+xml");
        var data = SheetParts.Add(package, part, SheetParts.Free(package, "/xl/activeX/activeX", ".bin"), design.ToStream(), "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary", "application/vnd.ms-office.activeX");
        package.Replace(part, Own(design, data));
        var shown = DrawingMarkup.AddPicture(package, sheet.Part!, image);
        var document = book.Parts.Read(drawing);
        document.Root!.Add(ControlMarkup.Place(draft, book));
        book.Parts.Write(drawing, document);
        legacy.Add(Legacy(draft, geometry, DrawingMarkup.AddPicture(package, legacy.Part, image), legacy.Shapes.Count + 1), ControlMarkup.LegacyType, ControlMarkup.LegacyTypeMarkup);
        legacy.Write();
        ControlMarkup.Enter(sheet, "controls", Entry(draft, held, shown, sheet.MainNamespace));
        book.Parts.Renewed();
        sheet.MarkupChanged();
        sheet.Touch();
        ControlNames.Came(sheet, name, draft.Id, design.Kind);
        return new SheetDrawing(sheet, drawing, DrawingAnchors.Of(book.Parts.Read(drawing).Root!).Last());
    }

    static byte[] Own(VbaControl design, string data) => PackageParts.Bytes(XDocument.Parse(
        $"<ax:ocx ax:classid=\"{design.ClassId.ToString("B").ToUpperInvariant()}\" ax:persistence=\"persistStreamInit\" r:id=\"{data}\" xmlns:ax=\"http://schemas.microsoft.com/office/2006/activeX\" xmlns:r=\"{Relationships}\"/>"));

    static string Escape(string text) => LegacyDrawing.Escaped(text, true).Replace("&nbsp;", " ", StringComparison.Ordinal);

    static XElement Entry(ObjectDraft draft, string held, string shown, string main)
    {
        static string Markers(string name, Corner corner) => $"<{name}><xdr:col>{Int(corner.Column)}</xdr:col><xdr:colOff>{Int(corner.ColumnOffset)}</xdr:colOff><xdr:row>{Int(corner.Row)}</xdr:row><xdr:rowOff>{Int(corner.RowOffset)}</xdr:rowOff></{name}>";
        var said = $"<control shapeId=\"{Int(draft.Id)}\" r:id=\"{held}\" name=\"{Escape(draft.Name)}\"";
        return XElement.Parse($"<mc:AlternateContent xmlns:mc=\"{Mc}\" xmlns=\"{main}\" xmlns:r=\"{Relationships}\" xmlns:xdr=\"{DrawingMarkup.DrawingNamespace}\"><mc:Choice Requires=\"x14\">{said}><controlPr defaultSize=\"0\" autoLine=\"0\" r:id=\"{shown}\">"
            + $"<anchor moveWithCells=\"1\">{Markers("from", draft.From)}{Markers("to", draft.To)}</anchor></controlPr></control></mc:Choice><mc:Fallback>{said}/></mc:Fallback></mc:AlternateContent>");
    }

    static string Legacy(ObjectDraft draft, DrawingEdits.Geometry geometry, string shown, int order)
    {
        const long Pixel = 9525;
        static string Points(long emu) => (emu / 12700.0).ToString("0.##", CultureInfo.InvariantCulture);
        var ((left, top), (right, bottom)) = (geometry.Place(draft.From.Marker), geometry.Place(draft.To.Marker));
        var anchor = string.Join(", ", new[] { draft.From, draft.To }.SelectMany(c => new[] { c.Column, c.ColumnOffset / Pixel, c.Row, c.RowOffset / Pixel }).Select(Int));
        return $"<v:shape id=\"{System.Xml.XmlConvert.EncodeLocalName(draft.Name)}\" o:spid=\"_x0000_s{Int(draft.Id)}\" type=\"#{ControlMarkup.LegacyType}\" style='position:absolute;margin-left:{Points(left)}pt;margin-top:{Points(top)}pt;width:{Points(right - left)}pt;height:{Points(bottom - top)}pt;z-index:{Int(order)}'"
            + " stroked=\"f\" strokecolor=\"windowText [64]\"\r\n  o:insetmode=\"auto\">"
            + $"\r\n  <v:imagedata o:relid=\"{shown}\" o:title=\"\"/>\r\n  <x:ClientData ObjectType=\"Pict\">\r\n   <x:SizeWithCells/>\r\n   <x:Anchor>{anchor}</x:Anchor>\r\n   <x:AutoLine>False</x:AutoLine>\r\n   <x:CF>Pict</x:CF>\r\n   <x:AutoPict/>\r\n  </x:ClientData>\r\n </v:shape>";
    }
}
