using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Ods;

// The controls of forms on the sheets: Excel's form controls, and ActiveX controls for what only those can do, such as a field for a text.
sealed partial class OdsReader
{
    /// <summary>How many controls of a workbook are made as such; any more are drawn as they look.</summary>
    const int MaxControls = 250;

    /// <summary>The forms of the sheets, and what they say of each control by its id.</summary>
    readonly List<XElement> forms = [];
    readonly Dictionary<string, XElement> controls = new(StringComparer.Ordinal);
    int controlsMade;

    static string? Formed(XElement control, string name) => (string?)control.Attribute(OdfNs.Form + name);

    static bool Yes(XElement control, string name) => Formed(control, name) == "true";

    void Forms(XElement said)
    {
        forms.Add(said);
        foreach (var control in said.Descendants().Where(e => e.Name.Namespace == OdfNs.Form))
        {
            foreach (var id in new[] { (string?)control.Attribute(OdfNs.Xml + "id"), Formed(control, "id") })
            {
                if (id is { Length: > 0 })
                    controls.TryAdd(id, control);
            }
        }
    }

    /// <summary>Puts a control on the sheet; false for one Excel has nothing for, which is drawn as it looks.</summary>
    bool Controlled(Worksheet sheet, XElement element, double left, double top, bool fastened)
    {
        if ((string?)element.Attribute(OdsNs.XDraw + "control") is not { } id || !controls.TryGetValue(id, out var said) || sheet.Kind != SheetKind.Worksheet || controlsMade >= MaxControls)
            return false;
        var (plain, active) = KindsOf(said);
        if (plain == null && active == null)
            return false;
        controlsMade++;
        var place = OdfPlace.Of(element);
        var (x, y, name) = (Math.Max(0, left + place.X), Math.Max(0, top + place.Y), (string?)element.Attribute(OdsNs.XDraw + "name") ?? Formed(said, "name"));
        SheetDrawing put;
        if (active is { } kind)
        {
            ActiveXControl? control = null;
            // The name of an ActiveX control is that of a variable, and no other control has it.
            if (name != null)
                Try(() => control = sheet.AddActiveX(kind, x, y, place.Width, place.Height, name));
            control ??= sheet.AddActiveX(kind, x, y, place.Width, place.Height);
            Set(control, said, sheet);
            put = control.Drawing;
        }
        else
        {
            var control = sheet.AddControl(plain!.Value, x, y, place.Width, place.Height);
            Set(control, said);
            put = control.Drawing;
            if (name is { Length: > 0 })
                Try(() => put.Name = name);
        }
        if (((string?)element.Element(OdsNs.XSvg + "desc") ?? Formed(said, "title")) is { Length: > 0 } words)
            put.Description = words;
        // A control prints unless the file says it does not, also a button, which does not in Excel.
        put.Prints = Formed(said, "printable") != "false";
        put.Placement = Placement(element, fastened);
        Made(put, element);
        // One that begins in a hidden row or column is hidden with it, or the file says it is.
        if ((string?)element.Attribute(OdfNs.DrawOoo + "display") == "none")
            put.Hidden = true;
        if (sheet.Workbook.Said != null)
            Try(() => Look(sheet, put, element, said, (x, y, place.Width, place.Height)));
        return true;
    }

    /// <summary>Keeps how a control looks in the program that wrote the file: its pages show it so.</summary>
    /// <param name="box">Its place on the sheet and its size in points.</param>
    void Look(Worksheet sheet, SheetDrawing put, XElement element, XElement said, (double X, double Y, double Width, double Height) box)
    {
        if (sheet.Objects.All.FirstOrDefault(o => o.Id.ToString(CultureInfo.InvariantCulture) == put.ShapeId) is not { } kept || kept.Corners() is not var (from, to, _))
            return;
        var drawn = Shapes(sheet.Workbook);
        if (Cells(sheet, said, "linked-cell") is { } link && ControlCells.Find(sheet, link) is var (home, range) && drawn.FormOf(element) is { } form)
            Now(form, home[range.Row, range.Column], home.Text(range.Row, range.Column));
        if (drawn.Loose(Drawn, [element]).FirstOrDefault().Shape is not { } shape)
            return;
        foreach (var part in shape.DescendantsAndSelf().Where(e => e.Name.Namespace == P).ToList())
            part.Name = Xdr + part.Name.LocalName;
        // Controls stand on whole pixels; on paper they begin and end where the file says.
        var geometry = DrawingEdits.Geometry.Of(sheet);
        var ((left, top), (right, bottom)) = (geometry.Place(from.Marker), geometry.Place(to.Marker));
        var (goesTo, endsAt) = EndOf(element) is { } end ? geometry.Place(end) : (Emu(box.X + box.Width), Emu(box.Y + box.Height));
        sheet.Workbook.Said!.Controls[(sheet, kept.Id)] = (shape, kept.State, (Emu(box.X) - left, Emu(box.Y) - top, goesTo - right, endsAt - bottom));

        static long Emu(double points) => (long)Math.Round(points * OdfUnits.EmuPerPoint);
    }

    /// <summary>Has the form say of a control what its cell does: that goes before what the file says of it (measured with LibreOffice 26.8).</summary>
    static void Now(XElement form, CellValue held, string shown)
    {
        void Say(XElement of, string name, string? value) => of.SetAttributeValue(OdfNs.Form + name, value);
        var on = held.Kind == ValueKind.Logical ? held.Logical : held.IsNumber && held.Number != 0;
        switch (form.Name.LocalName)
        {
            case "checkbox":
                Say(form, "current-state", on ? "checked" : "unchecked");
                break;
            case "radio":
                Say(form, "current-selected", (Formed(form, "value") is { Length: > 0 } own ? shown == own : on) ? "true" : "false");
                break;
            case "listbox":
                var options = form.Elements(OdfNs.Form + "option").ToList();
                var chosen = Counts(form) ? held.IsNumber ? (int)Math.Clamp(held.Number, 0, int.MaxValue) - 1 : -1 : held.IsEmpty ? -1 : options.FindIndex(o => (Formed(o, "label") ?? Formed(o, "value")) == shown);
                for (var i = 0; i < options.Count; i++)
                    Say(options[i], "current-selected", i == chosen ? "true" : null);
                break;
            case "value-range":
                Say(form, "current-value", held.IsNumber ? held.Number.ToString(CultureInfo.InvariantCulture) : null);
                break;
            case "text" or "textarea" or "combobox" or "password":
                Say(form, "current-value", held.IsEmpty ? "" : shown);
                break;
        }
    }

    /// <summary>Which control of Excel's does the same: a form control or, where none of those does, an ActiveX control.</summary>
    (ControlKind? Plain, VbaControlKind? Active) KindsOf(XElement said)
    {
        if ((string?)said.Attribute(XNamespace.Get(OdsWriter.Main) + "progId") is { } program && ActiveXMarkup.KindOf(program) is { } own)
            return (null, own);
        var (linked, implementation) = (Formed(said, "linked-cell") is { Length: > 0 }, Formed(said, "control-implementation") ?? "");
        switch (said.Name.LocalName)
        {
            case "button":
                return Yes(said, "toggle") ? (null, VbaControlKind.ToggleButton) : (ControlKind.Button, null);
            case "checkbox":
                return (ControlKind.CheckBox, null);
            case "radio":
                // The cell of Excel's own buttons gets the number of the one that is on, that of another program's what each button says, or TRUE and FALSE.
                return linked && Formed(said, "value") is null or "" ? (null, VbaControlKind.OptionButton) : (ControlKind.OptionButton, null);
            case "frame":
                return (ControlKind.GroupBox, null);
            case "fixed-text":
                return (ControlKind.Label, null);
            case "listbox":
                // A cell that gets the chosen entry itself is one of an ActiveX control, whose entries stand in cells.
                return linked && !Counts(said) && Formed(said, "source-cell-range") is { Length: > 0 } ? (null, Yes(said, "dropdown") ? VbaControlKind.ComboBox : VbaControlKind.ListBox)
                    : (Yes(said, "dropdown") ? ControlKind.DropDown : ControlKind.ListBox, null);
            case "value-range":
                var spins = implementation.Contains("SpinButton", StringComparison.OrdinalIgnoreCase);
                return Whole(said, "min-value", 0) >= 0 && Whole(said, "max-value", 100) <= 30000 ? (spins ? ControlKind.Spinner : ControlKind.ScrollBar, null)
                    : (null, spins ? VbaControlKind.SpinButton : VbaControlKind.ScrollBar);
            case "combobox":
                return (null, VbaControlKind.ComboBox);
            case "text" or "textarea" or "password" or "formatted-text" or "number" or "date" or "time" or "file":
                return (null, VbaControlKind.TextBox);
            default:
                return (null, null);
        }
    }

    /// <summary>Whether the cell of a list gets the number of the chosen entry rather than the entry itself.</summary>
    static bool Counts(XElement said) => Formed(said, "list-linkage-type") is "selection-indices" or "selection-indexes";

    static int Whole(XElement said, string name, int otherwise) =>
        double.TryParse(Formed(said, name), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && !double.IsNaN(number) ? (int)Math.Clamp(number, int.MinValue, int.MaxValue) : otherwise;

    /// <summary>What stands on a control: a tilde in it marks the letter that calls it.</summary>
    static string Label(XElement said) => OdfPresentation.Unmarked(Formed(said, "label"));

    /// <summary>The cells a control names, without their sheet where it is its own.</summary>
    string? Cells(Worksheet home, XElement said, string name)
    {
        if (Formed(said, name) is not { Length: > 0 } place || OdsReferences.ToExcel(place, renamed) is not { } reference)
            return null;
        return ControlCells.Find(home, reference) is var (sheet, range) && ReferenceEquals(sheet, home) ? range.ToString() : reference;
    }

    static List<int> Chosen(XElement said)
    {
        var options = said.Elements(OdfNs.Form + "option").ToList();
        var now = options.Exists(o => Formed(o, "current-selected") != null) ? "current-selected" : "selected";
        return [.. options.Select((o, i) => (Option: o, Number: i + 1)).Where(o => Yes(o.Option, now)).Select(o => o.Number)];
    }

    void Set(SheetControl control, XElement said)
    {
        var state = (Formed(said, "current-state") ?? Formed(said, "state")) switch { "checked" => ControlState.On, "unknown" => ControlState.Mixed, _ => ControlState.Off };
        var link = Cells(control.Sheet, said, "linked-cell");
        switch (control.Kind)
        {
            case ControlKind.CheckBox:
                control.State = state;
                break;
            case ControlKind.OptionButton:
                if ((Formed(said, "current-selected") ?? Formed(said, "selected")) == "true")
                    control.State = ControlState.On;
                // One cell for all of them: it is theirs where each says its own number for it.
                if (link != null && (control.Group.Count.ToString(CultureInfo.InvariantCulture) != Formed(said, "value") || control.Group.Count > 1 && control.Group[0].LinkedCell.Length == 0))
                    link = null;
                break;
            case ControlKind.ListBox or ControlKind.DropDown:
                if (Cells(control.Sheet, said, "source-cell-range") is { } entries)
                    control.InputRange = entries;
                else
                    control.SetItems(said.Elements(OdfNs.Form + "option").Select(o => Formed(o, "label") ?? Formed(o, "value") ?? ""));
                if (control.Kind == ControlKind.DropDown && Whole(said, "size", 0) is > 0 and <= 1000 and var lines)
                    control.DropDownLines = lines;
                var chosen = Chosen(said);
                if (control.Kind == ControlKind.ListBox && Yes(said, "multiple"))
                {
                    control.Selection = ListSelection.Multiple;
                    control.SelectOnly(chosen);
                }
                else if (chosen is [var one, ..] && one <= control.Items.Count)
                    control.Value = one;
                if (!Counts(said))
                    link = null;
                break;
            case ControlKind.ScrollBar or ControlKind.Spinner:
                var least = Whole(said, "min-value", 0);
                control.Maximum = Math.Max(least, Whole(said, "max-value", 100));
                control.Minimum = least;
                control.SmallChange = Math.Clamp(Whole(said, "step-size", 1), 0, 30000);
                control.LargeChange = Math.Clamp(Whole(said, "page-step-size", 10), 0, 30000);
                control.Value = Math.Clamp(Whole(said, "value", least), control.Minimum, control.Maximum);
                break;
        }
        if (control.Kind is ControlKind.Button or ControlKind.CheckBox or ControlKind.OptionButton or ControlKind.GroupBox or ControlKind.Label)
            control.Text = Label(said);
        if (Yes(said, "disabled"))
            control.Enabled = false;
        if (link != null)
            control.Tie(link);
    }

    void Set(ActiveXControl control, XElement said, Worksheet sheet)
    {
        var (kind, tag) = (control.Kind, said.Name.LocalName);
        control.Change(design =>
        {
            // What a control has no word for, or refuses, it goes without.
            void Say(string name, object? value) => Try(() => { if (design.HasProperty(name)) design[name] = value; });
            Say("Caption", Label(said));
            if (Yes(said, "disabled"))
                Say("Enabled", false);
            if (Yes(said, "readonly"))
                Say("Locked", true);
            if (Whole(said, "max-length", 0) is > 0 and var most)
                Say("MaxLength", most);
            switch (kind)
            {
                case VbaControlKind.CheckBox:
                    Say("Value", (Formed(said, "current-state") ?? Formed(said, "state")) switch { "checked" => true, "unknown" => null, _ => (object)false });
                    break;
                case VbaControlKind.ToggleButton:
                    // The format has no word for one that is pressed: our own files have Excel's.
                    Say("Value", (string?)said.Attribute(XNamespace.Get(OdsWriter.Main) + "checked") == "Checked");
                    break;
                case VbaControlKind.OptionButton:
                    Say("GroupName", Formed(said, "name") ?? "");
                    Say("Value", (Formed(said, "current-selected") ?? Formed(said, "selected")) == "true");
                    break;
                case VbaControlKind.TextBox:
                    if (tag == "textarea")
                        Say("MultiLine", true);
                    if (tag == "password")
                        Say("PasswordChar", Formed(said, "echo-char") is { Length: > 0 } echo ? echo[..1] : "*");
                    Say("Text", Formed(said, "current-value") ?? Formed(said, "value") ?? "");
                    break;
                case VbaControlKind.ComboBox:
                    if (tag == "listbox")
                        Say("Style", 2);
                    if (Whole(said, "size", 0) is > 0 and <= 1000 and var lines)
                        Say("ListRows", lines);
                    if (tag == "combobox")
                        Say("Text", Formed(said, "current-value") ?? Formed(said, "value") ?? "");
                    break;
                case VbaControlKind.ListBox when Yes(said, "multiple"):
                    Say("MultiSelect", 1);
                    break;
                case VbaControlKind.ScrollBar or VbaControlKind.SpinButton:
                    var least = Whole(said, "min-value", 0);
                    Say("Max", Math.Max(least, Whole(said, "max-value", 100)));
                    Say("Min", least);
                    Say("SmallChange", Whole(said, "step-size", 1));
                    Say("LargeChange", Whole(said, "page-step-size", 10));
                    Say("Value", Whole(said, "value", least));
                    break;
            }
        });
        if (kind is VbaControlKind.ComboBox or VbaControlKind.ListBox && Cells(sheet, said, "source-cell-range") is { } entries)
            Try(() => control.InputRange = entries);
        if (Cells(sheet, said, "linked-cell") is not { } link || ControlCells.Find(sheet, link) is not var (home, range))
            return;
        // The cell says what the control shows.
        var held = home[range.Row, range.Column];
        object? shown = kind switch
        {
            VbaControlKind.CheckBox or VbaControlKind.ToggleButton or VbaControlKind.OptionButton => held.Kind == ValueKind.Logical ? held.Logical : held.IsNumber ? held.Number != 0 : null,
            VbaControlKind.ScrollBar or VbaControlKind.SpinButton => held.IsNumber ? (int)Math.Clamp(held.Number, int.MinValue, int.MaxValue) : null,
            _ => held.IsEmpty ? null : home.Text(range.Row, range.Column),
        };
        if (shown != null)
            Try(() => control.Change(design => design["Value"] = shown));
        Try(() => control.LinkedCell = link);
    }
}
