using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Ods;

// The controls on the sheets: what each is and does stands in the sheet's form, where it stands in the drawing.
sealed partial class OdsWriter
{
    /// <summary>The namespace of the word by which our own reader knows an ActiveX control again.</summary>
    internal const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>What LibreOffice calls the kinds of its controls by.</summary>
    const string Kit = "ooo:com.sun.star.form.component.";

    /// <summary>The ids of the controls in the forms, by their sheets and the number of drawings below them.</summary>
    readonly Dictionary<(Worksheet Sheet, int Over), string> controls = [];

    static XName Form(string name) => OdfNs.Form + name;

    /// <summary>The form of a sheet, which holds its controls.</summary>
    void Forms(Worksheet sheet)
    {
        var made = new List<XElement>();
        var over = 0;
        foreach (var drawing in sheet.Drawings)
        {
            var control = drawing.Control is { } plain ? Formed(plain) : drawing.ActiveX is { } active ? Formed(active) : null;
            if (control != null)
            {
                var id = controls[(sheet, over)] = marks?.Of(sheet, drawing.ShapeId) is { } known ? $"control{known}_{sheet.Index}" : (told != null ? "new" : "control") + (controls.Count + 1).ToString(CultureInfo.InvariantCulture);
                control.SetAttributeValue(OdfNs.Xml + "id", id);
                control.SetAttributeValue(Form("id"), id);
                if (!drawing.Prints && control.Name != Form("frame") && control.Name != Form("fixed-text"))
                    control.SetAttributeValue(Form("printable"), "false");
                made.Add(control);
            }
            over++;
        }
        if (made.Count == 0)
            return;
        body.Raw(Bare(new XElement(OdfNs.Office + "forms", new XAttribute(Form("automatic-focus"), "false"), new XAttribute(Form("apply-design-mode"), "false"),
            new XElement(Form("form"), new XAttribute(Form("name"), "Form"), new XAttribute(Form("control-implementation"), Kit + "Form"), made))));
    }

    /// <summary>Where a control stands, and what its letters look like.</summary>
    XElement Placed(SheetDrawing drawing, string id, double left, double top)
    {
        const double Emu = OdfUnits.EmuPerPoint;
        var style = output.Styles.Style("graphic", new XElement(OdfNs.Style + "graphic-properties", new XAttribute(OdfNs.Style + "protect", "none")));
        var control = drawing.Control;
        var runs = control?.TextRuns;
        var (face, size) = runs is [var first, ..] ? (first.Font.Name, first.Font.Size) : drawing.ActiveX is { } active && active.HasProperty("FontName") ? (active["FontName"] as string, Number(active["FontSize"]) ?? 8) : (null, 8);
        var letters = output.Styles.Style("paragraph",
            control is { Kind: ControlKind.Button } ? new XElement(OdfNs.Style + "paragraph-properties", new XAttribute(OdfNs.Fo + "text-align", "center")) : null,
            new XElement(OdfNs.Style + "text-properties", face is { Length: > 0 } ? new XAttribute(OdfNs.Fo + "font-family", Family(face)) : null, new XAttribute(OdfNs.Fo + "font-size", Points(size))));
        return new XElement(Drawn("control"), new XAttribute(Drawn("name"), Clean(drawing.Name)), new XAttribute(Drawn("style-name"), style), new XAttribute(Drawn("text-style-name"), letters),
            OdfShapeWriter.Place((left * Emu, top * Emu, drawing.Width * Emu, drawing.Height * Emu), drawing.Rotation), new XAttribute(Drawn("control"), id),
            drawing.Description is { Length: > 0 } words ? new XElement(OdfNs.Svg + "desc", Clean(words)) : null);
    }

    static string Family(string face) => face.Contains(' ') ? "'" + Clean(face).Replace("'", "", StringComparison.Ordinal) + "'" : Clean(face);

    static double? Number(object? value) => value is IConvertible and not string ? Convert.ToDouble(value, CultureInfo.InvariantCulture) : null;

    static string Whole(object? value) => ((long)(Number(value) ?? 0)).ToString(CultureInfo.InvariantCulture);

    static XElement Made(string kind, string? implementation, string name) =>
        new(Form(kind), new XAttribute(Form("name"), Clean(name)), implementation != null ? new XAttribute(Form("control-implementation"), Kit + implementation) : null);

    static XAttribute Flag(string name, bool on) => new(Form(name), on ? "true" : "false");

    /// <summary>The cells a control takes its entries from or gives its value to, one of them or all; nothing for a name of none.</summary>
    static XAttribute? Cells(Worksheet home, string? reference, string name) => ControlCells.Find(home, reference) is var (sheet, cells)
        ? new XAttribute(Form(name), OdsFormulaWriter.Address(sheet, name == "linked-cell" ? new RangeRef(cells.Row, cells.Column, cells.Row, cells.Column) : cells)) : null;

    static void State(XElement made, ControlState state)
    {
        var said = state switch { ControlState.On => "checked", ControlState.Mixed => "unknown", _ => "unchecked" };
        made.Add(new XAttribute(Form("state"), said), new XAttribute(Form("current-state"), said));
        if (state == ControlState.Mixed)
            made.Add(Flag("is-tristate", true));
    }

    static void Options(XElement made, IEnumerable<string> entries, IReadOnlyList<int> chosen)
    {
        var number = 0;
        foreach (var entry in entries)
        {
            var on = chosen.Contains(++number);
            made.Add(new XElement(Form("option"), new XAttribute(Form("label"), Clean(entry)), on ? new XAttribute(Form("current-selected"), "true") : null, on ? new XAttribute(Form("selected"), "true") : null));
        }
    }

    /// <summary>A label, in which a tilde would mark the letter that calls the control.</summary>
    static XAttribute Label(string text) => new(Form("label"), Clean(text).Replace("~", "~~", StringComparison.Ordinal));

    /// <summary>What a form control is and does; null for one the format has no word for.</summary>
    static XElement? Formed(SheetControl control)
    {
        var (sheet, name) = (control.Sheet, control.Name);
        XElement made;
        switch (control.Kind)
        {
            case ControlKind.Button:
                made = Made("button", "CommandButton", name);
                made.Add(Label(control.Text));
                break;
            case ControlKind.CheckBox:
                made = Made("checkbox", "CheckBox", name);
                made.Add(Label(control.Text), Cells(sheet, control.LinkedCell, "linked-cell"));
                State(made, control.State);
                break;
            case ControlKind.OptionButton:
                // Those with one name belong together; the cell gets what the one that is on says.
                var group = control.Group;
                made = Made("radio", "RadioButton", "Group " + group[0].Name);
                var on = control.State == ControlState.On;
                var number = 1;
                while (number < group.Count && group[number - 1].Name != name)
                    number++;
                made.Add(Label(control.Text), new XAttribute(Form("value"), Whole(number)), Flag("selected", on), Flag("current-selected", on), Cells(sheet, control.LinkedCell, "linked-cell"));
                break;
            case ControlKind.GroupBox:
                made = Made("frame", "GroupBox", name);
                made.Add(Label(control.Text));
                break;
            case ControlKind.Label:
                made = Made("fixed-text", "FixedText", name);
                made.Add(Label(control.Text), Flag("multi-line", true));
                break;
            case ControlKind.ListBox or ControlKind.DropDown:
                made = Made("listbox", "ListBox", name);
                made.Add(Flag("dropdown", control.Kind == ControlKind.DropDown), control.Kind == ControlKind.DropDown ? new XAttribute(Form("size"), Whole(control.DropDownLines)) : null,
                    new XAttribute(Form("bound-column"), "1"), control.Selection != ListSelection.Single ? Flag("multiple", true) : null);
                if (Cells(sheet, control.LinkedCell, "linked-cell") is { } link)
                    made.Add(link, new XAttribute(Form("list-linkage-type"), "selection-indices"));
                if (Cells(sheet, control.InputRange, "source-cell-range") is { } source)
                    made.Add(new XAttribute(Form("list-source-type"), "table"), source);
                else
                    Options(made, control.Items, control.SelectedEntries);
                break;
            case ControlKind.ScrollBar or ControlKind.Spinner:
                made = Range(name, control.Kind == ControlKind.Spinner, control.Horizontal, control.Minimum, control.Maximum, control.SmallChange, control.LargeChange, control.Value);
                made.Add(Cells(sheet, control.LinkedCell, "linked-cell"));
                break;
            default:
                return null;
        }
        if (!control.Enabled)
            made.Add(Flag("disabled", true));
        return made;
    }

    static XElement Range(string name, bool spins, bool lies, object? least, object? most, object? step, object? page, object? value)
    {
        var made = Made("value-range", spins ? "SpinButton" : "ScrollBar", name);
        made.Add(new XAttribute(Form("orientation"), lies ? "horizontal" : "vertical"), new XAttribute(Form("min-value"), Whole(least)), new XAttribute(Form("max-value"), Whole(most)),
            new XAttribute(Form("step-size"), Whole(step)), new XAttribute(Form("page-step-size"), Whole(page)), new XAttribute(Form("value"), Whole(value)));
        return made;
    }

    /// <summary>What an ActiveX control is and does; null for a picture and for a control of another program, which show what they show.</summary>
    static XElement? Formed(ActiveXControl control)
    {
        var (sheet, name) = (control.Drawing.Sheet, control.Drawing.Name);
        string Text(string property) => control.HasProperty(property) ? Convert.ToString(control[property], CultureInfo.InvariantCulture) ?? "" : "";
        bool Is(string property) => control.HasProperty(property) && control[property] is true;
        var link = Cells(sheet, control.LinkedCell, "linked-cell");
        XElement made;
        switch (control.Kind)
        {
            case VbaControlKind.CommandButton:
                made = Made("button", "CommandButton", name);
                made.Add(Label(control.Caption));
                break;
            case VbaControlKind.ToggleButton:
                made = Made("button", "CommandButton", name);
                made.Add(Label(control.Caption), Flag("toggle", true), control.Value is true ? new XAttribute(XNamespace.Get(Main) + "checked", "Checked") : null);
                break;
            case VbaControlKind.CheckBox:
                made = Made("checkbox", "CheckBox", name);
                made.Add(Label(control.Caption), link);
                State(made, control.Value switch { true => ControlState.On, false => ControlState.Off, _ => ControlState.Mixed });
                break;
            case VbaControlKind.OptionButton:
                made = Made("radio", "RadioButton", Text("GroupName") is { Length: > 0 } group ? group : sheet.Name);
                made.Add(Label(control.Caption), Flag("selected", control.Value is true), Flag("current-selected", control.Value is true), link);
                break;
            case VbaControlKind.Label:
                made = Made("fixed-text", "FixedText", name);
                made.Add(Label(control.Caption), Flag("multi-line", true));
                break;
            case VbaControlKind.TextBox:
                var secret = Text("PasswordChar");
                made = secret.Length > 0 ? Made("password", "TextField", name) : Is("MultiLine") ? Made("textarea", "TextField", name) : Made("text", "TextField", name);
                if (secret.Length > 0)
                    made.Add(new XAttribute(Form("echo-char"), Clean(secret[..1])));
                else if (Text("Text") is { Length: > 0 } text)
                    made.Add(new XAttribute(Form("current-value"), Clean(text)));
                if (Text("MaxLength") is { Length: > 0 } most && most != "0")
                    made.Add(new XAttribute(Form("max-length"), most));
                made.Add(link);
                break;
            case VbaControlKind.ComboBox or VbaControlKind.ListBox:
                var free = control.Kind == VbaControlKind.ComboBox && Text("Style") != "2";
                made = free ? Made("combobox", "ComboBox", name) : Made("listbox", "ListBox", name);
                made.Add(Flag("dropdown", control.Kind == VbaControlKind.ComboBox), Text("ListRows") is { Length: > 0 } lines ? new XAttribute(Form("size"), lines) : null);
                if (!free)
                    made.Add(new XAttribute(Form("bound-column"), "1"), Text("MultiSelect") is "" or "0" ? null : Flag("multiple", true), link != null ? new XAttribute(Form("list-linkage-type"), "selection") : null);
                else if (Text("Text") is { Length: > 0 } chosen)
                    made.Add(new XAttribute(Form("current-value"), Clean(chosen)));
                if (Cells(sheet, control.InputRange, "source-cell-range") is { } source)
                    made.Add(new XAttribute(Form("list-source-type"), "table"), source);
                made.Add(link);
                break;
            case VbaControlKind.ScrollBar or VbaControlKind.SpinButton:
                // Where they do not say it (-1) they lie if they are wider than high.
                var lies = Text("Orientation") is "1" || Text("Orientation") is not "0" && control.Drawing.Width > control.Drawing.Height;
                made = Range(name, control.Kind == VbaControlKind.SpinButton, lies, control["Min"], control["Max"], control["SmallChange"], control.HasProperty("LargeChange") ? control["LargeChange"] : 1, control.Value);
                made.Add(link);
                break;
            default:
                return null;
        }
        if (!control.Enabled)
            made.Add(Flag("disabled", true));
        made.Add(new XAttribute(XNamespace.Get(Main) + "progId", control.ProgramId));
        return made;
    }
}
