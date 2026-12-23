using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The settings of a form control by the names its own part gives them (formControlPr, [MS-XLSX] 2.6), and how the VML
/// says the same in x:ClientData: under a name of its own for some, a yes as an empty element.
/// </summary>
static class ControlProperties
{
    static readonly (ControlKind Kind, string Name, string Legacy)[] Kinds =
    [
        (ControlKind.Button, "Button", "Button"), (ControlKind.CheckBox, "CheckBox", "Checkbox"), (ControlKind.OptionButton, "Radio", "Radio"), (ControlKind.GroupBox, "GBox", "GBox"),
        (ControlKind.Label, "Label", "Label"), (ControlKind.ListBox, "List", "List"), (ControlKind.DropDown, "Drop", "Drop"), (ControlKind.ScrollBar, "Scroll", "Scroll"),
        (ControlKind.Spinner, "Spin", "Spin"), (ControlKind.EditBox, "EditBox", "Edit"), (ControlKind.Dialog, "Dialog", "Dialog"),
    ];

    /// <summary>The kind of control a name of either form stands for; null for another object.</summary>
    public static ControlKind? KindOf(string name)
    {
        foreach (var kind in Kinds)
        {
            if (kind.Name == name || kind.Legacy == name)
                return kind.Kind;
        }
        return null;
    }

    public static string Name(ControlKind kind) => Kinds[(int)kind].Name;

    public static string Legacy(ControlKind kind) => Kinds[(int)kind].Legacy;

    /// <summary>The settings that say yes by standing there.</summary>
    static bool IsFlag(string name) => name is "colored" or "firstButton" or "horiz" or "justLastX" or "noThreeD" or "noThreeD2" or "multiLine" or "verticalBar" or "passwordEdit" or "lockText";

    static string LegacyName(ControlKind kind, string name) => name switch
    {
        // A list says under another name than the other controls that it is flat.
        "noThreeD" when kind is ControlKind.ListBox or ControlKind.DropDown => "NoThreeD2",
        "editVal" => "VTEdit", "verticalBar" => "VScroll", "passwordEdit" => "SecretEdit", "seltype" => "SelType", "itemLst" => "ListItem",
        _ => char.ToUpperInvariant(name[0]) + name[1..],
    };

    /// <summary>What a control's setting says: from its part, else from the VML; null for one that says nothing.</summary>
    public static string? Get(KeptObject kept, ControlKind kind, string name)
    {
        // Excel writes the cell a button shows into the VML alone (measured), though its part could say it.
        if (kept.Settings is { } settings && (settings.Attribute(name) != null || name != "fmlaTxbx"))
            return (string?)settings.Attribute(name);
        if (kept.Shape?.Field(LegacyName(kind, name)) is not { } text)
            return null;
        if (IsFlag(name))
            return kept.Shape.Flag(LegacyName(kind, name), true) ? "1" : "0";
        return name switch
        {
            "checked" => text switch { "1" => "Checked", "2" => "Mixed", _ => "Unchecked" },
            "seltype" => text switch { "Multi" => "multi", "Extend" => "extended", _ => "single" },
            "dropStyle" => text switch { "ComboEdit" => "comboedit", "Simple" => "simple", _ => "combo" },
            "editVal" => text.ToLowerInvariant(),
            _ => text,
        };
    }

    public static int Number(KeptObject kept, ControlKind kind, string name, int usual) =>
        double.TryParse(Get(kept, kind, name), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && Math.Abs(value) <= int.MaxValue ? (int)value : usual;

    public static bool Flag(KeptObject kept, ControlKind kind, string name) => Get(kept, kind, name) is "1" or "true" or "on";

    /// <summary>Sets one of a control's settings in both of its copies; null takes it out.</summary>
    public static void Set(KeptObject kept, ControlKind kind, string name, string? value)
    {
        if (kept.Settings is { } settings && (string?)settings.Attribute(name) != value && (name != "fmlaTxbx" || settings.Attribute(name) != null))
        {
            Put(settings, name, value);
            kept.Changed("settings");
        }
        var said = value == null ? null : IsFlag(name) ? value is "1" ? "" : null : name switch
        {
            "checked" => value switch { "Checked" => "1", "Mixed" => "2", _ => null },
            "seltype" => value switch { "multi" => "Multi", "extended" => "Extend", _ => "Single" },
            "dropStyle" => value switch { "comboedit" => "ComboEdit", "simple" => "Simple", _ => "Combo" },
            "editVal" => char.ToUpperInvariant(value[0]) + value[1..],
            _ => value,
        };
        // A list says in the VML also that it takes a single choice, and nothing of entries of which none is chosen.
        if (name == "seltype" && value == null)
            said = "Single";
        if (name == "multiSel" && value == "")
            said = null;
        kept.Shape?.Set(LegacyName(kind, name), said == null ? null : [said]);
        kept.Changed("legacy");
    }

    /// <summary>Excel writes a control's settings in the order of their names behind its kind.</summary>
    static void Put(XElement settings, string name, string? value)
    {
        var attributes = settings.Attributes().Where(a => a.Name != name).ToList();
        if (value != null)
        {
            var at = attributes.FindIndex(a => !a.IsNamespaceDeclaration && a.Name.LocalName != "objectType" && string.CompareOrdinal(a.Name.LocalName, name) > 0);
            attributes.Insert(at < 0 ? attributes.Count : at, new XAttribute(name, value));
        }
        settings.ReplaceAttributes(attributes);
    }

    /// <summary>The entries a list has of its own, without cells to take them from.</summary>
    public static List<string> Items(KeptObject kept) => kept.Settings is { } settings
        ? [.. settings.Elements().Where(e => e.Name.LocalName == "itemLst").Elements().Select(e => (string?)e.Attribute("val") ?? "")]
        : [.. kept.Shape?.Client?.Elements(LegacyDrawing.X + "ListItem").Select(e => e.Value) ?? []];

    public static void SetItems(KeptObject kept, IReadOnlyList<string> items)
    {
        if (kept.Settings is { } settings)
        {
            settings.Elements().Where(e => e.Name.LocalName == "itemLst").Remove();
            if (items.Count > 0)
                settings.AddFirst(new XElement(settings.Name.Namespace + "itemLst", items.Select(i => new XElement(settings.Name.Namespace + "item", new XAttribute("val", i)))));
            kept.Changed("settings");
        }
        kept.Shape?.Set("ListItem", items.Count > 0 ? [.. items] : null);
        kept.Changed("legacy");
    }
}
