using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// What settings.xml says about the window: the table in front, and for each table where the cursor stands, how the
/// window is split or frozen, the zoom, whether the grid shows. The settings of the view (ooo:view-settings) are read,
/// those of the document (ooo:configuration-settings) as defaults for every table.
/// </summary>
sealed class OdsSettings
{
    /// <summary>The name of the table in front.</summary>
    public string? ActiveTable { get; private set; }

    /// <summary>The settings of each table by its name: the items of the table's entry, by name.</summary>
    public Dictionary<string, Dictionary<string, string>> Tables { get; } = new(StringComparer.Ordinal);

    /// <summary>The view's own items (ShowGrid, HasColumnRowHeaders, ShowZeroValues …), by name.</summary>
    public Dictionary<string, string> View { get; } = new(StringComparer.Ordinal);

    /// <summary>The items of the document itself (ooo:configuration-settings), by name.</summary>
    public Dictionary<string, string> Document { get; } = new(StringComparer.Ordinal);

    public static OdsSettings Read(byte[] bytes)
    {
        var settings = new OdsSettings();
        try
        {
            using var reader = OdfPackage.Reader(bytes);
            var root = XDocument.Load(reader).Root;
            if (root == null)
                return settings;
            foreach (var set in root.Descendants(OdsNs.XConfig + "config-item-set"))
            {
                if ((string?)set.Attribute(OdsNs.XConfig + "name") == "ooo:configuration-settings")
                {
                    foreach (var item in set.Elements(OdsNs.XConfig + "config-item"))
                        settings.Document.TryAdd((string?)item.Attribute(OdsNs.XConfig + "name") ?? "", item.Value);
                }
                if ((string?)set.Attribute(OdsNs.XConfig + "name") != "ooo:view-settings")
                    continue;
                var views = set.Elements(OdsNs.XConfig + "config-item-map-indexed").FirstOrDefault(e => (string?)e.Attribute(OdsNs.XConfig + "name") == "Views");
                var view = views?.Elements(OdsNs.XConfig + "config-item-map-entry").FirstOrDefault();
                if (view == null)
                    continue;
                foreach (var item in view.Elements(OdsNs.XConfig + "config-item"))
                {
                    if ((string?)item.Attribute(OdsNs.XConfig + "name") is { } name)
                        settings.View[name] = item.Value;
                }
                settings.ActiveTable = settings.View.GetValueOrDefault("ActiveTable");
                var tables = view.Elements(OdsNs.XConfig + "config-item-map-named").FirstOrDefault(e => (string?)e.Attribute(OdsNs.XConfig + "name") == "Tables");
                foreach (var entry in tables?.Elements(OdsNs.XConfig + "config-item-map-entry") ?? [])
                {
                    if ((string?)entry.Attribute(OdsNs.XConfig + "name") is not { } table)
                        continue;
                    var items = new Dictionary<string, string>(StringComparer.Ordinal);
                    foreach (var item in entry.Elements(OdsNs.XConfig + "config-item"))
                    {
                        if ((string?)item.Attribute(OdsNs.XConfig + "name") is { } name)
                            items[name] = item.Value;
                    }
                    settings.Tables.TryAdd(table, items);
                }
            }
        }
        catch (XmlException)
        {
            // Settings that cannot be read are no settings: the file opens without them.
        }
        return settings;
    }

    /// <summary>A table's integer setting; null where it has none.</summary>
    public int? Integer(string table, string name) =>
        Tables.TryGetValue(table, out var items) && items.TryGetValue(name, out var text)
        && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>A table's logical setting, the view's where the table has none.</summary>
    public bool? Flag(string table, string name)
    {
        var text = Tables.TryGetValue(table, out var items) && items.TryGetValue(name, out var own) ? own : View.GetValueOrDefault(name);
        return text switch { "true" => true, "false" => false, _ => null };
    }
}

/// <summary>A validation of cells' contents (table:content-validation) as the data validation of a workbook.</summary>
sealed class OdsValidation
{
    public string? Condition { get; private init; }
    public string? BaseCell { get; private init; }
    public bool AllowEmpty { get; private init; } = true;
    public string DisplayList { get; private init; } = "unsorted";
    public string? HelpTitle { get; private init; }
    public string? HelpText { get; private init; }
    public bool HelpShown { get; private init; }
    public string? ErrorTitle { get; private init; }
    public string? ErrorText { get; private init; }
    public bool ErrorShown { get; private init; }
    public string ErrorKind { get; private init; } = "stop";

    public static OdsValidation Read(XElement element)
    {
        var help = element.Element(OdsNs.XTable + "help-message");
        var error = element.Element(OdsNs.XTable + "error-message");
        return new OdsValidation
        {
            Condition = (string?)element.Attribute(OdsNs.XTable + "condition"),
            BaseCell = (string?)element.Attribute(OdsNs.XTable + "base-cell-address"),
            AllowEmpty = (string?)element.Attribute(OdsNs.XTable + "allow-empty-cell") != "false",
            DisplayList = (string?)element.Attribute(OdsNs.XTable + "display-list") ?? "unsorted",
            HelpTitle = (string?)help?.Attribute(OdsNs.XTable + "title"),
            HelpText = help == null ? null : string.Join("\n", help.Elements(OdsNs.XText + "p").Select(p => p.Value)),
            HelpShown = help != null && (string?)help.Attribute(OdsNs.XTable + "display") == "true",
            ErrorTitle = (string?)error?.Attribute(OdsNs.XTable + "title"),
            ErrorText = error == null ? null : string.Join("\n", error.Elements(OdsNs.XText + "p").Select(p => p.Value)),
            ErrorShown = error != null && (string?)error.Attribute(OdsNs.XTable + "display") == "true",
            ErrorKind = (string?)error?.Attribute(OdsNs.XTable + "message-type") ?? "stop",
        };
    }
}
