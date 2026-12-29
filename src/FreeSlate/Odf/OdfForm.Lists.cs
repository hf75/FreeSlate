using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Xlsx.Databases;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Odf;

// What a form shows several rows in: lists, and tables of rows.
sealed partial class OdfForm
{
    /// <summary>The most entries of a list that are written down; the one that is chosen always is.</summary>
    const int MaxEntries = 2000;

    /// <summary>How high the heading and a row of a table are, in points.</summary>
    const double Heading = 15, Row = 13.4;

    readonly Dictionary<XElement, List<(string Label, object? Value)>> lists = [];

    /// <summary>What the lists ask, which reads a table once for all of them.</summary>
    OdfAsking? asked;

    /// <summary>
    /// The entries of a list: its own, or what it takes from the database, the first column shown and the one it is bound to the value (the second where it does
    /// not say, measured).
    /// </summary>
    List<(string Label, object? Value)> Entries(XElement control)
    {
        if (lists.TryGetValue(control, out var known))
            return known;
        var type = (string?)control.Attribute(F + "list-source-type");
        if (IsOwn(control))
            return lists[control] = [.. control.Elements().Where(e => e.Name == F + "option" || e.Name == F + "item").Select(o => ((string?)o.Attribute(F + "label") ?? "", (object?)((string?)o.Attribute(F + "value") ?? (string?)o.Attribute(F + "label"))))];
        try
        {
            if ((string?)control.Attribute(F + "list-source") is not { Length: > 0 } source || database.Rows(source, type is "sql" or "sql-pass-through", null, _ => null, asked ??= database.Asking(null)) is not { } rows)
                return lists[control] = [];
            if (type == "table-fields")
                return lists[control] = [.. rows.Columns.Select(c => (c.Name, (object?)c.Name))];
            var bound = control.Name == F + "combobox" ? 0 : OdfUnits.Whole((string?)control.Attribute(F + "bound-column")) ?? 1;
            return lists[control] = rows.Columns.Count == 0 ? [] : [.. rows.Rows.Select(r => (Text(r[0], rows.Columns[0], false), bound >= 0 && bound < r.Count ? r[bound] : null))];
        }
        catch (FormatException)
        {
            return lists[control] = [];
        }
    }

    /// <summary>Whether the entries of a list stand in the form itself.</summary>
    static bool IsOwn(XElement control) => (string?)control.Attribute(F + "list-source-type") is null or "value-list";

    /// <summary>Gives a list its entries, and has the one chosen that stands for the value of its column.</summary>
    void Choose(XElement control, Shown at, int column)
    {
        var (isList, isOwn) = (control.Name == F + "listbox", IsOwn(control));
        var entries = Entries(control);
        var chosen = isList && column >= 0 && at.Row >= 0 ? entries.FindIndex(e => Alike(e.Value, at.Value(column), at.Rows!.Columns[column])) : -1;
        if (!isOwn)
        {
            control.Elements().Where(e => e.Name == F + "option" || e.Name == F + "item").Remove();
            control.Add(entries.Where((_, i) => i < MaxEntries || i == chosen).Select(e => isList
                ? new XElement(F + "option", new XAttribute(F + "label", OdfMeta.Clean(e.Label)), e.Value is null or byte[] ? null : new XAttribute(F + "value", OdfMeta.Clean(OdfReportValues.Raw(e.Value))))
                : new XElement(F + "item", new XAttribute(F + "label", OdfMeta.Clean(e.Label)))));
        }
        if (!isList || column < 0)
            return;
        var place = 0;
        foreach (var option in control.Elements(F + "option"))
        {
            // Of a new record what the list begins with is chosen.
            option.SetAttributeValue(F + "current-selected", at.Row < 0 ? (string?)option.Attribute(F + "selected") : place == Math.Min(chosen, isOwn ? chosen : MaxEntries) ? "true" : null);
            if (at.Row >= 0)
                option.SetAttributeValue(F + "selected", null);
            place++;
        }
    }

    /// <summary>
    /// Writes the rows of a table into it, as many as it has room for: for each a {urn:freeslate:layout}row with a cell for each of the columns that are shown. It
    /// begins at its first row, or where the record it stands at is the last one seen; behind the last row stands an empty one for a new record.
    /// </summary>
    void Grid(XElement grid, XElement form, Shown at)
    {
        var (rows, columns) = (at.Rows!, new List<(XElement? Control, int Column, NumberFormat? Format, string Kind, string? Align)>());
        foreach (var column in grid.Elements(F + "column"))
        {
            var control = column.Elements().FirstOrDefault(e => e.Name.Namespace == F && e.Name.LocalName != "properties");
            if (control != null && Property(control, "Hidden") == "true")
                continue;
            var look = (string?)column.Attribute(F + "text-style-name");
            var (format, kind) = Style(look, "paragraph");
            columns.Add((control, (string?)control?.Attribute(F + "data-field") is { Length: > 0 } field ? rows.Find(field) : -1, format, kind, styles.Find(look, "paragraph")?.Get("paragraph", "fo:text-align")));
        }
        var shape = (string?)grid.Attribute(OdfNs.Xml + "id") is { } id && shapes.TryGetValue(id, out var drawn) || (string?)grid.Attribute(F + "id") is { } old && shapes.TryGetValue(old, out drawn) ? drawn : null;
        var room = Math.Clamp((int)Math.Ceiling(((OdfUnits.Points((string?)shape?.Attribute(OdfNs.Svg + "height")) ?? 800) - Heading) / Row), 1, 500);
        grid.Elements(Wml.Own + "row").Remove();
        var first = Math.Max(0, at.Row - room + 1);
        for (var r = first; r < rows.Rows.Count && r < first + room; r++)
            grid.Add(new XElement(Wml.Own + "row", columns.Select(c => Cell(c.Control, c.Column >= 0 ? rows.Rows[r][c.Column] : null, c.Column >= 0 ? rows.Columns[c.Column] : null, c.Format, c.Kind, c.Align))));
        // Where there is no other row, the boxes of the empty one are seen.
        if (first + room > rows.Rows.Count && (string?)form.Attribute(F + "allow-inserts") != "false")
            grid.Add(new XElement(Wml.Own + "row", columns.Select(c => rows.Rows.Count == 0 && c.Control != null && Kind(c.Control) == "checkbox" && c.Column >= 0 ? Cell(c.Control, false, rows.Columns[c.Column], null, "", c.Align) : new XElement(Wml.Own + "cell"))));
    }

    /// <summary>A cell of a table: what the control of its column shows of the value, numbers and days at its end, what is true or not in its middle (measured).</summary>
    XElement Cell(XElement? control, object? value, DatabaseColumn? column, NumberFormat? format, string kind, string? align)
    {
        var (text, side) = ("", "start");
        if (control != null && column != null && Kind(control) is var what)
        {
            if (what == "checkbox")
                (text, side) = (IsTrue(control, value) switch { true => "\u2612", null when (string?)control.Attribute(F + "is-tristate") == "true" => "\u25A3", null when (string?)control.Attribute(F + "state") == "checked" => "\u2612", _ => "\u2610" }, "center");
            else if (value is not (null or byte[]))
            {
                side = value switch { string => "start", bool => "center", _ => "end" };
                switch (what)
                {
                    case "listbox":
                        (text, side) = (Entries(control).Find(e => Alike(e.Value, value, column)).Label ?? "", "start");
                        break;
                    case "combobox":
                        (text, side) = (Text(value, column, false), "start");
                        break;
                    case "number" or "currency":
                        var places = Math.Clamp(OdfUnits.Whole(Property(control, "DecimalAccuracy")) ?? 2, 0, 20);
                        text = OdfReportValues.Shown(double.Parse(NumberText(value), NumberStyles.Float, CultureInfo.InvariantCulture), (Property(control, "ShowThousandsSeparator") == "true" ? "#,##0" : "0") + (places > 0 ? "." + new string('0', places) : ""), culture);
                        if (what == "currency")
                        {
                            var sign = Property(control, "CurrencySymbol") is { Length: > 0 } own ? own : culture.CurrencySymbol;
                            // Where the column does not say it, the sign stands where the language has it, "EUR20.25" and "20,25 EUR" (measured).
                            text = Property(control, "PrependCurrencySymbol") == "true" ? sign + " " + text : culture.Words.CurrencyAfter ? text + " " + sign
                                : (text.StartsWith('-') ? "-" : "") + sign + (culture.Region?.Positive == 2 ? " " : "") + text.TrimStart('-');
                        }
                        side = "end";
                        break;
                    case "date":
                        text = Day(value) is not { } day ? "" : format != null ? OdfReportValues.Shown(day, format, culture).Text : OdfDays.Day(day, culture);
                        side = "end";
                        break;
                    case "time":
                        text = Clock(value) is not { } time ? "" : format != null ? OdfReportValues.Shown(time, format, culture).Text : time.ToString("hh\\:mm", CultureInfo.InvariantCulture);
                        side = "start";
                        break;
                    case "pattern":
                        (text, side) = (Masked(control, Text(value, column, false)), "start");
                        break;
                    case "formatted-text":
                        text = format != null ? Formatted(control, value, format, kind).Text : Text(value, column, true);
                        break;
                    default:
                        text = Text(value, column, false);
                        break;
                }
            }
        }
        return new XElement(Wml.Own + "cell", (align ?? side) is not ("start" or "left") and var to ? new XAttribute(OdfNs.Fo + "text-align", to) : null, OdfMeta.Clean(text));
    }
}
