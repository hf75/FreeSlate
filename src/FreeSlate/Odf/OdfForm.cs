using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Odf;

/// <summary>
/// A form of a database: a document whose controls are bound to the columns of a table, a query or a statement. It is filled as LibreOffice shows it: its
/// fields have the values of one record, a form within it the first of those that belong to this record, a table of it its rows, a list the entries it takes from the database.
/// </summary>
sealed partial class OdfForm
{
    static readonly XNamespace F = OdfNs.Form;

    /// <summary>How deep forms may lie within each other.</summary>
    const int MaxDepth = 64;

    /// <summary>What the parameters are called by which a form within another one finds its rows.</summary>
    const string Link = "fsLinked";

    readonly Database database;
    readonly Culture culture;

    /// <summary>The content of the document: content.xml, or the whole of a flat one.</summary>
    readonly XElement content;

    readonly OdsStyles styles = new() { ByOthers = true };
    readonly Dictionary<string, XElement> shapes = new(StringComparer.Ordinal);
    readonly List<(string Name, string Type, byte[]? Bytes)> pictures = [];
    readonly Func<string, bool> isTaken;

    OdfForm(OdfPackage package, Database database)
    {
        (this.database, culture) = (database, database.Book.Culture);
        try
        {
            content = OdfPackage.Xml(package.Flat ? package.Whole : package.Read("content.xml")).Root!;
        }
        catch (XmlException e)
        {
            throw new InvalidDataException("The form is damaged: its content can not be read.", e);
        }
        isTaken = package.Exists;
        if (package.Beside("styles.xml") is { } common)
            styles.Read(common, content: false);
        styles.Read(content, content: true);
        foreach (var shape in content.Descendants(OdfNs.Draw + "control"))
        {
            if ((string?)shape.Attribute(OdfNs.Draw + "control") is { } id)
                shapes.TryAdd(id, shape);
        }
    }

    /// <summary>The document of a form as a file of its own.</summary>
    /// <exception cref="InvalidDataException">The file does not hold it.</exception>
    public static byte[] Document(OdfPackage package, OdfComponent form)
    {
        if (form.Folder is { } folder && package.Exists(folder + "content.xml"))
            return package.Part(folder, "application/vnd.oasis.opendocument." + (IsSheetIn(package, form) ? "spreadsheet" : "text"));
        if (form.Element.Element(OdfNs.Office + "document") is { } within)
            return OdfPackageWriter.Bytes(new XElement(within));
        throw new InvalidDataException($"The document of the form \"{form.Name}\" is not in the file.");
    }

    /// <summary>Whether a form is a spreadsheet; false for one that can not be read.</summary>
    public static bool IsSheetIn(OdfPackage package, OdfComponent form) =>
        ((form.Folder != null ? package.Beside(form.Folder + "content.xml") : form.Element.Element(OdfNs.Office + "document"))?.Element(OdfNs.Office + "body")?.Elements().FirstOrDefault())?.Name.LocalName == "spreadsheet";

    /// <summary>The rows of the first form of the document that has any; none where the database has nothing it asks for.</summary>
    public static DatabaseRows Records(byte[] document, Database database)
    {
        using var package = OdfPackage.Open(document);
        var form = new OdfForm(package, database);
        return form.Main() is { } main && form.Rows(main, null) is { } rows ? rows : new([], []);
    }

    /// <summary>The document with the values of a record.</summary>
    /// <param name="record">Which one of its first form it is, from 0; the others show their first one.</param>
    /// <exception cref="ArgumentOutOfRangeException">There are not as many.</exception>
    public static byte[] Filled(byte[] document, Database database, int record)
    {
        using var package = OdfPackage.Open(document);
        var form = new OdfForm(package, database);
        var main = form.Main();
        var known = record > 0 && main != null ? form.Rows(main, null) : null;
        if (record > 0 && record >= (known?.Rows.Count ?? 0))
            throw new ArgumentOutOfRangeException(nameof(record), record, $"The form has {known?.Rows.Count ?? 0} records.");
        foreach (var one in form.Own())
            form.Fill(one, null, ReferenceEquals(one, main) ? record : 0, 0);
        var bytes = OdfPackageWriter.Bytes(form.content);
        return package.Flat ? bytes : package.Again(new Dictionary<string, byte[]?>(StringComparer.Ordinal) { ["content.xml"] = bytes }, form.pictures);
    }

    /// <summary>The forms of the document that lie in no other.</summary>
    List<XElement> Own() => [.. content.Descendants(OdfNs.Office + "forms").Elements(F + "form")];

    XElement? Main() => Own().Find(f => (string?)f.Attribute(F + "command") is { Length: > 0 });

    // ---------------------------------------------------------------- the rows of forms

    /// <summary>What a form shows: its rows and the one it stands at, -1 for a new one; no rows for a form that has none to ask for.</summary>
    sealed record Shown(DatabaseRows? Rows, int Row)
    {
        public object? Value(int column) => Row >= 0 ? Rows!.Rows[Row][column] : null;
    }

    void Fill(XElement form, Shown? around, int record, int depth)
    {
        if (depth > MaxDepth)
            return;
        var rows = Rows(form, around);
        var shown = new Shown(rows, record < rows?.Rows.Count ? record : -1);
        foreach (var control in form.Elements().Where(e => e.Name.Namespace == F).ToList())
        {
            if (control.Name == F + "form")
                Fill(control, shown, 0, depth + 1);
            else if (rows == null)
                continue;
            else if (control.Name == F + "grid")
                Grid(control, form, shown);
            else
                Set(control, shown);
        }
    }

    /// <summary>
    /// The rows of a form: those of its table, query or statement which its filter lets through and which belong to the record of the form around it. Null where
    /// there is nothing to ask, or nobody gives a parameter it names: then its fields stay as they are.
    /// </summary>
    DatabaseRows? Rows(XElement form, Shown? around)
    {
        if ((string?)form.Attribute(F + "command") is not { Length: > 0 } command || around is { Rows: null } || !database.IsEmbedded)
            return null;
        // Fields of the form around it, and what must be like each here: a column, or a parameter of the statement. One that is not there counts nothing.
        var links = new List<(string Name, object? Value)>();
        if (around?.Rows is { } others)
        {
            var details = Names((string?)form.Attribute(F + "detail-fields"));
            foreach (var (name, detail) in Names((string?)form.Attribute(F + "master-fields")).Zip(details))
            {
                if (others.Find(name) is >= 0 and var column)
                    links.Add((detail, around.Value(column)));
            }
        }
        var isMissing = false;
        var asking = database.Asking(name =>
        {
            var place = name.StartsWith(Link, StringComparison.Ordinal) && int.TryParse(name.AsSpan(Link.Length), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : links.FindIndex(l => l.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            if (place >= 0 && place < links.Count)
                return links[place].Value;
            isMissing |= !database.Parameters.TryGetValue(name, out var value);
            return value;
        });
        try
        {
            // A filter holds unless the form says it does not; an order always does (measured).
            var filter = (string?)form.Attribute(F + "apply-filter") != "false" ? (string?)form.Attribute(F + "filter") : null;
            var rows = database.Rows(command, (string?)form.Attribute(F + "command-type") is not ("table" or "query"), filter, _ => (string?)form.Attribute(F + "order"), asking);
            if (rows == null || isMissing)
                return null;
            var conditions = links.Select((l, i) => (Column: rows.Find(l.Name), Place: i)).Where(l => l.Column >= 0).Select(l => $"{OdfStatement.NameText(rows.Columns[l.Column].Name)} = :{Link}{l.Place.ToString(CultureInfo.InvariantCulture)}");
            return OdfStatement.Arranged(rows, string.Join(" AND ", conditions), null, asking);
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>Names one after the other with commas between them, each of which may stand in quotation marks.</summary>
    static List<string> Names(string? text)
    {
        var names = new List<string>();
        var (name, isQuoted) = (new StringBuilder(), false);
        for (var i = 0; i <= (text?.Length ?? -1); i++)
        {
            if (i < text!.Length && text[i] == '"')
            {
                if (isQuoted && i + 1 < text.Length && text[i + 1] == '"')
                    name.Append(text[i++]);
                else
                    isQuoted = !isQuoted;
            }
            else if (i == text.Length || text[i] == ',' && !isQuoted)
            {
                if (name.ToString().Trim() is { Length: > 0 } said)
                    names.Add(said);
                name.Clear();
            }
            else
                name.Append(text[i]);
        }
        return names;
    }

    // ---------------------------------------------------------------- controls

    /// <summary>What a control is: LibreOffice says it more exactly beside the name the standard has for it.</summary>
    static string Kind(XElement control)
    {
        // Of what stands in a table its column says it.
        var said = (string?)control.Attribute(F + "control-implementation") ?? (control.Parent is { } column && column.Name == F + "column" ? (string?)column.Attribute(F + "control-implementation") : null) ?? "";
        return said[(said.LastIndexOfAny(['.', ':']) + 1)..] switch
        {
            "NumericField" => "number", "CurrencyField" => "currency", "DateField" => "date", "TimeField" => "time", "PatternField" => "pattern", "FormattedField" => "formatted-text", _ => control.Name.LocalName,
        };
    }

    static string? Property(XElement control, string name)
    {
        var said = control.Element(F + "properties")?.Elements(F + "property").FirstOrDefault(p => (string?)p.Attribute(F + "property-name") == name);
        return (string?)said?.Attribute(OdfNs.Office + "string-value") ?? (string?)said?.Attribute(OdfNs.Office + "value") ?? (string?)said?.Attribute(OdfNs.Office + "boolean-value");
    }

    /// <summary>Gives a control the value its column has in the record; one of a new record what it begins with.</summary>
    void Set(XElement control, Shown at)
    {
        var kind = Kind(control);
        // LibreOffice leaves a field whose column is not there as it is.
        var column = (string?)control.Attribute(F + "data-field") is { Length: > 0 } field ? at.Rows!.Find(field) : -1;
        var value = column >= 0 ? at.Value(column) : null;
        if (kind is "listbox" or "combobox")
            Choose(control, at, column);
        if (column < 0 || kind == "listbox")
            return;
        if (at.Row < 0)
        {
            switch (kind)
            {
                case "checkbox":
                    control.SetAttributeValue(F + "current-state", (string?)control.Attribute(F + "state") ?? "unchecked");
                    break;
                case "radio":
                    control.SetAttributeValue(F + "current-selected", (string?)control.Attribute(F + "selected") ?? "false");
                    break;
                case "image" or "image-frame":
                    control.SetAttributeValue(F + "image-data", null);
                    break;
                default:
                    Say(control, (string?)control.Attribute(F + "value") ?? "");
                    break;
            }
            return;
        }
        var described = at.Rows!.Columns[column];
        switch (kind)
        {
            case "checkbox":
                // One that knows no third state shows what it begins with (measured).
                control.SetAttributeValue(F + "current-state", IsTrue(control, value) switch { true => "checked", false => "unchecked", null when (string?)control.Attribute(F + "is-tristate") == "true" => "unknown", _ => (string?)control.Attribute(F + "state") ?? "unchecked" });
                break;
            case "radio":
                control.SetAttributeValue(F + "current-selected", Alike((string?)control.Attribute(F + "value"), value, described) ? "true" : "false");
                break;
            case "image" or "image-frame":
                control.SetAttributeValue(F + "image-data", value is byte[] { Length: > 0 } bytes ? Picture(bytes) : null);
                break;
            case "number" or "currency":
                Say(control, value is null or byte[] ? "" : NumberText(value));
                break;
            case "date":
                Say(control, Day(value)?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "");
                break;
            case "time":
                Say(control, Clock(value) is { } time ? $"PT{time.Hours}H{time.Minutes}M{time.Seconds}S" : "");
                break;
            case "formatted-text":
                Format(control, value, described);
                break;
            case "pattern":
                Say(control, Masked(control, Text(value, described, false)));
                break;
            default:
                Say(control, Text(value, described, false));
                break;
        }
    }

    /// <summary>Has a field show something. It is always said, even that it is nothing: what a field begins with would count else.</summary>
    static void Say(XElement control, string text)
    {
        control.SetAttributeValue(F + "current-value", OdfMeta.Clean(text));
        control.Elements(OdfNs.Text + "p").Remove();
    }

    /// <summary>
    /// A text as a field with a pattern shows it (measured): each letter of the pattern takes the next one it allows - "N" digits, "a" letters, "c" both, "x" any, capitals
    /// make them capitals -, the others are passed over; at "L" and where nothing is left to take stands what the field shows when it is empty.
    /// </summary>
    static string Masked(XElement control, string text)
    {
        if (Property(control, "EditMask") is not { Length: > 0 } pattern)
            return text;
        var (empty, made, at) = (Property(control, "LiteralMask") ?? "", new StringBuilder(), 0);
        for (var i = 0; i < pattern.Length; i++)
        {
            var own = i < empty.Length ? empty[i] : ' ';
            var taken = own;
            while (pattern[i] is 'N' or 'a' or 'A' or 'c' or 'C' or 'x' or 'X' && at < text.Length)
            {
                var letter = text[at++];
                if (letter != own && !(pattern[i] switch { 'N' => char.IsAsciiDigit(letter), 'a' or 'A' => char.IsLetter(letter), 'c' or 'C' => char.IsLetterOrDigit(letter), _ => !char.IsControl(letter) }))
                    continue;
                taken = pattern[i] is 'A' or 'C' or 'X' ? char.ToUpperInvariant(letter) : letter;
                break;
            }
            made.Append(taken);
        }
        return made.ToString().TrimEnd(' ');
    }

    /// <summary>Whether a value checks a box: what is true, a number that is not zero, the text the box stands for. Null for nothing.</summary>
    static bool? IsTrue(XElement control, object? value) => value switch
    {
        null or byte[] => null, bool logical => logical,
        string text => (string?)control.Attribute(F + "value") is { Length: > 0 } said ? text == said : text is "1" || text.Equals("true", StringComparison.OrdinalIgnoreCase),
        _ => OdfReportValues.Number(value) != 0,
    };

    /// <summary>Whether what a button or an entry of a list stands for is the value of a column: texts must be the same, a number may be written as one.</summary>
    static bool Alike(object? said, object? value, DatabaseColumn column)
    {
        if (said is null or byte[] || value is null or byte[])
            return false;
        if (column.Type == DatabaseType.Text)
            return OdfReportValues.Raw(said) == OdfReportValues.Raw(value);
        static double? Number(object value) => value switch
        {
            string text => bool.TryParse(text, out var logical) ? logical ? 1 : 0 : double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number
                : DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var moment) ? OdfReportFormula.Serial(moment) : null,
            _ => OdfReportValues.Number(value),
        };
        return Number(said) is { } one && Number(value) is { } other && one.Equals(other);
    }

    /// <summary>A value as the number it is, written as files do; a text that is none counts nothing (measured).</summary>
    static string NumberText(object value) => value switch
    {
        decimal exact => exact.ToString(CultureInfo.InvariantCulture),
        string text => decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number.ToString(CultureInfo.InvariantCulture) : "0",
        _ => OdfReportValues.Number(value).ToString("R", CultureInfo.InvariantCulture),
    };

    static DateTime? Day(object? value) => value switch
    {
        DateTime moment => moment.Date,
        string text => DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var said) ? said.Date : null,
        decimal or double when OdfReportValues.Number(value) is > -693_000 and < 2_958_466 and var days => new DateTime(1899, 12, 30).AddDays(Math.Floor(days)),
        _ => null,
    };

    static TimeSpan? Clock(object? value) => value switch
    {
        TimeSpan time => time, DateTime moment => moment.TimeOfDay,
        string text => TimeSpan.TryParse(text, CultureInfo.InvariantCulture, out var said) ? said : null,
        decimal or double when OdfReportValues.Number(value) is > -1e7 and < 1e7 and var days => TimeSpan.FromSeconds(Math.Round((days - Math.Floor(days)) * 86_400)),
        _ => null,
    };

    /// <summary>
    /// A value as a field of texts shows it: in the number format its table shows it in, else numbers with as many places as their column has, days as short
    /// as the language writes them (measured).
    /// </summary>
    /// <param name="words">Whether what is true is said in the language's own word.</param>
    string Text(object? value, DatabaseColumn column, bool words) => value switch
    {
        null or byte[] => "", string text => text, bool logical when words => logical ? culture.TrueText : culture.FalseText, bool => OdfReportValues.Raw(value),
        _ when column.Format is { } format => OdfReportValues.Shown(value, format, culture).Text,
        decimal when column.Type == DatabaseType.Decimal && column.Digits is > 0 and <= 30 => OdfReportValues.Shown(value, "0." + new string('0', column.Digits), culture),
        decimal exact when column.Type == DatabaseType.Whole => exact.ToString(CultureInfo.InvariantCulture),
        DateTime moment => OdfReportValues.ShortDate(moment, culture) + (column.Type == DatabaseType.Date ? "" : moment.ToString(" HH':'mm", CultureInfo.InvariantCulture)),
        TimeSpan time => time.ToString("hh\\:mm\\:ss", CultureInfo.InvariantCulture), _ => OdfReportValues.Plain(value, culture),
    };

    /// <summary>Has a field with a number format show a value.</summary>
    void Format(XElement control, object? value, DatabaseColumn column)
    {
        var shape = (string?)control.Attribute(OdfNs.Xml + "id") is { } id && shapes.TryGetValue(id, out var drawn) || (string?)control.Attribute(F + "id") is { } old && shapes.TryGetValue(old, out drawn) ? drawn : null;
        var (format, kind) = Style((string?)shape?.Attribute(OdfNs.Draw + "style-name"), "graphic");
        if (value is null or byte[])
            Say(control, "");
        else if (format == null)
        {
            var said = Text(value, column, true);
            // A field takes a text that is a number for one, and would show it in the usual format.
            if (value is string or bool || OdfUnits.Number(said) is not { } read || shape == null || OdfReportValues.Shown(read, NumberFormat.General, culture).Text == said)
                Say(control, said);
            else
            {
                Dress(shape, column.Format ?? NumberFormat.Parse(column.Type == DatabaseType.Decimal && column.Digits is > 0 and <= 30 ? "0." + new string('0', column.Digits) : "0.##"));
                Say(control, NumberText(value));
            }
        }
        else
            Say(control, Formatted(control, value, format, kind) is var (text, number) && number != null ? number : text);
    }

    /// <summary>What a field with a number format of its own shows, and the number it is where the format is one for numbers of the calendar of cells; a text counts as the number zero unless the field takes texts (measured).</summary>
    (string Text, string? Number) Formatted(XElement control, object value, NumberFormat format, string kind)
    {
        if (value is string said && Property(control, "TreatAsNumber") == "false")
            return (said, null);
        var number = value is string words ? double.TryParse(words, NumberStyles.Float, CultureInfo.InvariantCulture, out var read) ? read : 0 : OdfReportValues.Number(value);
        if (kind == "boolean")
            return (number != 0 ? culture.TrueText : culture.FalseText, null);
        if (kind == "text" || format.IsGeneral)
            return (OdfReportValues.Plain(number, culture), null);
        return (OdfReportValues.Shown(number, format, culture).Text, number < 61 && format.IsDateTime ? null : NumberText(value));
    }

    /// <summary>The number format a style names, and what kind of data style it is; null for none.</summary>
    (NumberFormat? Format, string Kind) Style(string? name, string family)
    {
        if (name == null || styles.Find(name, family)?.DataStyle is not { } data || styles.DataStyle(data) is not { } said)
            return (null, "");
        var code = OdsNumberFormats.Code(styles, said);
        return (styles.Dates.Contains(code) ? NumberFormat.Parse(OdsNumberFormats.InOrder(code, culture)) : NumberFormat.Entered(code, culture) ?? NumberFormat.General, said.Kind);
    }

    int dressed;

    /// <summary>Gives the shape of a field a number format its form does not name: that of the column.</summary>
    void Dress(XElement shape, NumberFormat format)
    {
        if (content.Element(OdfNs.Office + "automatic-styles") is not { } holder)
            content.AddFirst(holder = new XElement(OdfNs.Office + "automatic-styles"));
        var prefix = $"Database{++dressed}_";
        var (data, main) = OdfReportValues.DataStyles(format, prefix, culture);
        holder.Add(data);
        var own = (string?)shape.Attribute(OdfNs.Draw + "style-name");
        var before = content.Elements().Elements(OdfNs.Style + "style").FirstOrDefault(s => own != null && (string?)s.Attribute(OdfNs.Style + "name") == own && (string?)s.Attribute(OdfNs.Style + "family") == "graphic");
        var style = before != null ? new XElement(before) : new XElement(OdfNs.Style + "style", new XAttribute(OdfNs.Style + "family", "graphic"), own != null ? new XAttribute(OdfNs.Style + "parent-style-name", own) : null);
        style.SetAttributeValue(OdfNs.Style + "name", prefix + "field");
        style.SetAttributeValue(OdfNs.Style + "data-style-name", main);
        holder.Add(style);
        shape.SetAttributeValue(OdfNs.Draw + "style-name", prefix + "field");
    }

    /// <summary>Puts a picture into the document and gives its place; null for bytes that are none.</summary>
    string? Picture(byte[] bytes)
    {
        var (ending, type) = OfficeParts.Kind(bytes);
        if (ending == null || content.Name.LocalName == "document")
            return null;
        var number = pictures.Count + 1;
        string name;
        do
            name = $"Pictures/Database{number++}.{ending}";
        while (isTaken(name) || pictures.Exists(p => p.Name == name));
        pictures.Add((name, type, bytes));
        return name;
    }
}
