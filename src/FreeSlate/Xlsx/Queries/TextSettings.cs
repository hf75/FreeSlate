using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a column of a text file is read as.</summary>
public enum TextColumn
{
    /// <summary>What it looks like: a number, a date, else a text.</summary>
    General = 1,
    /// <summary>As it stands.</summary>
    Text,
    /// <summary>A date in the order month, day, year.</summary>
    MonthDayYear,
    DayMonthYear,
    YearMonthDay,
    MonthYearDay,
    DayYearMonth,
    YearDayMonth,
    /// <summary>Not at all: the column is left out.</summary>
    Skip,
    /// <summary>A date in the order year of the Taiwanese calendar, month, day.</summary>
    EraMonthDay,
}

/// <summary>
/// How a connection's text file is taken apart, as Excel's "Text Import Wizard" asks for it. A change goes into the connection
/// at once.
/// </summary>
public sealed class TextSettings
{
    readonly WorkbookConnection connection;
    XElement element;

    internal TextSettings(WorkbookConnection connection, XElement element) => (this.connection, this.element) = (connection, element);

    bool Flag(string attribute, bool missing) => (string?)element.Attribute(attribute) switch { null => missing, "1" or "true" => true, _ => false };

    string Said(string attribute, string missing) => (string?)element.Attribute(attribute) is { } text ? XString.Decode(text) : missing;

    int Number(string attribute, int missing) => int.TryParse((string?)element.Attribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : missing;

    void Set(string attribute, string? value) => Change(e => e.SetAttributeValue(attribute, value == null ? null : XString.Encode(value)));

    void SetFlag(string attribute, bool value, bool missing) => Set(attribute, value == missing ? null : value ? "1" : "0");

    void Change(Action<XElement> change) => connection.Change(one =>
    {
        element = one.Descendants().First(e => e.Name.LocalName == "textPr");
        change(element);
    });

    /// <summary>The file's path, as the connection names it.</summary>
    public string File
    {
        get => Said("sourceFile", "");
        set => Set("sourceFile", value);
    }

    /// <summary>Whether signs separate the columns; else each has a width (<see cref="Widths"/>).</summary>
    public bool Delimited
    {
        get => Flag("delimited", true);
        set => SetFlag("delimited", value, true);
    }

    /// <summary>Whether tabs separate columns, blanks, commas, semicolons.</summary>
    public bool Tab
    {
        get => Flag("tab", true);
        set => SetFlag("tab", value, true);
    }

    public bool Space
    {
        get => Flag("space", false);
        set => SetFlag("space", value, false);
    }

    public bool Comma
    {
        get => Flag("comma", false);
        set => SetFlag("comma", value, false);
    }

    public bool Semicolon
    {
        get => Flag("semicolon", false);
        set => SetFlag("semicolon", value, false);
    }

    /// <summary>Another sign that separates columns; null for none.</summary>
    public char? Other
    {
        get => Said("delimiter", "") is [not '\0' and var sign, ..] ? sign : null;
        set => Set("delimiter", value?.ToString());
    }

    /// <summary>Whether several separators in a row count as one.</summary>
    public bool Joined
    {
        get => Flag("consecutive", false);
        set => SetFlag("consecutive", value, false);
    }

    /// <summary>The sign around texts that may have separators in them: a quotation mark, an apostrophe, or null for none.</summary>
    public char? Quote
    {
        get => (string?)element.Attribute("qualifier") switch { "singleQuote" => '\'', "none" => null, _ => '"' };
        set => Set("qualifier", value switch { '\'' => "singleQuote", null => "none", _ => null });
    }

    /// <summary>The line the import begins with, counted from 1.</summary>
    public int FirstRow
    {
        get => Math.Max(Number("firstRow", 1), 1);
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value);
            Set("firstRow", value == 1 ? null : value.ToString(CultureInfo.InvariantCulture));
        }
    }

    /// <summary>The number of the characters' set: 1252 for Western Europe, 65001 for UTF-8, 1200 for UTF-16, 850 for DOS.</summary>
    public int CodePage
    {
        get => (string?)element.Attribute("codePage") != null ? Number("codePage", 1252) : (string?)element.Attribute("fileType") switch { "mac" => 10000, "dos" => 437, _ => 1252 };
        set => Change(e =>
        {
            e.SetAttributeValue("fileType", null);
            e.SetAttributeValue("codePage", value.ToString(CultureInfo.InvariantCulture));
        });
    }

    /// <summary>The sign before the decimals of the file's numbers, and the one between their thousands.</summary>
    public string DecimalSeparator
    {
        get => Said("decimal", ".");
        set => Set("decimal", value);
    }

    public string ThousandsSeparator
    {
        get => Said("thousands", ",");
        set => Set("thousands", value);
    }

    /// <summary>Whether the user is asked for the file each time.</summary>
    public bool AskForFile
    {
        get => Flag("prompt", true);
        set => SetFlag("prompt", value, true);
    }

    IEnumerable<XElement> Fields => element.Elements().Where(e => e.Name.LocalName == "textFields").Elements();

    /// <summary>What the columns are read as; those behind the last are <see cref="TextColumn.General"/>.</summary>
    public IReadOnlyList<TextColumn> Types
    {
        get => [.. Fields.Select(f => Array.IndexOf(Words, (string?)f.Attribute("type") ?? "general") is >= 0 and var at ? (TextColumn)(at + 1) : TextColumn.General)];
        set => SetFields(value, Widths);
    }

    /// <summary>How many characters each column of a file with columns of fixed widths has; the last takes what is left of a line.</summary>
    public IReadOnlyList<int> Widths
    {
        get
        {
            var places = Fields.Select(f => int.TryParse((string?)f.Attribute("position"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var at) ? at : 0).ToList();
            return places.TrueForAll(p => p == 0) ? [] : [.. places.Skip(1).Zip(places, (next, at) => Math.Max(next - at, 0))];
        }
        set => SetFields(Types, value);
    }

    static readonly string[] Words = ["general", "text", "MDY", "DMY", "YMD", "MYD", "DYM", "YDM", "skip", "EMD"];

    void SetFields(IReadOnlyList<TextColumn> types, IReadOnlyList<int> widths)
    {
        var count = Math.Max(types.Count, widths.Count == 0 ? 0 : widths.Count + 1);
        Change(e =>
        {
            e.Elements().Where(f => f.Name.LocalName == "textFields").Remove();
            if (count == 0)
                return;
            var main = e.Name.Namespace;
            var list = new XElement(main + "textFields", count == 1 ? null : new XAttribute("count", count));
            var at = 0;
            for (var i = 0; i < count; i++)
            {
                list.Add(new XElement(main + "textField", i < types.Count && types[i] != TextColumn.General ? new XAttribute("type", Words[(int)types[i] - 1]) : null, at == 0 ? null : new XAttribute("position", at)));
                if (i < widths.Count)
                    at += widths[i];
            }
            e.AddFirst(list);
        });
    }
}
