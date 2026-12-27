using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>Where the value of a connection's parameter comes from.</summary>
public enum ParameterSource
{
    /// <summary>The user is asked each time.</summary>
    Prompt,
    /// <summary>A value that stays the same.</summary>
    Value,
    /// <summary>A cell.</summary>
    Cell,
}

/// <summary>A value a connection's command asks for each time it is refreshed.</summary>
public sealed class ConnectionParameter
{
    readonly WorkbookConnection connection;
    readonly int index;

    internal ConnectionParameter(WorkbookConnection connection, int index) => (this.connection, this.index) = (connection, index);

    /// <summary>What the part says of it now; an element that says nothing once the connection has fewer parameters.</summary>
    XElement Now => connection.ParameterElements.ElementAtOrDefault(index) ?? new XElement("parameter");

    string? Text(string attribute) => (string?)Now.Attribute(attribute) is { } text ? XString.Decode(text) : null;

    int? Whole(string attribute) => int.TryParse((string?)Now.Attribute(attribute), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>What it is called, as the address of a page names it; empty where the file has no name for it.</summary>
    public string Name => Text("name") ?? "";

    /// <summary>Where its value comes from.</summary>
    public ParameterSource Source => (string?)Now.Attribute("parameterType") switch { "value" => ParameterSource.Value, "cell" => ParameterSource.Cell, _ => ParameterSource.Prompt };

    /// <summary>What the user is asked by; null for Excel's own words.</summary>
    public string? Prompt => Text("prompt");

    /// <summary>The value that stays the same (<see cref="ParameterSource.Value"/>).</summary>
    public CellValue Value => Text("string") is { } text ? CellValue.From(text)
        : double.TryParse((string?)Now.Attribute("double"), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? CellValue.From(number)
        : Whole("integer") is { } whole ? CellValue.From(whole)
        : (string?)Now.Attribute("boolean") is { } logical ? CellValue.From(logical is "1" or "true") : CellValue.Empty;

    /// <summary>The cell its value is taken from, as a formula names it (Sheet1!$C$1); null for none.</summary>
    public string? Cell => Text("cell");

    /// <summary>The type the value is given to the driver in, one of ODBC's numbers; 0 where the driver decides.</summary>
    public int SqlType
    {
        get => Whole("sqlType") ?? 0;
        set => connection.Change(element => One(element).SetAttributeValue("sqlType", value == 0 ? null : value));
    }

    /// <summary>Whether a new value in the cell refreshes the connection.</summary>
    public bool RefreshOnChange => (string?)Now.Attribute("refreshOnChange") is "1" or "true";

    /// <summary>Has the user asked for the value each time.</summary>
    public void Ask(string? prompt = null) => Change(ParameterSource.Prompt, element => element.SetAttributeValue("prompt", prompt == null ? null : XString.Encode(prompt)));

    /// <summary>Gives the parameter a value that stays.</summary>
    public void Set(CellValue value) => Change(ParameterSource.Value, element =>
    {
        switch (value.Kind)
        {
            case ValueKind.Number when value.Number == Math.Truncate(value.Number) && Math.Abs(value.Number) <= int.MaxValue:
                element.SetAttributeValue("integer", ((int)value.Number).ToString(CultureInfo.InvariantCulture));
                break;
            case ValueKind.Number:
                element.SetAttributeValue("double", value.Number.ToString("R", CultureInfo.InvariantCulture));
                break;
            case ValueKind.Logical:
                element.SetAttributeValue("boolean", value.Logical ? "1" : "0");
                break;
            default:
                element.SetAttributeValue("string", XString.Encode(value.IsText ? value.Text : ""));
                break;
        }
    });

    /// <summary>Takes the value from a cell each time.</summary>
    /// <param name="refreshOnChange">Whether another value in the cell refreshes the connection.</param>
    public void Follow(Worksheet sheet, CellRef cell, bool refreshOnChange = false) => Change(ParameterSource.Cell, element =>
    {
        element.SetAttributeValue("refreshOnChange", refreshOnChange ? "1" : null);
        element.SetAttributeValue("cell", XString.Encode(Places.Of(sheet, new RangeRef(cell))));
    });

    void Change(ParameterSource source, Action<XElement> change) => connection.Change(element =>
    {
        var one = One(element);
        foreach (var attribute in new[] { "refreshOnChange", "prompt", "boolean", "double", "integer", "string", "cell" })
            one.SetAttributeValue(attribute, null);
        one.SetAttributeValue("parameterType", source switch { ParameterSource.Value => "value", ParameterSource.Cell => "cell", _ => null });
        change(one);
    });

    XElement One(XElement element) => element.Elements().First(e => e.Name.LocalName == "parameters").Elements().Where(e => e.Name.LocalName == "parameter").ElementAt(index);

    public override string ToString() => Name;
}
