using System.Globalization;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// A part's markup written element by element as Excel writes it: the declaration first, attributes as they are given,
/// an element without content closed in its start tag.
/// </summary>
sealed class Markup
{
    readonly XmlOut xml = new();
    readonly List<string> open = [];
    // Whether the start tag of the innermost element still waits for its end.
    bool started;

    public Markup() => xml.Raw(XmlOut.Declaration);

    /// <summary>How many elements are open.</summary>
    public int Depth => open.Count;

    public Markup Start(string name)
    {
        Close();
        xml.Raw("<").Raw(name);
        open.Add(name);
        started = true;
        return this;
    }

    /// <summary>An attribute; none where the value is null.</summary>
    public Markup Attr(string name, string? value)
    {
        if (value != null)
            xml.Attribute(name, value);
        return this;
    }

    public Markup Attr(string name, int value)
    {
        xml.Attribute(name, value);
        return this;
    }

    public Markup Attr(string name, uint value) => Attr(name, value.ToString(CultureInfo.InvariantCulture));

    public Markup Attr(string name, long value) => Attr(name, value.ToString(CultureInfo.InvariantCulture));

    public Markup Attr(string name, double value)
    {
        xml.Attribute(name, value);
        return this;
    }

    /// <summary>An attribute written only where it differs from the value it has when it is left out.</summary>
    public Markup Attr(string name, int value, int otherwise) => value == otherwise ? this : Attr(name, value);

    public Markup Attr(string name, uint value, uint otherwise) => value == otherwise ? this : Attr(name, value);

    public Markup Attr(string name, double value, double otherwise) => value == otherwise ? this : Attr(name, value);

    /// <summary>A flag written as 1 or 0 only where it differs from the value it has when it is left out.</summary>
    public Markup Flag(string name, bool value, bool otherwise = false) => value == otherwise ? this : Attr(name, value ? "1" : "0");

    /// <summary>A text attribute with ST_Xstring's escapes, none where the text is null.</summary>
    public Markup Escaped(string name, string? value) => Attr(name, value == null ? null : XString.Encode(value));

    /// <summary>Characters as the element's content.</summary>
    public Markup Text(string text)
    {
        Close();
        xml.Text(text);
        return this;
    }

    /// <summary>An element of text: xml:space="preserve" where blanks stand at either end, ST_Xstring's escapes.</summary>
    public Markup TextElement(string name, string text)
    {
        Start(name);
        if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1])))
            Attr("xml:space", "preserve");
        if (text.Length > 0)
            Text(XString.Encode(text));
        return End();
    }

    /// <summary>Markup as it is.</summary>
    public Markup Raw(string markup)
    {
        Close();
        xml.Raw(markup);
        return this;
    }

    public Markup End()
    {
        var name = open[^1];
        open.RemoveAt(open.Count - 1);
        if (started)
        {
            xml.Raw("/>");
            started = false;
        }
        else
            xml.Raw("</").Raw(name).Raw(">");
        return this;
    }

    /// <summary>Ends elements until the given number is open.</summary>
    public Markup EndTo(int depth)
    {
        while (open.Count > depth)
            End();
        return this;
    }

    /// <summary>An element of one attribute and nothing else.</summary>
    public Markup Element(string name, string attribute, string value) => Start(name).Attr(attribute, value).End();

    public Markup Element(string name, string attribute, int value) => Start(name).Attr(attribute, value).End();

    void Close()
    {
        if (started)
        {
            xml.Raw(">");
            started = false;
        }
    }

    public byte[] ToArray()
    {
        EndTo(0);
        return xml.ToArray();
    }
}
