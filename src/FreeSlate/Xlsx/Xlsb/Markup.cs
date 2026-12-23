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
    // How many of the innermost elements are not written, as nothing is said of them yet.
    int waiting;

    public Markup() => xml.Raw(XmlOut.Declaration);

    Markup(XmlOut xml) => this.xml = xml;

    /// <summary>Markup to stand within a part's: without the declaration.</summary>
    public static Markup Piece() => new(new XmlOut());

    /// <summary>What is written so far, the elements that are open left open.</summary>
    public ReadOnlySpan<byte> Written
    {
        get
        {
            Close();
            return xml.Written;
        }
    }

    /// <summary>How many bytes are written so far.</summary>
    public int Length => xml.Written.Length;

    /// <summary>Forgets what is written, to begin again.</summary>
    public void Clear()
    {
        xml.Clear();
        open.Clear();
        started = false;
        waiting = 0;
    }

    /// <summary>How many elements are open.</summary>
    public int Depth => open.Count;

    /// <summary>Begins an element.</summary>
    /// <param name="name">Its name with its prefix.</param>
    /// <param name="quiet">Leaves it out where nothing is said of it, no attribute and no content.</param>
    public Markup Start(string name, bool quiet = false)
    {
        if (quiet)
        {
            open.Add(name);
            waiting++;
            return this;
        }
        Close();
        xml.Raw("<").Raw(name);
        open.Add(name);
        started = true;
        return this;
    }

    /// <summary>Writes the start tags of the elements that waited for something to say.</summary>
    void Wake()
    {
        for (var i = open.Count - waiting; i < open.Count; i++)
        {
            if (started)
                xml.Raw(">");
            xml.Raw("<").Raw(open[i]);
            started = true;
        }
        waiting = 0;
    }

    /// <summary>An attribute; none where the value is null.</summary>
    public Markup Attr(string name, string? value)
    {
        if (value == null)
            return this;
        if (waiting > 0)
            Wake();
        xml.Attribute(name, value);
        return this;
    }

    public Markup Attr(string name, int value)
    {
        if (waiting > 0)
            Wake();
        xml.Attribute(name, value);
        return this;
    }

    public Markup Attr(string name, uint value) => Attr(name, value.ToString(CultureInfo.InvariantCulture));

    public Markup Attr(string name, long value) => Attr(name, value.ToString(CultureInfo.InvariantCulture));

    public Markup Attr(string name, double value) => Attr(name, Number(value));

    /// <summary>An attribute written only where it differs from the value it has when it is left out.</summary>
    public Markup Attr(string name, int value, int otherwise) => value == otherwise ? this : Attr(name, value);

    public Markup Attr(string name, uint value, uint otherwise) => value == otherwise ? this : Attr(name, value);

    public Markup Attr(string name, double value, double otherwise) => value == otherwise ? this : Attr(name, value);

    /// <summary>
    /// A number as Excel writes it in its markup: seventeen significant digits, correctly rounded, without the zeros that
    /// end them (0.69999999999999996, 2, 40982.563138888887); below 0.1 with an exponent (7.0974999999999996E-2), as
    /// from 1E+17 on (1.2356598988800001E+42).
    /// </summary>
    public static string Number(double value)
    {
        if (value == 0)
            return "0";
        if (!double.IsFinite(value))
            return value.ToString(CultureInfo.InvariantCulture);
        Span<char> text = stackalloc char[40];
        value.TryFormat(text, out var written, "E16", CultureInfo.InvariantCulture);
        text = text[..written];
        var mark = text.IndexOf('E');
        var exponent = int.Parse(text[(mark + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        var negative = text[0] == '-';
        Span<char> digits = stackalloc char[17];
        var count = 0;
        foreach (var c in text[(negative ? 1 : 0)..mark])
        {
            if (c != '.' && count < digits.Length)
                digits[count++] = c;
        }
        while (count > 1 && digits[count - 1] == '0')
            count--;
        var result = new System.Text.StringBuilder(32);
        if (negative)
            result.Append('-');
        if (exponent < -1 || exponent >= 17)
        {
            result.Append(digits[0]);
            if (count > 1)
                result.Append('.').Append(digits[1..count]);
            result.Append('E').Append(exponent < 0 ? '-' : '+').Append(Math.Abs(exponent).ToString(CultureInfo.InvariantCulture));
        }
        else if (exponent < 0)
            result.Append("0.").Append(digits[..count]);
        else
        {
            for (var i = 0; i <= exponent; i++)
                result.Append(i < count ? digits[i] : '0');
            if (count > exponent + 1)
                result.Append('.').Append(digits[(exponent + 1)..count]);
        }
        return result.ToString();
    }

    /// <summary>
    /// A page margin as Excel writes it: a whole number of hundredths of an inch as such (0.7, 0.75, 1), any other
    /// as a number (0.78749999999999998, 0.55000000000000004 too, whose hundredths are not whole in doubles).
    /// </summary>
    public static string Margin(double value)
    {
        var hundredths = value * 100;
        if (hundredths != Math.Floor(hundredths) || Math.Abs(hundredths) >= 1e15)
            return Number(value);
        var whole = (long)Math.Abs(hundredths);
        var text = (value < 0 ? "-" : "") + (whole / 100).ToString(CultureInfo.InvariantCulture);
        var rest = whole % 100;
        if (rest != 0)
            text += "." + (rest % 10 == 0 ? (rest / 10).ToString(CultureInfo.InvariantCulture) : rest.ToString("00", CultureInfo.InvariantCulture));
        return text;
    }

    /// <summary>A flag written as 1 or 0 only where it differs from the value it has when it is left out.</summary>
    public Markup Flag(string name, bool value, bool otherwise = false) => value == otherwise ? this : Attr(name, value ? "1" : "0");

    /// <summary>A text attribute with ST_Xstring's escapes, none where the text is null. Line breaks are escaped too, as Excel does it in attributes (Handle_x000a_Bars).</summary>
    public Markup Escaped(string name, string? value) => Attr(name, value == null ? null : XString.EncodeAttribute(value));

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

    /// <summary>An element whose content is a formula.</summary>
    public Markup Formula(string name, string text) => Start(name).Text(XString.Encode(text)).End();

    /// <summary>Markup as it is.</summary>
    public Markup Raw(string markup)
    {
        Close();
        xml.Raw(markup);
        return this;
    }

    /// <summary>Another piece as it is.</summary>
    public Markup Raw(ReadOnlySpan<byte> markup)
    {
        Close();
        xml.Raw(markup);
        return this;
    }

    public Markup End()
    {
        var name = open[^1];
        open.RemoveAt(open.Count - 1);
        if (waiting > 0)
        {
            waiting--;
            return this;
        }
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
        if (waiting > 0)
            Wake();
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
