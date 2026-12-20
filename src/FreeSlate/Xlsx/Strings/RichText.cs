using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Strings;

/// <summary>
/// A text with more than its characters: runs with formatting of their own, or phonetic text beside it. Its markup is
/// kept as it was read (the children of the string item: t, r, rPh, phoneticPr) and written as it is.
/// </summary>
public sealed class RichText
{
    internal RichText(string text, string markup)
    {
        Text = text;
        Markup = markup;
    }

    /// <summary>The characters, without formatting and without the phonetic text.</summary>
    public string Text { get; }

    /// <summary>The children of the string item (si, is) as markup, each with the namespaces it needs.</summary>
    internal string Markup { get; }

    public override string ToString() => Text;

    /// <summary>
    /// Reads a string item (si, is) the reader stands on and moves behind it: a string for plain text, a RichText for
    /// runs and phonetic text.
    /// </summary>
    internal static object Read(XmlReader reader)
    {
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return "";
        }
        var depth = reader.Depth;
        reader.Read();
        string? plain = null, space = null;
        StringBuilder? text = null, markup = null;
        while (reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            switch (reader.LocalName)
            {
                case "t" when markup == null && plain == null:
                    space = reader.NamespaceURI;
                    plain = XString.Decode(XmlOut.ReadText(reader));
                    break;
                case "r" or "t":
                    Begin(ref text, ref markup, plain, space);
                    var preserve = reader.XmlSpace == XmlSpace.Preserve;
                    var run = reader.ReadOuterXml();
                    markup!.Append(run);
                    AppendRunText(run, text!, preserve);
                    break;
                default:
                    // Phonetic runs and properties: kept, not part of the text.
                    Begin(ref text, ref markup, plain, space);
                    markup!.Append(reader.ReadOuterXml());
                    break;
            }
        }
        reader.Read();
        if (markup == null)
            return plain ?? "";
        return new RichText(text!.ToString(), markup.ToString());
    }

    static void Begin(ref StringBuilder? text, ref StringBuilder? markup, string? plain, string? space)
    {
        if (markup != null)
            return;
        text = new StringBuilder(plain);
        markup = new StringBuilder();
        if (plain != null)
        {
            // The text read so far, as markup that names its namespace as the markup kept beside it does.
            markup.Append("<t xmlns=\"");
            XmlOut.Escape(markup, space ?? "", attribute: true);
            markup.Append("\" xml:space=\"preserve\">");
            XmlOut.Escape(markup, XString.Encode(plain), attribute: false);
            markup.Append("</t>");
        }
    }

    /// <summary>The characters of a run (r) or a text (t) given as markup; each text loses the whitespace around it unless it is to be preserved.</summary>
    static void AppendRunText(string markup, StringBuilder text, bool preserve)
    {
        using var reader = XmlReader.Create(new StringReader(markup), XmlOut.Fragment);
        reader.MoveToContent();
        if (reader.LocalName == "t")
        {
            text.Append(XString.Decode(XmlOut.ReadText(reader, preserve)));
            return;
        }
        reader.Read();
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "t" && reader.Depth == 1)
                text.Append(XString.Decode(XmlOut.ReadText(reader, preserve)));
            else
                reader.Read();
        }
    }
}
