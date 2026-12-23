using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The definitions of a model's objects: files of XML as [MS-SSAS] 2.2.4.2.2 describes the objects of a server, each with one object. Elements
/// younger than the format's first version are in namespaces of their own; their names alone tell them apart too.
/// </summary>
static partial class DefinitionText
{
    static readonly XmlReaderSettings Safe = new() { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CheckCharacters = false };

    /// <summary>Nothing in a definition nests deeper than a column's binding in a hierarchy's level's annotation; far below what a stack bears.</summary>
    const int Deepest = 64;

    /// <summary>Reads the document of a file.</summary>
    /// <exception cref="InvalidDataException">It is damaged.</exception>
    public static XElement Read(BackupFile file)
    {
        var bytes = file.Bytes();
        try
        {
            using (var depth = XmlReader.Create(new MemoryStream(bytes), Safe))
            {
                while (depth.Read())
                {
                    if (depth.Depth > Deepest)
                        throw new InvalidDataException($"The definition {file.Name} of the data model is nested too deeply.");
                }
            }
            using var reader = XmlReader.Create(new MemoryStream(bytes), Safe);
            return XElement.Load(reader, LoadOptions.PreserveWhitespace);
        }
        catch (XmlException e)
        {
            throw new InvalidDataException($"The definition {file.Name} of the data model is damaged: {e.Message}", e);
        }
    }

    /// <summary>The object a definition describes: what stands in Load/ObjectDefinition.</summary>
    public static XElement Object(XElement definition, string kind) =>
        definition.Child("ObjectDefinition")?.Child(kind) ?? throw new InvalidDataException($"A definition of the data model describes no {kind}.");

    /// <summary>The first element of a name directly within another, of whatever namespace; null where there is none.</summary>
    public static XElement? Child(this XElement? of, string name)
    {
        if (of == null)
            return null;
        foreach (var element in of.Elements())
        {
            if (element.Name.LocalName == name)
                return element;
        }
        return null;
    }

    /// <summary>The elements a collection holds, such as the columns in Attributes.</summary>
    public static IEnumerable<XElement> Items(this XElement? of, string collection) => of.Child(collection)?.Elements() ?? [];

    /// <summary>The text of an element within another; empty where there is none.</summary>
    public static string Text(this XElement? of, string name) => of.Child(name)?.Value ?? "";

    /// <summary>The type an element says it is of (xsi:type) without its namespace; empty where it says none.</summary>
    public static string TypeOf(this XElement? of)
    {
        var type = of?.Attribute(XName.Get("type", "http://www.w3.org/2001/XMLSchema-instance"))?.Value ?? "";
        return type[(type.IndexOf(':') + 1)..];
    }

    /// <summary>The value of an annotation: a name with a text or an element, by which Excel keeps what the engine does not know.</summary>
    public static XElement? Annotation(this XElement? of, string name)
    {
        foreach (var annotation in of.Items("Annotations"))
        {
            if (annotation.Text("Name") == name)
                return annotation.Child("Value");
        }
        return null;
    }

    /// <summary>A text as the value of an element, or of an attribute: "&lt;" and "&amp;" written as references, ">" left as it is.</summary>
    public static string Escape(string text, bool attribute = false)
    {
        if (text.AsSpan().IndexOfAny("&<\"\t\n\r") < 0)
            return text;
        var result = new StringBuilder(text.Length + 16);
        foreach (var c in text)
        {
            _ = c switch
            {
                '&' => result.Append("&amp;"),
                '<' => result.Append("&lt;"),
                '"' when attribute => result.Append("&quot;"),
                '\t' or '\n' when attribute => result.Append("&#").Append((int)c).Append(';'),
                '\r' => result.Append("&#xD;"),
                _ => result.Append(c),
            };
        }
        return result.ToString();
    }
}
