using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

static partial class DefinitionText
{
    static readonly XmlWriterSettings Bare = new() { OmitXmlDeclaration = true, CheckCharacters = false, Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize };

    /// <summary>The bytes of a definition's file.</summary>
    public static byte[] ToFile(XElement definition)
    {
        using var result = new MemoryStream();
        using (var writer = XmlWriter.Create(result, Bare))
            definition.WriteTo(writer);
        return result.ToArray();
    }

    /// <summary>An element every definition of Excel's has; put in at the end where a damaged file lacks it.</summary>
    public static XElement Need(this XElement of, string name)
    {
        if (of.Child(name) is { } known)
            return known;
        var added = Definitions.New(name);
        of.Add(added);
        return added;
    }

    /// <summary>
    /// Gives an element within another a text. Where there is none it is added behind the last of those named that is there; one of a later version
    /// of the format ("ddl300_300:FormatString") that gets no text is taken out, as it then is not written at all.
    /// </summary>
    public static void Put(this XElement of, string name, string value, params ReadOnlySpan<string> behind)
    {
        var element = of.Child(name[(name.IndexOf(':') + 1)..]);
        if (value.Length == 0 && name.Contains(':'))
        {
            element?.Remove();
            return;
        }
        if (element == null)
        {
            element = Definitions.New(name);
            XElement? last = null;
            foreach (var other in behind)
                last = of.Child(other) ?? last;
            if (last != null)
                last.AddAfterSelf(element);
            else
                of.Add(element);
        }
        if (element.Value == value)
            return;
        element.RemoveNodes();
        if (value.Length > 0)
            element.Add(value);
    }

    /// <summary>Gives an annotation another value, a text or an element; adds it where there is none.</summary>
    /// <param name="behind">The element annotations stand behind.</param>
    public static void Note(this XElement of, string name, object value, string behind = "Description")
    {
        var notes = of.Child("Annotations");
        if (notes == null)
            of.Need(behind).AddAfterSelf(notes = Definitions.New("Annotations"));
        var note = Definitions.Note(name, value);
        if (notes.Elements().FirstOrDefault(n => n.Text("Name") == name) is { } known)
            known.ReplaceWith(note);
        else
            notes.Add(note);
    }
}
