using System.Globalization;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// An object as the files *.tbl.xml describe the storage of a table ([MS-XLDM] 2.5): of a class ("XMRawColumn"), with properties, members,
/// collections of further objects, and the files that hold its data.
/// </summary>
sealed class StorageObject(string type, string name = "", int version = 0)
{
    const string Imbi = "http://schemas.microsoft.com/analysisservices/imbi", Instance = "http://www.w3.org/2001/XMLSchema-instance";

    /// <summary>A table holds columns, these segments, these their packing in two steps: nothing nests deeper than some ten objects.</summary>
    const int Deepest = 24;

    static readonly XmlReaderSettings Safe = new() { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = true, IgnoreComments = true, CheckCharacters = false };

    public string Type { get; } = type;
    public string Name { get; } = name;

    /// <summary>Of which version of its class the object is ("ProviderVersion"): 1 for columns, 0 for the others.</summary>
    public int Version { get; } = version;

    /// <summary>The simple values by name; each with its type in XML Schema ("long"), or none for texts.</summary>
    public List<(string Name, string Value, string? Type)> Properties { get; } = [];

    public List<(string Name, StorageObject Object)> Members { get; } = [];
    public List<(string Name, List<StorageObject> Objects)> Collections { get; } = [];
    public List<StorageObject> DataObjects { get; } = [];

    /// <summary>A text; empty where there is none.</summary>
    public string Text(string name)
    {
        foreach (var property in Properties)
        {
            if (property.Name == name)
                return property.Value;
        }
        return "";
    }

    /// <summary>A whole number.</summary>
    /// <exception cref="InvalidDataException">It is missing or none.</exception>
    public long Number(string name) => long.TryParse(Text(name), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) ? number : throw Damaged(name);

    /// <summary>A whole number; what is given where it is missing.</summary>
    public long Number(string name, long missing) => Text(name).Length == 0 ? missing : Number(name);

    public double Real(string name) => double.TryParse(Text(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) ? number : throw Damaged(name);

    public bool Flag(string name) => Text(name) is "true" or "1";

    public StorageObject? Member(string name)
    {
        foreach (var member in Members)
        {
            if (member.Name == name)
                return member.Object;
        }
        return null;
    }

    public IReadOnlyList<StorageObject> Collection(string name)
    {
        foreach (var collection in Collections)
        {
            if (collection.Name == name)
                return collection.Objects;
        }
        return [];
    }

    /// <summary>Adds a property of 32 bits.</summary>
    public StorageObject Int(string name, int value) => Put(name, value.ToString(CultureInfo.InvariantCulture), "int");

    /// <summary>Adds a property of 64 bits.</summary>
    public StorageObject Long(string name, long value) => Put(name, value.ToString(CultureInfo.InvariantCulture), "long");

    public StorageObject Put(string name, bool value) => Put(name, value ? "true" : "false", "boolean");

    /// <summary>Adds a property as it is written; a text has no type.</summary>
    public StorageObject Put(string name, string value, string? type = null)
    {
        Properties.Add((name, value, type));
        return this;
    }

    /// <summary>Gives a property that is there another value.</summary>
    public void Set(string name, string value)
    {
        for (var i = 0; i < Properties.Count; i++)
        {
            if (Properties[i].Name == name)
                Properties[i] = Properties[i] with { Value = value };
        }
    }

    /// <summary>Gives a collection that is there other objects.</summary>
    public void Set(string name, IEnumerable<StorageObject> objects)
    {
        for (var i = 0; i < Collections.Count; i++)
        {
            if (Collections[i].Name == name)
                Collections[i] = (name, [.. objects]);
        }
    }

    public StorageObject Add(string member, StorageObject value)
    {
        Members.Add((member, value));
        return this;
    }

    public StorageObject Add(string collection, IEnumerable<StorageObject> values)
    {
        Collections.Add((collection, [.. values]));
        return this;
    }

    InvalidDataException Damaged(string property) => new($"The storage of the data model is damaged: {Type} {Name} has no usable {property}.");

    /// <summary>Reads the object a file describes.</summary>
    /// <exception cref="InvalidDataException">The file is damaged.</exception>
    public static StorageObject Read(byte[] file)
    {
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(file), Safe);
            return reader.MoveToContent() == XmlNodeType.Element && reader.LocalName == "XMObject" ? Read(reader, 0) : throw new InvalidDataException("A file of the data model describes no storage.");
        }
        catch (XmlException e)
        {
            throw new InvalidDataException($"A file of the data model is damaged: {e.Message}", e);
        }
    }

    static StorageObject Read(XmlReader reader, int depth)
    {
        if (depth > Deepest)
            throw new InvalidDataException("The storage of the data model is nested too deeply.");
        var result = new StorageObject(reader.GetAttribute("class") ?? "", reader.GetAttribute("name") ?? "",
            int.TryParse(reader.GetAttribute("ProviderVersion"), NumberStyles.None, CultureInfo.InvariantCulture, out var version) ? version : 0);
        foreach (var part in Children(reader))
        {
            switch (part)
            {
                case "Properties":
                    foreach (var name in Children(reader))
                    {
                        var type = reader.GetAttribute("type", Instance);
                        result.Properties.Add((name, reader.ReadElementContentAsString(), type?[(type.IndexOf(':') + 1)..]));
                    }
                    break;
                case "Members":
                    foreach (var _ in Children(reader))
                    {
                        var (name, objects) = Named(reader, depth);
                        if (objects.Count > 0)
                            result.Members.Add((name, objects[0]));
                    }
                    break;
                case "Collections":
                    foreach (var _ in Children(reader))
                        result.Collections.Add(Named(reader, depth));
                    break;
                case "DataObjects":
                    foreach (var _ in Children(reader))
                        result.DataObjects.AddRange(Named(reader, depth).Objects);
                    break;
                default:
                    reader.Skip();
                    break;
            }
        }
        return result;
    }

    /// <summary>What a member, a collection or a data object holds: a name and objects.</summary>
    static (string Name, List<StorageObject> Objects) Named(XmlReader reader, int depth)
    {
        var name = "";
        var objects = new List<StorageObject>();
        foreach (var part in Children(reader))
        {
            if (part == "Name")
                name = reader.ReadElementContentAsString();
            else if (part == "XMObject")
                objects.Add(Read(reader, depth + 1));
            else
                reader.Skip();
        }
        return (name, objects);
    }

    /// <summary>
    /// Goes through the elements within the one the reader stands on and leaves it behind the end. Who asks reads or skips each element
    /// before the next.
    /// </summary>
    static IEnumerable<string> Children(XmlReader reader)
    {
        if (reader.IsEmptyElement)
        {
            reader.Read();
            yield break;
        }
        reader.Read();
        while (reader.NodeType != XmlNodeType.EndElement)
        {
            if (reader.NodeType == XmlNodeType.Element)
                yield return reader.LocalName;
            else if (!reader.Read())
                yield break;
        }
        reader.Read();
    }

    /// <summary>The file that describes the object, as Excel writes it: UTF-8, one line, no declaration.</summary>
    public byte[] ToFile()
    {
        var text = new StringBuilder(4096);
        Write(text, true);
        return Encoding.UTF8.GetBytes(text.ToString());
    }

    void Write(StringBuilder to, bool outermost)
    {
        to.Append("<XMObject");
        if (outermost)
            to.Append($" xmlns=\"{Imbi}\" xmlns:imbi200=\"http://schemas.microsoft.com/analysisservices/2010/imbi/200\" xmlns:imbi200_200=\"http://schemas.microsoft.com/analysisservices/2010/imbi/200/200\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\" xmlns:xsi=\"{Instance}\"");
        to.Append(" class=\"").Append(DefinitionText.Escape(Type, true)).Append('"');
        if (Name.Length > 0)
            to.Append(" name=\"").Append(DefinitionText.Escape(Name, true)).Append('"');
        to.Append(CultureInfo.InvariantCulture, $" ProviderVersion=\"{Version}\"");
        if (Properties.Count + Members.Count + Collections.Count + DataObjects.Count == 0)
        {
            to.Append("/>");
            return;
        }
        to.Append('>');
        if (Properties.Count > 0)
        {
            to.Append("<Properties>");
            foreach (var (name, value, type) in Properties)
            {
                to.Append('<').Append(name);
                if (type != null)
                    to.Append(" xsi:type=\"xsd:").Append(type).Append('"');
                if (value.Length == 0)
                    to.Append("/>");
                else
                    to.Append('>').Append(DefinitionText.Escape(value)).Append("</").Append(name).Append('>');
            }
            to.Append("</Properties>");
        }
        if (Members.Count > 0)
        {
            to.Append("<Members>");
            foreach (var (name, member) in Members)
            {
                to.Append("<Member><Name>").Append(name).Append("</Name>");
                member.Write(to, false);
                to.Append("</Member>");
            }
            to.Append("</Members>");
        }
        if (Collections.Count > 0)
        {
            to.Append("<Collections>");
            foreach (var (name, objects) in Collections)
            {
                to.Append("<Collection><Name>").Append(name).Append("</Name>");
                foreach (var one in objects)
                    one.Write(to, false);
                to.Append("</Collection>");
            }
            to.Append("</Collections>");
        }
        if (DataObjects.Count > 0)
        {
            to.Append("<DataObjects>");
            foreach (var one in DataObjects)
            {
                to.Append("<DataObject>");
                one.Write(to, false);
                to.Append("</DataObject>");
            }
            to.Append("</DataObjects>");
        }
        to.Append("</XMObject>");
    }
}
