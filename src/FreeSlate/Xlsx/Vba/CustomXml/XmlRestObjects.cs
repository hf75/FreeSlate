using System.Xml;
using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.CustomXml;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The prefixes XPaths about a part may use: those the part's own namespaces got (ns0, ns1 …), those a macro added, and xml.</summary>
sealed class XmlPrefixesObject(XmlSource source) : ExcelObject
{
    /// <summary>What Excel says where a prefix is one it uses itself.</summary>
    const int Taken = -536602624, NoPrefix = -2147024809;

    public static readonly VbaType Described = VbaType.Of<XmlPrefixesObject>("CustomXMLPrefixMappings", t =>
    {
        t.Get("Count As Long", o => o.All.Count);
        t.Get("Item(Index) As CustomXMLPrefixMapping", (o, a) => a[0].IsText ? throw ExcelErrors.Invalid() : ArgumentReading.Place(a[0], o.All.Count) is >= 0 and var place ? o.All[place] : throw ExcelErrors.OutOfRange());
        t.Default("Item");
        t.Each(o => o.All);
        t.Method("AddNamespace(Prefix As String, NamespaceURI As String)", (o, a) =>
        {
            var prefix = a[0].ToText();
            if (o.Source.Tree.IsOwn(prefix))
                throw XmlSource.Failed(Taken, "The prefix is one that is used already.");
            try
            {
                XmlConvert.VerifyNCName(prefix);
            }
            catch (Exception e) when (e is XmlException or ArgumentException)
            {
                throw XmlSource.Failed(NoPrefix, "This is no prefix.");
            }
            o.Source.Tree.Add(prefix, a[1].ToText());
        });
        t.Method("LookupNamespace(Prefix As String) As String", (o, a) => o.Source.Tree.Prefixes.FirstOrDefault(p => p.Prefix == a[0].ToText()).Uri ?? "");
        t.Method("LookupPrefix(NamespaceURI As String) As String", (o, a) => o.Source.Tree.PrefixOf(a[0].ToText()));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => ExcelApplication.Of(source.Book);

    public override VbaObject? Parent => new XmlPartObject(source);

    XmlSource Source => source;

    IReadOnlyList<XmlPrefixObject> All => [.. source.Tree.Prefixes.Select(p => new XmlPrefixObject(this, p.Prefix, p.Uri))];
}

/// <summary>A prefix and the namespace it stands for.</summary>
sealed class XmlPrefixObject(XmlPrefixesObject all, string prefix, string uri) : ExcelObject
{
    public static readonly VbaType Described = VbaType.Of<XmlPrefixObject>("CustomXMLPrefixMapping", t =>
    {
        t.Get("Prefix As String", o => o.Prefix);
        t.Get("NamespaceURI As String", o => o.Uri);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => all.Excel;

    public override VbaObject? Parent => all;

    string Prefix => prefix;

    string Uri => uri;
}

/// <summary>What a macro noted as wrong in a part. An error that is cleared on update goes once its node or anything within is changed.</summary>
sealed class XmlErrorsObject(XmlSource source) : ExcelObject
{
    public static readonly VbaType Described = VbaType.Of<XmlErrorsObject>("CustomXMLValidationErrors", t =>
    {
        t.Get("Count As Long", o => o.Source.Errors.Count);
        t.Get("Item(Index As Long) As CustomXMLValidationError", (o, a) => ArgumentReading.Place(a[0], o.Source.Errors.Count) is >= 0 and var place ? o.Of(o.Source.Errors[place]) : throw ExcelErrors.OutOfRange());
        t.Default("Item");
        t.Each(o => o.Source.Errors.Select(o.Of).ToArray());
        t.Method("Add(Node As CustomXMLNode, ErrorName As String, [ErrorText As String], [ClearedOnUpdate As Boolean = True])", (o, a) =>
            o.Source.Errors.Add(new XmlError((a.Object<XmlNodeObject>(0) ?? throw ExcelErrors.Invalid()).Node, a[1].ToText(), a.Text(2) ?? "", a.Flag(3, true))));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => ExcelApplication.Of(source.Book);

    public override VbaObject? Parent => new XmlPartObject(source);

    public XmlSource Source => source;

    XmlErrorObject Of(XmlError error) => new(this, error);
}

/// <summary>Something a macro noted as wrong.</summary>
sealed class XmlErrorObject(XmlErrorsObject all, XmlError error) : ExcelObject
{
    const int ClearedOnUpdate = 1, Manual = 2, NotDeleted = -536602604;

    public static readonly VbaType Described = VbaType.Of<XmlErrorObject>("CustomXMLValidationError", t =>
    {
        t.Get("Name As String", o => o.Error.Name);
        t.Get("Text As String", o => o.Error.Text);
        t.Get("Type As MsoCustomXMLValidationErrorType", o => o.Error.IsCleared ? ClearedOnUpdate : Manual);
        t.Get("ErrorCode As Long", _ => 0);
        t.Get("Node As CustomXMLNode", o => new XmlNodeObject(o.All.Source, o.Error.Node));
        t.Method("Delete", o =>
        {
            // One that goes by itself is not deleted (measured).
            if (o.Error.IsCleared)
                throw XmlSource.Failed(NotDeleted, "The error goes when its node is changed.");
            if (!o.All.Source.Errors.Remove(o.Error))
                throw ExcelErrors.Deleted();
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => all.Excel;

    public override VbaObject? Parent => all;

    XmlErrorsObject All => all;

    XmlError Error => error;
}

/// <summary>
/// The schemas of a part, which are known by the namespaces it has, or a collection a macro made to give parts. Nothing is checked against the text of a schema; no schemas are installed here, so that one is added
/// by its file.
/// </summary>
sealed class CustomXmlSchemasObject(XmlSource? source) : VbaObject
{
    /// <summary>The numbers of Excel's errors about schemas.</summary>
    const int Fixed = -536602622, NotDeleted = -536602623, Unknown = -536602608, NoPlace = -2147352565;

    static readonly XNamespace Xsd = "http://www.w3.org/2001/XMLSchema";

    public static readonly VbaType Described = VbaType.Of<CustomXmlSchemasObject>("CustomXMLSchemaCollection", t =>
    {
        t.Create(() => new CustomXmlSchemasObject(null));
        t.Get("Count As Long", o => o.All.Count);
        t.Get("Item(Index) As CustomXMLSchema", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.All.ToArray());
        t.Get("NamespaceURI(Index As Long) As String", (o, a) => o.Find(a[0]).Uri);
        t.Method("Add([NamespaceURI As String], [Alias As String], [FileName As String], [InstallForAllUsers As Boolean = False]) As CustomXMLSchema", (o, a) => o.Add(a, a.Text(0) ?? "", a.Text(2) ?? ""));
        t.Method("AddCollection(SchemaCollection As CustomXMLSchemaCollection)", (o, a) =>
        {
            o.CheckOwn();
            foreach (var schema in (a.Object<CustomXmlSchemasObject>(0) ?? throw ExcelErrors.Invalid()).All)
            {
                if (o.All.Any(s => s.Uri == schema.Uri))
                    throw XmlSource.Failed(Fixed, "The collection has a schema of this namespace.");
                o.Own.Add(schema);
            }
        });
        // Schemas that are none do not come into a collection.
        t.Method("Validate As Boolean", _ => true);
        t.Get("Application As Object", o => o.Source is { } part ? ExcelApplication.Of(part.Book).Object : null);
        t.Get("Creator As Long", _ => ExcelObject.Creator);
        t.Get("Parent As Object", o => o.Source is { } part ? new XmlPartObject(part) : null);
    });

    public override VbaType Type => Described;

    public XmlSource? Source => source;

    /// <summary>The schemas added to a collection that is no part's.</summary>
    List<CustomXmlSchemaObject> Own { get; } = [];

    List<CustomXmlSchemaObject> All => source == null ? Own : [.. source.Tree.Namespaces.Union(source.Part?.Schemas ?? []).Select(uri => new CustomXmlSchemaObject(this, uri, source.Tree.Schemas.GetValueOrDefault(uri, "")))];

    /// <summary>The schemas of a part are those of its XML: none is added to them or read again (measured), a collection is made by itself and given to the part as it is added.</summary>
    public void CheckOwn()
    {
        if (source != null)
            throw XmlSource.Failed(Fixed, "The schemas of a part do not change.");
    }

    CustomXmlSchemaObject Find(VbaValue index)
    {
        // Schemas are counted, not found by their namespaces (measured).
        var all = All;
        return !index.IsText && ArgumentReading.Place(index, all.Count) is >= 0 and var place ? all[place] : throw XmlSource.Failed(NoPlace, "The collection has no such schema.");
    }

    CustomXmlSchemaObject Add(VbaArguments a, string uri, string file)
    {
        CheckOwn();
        if (All.Any(s => s.Uri == uri && uri.Length > 0))
            throw XmlSource.Failed(Fixed, "The collection has a schema of this namespace.");
        if (file.Length == 0)
            throw XmlSource.Failed(Unknown, "No schema is known of this namespace.");
        var path = ExcelApplication.PathOf(a, file);
        var target = Target(ExcelApplication.FileNeeded(a, path));
        if (uri.Length > 0 && uri != target)
            throw XmlSource.Failed(Unknown, "The schema of the file is for another namespace.");
        var made = new CustomXmlSchemaObject(this, target, path);
        Own.Add(made);
        return made;
    }

    /// <summary>The namespace a schema is for.</summary>
    static string Target(byte[] bytes)
    {
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(bytes), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            if (reader.MoveToContent() == XmlNodeType.Element && reader.LocalName == "schema" && reader.NamespaceURI == Xsd.NamespaceName)
                return reader.GetAttribute("targetNamespace") ?? "";
        }
        catch (XmlException)
        {
        }
        throw XmlSource.Failed(Unknown, "The file holds no schema.");
    }

    /// <summary>Has a part know where its schemas are.</summary>
    public void Take(CustomXmlTree tree)
    {
        foreach (var schema in All)
            tree.Schemas[schema.Uri] = schema.File;
    }

    public void Remove(CustomXmlSchemaObject schema)
    {
        if (!Own.Remove(schema))
            throw XmlSource.Failed(NotDeleted, "The namespace is one the part has.");
    }
}

/// <summary>A schema of a collection.</summary>
sealed class CustomXmlSchemaObject(CustomXmlSchemasObject all, string uri, string file) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<CustomXmlSchemaObject>("CustomXMLSchema", t =>
    {
        t.Get("NamespaceURI As String", o => o.Uri);
        t.Get("Location As String", o => o.File);
        t.Method("Delete", o => o.All.Remove(o));
        t.Method("Reload", o => o.All.CheckOwn());
        t.Get("Application As Object", o => o.All.Source is { } part ? ExcelApplication.Of(part.Book).Object : null);
        t.Get("Creator As Long", _ => ExcelObject.Creator);
        t.Get("Parent As Object", o => o.All);
    });

    public override VbaType Type => Described;

    CustomXmlSchemasObject All => all;

    public string Uri => uri;

    public string File => file;
}
