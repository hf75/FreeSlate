using System.Text;
using FreeSlate.Vba;
using FreeSlate.Xlsx.CustomXml;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The custom XML parts of a workbook, or those of one namespace: the three every workbook has and those of programs.</summary>
sealed class XmlPartsObject(Workbook book, string? only = null, XmlPartsObject? all = null) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<XmlPartsObject>("CustomXMLParts", t =>
    {
        t.Get("Count As Long", o => o.Parts.Count);
        t.Get("Item(Index) As CustomXMLPart", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.Parts.Select(p => new XmlPartObject(p)));
        t.Method("Add([XML As String], [SchemaCollection]) As CustomXMLPart", (o, a) => o.AddAsync(a));
        t.Method("SelectByID(Id As String) As CustomXMLPart", (o, a) => o.Parts.Find(p => p.Id.Equals(a[0].ToText(), StringComparison.OrdinalIgnoreCase)) is { } found ? new XmlPartObject(found) : null);
        t.Method("SelectByNamespace(NamespaceURI As String) As CustomXMLParts", (o, a) => new XmlPartsObject(o.Book, a[0].ToText(), o));
        // The collection of a workbook and those chosen from it are heard as one (measured).
        t.Raises("PartAfterAdd, PartAfterLoad, PartBeforeDelete");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (Origin, "CustomXMLParts");

    public override VbaObject? Parent => all ?? base.Parent;

    List<XmlSource> Parts => only == null ? XmlSource.All(Book) : XmlSource.All(Book).FindAll(p => (p.Tree.Root?.NamespaceURI ?? "") == only);

    XmlPartObject Find(VbaValue index)
    {
        var parts = Parts;
        if (index.AsObject is { } holder)
            index = holder.GetDefault();
        if (index.IsText)
            return parts.Find(p => p.Tree.Root is { } root && root.NamespaceURI == index.ToText()) is { } found ? new XmlPartObject(found) : throw ExcelErrors.OutOfRange();
        var place = index.ToInt32();
        return place <= 0 ? throw XmlSource.Failed(-2147024809, "The parts are counted from 1.") : place <= parts.Count ? new XmlPartObject(parts[place - 1]) : throw ExcelErrors.OutOfRange();
    }

    /// <summary>Adds a part. Those who listen hear of a part without XML first, and then that it was loaded, as from Excel.</summary>
    async ValueTask<VbaValue> AddAsync(VbaArguments a)
    {
        var tree = a.Text(0) is { Length: > 0 } xml ? XmlPartObject.Read(xml) : null;
        var schemas = a.Has(1) && a[1].AsObject is not null ? a.Object<CustomXmlSchemasObject>(1) ?? throw ExcelErrors.Mismatch() : null;
        var part = Book.CustomXml.AddEmpty();
        var made = new XmlPartObject(XmlSource.Of(part, Book));
        await a.Machine.RaiseAsync(this, "PartAfterAdd", VbaValue.Object(made));
        if (tree != null)
        {
            part.Replace(tree);
            if (schemas != null)
                schemas.Take(tree);
            await a.Machine.RaiseAsync(this, "PartAfterLoad", VbaValue.Object(made));
        }
        return VbaValue.Object(made);
    }
}

/// <summary>A custom XML part. What was deleted, and what belongs to a workbook that was closed, still says its XML (measured).</summary>
sealed class XmlPartObject(XmlSource source) : ExcelObject
{
    /// <summary>The numbers of Excel's errors about parts.</summary>
    const int Gone = -536602620, HasXml = -536602616, BuiltIn = -536602603, NoXml = -2147467259;

    public static readonly VbaType Described = VbaType.Of<XmlPartObject>("CustomXMLPart", t =>
    {
        t.Get("Id As String", o => o.Source.Id);
        t.Get("BuiltIn As Boolean", o => o.Source.IsBuiltIn);
        t.Get("NamespaceURI As String", o => o.Source.Tree.Root?.NamespaceURI ?? "");
        t.Get("XML As String", o => o.Source.Tree.ToString());
        t.Get("DocumentElement As CustomXMLNode", o => o.Source.Tree.Root is { } root ? new XmlNodeObject(o.Source, root) : null);
        t.Get("NamespaceManager As CustomXMLPrefixMappings", o => new XmlPrefixesObject(o.Source));
        t.Get("Errors As CustomXMLValidationErrors", o => new XmlErrorsObject(o.Source));
        t.Get("SchemaCollection As CustomXMLSchemaCollection", o => new CustomXmlSchemasObject(o.Source));
        t.Let("SchemaCollection As CustomXMLSchemaCollection", (o, value) => (value.AsObject as CustomXmlSchemasObject ?? throw ExcelErrors.Mismatch()).Take(o.Source.Tree));
        t.Set("SchemaCollection As CustomXMLSchemaCollection", (o, value) => (value.AsObject as CustomXmlSchemasObject ?? throw ExcelErrors.Mismatch()).Take(o.Source.Tree));
        t.Method("AddNode(Parent As CustomXMLNode, [Name As String], [NamespaceURI As String], [NextSibling As CustomXMLNode], [NodeType As MsoCustomXMLNodeType = 1], [NodeValue As String])", (o, a) =>
        {
            var parent = a.Object<XmlNodeObject>(0) ?? throw ExcelErrors.Invalid();
            parent.Insert(parent.Made(a.Text(1) ?? "", a.Text(2) ?? "", a.Whole(4, 1), a.Text(5) ?? ""), a.Object<XmlNodeObject>(3), true);
        });
        t.Method("SelectNodes(XPath As String) As CustomXMLNodes", (o, a) => new XmlNodesObject(o.Source, XmlNodeObject.Select(o.Source, o.Source.Tree.Document, a[0].ToText()), o));
        t.Method("SelectSingleNode(XPath As String) As CustomXMLNode", (o, a) => XmlNodeObject.Select(o.Source, o.Source.Tree.Document, a[0].ToText()) is [var first, ..] ? new XmlNodeObject(o.Source, first) : null);
        t.Method("Load(FilePath As String) As Boolean", (o, a) =>
        {
            o.Check();
            var bytes = o.Excel.FileNeeded(ExcelApplication.PathOf(a, a[0].ToText()));
            using var reader = new StreamReader(new MemoryStream(bytes), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return o.FillAsync(a, Read(reader.ReadToEnd()));
        });
        t.Method("LoadXML(XML As String) As Boolean", (o, a) =>
        {
            o.Check();
            return o.FillAsync(a, Read(a[0].ToText()));
        });
        t.Method("Delete", (o, a) => o.DeleteAsync(a));
        // Excel tells nobody of these where a macro changes the nodes (measured); it does where the user fills in a control tied to them, which sheets do not have.
        t.Raises("NodeAfterInsert, NodeAfterDelete, NodeAfterReplace");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => ExcelApplication.Of(source.Book);

    public override VbaObject? Parent => new XmlPartsObject(source.Book);

    XmlSource Source => source;

    /// <summary>What a text says; one that is no XML is refused.</summary>
    public static CustomXmlTree Read(string xml)
    {
        try
        {
            return new CustomXmlTree(xml);
        }
        catch (FormatException e)
        {
            throw XmlSource.Failed(NoXml, e.Message);
        }
    }

    /// <summary>A part takes XML once, while it has none.</summary>
    void Check()
    {
        if (source.Part is not { Exists: true } || source.Tree.Root != null)
            throw XmlSource.Failed(HasXml, "The part has its XML already, or is no more.");
    }

    async ValueTask<VbaValue> FillAsync(VbaArguments a, CustomXmlTree tree)
    {
        source.Part!.Replace(tree);
        await a.Machine.RaiseAsync(Parent!, "PartAfterLoad", VbaValue.Object(this));
        return true;
    }

    async ValueTask<VbaValue> DeleteAsync(VbaArguments a)
    {
        if (source.IsBuiltIn)
            throw XmlSource.Failed(BuiltIn, "What all workbooks say of themselves is not deleted.");
        if (!source.Part!.Exists)
            throw XmlSource.Failed(Gone, "The part was deleted before.");
        await a.Machine.RaiseAsync(Parent!, "PartBeforeDelete", VbaValue.Object(this));
        if (source.Part.Exists)
            source.Part.Delete();
        return default;
    }
}
