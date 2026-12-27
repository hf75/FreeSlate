using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// The types of what fetches data from outside the workbook, and what sheets and workbooks have of them.

static partial class ExcelLibrary
{
    static partial void AddQueries(VbaLibrary l)
    {
        foreach (var type in new[]
        {
            QueryTableObject.Described, QueryTablesObject.Described, QueryParametersObject.Described, QueryParameterObject.Described, ConnectionObject.Described, ConnectionsObject.Described, NoCalculatedMembersObject.Described, ConnectionRangesObject.Described,
            QueriesObject.Described, QueryObject.Described,
            ModelObject.Described, ModelTablesObject.Described, ModelTableObject.Described, ModelColumnsObject.Described, ModelColumnObject.Described, ModelRelationshipsObject.Described,
            ModelRelationshipObject.Described, ModelMeasuresObject.Described, ModelMeasureObject.Described,
            XmlMapsObject.Described, XmlMapObject.Described, XmlSchemasObject.Described, XmlSchemaObject.Described, XmlNamespacesObject.Described, XmlNamespaceObject.Described, XmlDataBindingObject.Described, XPathObject.Described,
        }.Concat(ConnectionPartObject.Described.Values).Concat(ModelFormatObject.Described.Values))
        {
            l.Add(type);
        }
    }
}

sealed partial class WorksheetObject
{
    static partial void AddQueries(VbaTypeBuilder<WorksheetObject> t)
    {
        t.Get("QueryTables As QueryTables", o => new QueryTablesObject(o.Sheet));
        t.Method("XmlDataQuery(XPath As String, [SelectionNamespaces], [Map]) As Range", (o, a) => XPathObject.Find(o.Sheet, a, true));
        t.Method("XmlMapQuery(XPath As String, [SelectionNamespaces], [Map]) As Range", (o, a) => XPathObject.Find(o.Sheet, a, false));
    }
}

sealed partial class RangeObject
{
    static partial void AddXml(VbaTypeBuilder<RangeObject> t) => t.Get("XPath As XPath", o => new XPathObject(o.Sheet, o.Area.First, o));
}

sealed partial class WorkbookObject
{
    static partial void AddQueries(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("Connections As Connections", o => new ConnectionsObject(o.Book));
        t.Get("Queries As Queries", o => new QueriesObject(o.Book));
        t.Get("Model As Model", o => new ModelObject(o.Book));
        t.Get("XmlMaps As XmlMaps", o => new XmlMapsObject(o.Book));
        t.Get("XmlNamespaces As XmlNamespaces", o => new XmlNamespacesObject(o.Book));
        t.Method("XmlImport(Url As String, ByRef ImportMap As XmlMap, [Overwrite], [Destination]) As XlXmlImportResult", (o, a) => o.ImportAsync(XmlMapsObject.TextOf(o.Excel, a[0].ToText()), a, a[0].ToText()));
        t.Method("XmlImportXml(Data As String, ByRef ImportMap As XmlMap, [Overwrite], [Destination]) As XlXmlImportResult", (o, a) => o.ImportAsync(a[0].ToText(), a));
        t.Method("SaveAsXMLData(Filename As String, Map As XmlMap)", async (o, a) =>
        {
            var (given, map) = (a[0].ToText(), a.Object<XmlMapObject>(1) ?? throw ExcelErrors.Mismatch());
            var path = ExcelApplication.PathOf(a, given);
            if (!map.Map.IsExportable)
                throw XmlMapsObject.CannotWrite();
            await XmlMapsObject.ExportAsync(map, given, path, VbaErrors.Raise(VbaErrors.PathNotFound));
            return default;
        });
        // Everything is fetched before the macro goes on; what a source refuses is an error of the macro after all others were filled (decided without measuring).
        t.Method("RefreshAll", (o, _) => HostSource.RefreshAsync(o.Excel, o.Book, () => o.Book.RefreshAsync()));
    }
    /// <summary>XML into the cells of a map, or, without one, into a new table at a place, whose map the caller gets.</summary>
    /// <param name="address">Where the document is; XML itself, or a sign of it, for one that was given so.</param>
    async ValueTask<VbaValue> ImportAsync(string xml, VbaArguments a, string address = "<")
    {
        if (a.Object<XmlMapObject>(1) is { } given)
        {
            var result = await XmlMapsObject.ImportAsync(given, xml, a.Has(2) ? a[2].ToBoolean() : null, "Workbook", address);
            XmlMapsObject.From(given.Map, address);
            return result;
        }
        var to = a.Object<RangeObject>(3) ?? throw ExcelErrors.Invalid();
        Excel.Settle(Book);
        XmlMap? made = null;
        XmlMapsObject.Try(() => made = XmlData.XmlImporter.Place(to.Sheet, to.Area.First, XmlData.XmlText.Read(xml)), "XmlImport", "Workbook");
        XmlMapsObject.From(made!, address);
        var map = new XmlMapObject(Book, made!);
        a.Set(1, map);
        if (made!.Bindings.FirstOrDefault(b => b.Table != null)?.Table is { } table)
            await XmlMapsObject.HeadedAsync(Excel, to.Sheet, table.Range with { LastRow = table.Range.Row });
        return await XmlMapsObject.ImportAsync(map, xml, true, "Workbook", address, isNew: true);
    }
}
