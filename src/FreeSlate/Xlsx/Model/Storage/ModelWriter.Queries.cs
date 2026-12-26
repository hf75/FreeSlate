using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Xlsx.Model.Storage;

// What tables have that queries of the workbook fill: where the engine reaches each query, and the view that lists what they give.
sealed partial class ModelWriter
{
    /// <summary>For new tables of queries the objects that say how the queries are reached.</summary>
    readonly List<WrittenDefinition> sources = [];

    /// <summary>Whether the engine behind Excel is to ask for the rows of a new table: a query, or a source outside of the workbook the model knows how to reach.</summary>
    static bool IsQuery(ModelTable table) => table.Asked != null && (table.SourceKind == ModelSourceKind.Query || table.Reached != null);

    /// <summary>Whether the engine asks for the rows a definition stands for.</summary>
    static bool IsQuery(WrittenDefinition partition) => partition.Object.Child("Source").TypeOf() == "QueryBinding";

    /// <summary>Gives a new table the object that says how its query is reached, and its number.</summary>
    string Reach(ModelTable table)
    {
        var id = table.DataSourceId ??= Guid.NewGuid().ToString("D");
        // Several tables of a database are reached in one way.
        if (sources.Exists(s => s.Object.Text("ID") == id) || Others(BackupGroup.DataSource).Any(g => g.Id == id))
            return id;
        // Brackets do not belong into the name of such an object (measured: "Query - Data (1)" is "Query - Data  1").
        var name = string.Concat((table.Connection is { Length: > 0 } known ? known : ModelParts.QueryConnection(table.Source!)).Select(c => "()[]{}<>/\\:*?|\"".Contains(c) ? ' ' : c)).Trim();
        sources.Add(new WrittenDefinition((BackupGroup.DataSource, "DataSource"), Definitions.DataSource(database, id, name, table.SourceKind == ModelSourceKind.Query ? ModelParts.ConnectionString(table.Source!) : table.Reached!, now),
            $"{owner.Folder}\\{id}.0.ds.xml", $"{owner.Folder}\\{id}.0.ds"));
        return id;
    }

    /// <summary>The object that says how a source is reached, as the model has it now.</summary>
    BackupGroup Renewed(BackupGroup source)
    {
        if (model.Tables.FirstOrDefault(t => t.DataSourceId == source.Id && t.IsOutside)?.Reached is not { } reached || reached == stored!.Reached.GetValueOrDefault(source.Id))
            return source;
        var definition = new WrittenDefinition(source, DefinitionText.Read(source.Files.Find(WrittenDefinition.IsDefinition)!), "DataSource");
        definition.Object.Put("ConnectionString", reached);
        return definition.ToGroup();
    }

    /// <summary>The table and the column a query gives for a column of a model; null for a column whose values no query gives.</summary>
    /// <param name="known">The column's definition in the file, which names the table.</param>
    static (string Table, string Column)? Binding(WrittenTable table, ModelColumn column, XElement? known = null)
    {
        if (!table.Query || column.Formula != null)
            return null;
        var source = known.Items("KeyColumns").FirstOrDefault().Child("Source");
        return (source.TypeOf() == "ColumnBinding" ? source.Text("TableID") : XmlConvert.EncodeLocalName(table.Id), column.Source ?? column.Name);
    }

    /// <summary>
    /// The view: that of the file without tables that are gone and with new ones, or a new one; null where no query fills a table. Views of others
    /// than Excel stay as they are.
    /// </summary>
    BackupGroup? DescribeView()
    {
        var group = Others(BackupGroup.DataSourceView).FirstOrDefault(g => g.Id == Definitions.View);
        var asked = tables.Where(t => t.Query).ToList();
        if (asked.Count == 0)
        {
            if (group == null || !HasLost(BackupGroup.DataSource))
                return group;
            // The last table of a query is gone: the model is as if it never had one.
            cube.Object.Child("Source")?.Remove();
            return null;
        }
        var view = group != null
            ? new WrittenDefinition(group, DefinitionText.Read(group.Files.Find(WrittenDefinition.IsDefinition) ?? throw new InvalidDataException("The data model has no definition of its view.")), "DataSourceView")
            : new WrittenDefinition((BackupGroup.DataSourceView, "DataSourceView"), Definitions.DataSourceView(database, Locale(), SourceOf(asked[0]), now), $"{owner.Folder}\\{Definitions.View}.0.dsv.xml", owner.Folder);
        if (cube.Object.Child("Source") == null)
            cube.Object.Need("EstimatedRows").AddAfterSelf(Definitions.OfView());
        if (Definitions.Tables(view.Object) is not { } list)
            return group;

        var listed = list.Elements().GroupBy(Definitions.ViewName, StringComparer.Ordinal).ToDictionary(t => t.Key, t => t.First(), StringComparer.Ordinal);
        foreach (var gone in stored?.Tables.Where(t => !tables.Exists(w => w.Id == t.Id)) ?? [])
        {
            if (listed.Remove(gone.Id, out var element))
                element.Remove();
        }
        // Tables that do not say where their query is reached are of the view's own source.
        var main = view.Object.Text("DataSourceID");
        if (!asked.Exists(t => SourceOf(t) == main))
        {
            main = SourceOf(asked[0]);
            view.Object.Put("DataSourceID", main);
        }
        foreach (var table in asked)
        {
            if (!listed.TryGetValue(table.Id, out var element))
            {
                if (table.Stored != null)
                    continue;
                var called = table.Table.SourceKind == ModelSourceKind.Query ? table.Table.Source : table.Table.InSource?.Last;
                list.Add(element = Definitions.ViewTable(table.Id, table.Table.Name, SourceOf(table) == main ? null : SourceOf(table), table.Table.Asked!, called, table.Table.InSource != null ? "Table" : "View"));
            }
            else if (table.Table.IsOutside)
                Definitions.Ask(element, table.Table.Command);
            if (Definitions.Columns(element) is not { } columns)
                continue;
            var known = columns.Elements().Select(Definitions.ViewName).ToHashSet(StringComparer.Ordinal);
            foreach (var column in table.Table.Columns)
            {
                if (table.Before(table.Columns[column]) == null && column.Formula == null && known.Add(column.Source ?? column.Name))
                    columns.Add(Definitions.ViewColumn(table.Columns[column], column.Source ?? column.Name, TypeName(column.Type)));
            }
        }
        return view.ToGroup();

        static string SourceOf(WrittenTable table) => table.Partition.Object.Child("Source").Text("DataSourceID");
    }

    /// <summary>Whether tables have gone whose rows an object of a kind led to.</summary>
    bool HasLost(int kind) => Others(kind).Any(g => !IsUsed(g));

    /// <summary>Whether an object that says where rows come from is that of a table the model has, or of none it ever had.</summary>
    bool IsUsed(BackupGroup source) =>
        tables.Exists(t => t.Partition.Object.Child("Source").Text("DataSourceID") == source.Id) || !stored!.Tables.Exists(t => !tables.Exists(w => w.Id == t.Id)
            && t.Partition != null && DefinitionText.Object(t.Partition, "Partition").Child("Source").Text("DataSourceID") == source.Id);

    /// <summary>The name of the model's language ("de-DE").</summary>
    string Locale() => OdsLanguages.Name(model.Language) is var (name, country) ? country == null ? name : $"{name}-{country}" : "en-US";
}
