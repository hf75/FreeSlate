using System.Xml.Linq;
using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx.Queries;

// Connections that fill tables of the data model with what is outside of the workbook. The workbook has nothing but their names: how the source is
// reached and what is asked of it stands in the model.
public sealed partial class WorkbookConnection
{
    /// <summary>The tables of the data model the connection fills, all of them for that of the model itself; none for a connection that fills none.</summary>
    /// <exception cref="InvalidDataException">The model in the file is damaged.</exception>
    public IReadOnlyList<ModelTable> ModelTables => !Exists || !Workbook.HasModel ? [] : Kind == ConnectionKind.Model ? Workbook.Model.Tables : IsOfModel ? [.. Workbook.Model.Tables.Where(Fills)] : [];

    /// <summary>Whether it is one of those the data model has for its tables.</summary>
    bool IsOfModel => Number(Element, "type", 0) >= 100;

    bool Fills(ModelTable table) => DataModel.Same(table.Connection ?? "", Known);

    /// <summary>The tables of the data model it fills from outside of the workbook.</summary>
    internal IReadOnlyList<ModelTable> Modeled
    {
        get
        {
            if (Element == null || !IsOfModel || !Workbook.HasModel)
                return [];
            try
            {
                return [.. Workbook.Model.Tables.Where(t => t.IsOutside && Fills(t))];
            }
            catch (InvalidDataException)
            {
                // A damaged model tells nothing.
                return [];
            }
        }
    }

    /// <summary>What is asked for some tables: a statement, or their names as Excel writes them: "Goods","Orders".</summary>
    string CommandOf(IReadOnlyList<ModelTable> tables) => tables[0].InSource == null ? tables[0].Command ?? ""
        : string.Join(',', (Workbook.Model.Wanted.GetValueOrDefault(Known) ?? [.. tables.Select(t => t.InSource).OfType<SourceName>()]).Select(n => n.Quoted));

    /// <summary>
    /// Has the source of tables of the model be asked for something else at the next refresh. A connection that asks for tables goes on to do so (measured):
    /// those it names no more leave the model then, others come into it.
    /// </summary>
    void Ask(IReadOnlyList<ModelTable> tables, string command)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(command);
        if (tables[0].InSource == null)
            (tables[0].Command, tables[0].Source) = (command, command);
        else
            Workbook.Model.Want(Known, SourceName.List(command));
    }

    /// <summary>Has the connection be one of the data model: what says how its source is reached goes from here into the model.</summary>
    internal void IntoModel() => Change(element =>
    {
        element.Elements().Where(e => e.Name.LocalName != "extLst").Remove();
        foreach (var said in new[] { "background", "keepAlive", "saveData", "credentials", "singleSignOnId" })
            element.SetAttributeValue(said, null);
        element.SetAttributeValue("type", "100");
        element.SetAttributeValue("refreshedVersion", "8");
        element.SetAttributeValue("minRefreshableVersion", "5");
        Extended(element).Elements().Remove();
    });

    /// <summary>The tables of the model go with the connection that fills them, and so do their relationships and measures (measured).</summary>
    /// <returns>Whether there were any.</returns>
    bool LeaveModel()
    {
        _ = Now;
        if (!IsOfModel || ModelTables is not { Count: > 0 } tables)
            return false;
        foreach (var table in tables)
            Workbook.Model.Remove(table);
        Workbook.SettleModel();
        return true;
    }

    /// <summary>The connection has another name: tables of the model go on to come through it.</summary>
    void Renamed(string old, string name)
    {
        if (!IsOfModel || !Workbook.HasModel)
            return;
        foreach (var table in Workbook.Model.Tables.Where(t => DataModel.Same(t.Connection ?? "", old)))
            table.Connection = name;
        Workbook.SettleModel();
    }
}
