using FreeSlate.Xlsx.Model;

namespace FreeSlate;

// The data model among the parts of a workbook.
public sealed partial class Workbook
{
    /// <summary>Reads the data model of the file as it is in the package now, with the connections that fill its tables; null where it has none.</summary>
    /// <exception cref="InvalidDataException">It is damaged.</exception>
    internal DataModel? ReadModel() => ModelParts.Read(Package, part, markup.Root!, Names);

    /// <summary>The table ("Sales[]") or range ("Data!$A$1:$C$4") of the workbook that fills a table of the model now; null where none does.</summary>
    internal string? ModelPlace(ModelTable table) => ModelParts.Place(Package, part, Names, table);

    /// <summary>
    /// Puts a data model into the package, or takes it out: its part, the list of its tables in the workbook part, the connections that fill
    /// them, the hidden names of the ranges and tables that are in it. Nothing is written where it says what the file says.
    /// </summary>
    /// <exception cref="InvalidOperationException">Excel would not take the model.</exception>
    internal void WriteModel(DataModel? model)
    {
        partChanged |= ModelParts.Write(Package, part, markup.Root!, Names, model);
        this.model = null;
        Edited();
    }
}
