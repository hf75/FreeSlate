using FreeSlate.Xlsx.Model.Storage;

namespace FreeSlate.Xlsx.Model;

/// <summary>
/// The part of a workbook its data model is in ("/xl/model/item.data"): the database of an engine of its own, all its files in one, with every
/// column packed for itself.
/// </summary>
public static class ModelFile
{
    /// <summary>Reads a model. The values of a column are read when somebody asks for them.</summary>
    /// <exception cref="InvalidDataException">The bytes are no data model, or damaged.</exception>
    public static DataModel Read(byte[] part)
    {
        ArgumentNullException.ThrowIfNull(part);
        return ModelReader.Read(part);
    }
}
