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

    /// <summary>
    /// Writes a model. One that was read and says what it said gives the bytes it was read from; of one whose measures, formats or relationships
    /// are others the values stay as they were packed.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// Excel would not take the model: columns of a table have different numbers of values, a relationship leads to a column with a value twice.
    /// </exception>
    public static byte[] Write(DataModel model)
    {
        ArgumentNullException.ThrowIfNull(model);
        return ModelWriter.Write(model);
    }
}
