using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate;

// The data model of a workbook: read when somebody asks for it, kept in step with what the workbook says about it, saved where it changed.
public sealed partial class Workbook
{
    DataModel? model;

    /// <summary>What the model said when it was read, or begun in a workbook without one.</summary>
    DataModel.Kept? modelOfFile;

    /// <summary>The state of the model the workbook's list of its tables, its connections and names were last brought in step with.</summary>
    int settledModel;

    /// <summary>
    /// The workbook's data model: tables whose values are kept in columns, not in cells, relationships between them, and measures in the
    /// language DAX, which pivot tables and cube functions calculate over them. It is read when it is first asked for. A workbook without one
    /// has an empty one here, which the file gets when a table is added to it.
    /// </summary>
    /// <exception cref="InvalidDataException">The file's model is damaged. The workbook keeps it as it is.</exception>
    public DataModel Model
    {
        get
        {
            if (model == null)
            {
                var read = ReadModel() ?? new DataModel { Language = ModelLanguage() };
                read.Book = this;
                (model, modelOfFile, settledModel) = (read, read.Take(null), read.Version);
            }
            return model;
        }
    }

    /// <summary>Whether the workbook has a data model with a table in it.</summary>
    public bool HasModel => model != null ? model.Tables.Count > 0 : ModelParts.PartOf(Package, part) != null;

    /// <summary>The state of the model, for those who keep something they worked out from it; 0 while nobody asked for it.</summary>
    internal int ModelVersion => model?.Version ?? 0;

    /// <summary>The number Windows has for the language of the workbook, in which a new model compares and sorts texts.</summary>
    int ModelLanguage()
    {
        var names = Culture.Name.Split('-');
        return OdsLanguages.Number(names[0], names.Length > 1 ? names[^1] : null) is > 0 and var number ? number : 1033;
    }

    /// <summary>
    /// Brings the workbook's list of the model's tables, the connections that fill them and the hidden names of ranges in it in step with the
    /// model, where that changed since the last time.
    /// </summary>
    internal void SettleModel()
    {
        if (model == null || model.Version == settledModel)
            return;
        // No formula reads the hidden names: what waits to be calculated is what waited before.
        var stale = calculator?.Stale;
        model.Quietly(() => partChanged |= ModelParts.Settle(Package, part, markup.Root!, Names, model.Tables.Count > 0 ? model : null));
        if (stale is { } waits)
            calculator!.Stale = waits;
        settledModel = model.Version;
    }

    /// <summary>Puts the model among the parts to be saved where it says something else than the file's.</summary>
    /// <exception cref="InvalidOperationException">Excel would not take the model.</exception>
    void SaveModel(Dictionary<string, byte[]?> parts)
    {
        if (model != null && model.Version != modelOfFile!.Version)
            ModelParts.Save(Package, parts, part, model.Tables.Count > 0 ? model : null);
    }

    /// <summary>The model at a moment.</summary>
    /// <param name="Model">The model; null while nobody asked for the file's.</param>
    /// <param name="OfFile">What it said when it was read.</param>
    /// <param name="Held">What it said; null for what it said when it was read.</param>
    internal sealed record ModelState(DataModel? Model, DataModel.Kept? OfFile, DataModel.Kept? Held)
    {
        /// <summary>Whether two moments have the same model; that somebody read it in between does not count.</summary>
        public bool Same(ModelState other) => ReferenceEquals(Held, other.Held);
    }

    ModelState TakeModel(ModelState? before)
    {
        SettleModel();
        var state = new ModelState(model, modelOfFile, model == null || model.Version == modelOfFile!.Version ? null : model.Take(before?.Held));
        return state == before ? before : state;
    }

    /// <param name="renewed">Whether the file's part is another than it was.</param>
    void RestoreModel(ModelState state, bool renewed)
    {
        if (renewed || state.Model != null && state.Model != model)
            (model, modelOfFile) = (state.Model, state.OfFile);
        if (model == null)
            return;
        model.Restore(state.Held ?? modelOfFile!);
        settledModel = model.Version;
    }
}
