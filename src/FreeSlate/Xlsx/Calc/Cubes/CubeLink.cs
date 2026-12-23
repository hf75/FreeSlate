using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Dax;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Calc.Cubes;

/// <summary>
/// The cubes the formulas of a workbook ask: its own data model, and others a program answers for (<see cref="ICubeProvider"/>). What they answered is
/// kept until the model changes or the program says that a cube did.
/// </summary>
sealed class CubeLink(Calculator calculator)
{
    /// <summary>The cubes by the connections formulas named; null for a name that is none.</summary>
    readonly Dictionary<string, CubeSource?> sources = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The sets the names of slicers and timelines stand for; null for a name that is none of theirs.</summary>
    readonly Dictionary<string, CubeResult?> choices = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The state of the model formulas asked; -1 while none did.</summary>
    int version = -1;

    bool forgotten;

    bool ModelChanged => version >= 0 && version != calculator.Book.ModelVersion;

    /// <summary>Whether cubes say something else than when formulas asked them, or may have answers now they did not have yet.</summary>
    public bool Outdated => forgotten || ModelChanged || sources.Values.Any(s => s is { Pending: true });

    /// <summary>All cubes are to be asked again.</summary>
    public void Forget() => forgotten = true;

    /// <summary>Formulas that ask cubes are about to be calculated: answers that hold no longer are forgotten.</summary>
    public void Renew()
    {
        choices.Clear();
        if (forgotten)
            sources.Clear();
        foreach (var (name, source) in sources)
        {
            // A connection may lead somewhere else by now, or be there now.
            if (source == null || (source.At == null ? ModelChanged : calculator.Book.CubeAt(name) != source.At))
                sources.Remove(name);
            else
                source.Retry();
        }
        forgotten = false;
        if (!sources.Values.Any(s => s is { At: null }))
            version = -1;
    }

    /// <summary>
    /// What a slicer or a timeline on the workbook's data model chooses, as the set its name stands for in cube functions (elsewhere the name is the
    /// error #N/A it was defined as); null where a name is none of theirs.
    /// </summary>
    public CubeResult? Choice(string name)
    {
        var book = calculator.Book;
        if (!book.HasModel)
            return null;
        if (!choices.TryGetValue(name, out var known))
        {
            var set = book.SlicerCaches.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase) && c.IsOnModel)?.AsSet
                ?? book.TimelineCaches.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase) && c.IsOnModel)?.AsSet;
            choices[name] = known = set == null ? null : new CubeResult(CubeKind.Set, ModelParts.ModelConnection) { Set = set };
        }
        return known;
    }

    /// <summary>The cube a connection of the workbook leads to; null where there is none.</summary>
    public CubeSource? Source(string connection)
    {
        if (sources.TryGetValue(connection, out var known))
            return known;
        return sources[connection] = string.Equals(connection, ModelParts.ModelConnection, StringComparison.OrdinalIgnoreCase) ? OfModel() : Outside(connection);
    }

    CubeSource? OfModel()
    {
        var book = calculator.Book;
        const string name = ModelParts.ModelConnection;
        try
        {
            var model = book.HasModel ? book.Model : null;
            version = book.ModelVersion;
            var options = new DaxOptions { Now = calculator.Now };
            return model == null ? null : new CubeSource(name, Model.Mdx.Cube.Bracket(Model.Mdx.Cube.Name), null, query => model.EvaluateMdx(query, options))
            {
                Caption = member => model.IsTextBlank(member) ? PivotWords.For(book.Culture).Blank : member.Caption,
            };
        }
        catch (InvalidDataException e)
        {
            return new CubeSource(name, "", null, _ => null) { Unable = e.Message };
        }
    }

    CubeSource? Outside(string connection)
    {
        var book = calculator.Book;
        if (book.CubeAt(connection) is not { } at)
            return null;
        return book.CubeProvider is { } provider
            ? new CubeSource(at.Name, Model.Mdx.Cube.Bracket(at.Cube), at, query => provider.Evaluate(at, query))
            : new CubeSource(at.Name, "", at, _ => null) { Unable = $"the cube {at.Name} outside the workbook" };
    }

    /// <summary>Asks the cubes for all values formulas wait for.</summary>
    public void Ask()
    {
        foreach (var source in sources.Values)
            source?.Ask();
    }
}
