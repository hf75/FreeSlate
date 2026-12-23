using FreeSlate.Xlsx.Model.Dax;
using FreeSlate.Xlsx.Model.Mdx;

namespace FreeSlate.Xlsx.Model;

// The model as a cube, as cube functions and pivot tables name it.
public sealed partial class DataModel
{
    /// <summary>The cube of the model as it was when somebody asked last.</summary>
    internal Cube? Cube;

    /// <summary>
    /// The answer to a query in MDX, the language pivot tables and cube functions ask cubes in: SELECT … ON COLUMNS, … ON ROWS FROM [Model] WHERE …,
    /// with members and sets of its own before it (WITH) and other queries in FROM (…). Tables are dimensions, columns and the hierarchies made of
    /// them are hierarchies: [Dates].[Year].&amp;[2023], [Measures].[Total]. Captions are in the language of the workbook, those of a model on its own in
    /// the model's (<see cref="Language"/>).
    /// </summary>
    /// <exception cref="MdxException">The query is wrong, names something the model does not have, or passed a limit.</exception>
    /// <exception cref="OperationCanceledException">The run was ended by <see cref="DaxOptions.Cancellation"/>.</exception>
    public MdxResult EvaluateMdx(string query, DaxOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(query);
        return new Evaluator(AsCube(), options ?? DaxOptions.Default).Run(query);
    }

    Cube AsCube() => Mdx.Cube.Of(this, Book?.Culture ?? ModelStore.Of(this).Collation.Culture);

    /// <summary>
    /// Whether a member stands for the blanks of a column of texts, or for the rows without a partner in it. It has no caption, and cells show it as
    /// "(blank)"; those of numbers, dates and of hierarchies made of columns stay empty (measured).
    /// </summary>
    internal bool IsTextBlank(MdxMember member) => member.Value.IsBlank && member.Depth == 1 && member.UniqueName.EndsWith(".&", StringComparison.Ordinal)
        && Array.Find(AsCube().Hierarchies, h => h.UniqueName == member.Hierarchy) is { IsMade: false } hierarchy && hierarchy.Levels[1].Column!.Model?.Type == ModelType.Text;
}
