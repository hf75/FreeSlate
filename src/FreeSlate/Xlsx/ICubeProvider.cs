using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx;

/// <summary>A connection of the workbook to a cube outside of it.</summary>
/// <param name="Name">What the workbook calls it: the first argument of CUBEVALUE.</param>
/// <param name="ConnectionString">How the server is reached.</param>
/// <param name="Cube">The name of the cube there.</param>
public sealed record CubeConnection(string Name, string ConnectionString, string Cube);

/// <summary>
/// What answers for cubes outside the workbook (Analysis Services): a program's bridge to them, given to
/// <see cref="Workbook.CubeProvider"/>. The engine reaches no server itself: without a provider cube functions over such connections keep the values
/// the file has. Those over the workbook's own data model need none.
/// </summary>
public interface ICubeProvider
{
    /// <summary>
    /// The answer to a query in MDX. Null where it is not there yet: the cells show #GETTING_DATA until the program calculates again
    /// (<see cref="Workbook.Recalculate"/>), for which they are asked for once more.
    /// </summary>
    /// <exception cref="MdxException">The cube refuses the query: the cells show #N/A. For other exceptions, as of a server that does not answer, they show #NAME?.</exception>
    MdxResult? Evaluate(CubeConnection connection, string query);
}
