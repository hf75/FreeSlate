namespace FreeSlate.Xlsx.Queries;

/// <summary>What is asked of a connection's source when it is refreshed.</summary>
/// <param name="Connection">The connection.</param>
/// <param name="ConnectionString">How the source is reached, a saved password included: the string for a provider or driver, a file's path, a page's address with its parameters put in.</param>
/// <param name="Command">What is asked, in the source's language; empty for a file or a page.</param>
/// <param name="Parameters">The values of the command's parameters, in their order.</param>
public sealed record ConnectionRequest(WorkbookConnection Connection, string ConnectionString, string Command, IReadOnlyList<CellValue> Parameters);

/// <summary>
/// What answers for connections: a program's bridge to databases, files and services. The engine opens none of them itself;
/// a source is added to <see cref="WorkbookConnections.Sources"/>.
/// </summary>
public interface IConnectionSource
{
    /// <summary>The table a database or service answers with; null where the source does not know the connection.</summary>
    /// <exception cref="Exception">The source refuses or fails: the message is what the user reads.</exception>
    ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel);

    /// <summary>
    /// The bytes of a text file or a page, which the engine takes apart by the connection's settings; null where the source
    /// does not know it.
    /// </summary>
    /// <exception cref="Exception">The file or page cannot be had: the message is what the user reads.</exception>
    ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel) => new((byte[]?)null);
}
