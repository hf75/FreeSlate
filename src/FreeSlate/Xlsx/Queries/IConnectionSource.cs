using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What is asked of a source when a connection is refreshed, or when a query's formula wants a file, an address or a database.</summary>
/// <param name="Connection">The connection; null where a formula asks (<see cref="Function"/>).</param>
/// <param name="ConnectionString">How the source is reached, a saved password included: the string for a provider or driver, a file's path, a page's address with its parameters put in.</param>
/// <param name="Command">What is asked, in the source's language; empty for a file or a page.</param>
/// <param name="Parameters">The values of the command's parameters, in their order.</param>
public sealed record ConnectionRequest(WorkbookConnection? Connection, string ConnectionString, string Command, IReadOnlyList<CellValue> Parameters)
{
    /// <summary>
    /// What <see cref="Command"/> is, a statement or the name of a table, with that of its schema before it in quotation marks ("dbo"."Orders"). A connection
    /// that names several tables for the data model asks for them one by one.
    /// </summary>
    public CommandKind CommandKind { get; init; } = CommandKind.Sql;

    /// <summary>The function by which a query's formula asks, "File.Contents", "Web.Contents", "Sql.Database", or a cell's, "WEBSERVICE"; null where a connection does.</summary>
    public string? Function { get; init; }

    /// <summary>What a formula wants of the web besides the address: its headers, the method, what it sends; null for all else.</summary>
    public MashupRequest? Web { get; init; }
}

/// <summary>
/// What answers for connections, and for the formulas of queries: a program's bridge to databases, files and services. The
/// engine opens none of them itself; a source is added to <see cref="WorkbookConnections.Sources"/>.
/// </summary>
/// <remarks>
/// An answer may take its time. What is refreshed or loaded asynchronously asks for several things at once, as many as the
/// queries of the workbook and the rows of a table lead to, up to 32 for one table.
/// </remarks>
public interface IConnectionSource
{
    /// <summary>The table a database or service answers with; null where the source does not know the connection.</summary>
    /// <exception cref="Exception">The source refuses or fails: the message is what the user reads.</exception>
    ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel);

    /// <summary>
    /// The bytes of a text file or a page, which the engine takes apart by the connection's settings, or of any file or address
    /// a query's formula reads; null where the source does not know it.
    /// </summary>
    /// <exception cref="Exception">The file or page cannot be had: the message is what the user reads.</exception>
    ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel) => new((byte[]?)null);
}
