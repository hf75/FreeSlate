using System.Security;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx.Vba;

/// <summary>How macros write what a connection leads to: the kind, a semicolon and what the kind needs ("TEXT;C:\list.csv", "OLEDB;Provider=…").</summary>
static class ConnectionText
{
    static readonly (string Word, ConnectionKind Kind)[] Kinds = [("OLEDB;", ConnectionKind.OleDb), ("ODBC;", ConnectionKind.Odbc), ("TEXT;", ConnectionKind.Text), ("URL;", ConnectionKind.Web), ("DATAFEED;", ConnectionKind.DataFeed)];

    /// <summary>The kinds as XlConnectionType numbers them.</summary>
    public static readonly Choices<ConnectionKind> Types = new((ConnectionKind.OleDb, 1), (ConnectionKind.Odbc, 2), (ConnectionKind.XmlMap, 3), (ConnectionKind.Text, 4), (ConnectionKind.Web, 5), (ConnectionKind.DataFeed, 6),
        (ConnectionKind.Model, 7), (ConnectionKind.Worksheet, 8), (ConnectionKind.None, 9), (ConnectionKind.Other, 1));

    /// <summary>Takes a text apart; false for one that names no kind.</summary>
    public static bool Read(string text, out ConnectionKind kind, out string source)
    {
        foreach (var (word, known) in Kinds)
        {
            if (text.StartsWith(word, StringComparison.OrdinalIgnoreCase))
            {
                (kind, source) = (known, text[word.Length..]);
                return source.Length > 0;
            }
        }
        (kind, source) = (default, "");
        return false;
    }

    public static string Told(WorkbookConnection connection)
    {
        var kind = connection.Kind;
        return Array.Find(Kinds, k => k.Kind == kind).Word + connection.ConnectionString;
    }

    /// <summary>Another source of the same kind.</summary>
    public static void Change(WorkbookConnection connection, string text)
    {
        if (!Read(text, out var kind, out var source) || kind != connection.Kind)
            throw ExcelErrors.Failed();
        connection.ConnectionString = source;
    }

    /// <summary>Writes the file that describes a connection (SaveAsODC): the name, a description and words to find it by.</summary>
    public static void Save(ExcelApplication excel, WorkbookConnection connection, VbaArguments a)
    {
        var path = ExcelApplication.PathOf(a, a[0].ToText());
        if (!excel.HasFolderOf(path))
            throw new VbaException(76);
        excel.WriteFile(path, connection.ToConnectionFile(a.Text(1) ?? "", a.Text(2) ?? ""));
    }

    /// <summary>A text, or the pieces of a long one in an array, as the recorder writes them.</summary>
    public static string Joined(VbaValue value) => value.IsArray ? string.Concat(Enumerable.Range(0, value.AsArray!.Length).Select(i => value.AsArray.ElementAt(i).ToText())) : value.ToText();

    /// <summary>Makes a connection as Connections.Add2, QueryTables.Add and ListObjects.Add do.</summary>
    /// <param name="name">Its name; null for the one Excel gives: that of the file for a text file, else its word for a connection (measured).</param>
    public static WorkbookConnection Make(Workbook book, string? name, string text, string command = "", int type = 0, string description = "")
    {
        if (!Read(text, out var kind, out var source))
            throw ExcelErrors.Invalid();
        if (name == null && kind == ConnectionKind.Text)
        {
            var file = source[(source.LastIndexOfAny(['\\', '/', ':']) + 1)..];
            name = file.LastIndexOf('.') is > 0 and var dot ? file[..dot] : file;
        }
        return book.Connections.Add(name ?? "", kind, source, command, type is >= 1 and <= 8 ? (CommandKind)type : CommandKind.Sql, description);
    }
}

/// <summary>
/// Gives a workbook's connections, while a macro refreshes them, the text files its host has for macros (<see cref="IVbaHost.Files"/>). What else a workbook may reach the program says itself
/// (<see cref="WorkbookConnections.Sources"/>).
/// </summary>
sealed class HostSource : IConnectionSource, IDisposable
{
    readonly ExcelApplication excel;
    readonly Workbook book;

    public HostSource(ExcelApplication excel, Workbook book)
    {
        (this.excel, this.book) = (excel, book);
        book.Connections.Sources.Add(this);
    }

    public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) => default;

    public ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel)
    {
        if (request.Connection is not { Kind: ConnectionKind.Text or ConnectionKind.XmlMap })
            return default;
        try
        {
            return new(excel.ReadFile(request.ConnectionString));
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or SecurityException or ArgumentException)
        {
            throw new InvalidOperationException($"The text file {request.ConnectionString} cannot be read.");
        }
    }

    public void Dispose() => book.Connections.Sources.Remove(this);

    /// <summary>Refreshes something, raises its errors as those of the macro and calculates what depends on the cells.</summary>
    public static async ValueTask RefreshAsync(ExcelApplication excel, Workbook book, Func<Task<IReadOnlyList<RefreshResult>>> refresh)
    {
        excel.Settle(book);
        IReadOnlyList<RefreshResult> results;
        using (new HostSource(excel, book))
            results = await refresh();
        await excel.Affected(book);
        if (results.FirstOrDefault(r => r.Error != null) is { Error: { } error })
            throw ExcelErrors.Failed(error);
    }
}
