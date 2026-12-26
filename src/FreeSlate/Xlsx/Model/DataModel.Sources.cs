using System.Diagnostics.CodeAnalysis;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx.Model;

// Tables that a database, or anything else outside of the workbook, fills through a connection of the workbook.
public sealed partial class DataModel
{
    /// <summary>What connections that ask for tables are to ask for at the next refresh, by their names; none for those that ask as they did.</summary>
    internal IReadOnlyDictionary<string, IReadOnlyList<SourceName>> Wanted { get; private set; } = NoneWanted;

    static readonly Dictionary<string, IReadOnlyList<SourceName>> NoneWanted = [];

    /// <param name="names">The names of the source's tables; null for those there are.</param>
    internal void Want(string connection, IReadOnlyList<SourceName>? names)
    {
        var wanted = new Dictionary<string, IReadOnlyList<SourceName>>(Wanted, StringComparer.OrdinalIgnoreCase);
        if (names is { Count: > 0 })
            wanted[connection] = names;
        else if (!wanted.Remove(connection))
            return;
        Wanted = wanted;
        Changed();
    }

    /// <summary>A table that is to come from outside of the workbook. It is in the model once it has its rows (<see cref="Join"/>).</summary>
    /// <param name="connection">The name of the connection that fills it.</param>
    /// <param name="reached">How the source is reached.</param>
    /// <param name="name">What the source calls the table; null for the rows of a statement.</param>
    /// <param name="statement">The statement; null for a table of the source.</param>
    /// <param name="like">A table of the same connection, which leads to the same source; null for the first one.</param>
    internal ModelTable Outside(string connection, string? reached, SourceName? name, string? statement, ModelTable? like)
    {
        var made = new ModelTable(this, name?.Last ?? (Book!.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Abfrage" : "Query"));
        (made.SourceKind, made.Source, made.Command, made.Reached) = (ModelSourceKind.External, name?.Plain ?? statement, name?.Statement ?? statement, reached);
        (made.Connection, made.DataSourceId) = (connection, like?.DataSourceId ?? Guid.NewGuid().ToString("D"));
        return made;
    }

    /// <summary>Takes a table that has its columns into the model. One of its name there is already gives it a number ("Goods 1", measured).</summary>
    internal void Join(ModelTable table)
    {
        table.Name = Free(table.Name);
        tables.Add(table);
        Changed();
    }

    /// <summary>What no table of a model has in its name: Excel refuses the file.</summary>
    const string Signs = ".,;'`:/\\*|?\"&%$!+=()[]{}<>";

    /// <summary>
    /// A name for a table that comes from somewhere, with a number behind it where the model has one of that name. Signs a name cannot have are blanks
    /// (measured: the table T.1\x of a sheet is "T 1 x", the query "50% off" is "50  off").
    /// </summary>
    string Free(string name)
    {
        name = string.Concat(name.Select(c => Signs.Contains(c, StringComparison.Ordinal) ? ' ' : c)).Trim();
        // The name all measures of a model stand under is none for a table, either: Excel calls the table Measures of a sheet "A".
        if (name.Length == 0 || Same(name, "Measures"))
            name = "A";
        var free = name = name.Length > LongestName ? name[..LongestName] : name;
        for (var number = 1; this[free] != null; number++)
        {
            var behind = " " + number.ToString(System.Globalization.CultureInfo.InvariantCulture);
            free = name[..Math.Min(name.Length, LongestName - behind.Length)] + behind;
        }
        return free;
    }
}

public sealed partial class ModelTable
{
    /// <summary>Whether its rows come from outside of the workbook, and the model tells what is to be asked for them.</summary>
    [MemberNotNullWhen(true, nameof(Command))]
    internal bool IsOutside => SourceKind == ModelSourceKind.External && Command is { Length: > 0 };

    /// <summary>What its source calls it; null where a statement gives its rows, and for one that does not come from outside of the workbook.</summary>
    internal SourceName? InSource => IsOutside ? SourceName.Of(Command) : null;

    /// <summary>What the engine asks for its rows; null where nobody is asked.</summary>
    internal string? Asked => SourceKind == ModelSourceKind.Query && Source is { Length: > 0 } query ? new SourceName([query]).Statement : IsOutside ? Command : null;
}
