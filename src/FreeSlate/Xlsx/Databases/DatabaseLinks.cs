using System.Globalization;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Databases;

/// <summary>
/// Asks for the rows of something that stands in something else and goes by it: a form in a form, a chart in a report. Those are its rows that are like the
/// place where it stands in the fields that tie the two. Such a field is a column of its own, or a parameter its statement asks for; one that is neither
/// counts nothing (measured).
/// </summary>
sealed class DatabaseLinks
{
    /// <summary>What the conditions this makes itself call the values of the fields.</summary>
    const string Link = "fsLinked";

    readonly Database database;
    readonly OdfAsking asking;

    /// <summary>The fields of what stands within, each with the value it has to have.</summary>
    readonly IReadOnlyList<(string Name, object? Value)> links;

    /// <summary>Whether a statement has asked for a parameter nobody gives.</summary>
    public bool IsMissing { get; private set; }

    /// <summary>The fields statements have asked for as parameters. Their answers are others at another place.</summary>
    public HashSet<string> Asked { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <param name="sources">What there is to ask, where it has been read before; null for all there is in the database.</param>
    /// <param name="work">What the work is counted with as well; null for nothing.</param>
    public DatabaseLinks(Database database, IReadOnlyList<(string Name, object? Value)> links, Func<List<Database.Source>>? sources = null, OdfAsking? work = null)
    {
        (this.database, this.links) = (database, links);
        asking = database.Asking(Value, sources, work);
    }

    object? Value(string name)
    {
        if (name.StartsWith(Link, StringComparison.Ordinal) && int.TryParse(name.AsSpan(Link.Length), NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number < links.Count)
            return links[number].Value;
        foreach (var (link, said) in links)
        {
            if (link.Equals(name, StringComparison.OrdinalIgnoreCase))
            {
                Asked.Add(link);
                return said;
            }
        }
        IsMissing |= !database.Parameters.TryGetValue(name, out var value);
        return value;
    }

    /// <summary>The rows of a table, a query or a statement, whatever they are tied to; null where there is no table or query of the name.</summary>
    /// <exception cref="FormatException">The statement, the condition or the order can not be read or worked out.</exception>
    public DatabaseRows? Rows(string source, bool isStatement, string? filter, string? order) => database.Rows(source, isStatement, filter, _ => order, asking);

    /// <summary>Those of its rows that belong to the place.</summary>
    /// <exception cref="FormatException">They are too many to look at.</exception>
    public DatabaseRows Like(DatabaseRows rows)
    {
        var conditions = links.Select((l, i) => (Column: rows.Find(l.Name), Place: i)).Where(l => l.Column >= 0)
            .Select(l => $"{OdfStatement.NameText(rows.Columns[l.Column].Name)} = :{Link}{l.Place.ToString(CultureInfo.InvariantCulture)}");
        return OdfStatement.Arranged(rows, string.Join(" AND ", conditions), null, asking);
    }
}
