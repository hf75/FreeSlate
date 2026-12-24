using System.Buffers.Binary;
using System.Collections;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using FreeSlate.Mashup;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// The queries of a workbook (Power Query, "Get and Transform Data"): formulas in the language M that fetch tables and
/// bring them into shape. The file keeps them in a part of its own; what is not changed there stays as it was read.
/// </summary>
public sealed partial class WorkbookQueries : IReadOnlyList<Query>
{
    const string RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
        PropertiesType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps",
        PropertiesContent = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";

    readonly Workbook book;

    /// <summary>The queries met so far: each stays the same object as long as the workbook has it.</summary>
    readonly List<Query> known = [];

    /// <summary>The part's bytes as they were read last with what they say; null bytes for a workbook without the part.</summary>
    (byte[]? Bytes, Mashup? Mashup, InvalidDataException? Damage) read;

    Query[] list = [];

    /// <summary>The package's changes when the part was looked for, and what was found: looked for again only once something changed.</summary>
    (object? Changes, string? Part) found;

    internal WorkbookQueries(Workbook book) => this.book = book;

    internal Workbook Workbook => book;

    /// <summary>The part the queries are in; null for a workbook without.</summary>
    string? Part
    {
        get
        {
            var package = book.Package;
            if (found.Changes is { } changes && ReferenceEquals(changes, package.Changes))
                return found.Part;
            string? part = null;
            foreach (var relationship in package.Relationships(book.PartName))
            {
                if (relationship.Is("customXml") && !relationship.External && package.Exists(relationship.Target) && Mashup.Is(package.ReadBytes(relationship.Target, keep: true)))
                {
                    part = relationship.Target;
                    break;
                }
            }
            found = (package.Changes, part);
            return part;
        }
    }

    /// <summary>What the part says now; null for a workbook without queries, and for one whose part cannot be read.</summary>
    internal Mashup? Current
    {
        get
        {
            var bytes = Part is { } part ? book.Package.ReadBytes(part, keep: true) : null;
            if (ReferenceEquals(bytes, read.Bytes))
                return read.Mashup;
            try
            {
                read = (bytes, bytes == null ? null : Mashup.Read(bytes), null);
            }
            catch (InvalidDataException damage)
            {
                read = (bytes, null, damage);
            }
            var members = read.Mashup?.Section.Root.Members ?? [];
            var (queries, rest) = (new Query?[members.Count], new List<Query>(known));
            // A query renamed stays the same by the number Excel gives it; those of a file without numbers by their names, and
            // one whose name undoing a step gave back by its place.
            for (var pass = 0; pass < 3; pass++)
            {
                for (var i = 0; i < queries.Length; i++)
                {
                    if (queries[i] != null)
                        continue;
                    var (name, id) = (members[i].Name.Name, read.Mashup!.Metadata.Text(members[i].Name.Name, "QueryID"));
                    var same = pass switch
                    {
                        0 => rest.Find(q => id != null && q.Id == id) ?? rest.Find(q => (q.Id == null || id == null) && q.Known == name),
                        1 => id == null ? rest.Find(q => q.Id == null && q.Place == i) : null,
                        _ => new Query(this),
                    };
                    if (same == null)
                        continue;
                    if (!rest.Remove(same))
                        known.Add(same);
                    same.Load(name, id, i);
                    queries[i] = same;
                }
            }
            foreach (var gone in rest)
                gone.Gone();
            list = queries!;
            return read.Mashup;
        }
    }

    Query[] All
    {
        get
        {
            _ = Current;
            return list;
        }
    }

    public int Count => All.Length;

    public Query this[int index] => All[index];

    /// <summary>The query of a name; null where there is none. Two queries can have names that differ in their letters' case alone: the one written so comes first.</summary>
    public Query? this[string name] => Array.Find(All, q => q.Known == name) ?? Array.Find(All, q => string.Equals(q.Known, name, StringComparison.OrdinalIgnoreCase));

    public IEnumerator<Query> GetEnumerator() => ((IEnumerable<Query>)All).GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>
    /// The formulas of all queries as one document of the language M (section Section1; shared Sales = …;), which is what is
    /// evaluated: a query may use every other. Null for a workbook without queries.
    /// </summary>
    public string? Section => Current?.Section.Text;

    IQueryEvaluator? evaluator;
    IMashupHost? host;

    /// <summary>What calculates the queries: the engine's own evaluator of M, or what a program puts in its place; null for the own one again.</summary>
    [AllowNull]
    public IQueryEvaluator Evaluator
    {
        get => evaluator ??= new MashupEvaluator();
        set => evaluator = value;
    }

    /// <summary>
    /// What the engine's own evaluator gives the queries from outside: a <see cref="QueryHost"/>, which has files, pages and
    /// databases from the sources of the connections (<see cref="WorkbookConnections.Sources"/>), or what a program puts in its
    /// place; null for the usual one again.
    /// </summary>
    [AllowNull]
    public IMashupHost Host
    {
        get => host ??= new QueryHost(book);
        set => host = value;
    }

    /// <summary>The region by which the queries read and write numbers and dates where they name none ("en-US").</summary>
    internal string Region => Current?.Culture is { Length: > 0 } said ? said : book.Culture.Name;

    /// <summary>
    /// Whether what several sources give may be combined whatever their levels of privacy ("Ignore the Privacy Levels", Excel's
    /// Queries.FastCombine). A file changed elsewhere than in the user's own Excel says it in vain: Excel takes no for an
    /// answer there, since the checksum over it can only be made by the user's Windows.
    /// </summary>
    public bool IgnorePrivacy
    {
        get => Current is { Firewall: false };
        set
        {
            if (value != IgnorePrivacy)
                Change(mashup => mashup.Firewall = !value);
        }
    }

    /// <summary>
    /// Adds a query, as Excel's Queries.Add does: it loads nowhere yet (<see cref="Query.Load"/>).
    /// </summary>
    /// <param name="name">Its name, by which other queries use it and by which its table is called.</param>
    /// <param name="formula">Its formula in the language M: let … in …, or any other expression. A text that is none is kept as well: the query fails then.</param>
    /// <param name="description">What it is for; null for nothing.</param>
    /// <exception cref="InvalidOperationException">There is a query of the name, or the name is none.</exception>
    public Query Add(string name, string formula, string? description = null)
    {
        Check(name);
        ArgumentNullException.ThrowIfNull(formula);
        Change(mashup =>
        {
            mashup.Section.Add(name, SectionText.Written(formula), attributes: SectionText.Described(description));
            var data = mashup.Metadata;
            data.Remove(name);
            data.SetFlag(name, "IsPrivate", false);
            data.SetFlag(name, "FillEnabled", false);
            data.SetText(name, "FillObjectType", "ConnectionOnly");
            data.SetFlag(name, "FillToDataModelEnabled", false);
            data.SetText(name, "QueryID", Guid.NewGuid().ToString());
            data.SetSteps(name, StepsOf(formula));
        });
        return this[name]!;
    }

    /// <summary>
    /// Copies a query for the copy of its table: it gets the name with the next number that is free behind it in brackets
    /// (measured by copying a sheet and a range: Sales, Sales (2), Sales (3)), and says what the query said of its last load.
    /// </summary>
    /// <param name="table">The name of the table it loads into.</param>
    internal Query Copy(Query query, string table)
    {
        var (name, stem) = (query.Name, query.Name);
        if (stem[^1] == ')' && stem.LastIndexOf(" (", StringComparison.Ordinal) is > 0 and var open && int.TryParse(stem.AsSpan(open + 2, stem.Length - open - 3), NumberStyles.None, CultureInfo.InvariantCulture, out _))
            stem = stem[..open];
        var free = stem;
        for (var n = 2; free == stem || Array.Exists(All, q => string.Equals(q.Known, free, StringComparison.OrdinalIgnoreCase)); n++)
            free = $"{stem} ({n.ToString(CultureInfo.InvariantCulture)})";
        Change(mashup =>
        {
            mashup.Section.Add(free, mashup.Section.Formula(name)!, attributes: SectionText.Described(mashup.Section.Description(name)));
            var data = mashup.Metadata;
            data.Copy(name, free);
            data.SetText(free, "QueryID", Guid.NewGuid().ToString());
            data.SetFlag(free, "FillEnabled", true);
            data.SetText(free, "FillObjectType", "Table");
            data.SetText(free, "FillTarget", table);
            data[free, "NameUpdatedAfterFill"] = null;
        });
        return this[free]!;
    }

    internal static IEnumerable<string> StepsOf(string formula) => SectionText.Read(formula)?.Steps.Select(s => s.Name) ?? [];

    /// <summary>
    /// Refuses a name no query can have, or one that another has. Measured: a period and a quotation mark are refused, blanks at
    /// the ends are not; x and X are two queries, as the language tells them apart.
    /// </summary>
    internal void Check(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (string.IsNullOrWhiteSpace(name))
            throw new InvalidOperationException("The name of a query is empty or has only blanks.");
        if (name.AsSpan().IndexOfAny('"', '.') >= 0 || name.Any(char.IsControl))
            throw new InvalidOperationException($"The name of a query has no periods and no quotation marks: {name}.");
        if (Array.Exists(All, q => q.Known == name))
            throw new InvalidOperationException($"There is a query {name}.");
    }

    /// <summary>Changes the queries: what is done to them is written into the part, which a workbook without gets now.</summary>
    internal void Change(Action<Mashup> change)
    {
        var package = book.Package;
        if (Part is { } part)
        {
            _ = Current;
            if (read.Damage is { } damage)
                throw new InvalidOperationException("The workbook's queries cannot be read, so that they cannot be changed.", damage);
            var mashup = Mashup.Read(package.ReadBytes(part));
            change(mashup);
            package.Replace(part, mashup.Write());
        }
        else
        {
            var mashup = Mashup.New(book.Culture.Name);
            change(mashup);
            part = SheetParts.Free(package, "/customXml/item", ".xml");
            // The part is one of XML, which the extension says; the part beside it names what it is by its schema.
            var properties = SheetParts.Free(package, "/customXml/itemProps", ".xml");
            package.Replace(part, mashup.Write());
            SheetParts.Relate(package, book.PartName, part, RelationshipType);
            SheetParts.Add(package, part, properties, Encoding.UTF8.GetBytes(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"no\"?>\r\n<ds:datastoreItem ds:itemID=\"{" + Guid.NewGuid().ToString().ToUpperInvariant()
                + "}\" xmlns:ds=\"http://schemas.openxmlformats.org/officeDocument/2006/customXml\"><ds:schemaRefs><ds:schemaRef ds:uri=\"" + Mashup.Namespace + "\"/></ds:schemaRefs></ds:datastoreItem>"),
                PropertiesType, PropertiesContent);
        }
        book.Revision++;
    }

    /// <summary>The groups queries are put into, folders of the list of queries, in their order.</summary>
    public IReadOnlyList<QueryGroup> Groups => ReadGroups(Current);

    /// <summary>Makes a group for queries, within another one or at the top.</summary>
    public QueryGroup AddGroup(string name, string? description = null, QueryGroup? parent = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        var groups = Groups.ToList();
        if (parent != null && !groups.Exists(g => g.Id == parent.Id))
            throw new InvalidOperationException($"The workbook has no group {parent.Name} any more.");
        if (groups.Exists(g => g.ParentId == parent?.Id && string.Equals(g.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException($"There is a group {name}.");
        var made = new QueryGroup(this, Guid.NewGuid(), name, description ?? "", parent?.Id, groups.Where(g => g.ParentId == parent?.Id).Select(g => g.Order + 1).DefaultIfEmpty(0).Max());
        WriteGroups([.. groups, made]);
        return made;
    }

    /// <summary>
    /// The groups as the metadata have them: their count, then each with the version of what follows, its number, name and
    /// description, whether it lies within another and that one's number, and its place. The specification calls the numbers
    /// texts; Excel reads sixteen bytes there, and four for a place (measured with entries of every length: the first that
    /// Excel takes is the one with all of this).
    /// </summary>
    internal IReadOnlyList<QueryGroup> ReadGroups(Mashup? mashup)
    {
        if (mashup?.Metadata.Text(null, "QueryGroups") is not { Length: > 0 } text)
            return [];
        try
        {
            using var reader = new BinaryReader(new MemoryStream(Convert.FromBase64String(text)), Encoding.UTF8);
            var count = reader.ReadInt32();
            var groups = new List<QueryGroup>();
            for (var i = 0; i < count && reader.BaseStream.Position < reader.BaseStream.Length; i++)
            {
                reader.ReadInt32();
                var (id, name, description) = (new Guid(reader.ReadBytes(16)), reader.ReadString(), reader.ReadString());
                Guid? parent = reader.ReadBoolean() ? new Guid(reader.ReadBytes(16)) : null;
                groups.Add(new QueryGroup(this, id, name, description, parent, reader.ReadInt32()));
            }
            return groups;
        }
        catch (Exception e) when (e is IOException or FormatException or ArgumentException)
        {
            return [];
        }
    }

    internal void WriteGroups(IReadOnlyList<QueryGroup> groups) => Change(mashup =>
    {
        using var made = new MemoryStream();
        using (var writer = new BinaryWriter(made, Encoding.UTF8, leaveOpen: true))
        {
            writer.Write(groups.Count);
            foreach (var group in groups)
            {
                writer.Write(0);
                writer.Write(group.Id.ToByteArray());
                writer.Write(group.Name);
                writer.Write(group.Description);
                writer.Write(group.ParentId != null);
                if (group.ParentId is { } parent)
                    writer.Write(parent.ToByteArray());
                writer.Write(group.Order);
            }
        }
        mashup.Metadata.SetText(null, "QueryGroups", Convert.ToBase64String(made.GetBuffer(), 0, (int)made.Length));
    });
}

/// <summary>A folder of a workbook's list of queries.</summary>
public sealed class QueryGroup
{
    internal QueryGroup(WorkbookQueries queries, Guid id, string name, string description, Guid? parent, int order) =>
        (this.queries, Id, this.name, this.description, ParentId, Order) = (queries, id, name, description, parent, order);

    readonly WorkbookQueries queries;
    string name, description;

    internal Guid Id { get; }

    internal Guid? ParentId { get; }

    internal int Order { get; }

    /// <summary>What the group is called.</summary>
    public string Name
    {
        get => name;
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            name = value;
            Write();
        }
    }

    /// <summary>What it is for, as the pane of queries tells it.</summary>
    public string Description
    {
        get => description;
        set
        {
            description = value ?? "";
            Write();
        }
    }

    /// <summary>The group it lies in; null for one at the top.</summary>
    public QueryGroup? Parent => ParentId is { } id ? queries.Groups.FirstOrDefault(g => g.Id == id) : null;

    /// <summary>The queries put into it.</summary>
    public IEnumerable<Query> Queries => queries.Where(q => q.GroupId == Id);

    void Write() => queries.WriteGroups([.. queries.Groups.Select(g => g.Id == Id ? this : g)]);

    /// <summary>Takes the group away; the queries and groups in it move to the one it lies in.</summary>
    public void Delete()
    {
        var inside = Queries.ToList();
        queries.WriteGroups([.. queries.Groups.Where(g => g.Id != Id).Select(g => g.ParentId == Id ? new QueryGroup(queries, g.Id, g.Name, g.Description, ParentId, g.Order) : g)]);
        foreach (var query in inside)
            query.Group = Parent;
    }

    public override string ToString() => name;
}
