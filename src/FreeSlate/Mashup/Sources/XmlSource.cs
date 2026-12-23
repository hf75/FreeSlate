using System.Text;
using System.Xml;

namespace FreeSlate.Mashup;

/// <summary>XML as tables (<c>Xml.Document</c>, <c>Xml.Tables</c>), as Excel's answers show it (questions/m/sources-xml.txt).</summary>
static class XmlSource
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Xml.Document", "(contents as any, optional encoding as nullable number) as table", c => Nodes([Root(c, 0, 1)]));
        to.Function("Xml.Tables", "(contents as any, optional options as nullable record, optional encoding as nullable number) as table", c =>
        {
            var root = Root(c, 0, 2);
            // An element without anything in it holds an empty text elsewhere, but not here (measured).
            return Navigated(Level.Of([root], true, !(root.IsEmpty && !Attributes(root).Any())));
        });
    }

    /// <summary>
    /// The element that holds all others. White space between elements, comments and instructions are not there; entities
    /// a document defines itself are, but nothing it names outside is read. What the document says of its code does not
    /// count (measured: windows-1252 said there is read as UTF-8), and a document that is none is the detail of the error.
    /// </summary>
    static XmlElement Root(Call call, int contents, int code)
    {
        var text = Characters.Of(call, contents, code).Rest();
        var document = new XmlDocument { XmlResolver = null };
        try
        {
            using var reader = XmlReader.Create(new StringReader(text), new XmlReaderSettings
            {
                IgnoreWhitespace = true, IgnoreComments = true, IgnoreProcessingInstructions = true, DtdProcessing = DtdProcessing.Parse, XmlResolver = null,
                MaxCharactersFromEntities = 1 << 24,
            });
            document.Load(reader);
        }
        catch (XmlException error)
        {
            throw MException.Format("The document is no XML: " + error.Message, call[contents]);
        }
        return document.DocumentElement!;
    }

    static readonly MTableType Attribute = (MTableType)LibraryBuilder.Type("table [Name = text, Namespace = text, Value = text]");
    static readonly MTableType Node = MTableType.Of(MRecordType.Of(MKeys.Of(["Name", "Namespace", "Value", "Attributes"]), [MType.Text, MType.Text, MType.Any, Attribute]));

    // --- As it is -------------------------------------------------------------------------------------------------

    /// <summary>A row for each element: its name, what is in it and its attributes.</summary>
    static MTable Nodes(IReadOnlyList<XmlElement> elements) => MTable.Of(Node, [.. elements.Select(element => new MRecord(Node.Columns,
        MText.Of(element.LocalName), MText.Of(element.NamespaceURI), MDelayed.Of(() => Contents(element)), MDelayed.Of(() =>
            MTable.Of(Attribute, [.. Attributes(element).Where(a => a.Prefix != "xml").Select(a => new MRecord(Attribute.Columns, MText.Of(a.LocalName), MText.Of(a.NamespaceURI), MText.Of(a.Value)))]))))]);

    /// <summary>
    /// The elements in an element, or its text: with elements among it the text is the XML as it stands there, whose signs
    /// stay escaped, also where it is text alone; but where the first of its texts is a CDATA section, what is in this is all
    /// that counts, whatever elements there are. White space is no text, even where the document wants it to stay (all measured).
    /// </summary>
    static MValue Contents(XmlElement element) => Texts(element).FirstOrDefault(t => t is not XmlSignificantWhitespace) switch
    {
        null => Nodes([.. Elements(element)]),
        XmlCDataSection section => MText.Of(section.Value ?? ""),
        _ => MText.Of(element.InnerXml),
    };

    static IEnumerable<XmlElement> Elements(XmlElement element) => element.ChildNodes.OfType<XmlElement>();

    /// <summary>Texts and CDATA sections.</summary>
    static IEnumerable<XmlCharacterData> Texts(XmlElement element) => element.ChildNodes.OfType<XmlCharacterData>();

    static IEnumerable<XmlAttribute> Attributes(XmlElement element) => element.HasAttributes ? element.Attributes.Cast<XmlAttribute>().Where(a => a.NamespaceURI != "http://www.w3.org/2000/xmlns/") : [];

    // --- Flattened ------------------------------------------------------------------------------------------------

    /// <summary>What stands under one name in an element: elements, a text, or what belongs to another namespace.</summary>
    sealed class Part
    {
        public List<XmlElement> Elements { get; } = [];
        public string? Text { get; set; }
        public Dictionary<string, Part>? Others { get; set; }

        /// <summary>The text it is where it is no table.</summary>
        public string? Plain => Text ?? (Elements.Count == 1 && !Attributes(Elements[0]).Any() ? TextOf(Elements[0]) : null);
    }

    /// <summary>
    /// The text of an element with no others in it; null where there is none. An element that is closed at once has an empty
    /// one, but where it has attributes; one with nothing between its two ends has none (all measured).
    /// </summary>
    static string? TextOf(XmlElement element)
    {
        if (element.IsEmpty)
            return Attributes(element).Any() ? null : "";
        if (Elements(element).Any())
            return null;
        StringBuilder? text = null;
        foreach (var part in Texts(element))
            (text ??= new StringBuilder()).Append(part.Value);
        return text?.ToString();
    }

    /// <summary>
    /// What stands in an element, by the names of the columns it makes: first the elements, then the text, then the
    /// attributes, those of another namespace than the element's under the name of this one.
    /// </summary>
    static Dictionary<string, Part> Parts(XmlElement element, bool hasText)
    {
        var parts = new Dictionary<string, Part>();
        foreach (var child in Elements(element))
            Under(parts, child, element.NamespaceURI, child.LocalName).Elements.Add(child);
        if (hasText && TextOf(element) is { } text)
            parts["Element:Text"] = new Part { Text = text };
        foreach (var attribute in Attributes(element))
            Under(parts, attribute, "", "Attribute:" + attribute.LocalName).Text = attribute.Value;
        return parts;
    }

    static Part Under(Dictionary<string, Part> parts, XmlNode node, string space, string name)
    {
        if (node.NamespaceURI == space)
            return At(parts, name);
        var other = At(parts, node.NamespaceURI.Contains(':') ? node.NamespaceURI : "Namespace:" + node.NamespaceURI);
        return At(other.Others ??= [], name);
    }

    static Part At(Dictionary<string, Part> parts, string name)
    {
        if (!parts.TryGetValue(name, out var part))
            parts.Add(name, part = new Part());
        return part;
    }

    /// <summary>
    /// The table elements of one name make: a row for each, a column for each name of what is in them, in the order they are
    /// met. A column holds texts where each of its elements is no more than one, and otherwise tables; where that differs
    /// from row to row the texts are tables, too, and the column may be anything (measured).
    /// </summary>
    /// <param name="Table">The table.</param>
    /// <param name="IsLevel">Whether it is one row of tables only, which are listed by their names then.</param>
    /// <param name="Tables">These tables by their names.</param>
    sealed record Level(MTable Table, bool IsLevel, IReadOnlyList<(string Name, Func<Level> Level)> Tables)
    {
        /// <param name="elements">The elements.</param>
        /// <param name="exact">Whether the types of the columns tell what the tables in them look like: they do in the first row of all, and nowhere else (measured).</param>
        /// <param name="hasText">Whether an element without anything in it holds an empty text.</param>
        public static Level Of(IReadOnlyList<XmlElement> elements, bool exact = false, bool hasText = true) => Of([.. elements.Select(e => Parts(e, hasText))], exact);

        static Level Of(Dictionary<string, Part>[] rows, bool exact)
        {
            var places = new Dictionary<string, int>();
            var (texts, tables) = (new List<int>(), new List<int>());
            foreach (var row in rows)
            {
                foreach (var (name, part) in row)
                {
                    if (!places.TryGetValue(name, out var place))
                    {
                        places.Add(name, place = places.Count);
                        texts.Add(0);
                        tables.Add(0);
                    }
                    (part.Plain != null ? texts : tables)[place]++;
                }
            }
            var names = MKeys.Unique([.. places.Keys]);
            var levels = new List<(string, Func<Level>)>();
            var isLevel = rows.Length == 1 && texts.All(t => t == 0);
            var made = rows.Select(row =>
            {
                var cells = new MReference[names.Count];
                Array.Fill(cells, MNull.Value);
                foreach (var (name, part) in row)
                {
                    var place = places[name];
                    if (tables[place] == 0)
                    {
                        cells[place] = MText.Of(part.Plain!);
                        continue;
                    }
                    var level = new Lazy<Level>(() => part.Others is { } others ? Of([others], exact) : Of(part.Elements));
                    cells[place] = MDelayed.Of(() => level.Value.Table);
                    if (isLevel)
                        levels.Add((name, () => level.Value));
                }
                return new MRecord(names, cells);
            }).ToArray();
            var types = new MType[names.Count];
            for (var i = 0; i < types.Length; i++)
            {
                types[i] = tables[i] == 0 ? MType.Text : texts[i] > 0 ? MType.Any : exact && rows.Length == 1 ? ((MTable)made[0][i].Value).Layout : MType.Table;
                if (texts[i] + tables[i] < rows.Length)
                    types[i] = types[i].Nullable;
            }
            return new Level(MTable.Of(MTableType.Of(MRecordType.Of(names, types)), made), isLevel, levels);
        }
    }

    static readonly MTableType Listing = (MTableType)MTableType.Of(MRecordType.Of(MKeys.Of(["Name", "Table"]), [MType.Text, MType.Table]))
        .WithMetadata(new MRecord(("NavigationTable.NameColumn", MText.Of("Name")), ("NavigationTable.DataColumn", MText.Of("Table"))));

    /// <summary>A table of one row that holds only tables is a list of these by their names, and so are they as far as this goes (measured).</summary>
    static MTable Navigated(Level level) => !level.IsLevel ? level.Table
        : MTable.Of(Listing, [.. level.Tables.Select(t => new MRecord(Listing.Columns, MText.Of(t.Name), MDelayed.Of(() => Navigated(t.Level()))))]);
}
