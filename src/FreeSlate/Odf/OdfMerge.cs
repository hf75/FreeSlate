using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Odf;

/// <summary>
/// Saves a document that was opened from a file of OpenDocument as such a file again. What it was opened as is a document of Office, which
/// cannot say all that a file of OpenDocument does; so the file itself is taken, and only what was changed since is changed in it. For
/// that the document is written twice, as it was opened and as it is now, each piece with the number of the one in the file it was made of
/// (see <see cref="OdfMarks"/>): what differs between the two was changed, and is carried over. What nobody touched stays to the letter,
/// also what this engine knows nothing of.
/// </summary>
sealed partial class OdfMerge
{
    static XName Text(string name) => OdfNs.Text + name;
    static XName Style(string name) => OdfNs.Style + name;
    static XName Table(string name) => OdfNs.Table + name;
    static XName Draw(string name) => OdfNs.Draw + name;
    static XName Fo(string name) => OdfNs.Fo + name;
    static XName Office(string name) => OdfNs.Office + name;

    /// <summary>One of the three documents that are held against each other, with its parts and styles.</summary>
    sealed class Side
    {
        public Side(OdfPackage package)
        {
            Package = package;
            Content = Part("content.xml") ?? throw new InvalidDataException("The OpenDocument file has no content.");
            Styles = Part("styles.xml") ?? OdfOutput.Root("document-styles", new XElement(Office("styles")));
            (Meta, Settings) = (package.Beside("meta.xml"), package.Beside("settings.xml"));
            foreach (var root in new[] { Content, Styles })
            {
                foreach (var element in root.Descendants().Where(e => e.Name.Namespace == OdfNs.Loext && (e.Name.LocalName.StartsWith("table", StringComparison.Ordinal) && e.Name.LocalName != "table-protection" || e.Name.LocalName == "covered-table-cell")).ToList())
                {
                    element.AddAnnotation(new Former(element.Name));
                    element.Name = Table(element.Name.LocalName);
                }
            }
            Looks.Read(Styles, ofMaster: true);
            Looks.Read(Content, ofMaster: false);
        }

        XElement? Part(string name) => Package.TryRead(name) is { Length: > 0 } bytes ? OdfPackage.Xml(bytes).Root : null;

        public OdfPackage Package { get; }
        public XElement Content { get; }
        public XElement Styles { get; }
        public XElement? Meta { get; }
        public XElement? Settings { get; }
        public OdfStyles Looks { get; } = new();

        /// <summary>What the document holds (office:text, office:presentation …).</summary>
        public XElement Body => Content.Element(Office("body"))!.Elements().First(e => e.Name.Namespace == OdfNs.Office);

        /// <summary>Its pieces by the numbers of those of the file they were made of, each the first that has it.</summary>
        public Dictionary<string, XElement> Numbered { get; } = new(StringComparer.Ordinal);

        /// <summary>The names of marks and changes by what they were called in the file.</summary>
        public Dictionary<string, string> Called { get; } = new(StringComparer.Ordinal);

        /// <summary>How many changes it has for each of the file.</summary>
        public Dictionary<string, int> Cut { get; } = new(StringComparer.Ordinal);

        /// <summary>Its elements by their ids, for those that lists go on from, and its notes by theirs.</summary>
        public Dictionary<string, XElement> Ids { get; } = new(StringComparer.Ordinal);
        public Dictionary<string, XElement> Notes { get; } = new(StringComparer.Ordinal);

        /// <summary>Its remarks by their names, by which what ends their ranges finds them.</summary>
        public Dictionary<string, XElement> Remarks { get; } = new(StringComparer.Ordinal);
    }

    /// <summary>The name an element had before it got that of the standard.</summary>
    sealed record Former(XName Name);

    readonly Side original, before, after;

    /// <summary>Whether the file is one of this engine, which finds words of its own in it again.</summary>
    readonly bool ours;

    /// <summary>Whether it is a presentation or a drawing.</summary>
    bool Paged => after.Body.Name.LocalName is "presentation" or "drawing";

    /// <summary>The pieces of the document as it is now that have a number, by it: the first of each, or the one that is still as it was.</summary>
    readonly Dictionary<string, XElement> owners = new(StringComparer.Ordinal);

    /// <summary>The pieces of the file that have found their place in the document as it is now.</summary>
    readonly HashSet<XElement> used = [];

    /// <summary>Which parts of the file are changed.</summary>
    bool contentChanged, stylesChanged, metaChanged, settingsChanged;

    /// <summary>The styles, pictures and objects the file named before.</summary>
    readonly HashSet<(string Kind, string Name, bool Master)> namedBefore;

    /// <summary>The automatic styles the file had.</summary>
    readonly HashSet<XElement> styled;

    /// <param name="told">What the tables of a workbook came to, as it was opened, and what they come to now: these are held beside the packages.</param>
    /// <param name="within">What the document is a part of, as a chart is.</param>
    /// <param name="flat">Whether the file was of one piece.</param>
    OdfMerge(OdfPackage file, OdfPackage was, OdfPackage now, (OdsTold Was, OdsTold Now)? told = null, OdfMerge? within = null, bool flat = false)
    {
        (original, before, after) = (new Side(file), new Side(was), new Side(now));
        (this.told, tells) = (told?.Was, told?.Now);
        if (told != null)
            OdsMarks.Number(original.Content, 1);
        else if (within == null)
            OdfMarks.Put([original.Styles, original.Content]);
        var generator = (string?)(within?.original ?? original).Meta?.Descendants(OdfNs.Meta + "generator").FirstOrDefault() ?? "";
        ours = generator.StartsWith(OdfOutput.Generator, StringComparison.Ordinal);
        // What letters of other scripts look like where no style says it, as the reader has it.
        if (!generator.StartsWith("MicrosoftOffice", StringComparison.Ordinal))
            original.Looks.Usual = OdfStyles.OtherScripts;
        original.Looks.Shares = OdfDocument.SharesOf(generator, original.Body);
        if (original.Body.Name.LocalName == "text" && !ours && !generator.StartsWith("MicrosoftOffice", StringComparison.Ordinal))
            original.Looks.Linked = OdfDocument.LinkedBy([original.Styles, original.Content], flat);
        foreach (var side in new[] { original, before, after })
        {
            foreach (var root in new[] { side.Content, side.Styles })
            {
                foreach (var element in root.Descendants())
                {
                    if ((string?)element.Attribute(OdfMarks.Number) is { } numbers)
                    {
                        side.Numbered.TryAdd(numbers, element);
                        if (side == after && (!owners.TryGetValue(numbers, out var known) || !Untouched(known) && Untouched(element)))
                            owners[numbers] = element;
                    }
                    var id = (string?)element.Attribute(OdfNs.Xml + "id");
                    if (id != null)
                        side.Ids.TryAdd(id, element);
                    if (side == original)
                        usedIds.UnionWith(new[] { id, (string?)element.Attribute(Text("id")), (string?)element.Attribute(Draw("id")) }.OfType<string>());
                    if (element.Name == Text("note") && (string?)element.Attribute(Text("id")) is { } noted)
                        side.Notes.TryAdd(noted, element);
                    else if (element.Name == Office("annotation") && (string?)element.Attribute(Office("name")) is { } said)
                        side.Remarks.TryAdd(said, element);
                    if (element.Name.Namespace == OdfNs.Text && element.Name.LocalName is "bookmark-start" or "bookmark" or "changed-region" or "reference-mark-start" or "reference-mark")
                        side.Called.TryAdd((string?)element.Attribute(Text("name")) ?? (string?)element.Attribute(OdfNs.Xml + "id") ?? (string?)element.Attribute(Text("id")) ?? "", CalledIn(element, side));
                }
            }
        }
        namedBefore = Named();
        styled = [.. new[] { original.Content, original.Styles }.SelectMany(root => root.Element(Office("automatic-styles"))?.Elements() ?? [])];
        original.Content.Changed += (_, _) => contentChanged = true;
        original.Styles.Changed += (_, _) => stylesChanged = true;
    }

    /// <summary>What a mark or a change was called in the file: in the file itself its name, in what was written of it what it says of that.</summary>
    string CalledIn(XElement element, Side side)
    {
        var name = (string?)element.Attribute(Text("name")) ?? (string?)element.Attribute(OdfNs.Xml + "id") ?? (string?)element.Attribute(Text("id")) ?? "";
        if (side == original)
            return element.Name.LocalName.StartsWith("reference-mark", StringComparison.Ordinal) ? "ref:" + name : name;
        if ((string?)element.Attribute(OdfMarks.Called) is not { Length: > 0 } called)
            return "\u0001" + name;
        // A change may have been cut into several: the first is that of the file.
        if (element.Name != Text("changed-region"))
            return called;
        var times = side.Cut[called] = side.Cut.GetValueOrDefault(called) + 1;
        return times > 1 ? called + Part + Say(times) : called;
    }

    /// <summary>What stands between the name of a change of the file and which of the parts it is now cut into it is.</summary>
    const char Part = '\u0002';

    /// <summary>Whether a piece of the document as it is now says what it said when it was opened.</summary>
    bool Untouched(XElement now) => (string?)now.Attribute(OdfMarks.Print) is { } print && (string?)now.Attribute(OdfMarks.Number) is { } number && before.Numbered.TryGetValue(number, out var was)
        && was.Name == now.Name && (string?)was.Attribute(OdfMarks.Print) == print;

    /// <summary>
    /// The file a document was read from, with what was changed in the document since; null where that was another kind of document, or no
    /// file of OpenDocument at all.
    /// </summary>
    /// <param name="opened">The package it was opened as.</param>
    /// <param name="now">The package it is now, with its marks.</param>
    /// <param name="write">Writes such a package as a document of OpenDocument, with the marks.</param>
    public static byte[]? Save(OpcPackage opened, byte[] now, OdfKind kind, bool template, bool flat, string? password, Func<byte[], byte[]> write) =>
        Guarded(() => Place(opened, now, kind, template, flat, password, write));

    static byte[]? Place(OpcPackage opened, byte[] now, OdfKind kind, bool template, bool flat, string? password, Func<byte[], byte[]> write)
    {
        if (opened is not { Foreign: { } file, Origin: { } was })
            return null;
        using var own = OdfPackage.Open(file);
        if (TypeOf(own, file) is not { } type || OdfPackage.KindOf(type) != kind)
            return null;
        var same = Same(was, now);
        if (!same && kind is not (OdfKind.Text or OdfKind.Master or OdfKind.Presentation or OdfKind.Drawing))
            return null;
        if (same && own.Flat == flat && Wanted(type, template) == type && Still(file, opened.Signed, password) is { } still)
            return still;
        var whole = own.Flat ? OdfFlat.Package(file) : file;
        if (!same)
        {
            using var package = OdfPackage.Open(whole);
            var anew = write(now);
            using var first = OdfPackage.Open(write(was));
            using var second = OdfPackage.Open(anew);
            var merge = new OdfMerge(package, first, second, flat: own.Flat);
            var counted = kind is OdfKind.Presentation or OdfKind.Drawing && new[] { merge.original.Content, merge.original.Styles }.Any(p => p.Descendants(Text("page-count")).Any());
            whole = merge.Merged();
            Compare(whole, now, anew, counted);
        }
        return Given(whole, type, template, flat, password);
    }

    /// <summary>
    /// The file of a document nobody changed, to the letter; null where it is to be enciphered. One that is signed is so as it is enciphered,
    /// and stays as it was opened while it keeps its password.
    /// </summary>
    static byte[]? Still(byte[] file, OdfSigned? signed, string? password) => string.IsNullOrEmpty(password) ? file : signed?.With(password);

    /// <summary>What kind of document a file says it is.</summary>
    static string? TypeOf(OdfPackage package, byte[] file) => package.Flat ? (string?)OdfPackage.Xml(file).Root?.Attribute(Office("mimetype")) : package.MediaType;

    /// <summary>The same kind of document, as a template or as none.</summary>
    static string Wanted(string type, bool template)
    {
        const string Template = "-template";
        var plain = type.EndsWith(Template, StringComparison.Ordinal) ? type[..^Template.Length] : type;
        return template ? plain + Template : plain;
    }

    /// <summary>A package the way it is asked for: as a template or a document, as one XML document or a package, with a password.</summary>
    static byte[] Given(byte[] whole, string type, bool template, bool flat, string? password)
    {
        var wanted = Wanted(type, template);
        if (wanted != type || !string.IsNullOrEmpty(password))
        {
            using var result = OdfPackage.Open(whole);
            whole = result.Again(new Dictionary<string, byte[]?>(), [], wanted != type ? wanted : null, flat ? null : OdfLock.Of(password));
        }
        return flat ? OdfFlat.Write(whole) : whole;
    }

    /// <summary>Whether two packages hold the same.</summary>
    static bool Same(byte[] first, byte[] second)
    {
        if (first.AsSpan().SequenceEqual(second))
            return true;
        using var a = new ZipArchive(new MemoryStream(first, writable: false));
        using var b = new ZipArchive(new MemoryStream(second, writable: false));
        var others = b.Entries.GroupBy(e => e.FullName, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
        if (a.Entries.Count != b.Entries.Count)
            return false;
        static byte[] Bytes(ZipArchiveEntry entry)
        {
            using var stream = entry.Open();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            return buffer.ToArray();
        }
        return a.Entries.All(e => others.TryGetValue(e.FullName, out var other) && other.Length == e.Length && Bytes(e).AsSpan().SequenceEqual(Bytes(other)));
    }

    byte[] Merged()
    {
        // Which styles look alike is asked of the file as it was.
        _ = Likes;
        if (tells != null)
            Sheets();
        else if (after.Body.Name.LocalName == "chart")
            Chart();
        else if (Paged)
            Slides();
        else
        {
            Common();
            Pages();
            Story(original.Body, before.Body, after.Body, master: false);
            Sections();
            Objects();
        }
        Gone();
        Apart();
        Records();
        if (tells == null)
            Statement();
        Tidy();

        var changed = new Dictionary<string, byte[]?>(StringComparer.Ordinal);
        foreach (var (name, root, dirty) in new[] { ("content.xml", original.Content, contentChanged), ("styles.xml", original.Styles, stylesChanged), ("meta.xml", original.Meta, metaChanged), ("settings.xml", original.Settings, settingsChanged) })
        {
            if (!dirty || root == null)
                continue;
            Finished(root);
            var bytes = OdfPackageWriter.Bytes(root);
            if (original.Package.Exists(name))
                changed[name] = bytes;
            else
                added.Add((name, "text/xml", bytes));
        }
        foreach (var (name, bytes) in parts)
            changed[name] = bytes;
        foreach (var name in unnamed)
            changed[name] = null;
        // A picture of its first page is one of the document as it was.
        if (contentChanged || stylesChanged)
        {
            foreach (var name in original.Package.Names.Where(n => n.StartsWith("Thumbnails/", StringComparison.Ordinal) || n == "layout-cache"))
                changed[name] = null;
        }
        return original.Package.Again(changed, added);
    }

    /// <summary>What comes to the package.</summary>
    readonly List<(string Name, string Type, byte[]? Bytes)> added = [];

    /// <summary>The entries of the package nothing names any more.</summary>
    readonly List<string> unnamed = [];

    /// <summary>What has become of parts of the documents within the package, as charts are.</summary>
    readonly Dictionary<string, byte[]> parts = new(StringComparer.Ordinal);

    /// <summary>Takes the marks off a part and gives its elements the names back they had.</summary>
    static void Finished(XElement root)
    {
        foreach (var element in root.DescendantsAndSelf())
        {
            element.Attributes().Where(a => a.Name.Namespace == Docx.Wml.Own && a.Name != OdfMarks.Repeated && element.Name.LocalName is not ("scenario" or "table-protection" or "condition" or "date-is") && (a.Name.LocalName != "code" || element.Name != Text("bibliography-mark") && element.Attribute(Table("formula")) == null)).Remove();
            if (element.Annotation<Former>() is { } former)
                element.Name = former.Name;
            else if (element.Name.Namespace == OdfNs.Table && element.Parent is { } parent && (parent.Name.Namespace == OdfNs.Loext && parent.Name.LocalName.StartsWith("table", StringComparison.Ordinal)
                || parent.Name.Namespace == OdfNs.Draw && element.Name == Table("table") && parent.Name.LocalName is not ("text-box" or "frame")))
                element.Name = OdfNs.Loext + element.Name.LocalName;
        }
        OdfMarks.Fold(root);
        // What came to it may be of a namespace nothing in the part was before.
        var known = root.Attributes().Where(a => a.IsNamespaceDeclaration).Select(a => a.Value).ToHashSet(StringComparer.Ordinal);
        var prefixes = root.Attributes().Where(a => a.IsNamespaceDeclaration).Select(a => a.Name.LocalName).ToHashSet(StringComparer.Ordinal);
        var needed = root.Descendants().SelectMany(e => e.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => a.Name.Namespace).Append(e.Name.Namespace)).ToHashSet();
        foreach (var (prefix, name) in OdfNs.Usual)
        {
            if (needed.Contains(name) && known.Add(name.NamespaceName) && prefixes.Add(prefix))
                root.Add(new XAttribute(XNamespace.Xmlns + prefix, name.NamespaceName));
        }
        // The words a formula begins with are of a namespace, too.
        if (prefixes.Add("of") && root.Descendants().Attributes().Any(a => a.Value.StartsWith("of:", StringComparison.Ordinal)))
            root.Add(new XAttribute(XNamespace.Xmlns + "of", "urn:oasis:names:tc:opendocument:xmlns:of:1.2"));
    }

    // What the document says of itself, and how it is to be laid out.

    /// <summary>Carries over what the document says of itself, but which program wrote the file: that is what tells its readers how to take it.</summary>
    void Records()
    {
        if (before.Meta?.Element(Office("meta")) is not { } was || after.Meta?.Element(Office("meta")) is not { } now)
            return;
        static string Key(XElement e) => e.Name + "|" + (string?)e.Attribute(OdfNs.Meta + "name");
        XElement? own = null;
        void Changing()
        {
            if (own != null)
                return;
            metaChanged = true;
            if (original.Meta is not { } root)
                return;
            own = root.Element(Office("meta"));
            if (own == null)
                root.Add(own = new XElement(Office("meta")));
        }
        foreach (var group in was.Elements().Concat(now.Elements()).Select(Key).Distinct().ToList())
        {
            var (first, second) = (was.Elements().Where(e => Key(e) == group).ToList(), now.Elements().Where(e => Key(e) == group).ToList());
            var name = (first.FirstOrDefault() ?? second[0]).Name;
            if (name == OdfNs.Meta + "generator" || first.Count == second.Count && first.Zip(second).All(p => XNode.DeepEquals(p.First, p.Second)))
                continue;
            Changing();
            if (own == null)
                return;
            var there = own.Elements().Where(e => Key(e) == group).ToList();
            if (name == OdfNs.Meta + "document-statistic")
            {
                if (there.FirstOrDefault() is not { } counts)
                    continue;
                foreach (var attribute in second.FirstOrDefault()?.Attributes() ?? [])
                {
                    if (counts.Attribute(attribute.Name) != null && (string?)first.FirstOrDefault()?.Attribute(attribute.Name) != attribute.Value)
                        counts.SetAttributeValue(attribute.Name, attribute.Value);
                }
                continue;
            }
            var place = there.FirstOrDefault()?.PreviousNode;
            var had = there.Count > 0;
            there.Remove();
            var fresh = second.Select(e => new XElement(e)).ToList();
            if (had && place != null)
                place.AddAfterSelf(fresh);
            else if (had)
                own.AddFirst(fresh);
            else
                own.Add(fresh);
        }
    }

    /// <summary>Carries over the settings that were changed.</summary>
    void Statement()
    {
        static Dictionary<string, XElement> Items(Side side) => side.Settings?.Descendants(OdfNs.Config + "config-item").GroupBy(i => (string?)i.Attribute(OdfNs.Config + "name") ?? "", StringComparer.Ordinal)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal) ?? [];
        var (was, now) = (Items(before), Items(after));
        // Files of other programs tell of their sources in the marks alone.
        if (!ours)
            now.Remove(OdfSources.Setting);
        foreach (var (name, item) in now)
        {
            if (was.TryGetValue(name, out var old) && old.Value == item.Value || original.Settings == null)
                continue;
            settingsChanged = true;
            var places = original.Settings.Descendants(OdfNs.Config + "config-item").Where(i => (string?)i.Attribute(OdfNs.Config + "name") == name).ToList();
            foreach (var place in places)
                place.Value = item.Value;
            if (places.Count > 0)
                continue;
            var set = original.Settings.Descendants(OdfNs.Config + "config-item-set").FirstOrDefault(s => ((string?)s.Attribute(OdfNs.Config + "name"))?.EndsWith("configuration-settings", StringComparison.Ordinal) == true);
            if (set != null)
                set.Add(new XElement(item));
        }
    }

    // What nothing names any more.

    /// <summary>The styles, pictures and objects the file names, each kind with the name.</summary>
    HashSet<(string Kind, string Name, bool Master)> Named()
    {
        var result = new HashSet<(string, string, bool)>();
        foreach (var (root, master) in new[] { (original.Content, false), (original.Styles, true) })
        {
            foreach (var element in root.Descendants())
            {
                foreach (var attribute in element.Attributes())
                {
                    if (Reference(element, attribute.Name) is not var (kind, family))
                        continue;
                    if (kind == Linked)
                    {
                        if (EntryOf(attribute.Value, original) is { } entry)
                            result.Add((kind, entry, false));
                    }
                    else
                    {
                        result.Add((kind + family, attribute.Value, master));
                        // The styles of the pages are named by the common ones too, which stand in the same part.
                        if (kind is Region)
                            result.Add((kind, attribute.Value, false));
                    }
                }
            }
        }
        return result;
    }

    /// <summary>Takes out what only was there for what has gone: automatic styles, changes, pictures and objects.</summary>
    void Tidy()
    {
        if (!contentChanged && !stylesChanged)
            return;
        var now = Named();
        // Common styles the file did not have, which nothing has after all, the last ones first: those they stand on were made before them.
        foreach (var style in Enumerable.Reverse(tried))
        {
            if (((string?)style.Attribute(Style("name")), Look + (string?)style.Attribute(Style("family"))) is not ({ } name, var kind) || now.Contains((kind, name, true)) || now.Contains((kind, name, false)))
                continue;
            style.Remove();
            now = Named();
        }
        foreach (var (root, master) in new[] { (original.Content, false), (original.Styles, true) })
        {
            foreach (var style in root.Element(Office("automatic-styles"))?.Elements().ToList() ?? [])
            {
                var kind = KindOf(style);
                if (kind != null && (string?)style.Attribute(Style("name")) is { } name && !now.Contains((kind, name, master)) && (namedBefore.Contains((kind, name, master)) || !styled.Contains(style)))
                    style.Remove();
            }
        }
        if (original.Body.Element(Text("tracked-changes")) is { } changes)
        {
            foreach (var region in changes.Elements(Text("changed-region")).ToList())
            {
                var ids = new[] { (string?)region.Attribute(Text("id")), (string?)region.Attribute(OdfNs.Xml + "id") }.OfType<string>().ToList();
                if (ids.Any(id => namedBefore.Contains((Region, id, false))) && !ids.Any(id => now.Contains((Region, id, false))))
                    region.Remove();
            }
            if (!changes.HasElements && changes.Attribute(Text("track-changes")) == null)
                changes.Remove();
        }
        foreach (var (kind, name, _) in namedBefore)
        {
            if (kind != Linked || now.Contains((kind, name, false)))
                continue;
            var folder = name.TrimEnd('/') + "/";
            unnamed.AddRange(original.Package.Names.Where(n => n == name || n.StartsWith(folder, StringComparison.Ordinal)));
            unnamed.AddRange(original.Package.Folders.Where(f => f == folder || f.StartsWith(folder, StringComparison.Ordinal)));
        }
    }

    /// <summary>What names an automatic style, as <see cref="Named"/> says it.</summary>
    internal static string? KindOf(XElement style) => style.Name == Style("style") ? Look + (string?)style.Attribute(Style("family")) : style.Name == Text("list-style") ? Listed : style.Name.Namespace == OdfNs.Number ? Data : style.Name == Style("page-layout") ? Layout : null;

    /// <summary>Which entry of a package an address means; null for one that means none.</summary>
    static string? EntryOf(string address, Side side)
    {
        if (address.Length == 0 || address.StartsWith('#'))
            return null;
        var name = address.StartsWith("./", StringComparison.Ordinal) ? address[2..] : address;
        if (side.Package.Exists(name) || side.Package.Exists(name.TrimEnd('/') + "/content.xml"))
            return name;
        if (name.Contains(':', StringComparison.Ordinal) || name.StartsWith('.') || name.StartsWith('/'))
            return null;
        var plain = Uri.UnescapeDataString(name);
        return side.Package.Exists(plain) || side.Package.Names.Any(n => n.StartsWith(name.TrimEnd('/') + "/", StringComparison.Ordinal)) ? plain : null;
    }

    /// <summary>What tells whether two texts are the same, in few signs.</summary>
    static string Mark(ReadOnlySpan<byte> bytes) => Convert.ToHexString(SHA256.HashData(bytes).AsSpan(0, 12));

    static string Mark(string text) => Mark(Encoding.UTF8.GetBytes(text));

    static string Say(int number) => number.ToString(CultureInfo.InvariantCulture);
}
