using System.Xml;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

/// <summary>A zero-based entry in the XFA resource. Length is in decoded bytes.</summary>
public sealed record PdfXfaPacket(int Index, string Name, int Length);

/// <summary>Static dataset path and text. Paths use dots, zero-based indices for repeated
/// siblings and @ for attributes. No template expressions or scripts are evaluated.</summary>
public sealed record PdfXfaValue(string Name, string Value);

public sealed partial class PdfDocument
{
    readonly List<byte[]> packetData = [];
    IReadOnlyList<PdfXfaPacket>? packetList;
    IReadOnlyList<PdfXfaValue>? datasetValues;
    readonly Dictionary<string, string?> datasetLookup = new(StringComparer.Ordinal);
    XfaMerge? xfaMerge;
    XDocument? xfaDocument;
    int xfaDataCount;
    HashSet<string> xfaPasswords = [];

    /// <summary>True when the displayed pages were laid out from the embedded XFA template.</summary>
    public bool UsesXfaLayout => pages.Count != 0 && pages[0].Xfa != null;

    // Keep hybrid forms intact. Neither an XFA entry nor NeedsRendering by itself
    // authorizes replacing normal page content, existing widgets or other annotations.
    bool XfaPlaceholder()
    {
        int remaining = 128 * 1024;
        bool empty = true, placeholderText = false;
        foreach (var page in pages)
        {
            if (file.Array(page.Page.Get("Annots")).Length != 0) return false;
            var contents = file.Resolve(page.Page.Get("Contents"));
            if (contents == null) continue;
            foreach (var item in contents as object?[] ?? [contents])
            {
                if (file.Dictionary(item) is not { Stream: not null } d) return false;
                var bytes = file.Decode(d);
                if ((remaining -= bytes.Length + 1) < 0) return false;
                var lex = new Lexer(bytes);
                while (lex.Take("q"u8) || lex.Take("Q"u8)) { }
                if (lex.Peek < 0) continue;
                empty = false;
                if (pages.Count != 1) return false;
                placeholderText |= bytes.AsSpan().IndexOf("Please"u8) >= 0 || bytes.AsSpan().IndexOf("please"u8) >= 0;
            }
        }
        if (empty) return true;
        bool needsRendering = file.Resolve(file.Catalog.Get("NeedsRendering")) is true;
        if (!placeholderText && !needsRendering) return false;
        var result = DisplayPage(1);
        static bool TextOnly(VectorMark mark) => mark is VectorPath { Text: not null } ||
            mark is VectorGroup group && group.Children.All(TextOnly);
        var message = string.Concat(result.Text.Where(c => !char.IsWhiteSpace(c))).ToLowerInvariant();
        return message.Length < 2400 && message.StartsWith("pleasewait", StringComparison.Ordinal)
            && (message.Contains("ifthismessageisnoteventuallyreplacedbythepropercontents", StringComparison.Ordinal)
                || needsRendering && message is "pleasewait..." or "pleasewait\u2026")
            && result.Scene.Items.OfType<VectorCanvas>().SelectMany(c => c.Marks).All(TextOnly);
    }

    void InitializeXfaLayout()
    {
        // Validation addresses physical PDF pages, even if a static XFA
        // layout replaces every one of them for display. In particular a
        // placeholder can have invalid q/Q pairs or an invalid page tree.
        // The XML envelope and the merge are checked independently.
        if (file.Diagnostics != null)
        {
            file.Warnings.Add("Validating original PDF pages and static XFA data with scripts and external references disabled");
            return;
        }
        try
        {
            if (XfaPlaceholder())
            {
                datasetValues = ReadDataset(out var layout, prepareLayout: true);
                if (layout != null)
                {
                    var first = pages[0];
                    var sheets = layout.Pages();
                    if (layout.SkippedImages) file.Warnings.Add("Skipped unsupported or invalid XFA image");
                    if (sheets.Any(sheet => sheet.Boxes.Count != 0))
                    {
                        xfaOriginalPage = first;
                        initialSheets = sheets;
                        SetXfaSheets(sheets);
                        file.Warnings.Add("Static XFA template layout; scripts and external references are disabled");
                        return;
                    }
                }
            }
            file.Warnings.Add("Retained PDF pages; dynamic XFA not evaluated");
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or OverflowException or ArgumentException or XmlException)
        {
            file.Warnings.Add("Unreadable XFA layout; retained PDF pages");
        }
    }

    /// <summary>ISO 32000-1, 12.7.8. A single XDP stream is exposed as one xdp:xdp packet.
    /// For an array, retain packet order, duplicates and the surrounding XDP tags.</summary>
    public IReadOnlyList<PdfXfaPacket> XfaPackets
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            if (file.IgnoreLegacyFormsAndMedia) return [];
            return packetList ??= ReadPackets();
        }
    }

    /// <summary>Returns a copy of the decoded packet as untrusted bytes. Raw packets may
    /// contain scripts, confidential field values and external references.</summary>
    public byte[] ReadXfaPacket(int index)
    {
        CheckExtraction();
        _ = XfaPackets;
        return packetData[index].ToArray();
    }

    /// <summary>Values below xfa:datasets/xfa:data in document order. Skips fields
    /// identified as passwords. This projection does not perform dynamic XFA layout.</summary>
    public IReadOnlyList<PdfXfaValue> XfaValues
    {
        get
        {
            CheckExtraction();
            return CurrentXfaValues();
        }
    }

    IReadOnlyList<PdfXfaValue> Dataset
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            // A stored widget without V would otherwise acquire a dataset
            // value lazily after a declined or failed regeneration attempt.
            if (file.IgnoreLegacyFormsAndMedia ||
                XfaRendering is not (null or PdfXfaRenderingStatus.Rendered)) return [];
            return datasetValues ??= ReadDataset(out _);
        }
    }

    IReadOnlyList<PdfXfaPacket> ReadPackets()
    {
        var result = new List<PdfXfaPacket>();
        long total = 0;
        void Add(string name, object? item)
        {
            if (name.Length is 0 or > 4096 || file.Dictionary(item) is not { Stream: not null } stream)
                throw new InvalidDataException("Malformed XFA packet.");
            var bytes = file.Decode(stream);
            if ((total += bytes.Length) > PdfFile.Limit) throw new InvalidDataException("XFA resource limit.");
            result.Add(new(result.Count, name, bytes.Length));
            packetData.Add(bytes);
        }
        try
        {
            var resource = file.Resolve(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("XFA"));
            if (resource is object?[] items)
            {
                if (items.Length % 2 != 0 || items.Length > 8192) throw new InvalidDataException("Invalid XFA packet array.");
                for (int i = 0; i < items.Length; i += 2) Add(file.Text(items[i]), items[i + 1]);
            }
            else if (resource != null) Add("xdp:xdp", resource);
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or OverflowException)
        {
            file.Warnings.Add("Unreadable XFA packets");
            packetData.Clear();
            return [];
        }
        return result.AsReadOnly();
    }

    // Only use a unique match. An explicitly empty PDF value and a stored appearance
    // both retain priority over a static XFA dataset.
    string? XfaValue(string name)
    {
        if (name.Length is 0 or > 4096) return null;
        _ = Dataset;
        if (xfaMerge?.Find(name) is { } field) return field.Initial;
        var parts = name.Split('.').Where(p => !p.StartsWith("#subform[", StringComparison.Ordinal));
        var path = string.Join('.', parts);
        if (datasetLookup.TryGetValue(path, out var value)) return value;
        return datasetLookup.GetValueOrDefault(path.Replace("[0]", "", StringComparison.Ordinal));
    }

    static string LeafName(string path)
    {
        var last = path[(path.LastIndexOf('.') + 1)..];
        int bracket = last.LastIndexOf('[');
        return (bracket < 0 ? last : last[..bracket]).TrimStart('@');
    }

    HashSet<string> PasswordFields()
    {
        // Do not call Fields here: reading an AcroForm field can itself request a dataset value.
        var passwords = new HashSet<string>(StringComparer.Ordinal);
        var seen = new HashSet<Dict>();
        int budget = 2_000_000;
        file.WalkFields(file.Array(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("Fields")),
            (Name:"",Kind:"",Flags:0), (_,field,parent,several) =>
            {
                if (--budget < 0 || seen.Count > 250000) throw new InvalidDataException("XFA field limit.");
                if (field == null || !seen.Add(field)) return null;
                string name = file.Text(field.Get("T")) is { Length: > 0 } part ? LeafName(part) : parent.Name;
                string kind = file.Name(field.Get("FT"), parent.Kind);
                int flags = (int)file.Num(field.Get("Ff"), parent.Flags);
                if (kind == "Tx" && (flags & 8192) != 0) passwords.Add(name);
                return (name,kind,flags);
            });
        return passwords;
    }

    static List<PdfXfaValue> ProjectXfa(IEnumerable<XElement> datasets,HashSet<string> passwords,
        Dictionary<XObject,string>? bindings = null,HashSet<XObject>? hidden = null)
    {
        const int limit = 16 * 1024 * 1024;
        var result = new List<PdfXfaValue>();
        int characters = 0;
        void Add(XObject node, string name, string value)
        {
            if (hidden?.Contains(node) == true || passwords.Contains(LeafName(name))) return;
            if (name.Length > 4096 || (characters += name.Length + value.Length) > limit || result.Count >= 100000)
                throw new InvalidDataException("XFA value limit.");
            result.Add(new(name, value));
            bindings?.Add(node,value);
        }
        void Visit(XElement group, string prefix)
        {
            var total = group.Elements().CountBy(e => e.Name.LocalName).ToDictionary();
            var indices = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (var child in group.Elements())
            {
                string key = child.Name.LocalName;
                if (passwords.Contains(LeafName(key))) continue;
                int index = indices.GetValueOrDefault(key);
                indices[key] = index + 1;
                string path = prefix + key + (total[key] > 1 ? $"[{index}]" : "");
                if (path.Length > 4096) throw new InvalidDataException("XFA path limit.");
                foreach (var attr in child.Attributes())
                    if (!attr.IsNamespaceDeclaration && attr.Name.Namespace == XNamespace.None)
                        Add(attr, path + ".@" + attr.Name.LocalName, attr.Value);
                string? node = child.Attributes().FirstOrDefault(a => a.Name.LocalName == "dataNode")?.Value;
                if (node == "dataValue" || !child.HasElements && node != "dataGroup")
                    Add(child, path, child.Value);
                else Visit(child, path + ".");
            }
        }
        foreach (var data in datasets) Visit(data,"");
        return result;
    }

    IReadOnlyList<PdfXfaValue> ReadDataset(out XfaLayout? layout, bool prepareLayout = false,
        Action<XElement>? configuration = null)
    {
        layout = null;
        if (XfaPackets.Count == 0) return [];
        const int limit = 16 * 1024 * 1024;
        var datasets = new List<XElement>();
        XElement? template = null;
        Dictionary<XObject, string> bindings = [];
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = limit
        };
        try
        {
            var passwords = PasswordFields();
            int remaining = limit, nodes = 0;
            void Parse(Stream source)
            {
                if (source.Length > remaining) throw new InvalidDataException("XFA XML size limit.");
                remaining -= (int)source.Length;
                // Bound the tree before materializing any elements or constructing paths.
                using (var scan = XmlReader.Create(source, settings))
                    while (scan.Read())
                        if (scan.Depth > 64 || scan.AttributeCount > 512 || (nodes += 1 + scan.AttributeCount) > 250000)
                            throw new InvalidDataException("XFA XML nesting or node limit.");
                source.Position = 0;
                using var reader = XmlReader.Create(source, settings);
                var parsed = XDocument.Load(reader,LoadOptions.PreserveWhitespace);
                var root = parsed.Root ?? throw new InvalidDataException("Missing XFA XML root.");
                xfaDocument ??= parsed;
                IEnumerable<XElement> packets = root.Name.LocalName == "xdp" ? root.Elements() : [root];
                foreach (var packet in packets)
                {
                    if (packet.Name.LocalName == "config") configuration?.Invoke(packet);
                    if (packet.Name.LocalName == "datasets")
                        datasets.AddRange(packet.Elements().Where(e => e.Name.LocalName == "data"));
                    if (packet.Name.LocalName != "template") continue;
                    template ??= packet;
                    foreach (var edit in packet.Descendants().Where(e => e.Name.LocalName == "passwordEdit"))
                    {
                        var field = edit.Ancestors().FirstOrDefault(e => e.Name.LocalName == "field");
                        if (field == null) continue;
                        if (field.Attribute("name") is { } name) passwords.Add(LeafName(name.Value));
                        foreach (var bind in field.Elements().Where(e => e.Name.LocalName == "bind"))
                            if (bind.Attribute("ref") is { } path) passwords.Add(LeafName(path.Value));
                    }
                }
            }

            var packets = XfaPackets;
            if (packets.Count == 1) Parse(new MemoryStream(packetData[0], writable: false));
            else if (packets[0].Name is "xdp:xdp" or "preamble")
            {
                // Namespace declarations can live on the opening tag in the first packet.
                using var joined = new MemoryStream();
                foreach (var packet in packetData)
                {
                    if (joined.Length + packet.Length > limit) throw new InvalidDataException("XFA XML size limit.");
                    joined.Write(packet);
                }
                joined.Position = 0;
                Parse(joined);
            }
            else
                foreach (var packet in packets)
                    if (packet.Name is "template" or "datasets" or "xfa:datasets" ||
                        configuration != null && packet.Name == "config")
                        Parse(new MemoryStream(packetData[packet.Index], writable: false));

            xfaDataCount = datasets.Count;
            if (template != null && datasets.Count == 0)
            {
                XNamespace ns = "http://www.xfa.org/schema/xfa-data/1.0/";
                var data = new XElement(ns+"data");
                _ = new XElement(ns+"datasets",new XAttribute(XNamespace.Xmlns+"xfa",ns.NamespaceName),data);
                datasets.Add(data);
            }
            xfaPasswords = passwords;
            var result = ProjectXfa(datasets,passwords,bindings);
            if (template != null)
            {
                var prototypes = new XfaPrototypes(template);
                XElement effective;
                try { effective = prototypes.Resolve(); }
                catch (InvalidDataException)
                {
                    file.Warnings.Add("Cyclic or oversized XFA prototype, retained PDF pages");
                    return [];
                }
                if (prototypes.Incomplete) file.Warnings.Add("Unavailable XFA prototype, external references are disabled");
                xfaMerge = new(effective,datasets.FirstOrDefault(),bindings);
                xfaMerge.PrepareDecorations(prototypes);
                if (xfaMerge.Sensitive.Count != 0)
                    result = ProjectXfa(datasets,passwords,hidden:xfaMerge.Sensitive);
                if (prepareLayout) layout = new(xfaMerge,pages[0].Width,pages[0].Height,new(file,[],hidden,pages[0],_ => null));
            }
            foreach (var item in result)
            {
                void Register(string key)
                {
                    if (!datasetLookup.TryAdd(key, item.Value)) datasetLookup[key] = null;
                }
                Register(item.Name);
                // AcroForm copies of an XFA path often include [0] on every singleton.
                // Preserve significant indices on repeated records, including the first one.
                if (item.Name.Contains("[0]", StringComparison.Ordinal))
                {
                    string indexed = string.Join('.', item.Name.Split('.').Select(p => p.EndsWith(']') ? p : p + "[0]"));
                    if (indexed != item.Name) Register(indexed);
                }
                int dot = item.Name.LastIndexOf('.');
                if (dot >= 0) Register(item.Name[(dot + 1)..]);
            }
            return result.AsReadOnly();
        }
        catch (Exception ex) when (ex is XmlException or InvalidDataException or NotSupportedException or OverflowException)
        {
            if (file.Validating)
            {
                string clause = Version == "2.0" ? "K.2" : "12.7.8";
                var form = file.Dictionary(file.Catalog.Get("AcroForm"));
                int? owner = (file.Resolve(form?.Get("XFA")) as Dict)?.Number ?? form?.Number ?? file.Catalog.Number;
                if (ex is XmlException)
                    file.ContentViolation(clause, "xfa.xml",
                        "The XFA XML cannot be parsed without external resources or a document type declaration.",owner);
                else if (ex.Message.Contains("limit",StringComparison.OrdinalIgnoreCase))
                    file.ContentViolation(clause, "xfa.xmlLimit",
                        "The XFA XML exceeds the local size, depth, attribute, node or binding budget.",owner,"Limitation");
            }
            datasetLookup.Clear();
            xfaMerge = null;
            file.Warnings.Add("Unreadable XFA datasets");
            return [];
        }
    }
}
