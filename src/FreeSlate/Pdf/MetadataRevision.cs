using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Explicit updates to document-level properties. Unspecified fields are retained.
/// Use x-default for the default language. Authors replace the complete author sequence.
/// The optional creation instant must be exactly representable in whole PDF seconds.</summary>
public sealed record PdfMetadataEdit
{
    public IReadOnlyDictionary<string,string>? Titles { get; init; }
    public IReadOnlyDictionary<string,string>? Descriptions { get; init; }

    /// <summary>The title in the default language, the short form of <see cref="Titles"/> with x-default.</summary>
    public string? Title
    {
        get => Titles?.GetValueOrDefault("x-default");
        init => Titles = value == null ? null : new Dictionary<string,string> { ["x-default"] = value };
    }

    /// <summary>What the document is about, the short form of <see cref="Descriptions"/> with x-default.</summary>
    public string? Subject
    {
        get => Descriptions?.GetValueOrDefault("x-default");
        init => Descriptions = value == null ? null : new Dictionary<string,string> { ["x-default"] = value };
    }

    public IReadOnlyList<string>? Authors { get; init; }
    public string? Creator { get; init; }
    public string? Producer { get; init; }
    public string? Keywords { get; init; }
    public bool? Trapped { get; init; }
    public DateTimeOffset? CreationTime { get; init; }
    internal bool Empty => Titles is not { Count: > 0 } && Descriptions is not { Count: > 0 } &&
        Authors == null && Creator == null && Producer == null && Keywords == null && Trapped == null && CreationTime == null;
}

public sealed partial class PdfDocument
{
    /// <summary>Append a synchronized document metadata revision to an empty destination.
    /// The original bytes, including earlier metadata, are retained. The source stays open.</summary>
    public void WriteMetadataRevision(Stream output, PdfMetadataEdit edit)
    {
        ArgumentNullException.ThrowIfNull(edit);
        WriteIncrementalCopy(output,new PdfRevisionEdit { Metadata = edit });
    }

    void RequireDocumentChange()
    {
        if (!AccessRights.CanModify) throw new UnauthorizedAccessException("PDF permissions prohibit document changes.");
        _ = DisplayFields;
        if (ProtectedHistory || UnknownSignatures)
            throw new UnauthorizedAccessException("Cannot authorize an unrestricted document change to a signed revision.");
    }

    // Table 225. A form that says there are signatures means the fields for them, whether they have been used or not.
    // Where there is no such field, or a signature is somewhere else, nobody can tell what was signed.
    bool UnknownSignatures => ((int)file.Num(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("SigFlags")) & 1) != 0 &&
        (!bindings.Values.Any(b => b?.Field.Type == "Sig") || signatures.Count != 0 || (rangeInSource ??= ContainsRange(file.Source.Span)));

    static string XmpStamp(DateTime utc) => utc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
    static byte[] InfoStamp(DateTime utc) =>
        Encoding.ASCII.GetBytes(utc.ToString("'D:'yyyyMMddHHmmss'Z'", CultureInfo.InvariantCulture));

    byte[]? UpdatePacketDates(DateTime utc, ObjectPlan plan, PdfMetadataEdit? edit = null, string? targetVersion = null, bool renew = false)
    {
        string target = targetVersion ?? Version;
        object? original = file.Resolve(file.Catalog.Get("Metadata"));
        if (original == null && edit == null) return null;
        if (original != null && (original is not Dict { Number: not null, Stream: not null } d ||
            file.Resolve(d.Get("F")) != null || file.Name(d.Get("Type")) != "Metadata" || file.Name(d.Get("Subtype")) != "XML"))
            throw new InvalidDataException("Expected a local XML metadata stream.");
        var edited = new XmpUpdate(original == null || renew ? null : LoadPacket(DocumentPacket, default));
        // A 1.7 writer may be changing the page or form only. Do not silently
        // change which pre-existing source is authoritative, or copy private
        // Info strings to a cleartext metadata stream on an encrypted input.
        bool keepOlderStamp = target != "2.0" && MetadataChoices.Any(c =>
            c.Name != "ModDate" && c.Selected == "Info" && c.Comparison == "Different");
        if (edit != null)
        {
            Dict? info = null;
            if (file.Info is { Stream: null, Number: not null } dictionary) info = plan.Patch(dictionary);
            else if (target == "2.0" && file.Info is { Stream: null } direct)
            {
                info = ObjectPlan.Copy(direct);
                info["ModDate"] = InfoStamp(utc);
                plan.NewInfo = plan.Add(info);
            }
            else if (file.Resolve(file.InfoEntry) != null) throw new InvalidDataException("Invalid document information dictionary.");
            else if (target != "2.0" || edit.CreationTime != null)
            {
                info = new Dict { ["ModDate"] = InfoStamp(utc) };
                plan.NewInfo = plan.Add(info);
            }
            void Mirror(string key, string? value)
            {
                if (value != null && info != null && (target != "2.0" || file.Resolve(file.Info?.Get(key)) != null))
                    info[key] = key == "Trapped" ? value : PdfFile.TextBytes(value);
            }
            Mirror("Title", edited.Localized("title", edit.Titles));
            Mirror("Subject", edited.Localized("description", edit.Descriptions));
            Mirror("Author", edited.Authors(edit.Authors));
            Mirror("Keywords", edited.Simple(XmpPdf, "Keywords", edit.Keywords));
            Mirror("Creator", edited.Simple(XmpBasic, "CreatorTool", edit.Creator));
            Mirror("Producer", edited.Simple(XmpPdf, "Producer", edit.Producer));
            Mirror("Trapped", edited.Simple(XmpPdf, "Trapped", edit.Trapped?.ToString()));
            if (edit.CreationTime is { } created)
            {
                var instant = created.UtcDateTime;
                info!["CreationDate"] = InfoStamp(instant);
                edited.Simple(XmpBasic, "CreateDate", XmpStamp(instant));
            }
        }
        var packet = edited.Finish(XmpStamp(utc), keepOlderStamp, edit != null);
        var previous = original as Dict;
        if (previous != null && !MetadataOwners(default).Any(x => x.Packet == previous && x.Owner != file.Catalog))
            return packet;

        // A document and a component may name the same stream. A document
        // update must break only the catalog link, never change the component.
        var stream = ObjectPlan.Copy(previous, "Length", "DL", "Filter", "DecodeParms");
        stream["Type"] = "Metadata";
        stream["Subtype"] = "XML";
        stream.Stream = packet;
        stream.ClearMetadata = previous?.ClearMetadata ?? file.NewMetadataClear;
        if ((previous?.ExplicitCryptFilter ?? (stream.ClearMetadata && file.NewMetadataClear ? "Identity" : null)) is { } filter)
        {
            stream.ExplicitCryptFilter = filter;
            stream["Filter"] = "Crypt";
            stream["DecodeParms"] = new Dict { ["Name"] = filter };
        }
        plan.Patch(file.Catalog)["Metadata"] = plan.Add(stream);
        return null;
    }

    sealed class XmpUpdate
    {
        static readonly XNamespace Rdf = RdfMetadata, Dc = DublinCore, Mm = XmpMm, Event = XmpEvent;
        static readonly XName Language = XNamespace.Xml + "lang";
        readonly XDocument packet;
        readonly XElement[] descriptions;
        readonly XElement target;
        long remaining = PacketLimit;
        public XmpUpdate(XDocument? existing)
        {
            packet = existing ?? new XDocument(
                new XProcessingInstruction("xpacket", "begin=\"\uFEFF\" id=\"W5M0MpCehiHzreSzNTczkc9d\""),
                new XElement(XName.Get("xmpmeta", "adobe:ns:meta/"),
                    new XAttribute(XNamespace.Xmlns + "x", "adobe:ns:meta/"),
                    new XElement(Rdf + "RDF", new XAttribute(XNamespace.Xmlns + "rdf", Rdf),
                        new XElement(Rdf + "Description", new XAttribute(Rdf + "about", "")))),
                new XProcessingInstruction("xpacket", "end=\"w\""));
            var root = packet.Root!;
            var graph = root.Name == Rdf + "RDF" ? root : root.Element(Rdf + "RDF")
                ?? throw new InvalidDataException("Missing document XMP graph.");
            descriptions = graph.Elements(Rdf + "Description").ToArray();
            if (descriptions.Length == 0 || descriptions.Select(e => (string?)e.Attribute(Rdf + "about") ?? "")
                .Distinct(StringComparer.Ordinal).Skip(1).Any())
                throw new InvalidDataException("A document update requires exactly one XMP subject.");
            target = descriptions[0];
        }

        string Checked(string text)
        {
            ArgumentNullException.ThrowIfNull(text);
            if ((remaining -= text.Length + 32) < 0) throw new InvalidDataException("XMP update size limit.");
            return XmlConvert.VerifyXmlChars(text);
        }

        XObject? Property(XName name)
        {
            XObject? found = null;
            foreach (var d in descriptions)
            {
                if (d.Attribute(name) is { } a)
                {
                    if (found != null) throw new InvalidDataException("Ambiguous XMP property.");
                    found = a;
                }
                foreach (var element in d.Elements(name))
                {
                    if (found != null) throw new InvalidDataException("Ambiguous XMP property.");
                    found = element;
                }
            }
            return found;
        }

        static XElement Underlying(XElement e)
        {
            var body = e.Element(Rdf + "Description") ?? e;
            if (body.Element(Rdf + "value") is not { } value) return e;
            if (body.Elements().First() != value || body.Elements(Rdf + "value").Skip(1).Any())
                throw new InvalidDataException("Ambiguous qualified XMP value.");
            return value;
        }

        static void SetLiteral(XElement element, string value)
        {
            var e = Underlying(element);
            if (e.HasElements || e.Attributes().Any(a => !a.IsNamespaceDeclaration && a.Name != Language))
                throw new InvalidDataException("Expected a simple or qualified XMP literal.");
            e.Value = value;
        }

        XElement Add(XName name)
        {
            var element = new XElement(name);
            target.Add(element);
            return element;
        }

        internal string? Simple(string ns, string name, string? value)
        {
            if (value == null) return null;
            Checked(value);
            XName key = XName.Get(name, ns);
            switch (Property(key))
            {
                case XAttribute a: a.Value = value; break;
                case XElement element: SetLiteral(element, value); break;
                default: Add(key).Value = value; break;
            }
            return value;
        }

        XElement Container(XName name, string kind)
        {
            var owner = Property(name);
            if (owner == null)
            {
                var made = new XElement(Rdf + kind);
                Add(name).Add(made);
                return made;
            }
            if (owner is XElement e)
            {
                var value = Underlying(e);
                if (value.Element(Rdf + kind) is { } list && !value.Elements().Skip(1).Any() &&
                    list.Elements().All(x => x.Name == Rdf + "li")) return list;
                // Many programs take another kind of list.
                if (value.Elements().ToArray() is [var other] && other.Name.Namespace == Rdf && other.Name.LocalName is "Alt" or "Bag" or "Seq" &&
                    other.Elements().All(x => x.Name == Rdf + "li"))
                {
                    other.Name = Rdf + kind;
                    if (kind == "Alt") Spoken(other);
                    return other;
                }
            }
            // Others write a value alone.
            string? alone = name.Namespace != Dc ? null : owner is XAttribute a ? a.Value : owner is XElement plain && !Underlying(plain).HasElements ? Underlying(plain).Value : null;
            if (alone == null) throw new InvalidDataException("Unexpected XMP container type.");
            if (owner is XAttribute old) old.Remove();
            else ((XElement)owner).Remove();
            var only = new XElement(Rdf + kind);
            if (!string.IsNullOrWhiteSpace(alone)) only.Add(new XElement(Rdf + "li", alone));
            if (kind == "Alt") Spoken(only);
            Add(name).Add(only);
            return only;
        }

        // Every alternative has a language. Without any, the first one is the usual one.
        static void Spoken(XElement alternatives)
        {
            var items = alternatives.Elements().ToArray();
            if (items.Any(i => (Underlying(i).Attribute(Language) ?? i.Attribute(Language)) != null)) return;
            foreach (var item in items.Skip(1)) item.Remove();
            items.FirstOrDefault()?.SetAttributeValue(Language, "x-default");
        }

        public string? Localized(string name, IReadOnlyDictionary<string,string>? updates)
        {
            if (updates is not { Count: > 0 }) return null;
            var alt = Container(Dc + name, "Alt");
            var byLanguage = new Dictionary<string,XElement>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in alt.Elements())
            {
                if ((string?)(Underlying(item).Attribute(Language) ?? item.Attribute(Language)) is not { Length: > 0 } lang ||
                    !byLanguage.TryAdd(lang, item))
                    throw new InvalidDataException("Ambiguous XMP language alternatives.");
            }
            var changed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var (language, text) in updates)
            {
                if (!XmpReader.ValidLanguage(language) || !changed.Add(language))
                    throw new ArgumentException("Expected distinct XMP language tags.");
                Checked(text);
                if (byLanguage.TryGetValue(language, out var item)) SetLiteral(item, text);
                else
                {
                    bool fallback = language.Equals("x-default", StringComparison.OrdinalIgnoreCase);
                    item = new XElement(Rdf + "li", new XAttribute(Language, fallback ? "x-default" : language), text);
                    byLanguage.Add(language, item);
                    if (fallback) alt.AddFirst(item);
                    else alt.Add(item);
                }
            }
            var primary = byLanguage.GetValueOrDefault("x-default") ?? alt.Elements().First();
            return changed.Contains((string)(Underlying(primary).Attribute(Language) ?? primary.Attribute(Language))!)
                ? Underlying(primary).Value : null;
        }

        public string? Authors(IReadOnlyList<string>? values)
        {
            if (values == null) return null;
            var list = Container(Dc + "creator", "Seq");
            list.RemoveNodes();
            var items = new List<string>();
            foreach (var author in values)
            {
                list.Add(new XElement(Rdf + "li", Checked(author)));
                items.Add(author);
            }
            return string.Join(", ", items);
        }

        internal byte[] Finish(string stamp, bool keepOlderStamp, bool explicitEdit)
        {
            Simple(XmpBasic, "ModifyDate", stamp);
            if (!keepOlderStamp && (explicitEdit || Property(XName.Get("MetadataDate", XmpBasic)) != null))
                Simple(XmpBasic, "MetadataDate", stamp);
            bool history = explicitEdit || Property(Mm + "History") != null;
            if (history || Property(Mm + "InstanceID") != null)
            {
                string instance = $"xmp.iid:{Guid.NewGuid():D}";
                Simple(XmpMm, "InstanceID", instance);
                if (history)
                {
                    var historyList = Container(Mm + "History", "Seq");
                    historyList.Add(new XElement(Rdf + "li", new XAttribute(Rdf + "parseType", "Resource"),
                        new XElement(Event + "action", "saved"), new XElement(Event + "when", stamp),
                        new XElement(Event + "instanceID", instance), new XElement(Event + "softwareAgent", "FreeSlate"),
                        new XElement(Event + "changed", explicitEdit ? "/metadata" : "/")));
                }
            }
            return Serialize();
        }

        internal byte[] Serialize()
        {
            if (!PacketWrapper(packet, true)) throw new InvalidDataException("Malformed XMP packet wrapper.");
            using var output = new MemoryStream();
            using (var writer = XmlWriter.Create(output, new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(false, true), OmitXmlDeclaration = true,
                NewLineHandling = NewLineHandling.Entitize, CheckCharacters = true
            }))
                packet.Save(writer);
            if (output.Length > PacketLimit) throw new InvalidDataException("XMP packet size limit.");
            var bytes = output.ToArray();
            _ = LoadPacket(bytes, default);
            return bytes;
        }
    }
}
