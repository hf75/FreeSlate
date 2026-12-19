using System.Collections.ObjectModel;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A simple XMP value or one array member, in source order. Names are namespace qualified.
/// Resources are inert strings. The original packet retains structures and qualifiers.</summary>
public sealed record PdfMetadataProperty(string Namespace, string Name, string Value,
    string? Language = null, string? Container = null, bool IsResource = false);

/// <summary>Calendar fields actually present in a PDF date or XMP timestamp. No inferred time zone.
/// Fraction holds the decimal digits following the seconds field, preserving their precision.</summary>
public sealed partial record PdfMetadataDate(int Year, int? Month, int? Day, int? Hour, int? Minute,
    int? Second, string? Fraction, int? OffsetMinutes)
{
    /// <summary>Offset for comparisons. PDF dates without a zone default to GMT.
    /// An XMP timestamp without a zone retains its unknown offset.</summary>
    public int? EffectiveOffsetMinutes { get; internal init; } = OffsetMinutes;

    internal long? UtcTicks => Year is >= 1 and <= 9999 && EffectiveOffsetMinutes is int zone
        ? new DateTime(Year, Month ?? 1, Day ?? 1, Hour ?? 0, Minute ?? 0, Second ?? 0).Ticks
          - zone * TimeSpan.TicksPerMinute
        : null;
    const string Calendar = @"(?<year>[0-9]{4})(?:-(?<month>[0-9]{2})(?:-(?<day>[0-9]{2})" +
        @"(?:T(?<hour>[0-9]{2}):(?<minute>[0-9]{2})(?::(?<second>[0-9]{2})(?:\.(?<fraction>[0-9]+))?)?)?)?)?";
    const string Offset = @"(?:(?<utc>Z)|(?<sign>[-+])(?<hours>[0-9]{2}):(?<minutes>[0-9]{2}))?";
    static readonly Regex Iso = new(@"\A" + Calendar + Offset + @"\z", RegexOptions.CultureInvariant);
    static readonly Regex Pdf = new(@"\AD:(?<year>[0-9]{4})(?:(?<month>[0-9]{2})(?:(?<day>[0-9]{2})" +
        @"(?:(?<hour>[0-9]{2})(?:(?<minute>[0-9]{2})(?<second>[0-9]{2})?)?)?)?)?" +
        @"(?:(?<utc>Z)(?:00(?:'(?:00'?)?)?)?|(?<sign>[-+])(?:(?<hours>[0-9]{2})(?:'(?:(?<minutes>[0-9]{2})'?)?)?)?)?\z",
        RegexOptions.CultureInvariant);

    internal string ForPdfOutput(string source)
    {
        if (OffsetMinutes is not int zone) return source;
        string local = source[..14] + (Second ?? 0).ToString("00",CultureInfo.InvariantCulture);
        int minutes = Math.Abs(zone);
        return zone == 0 ? local + "Z" : local + (zone > 0 ? "+" : "-") +
            FormattableString.Invariant($"{minutes / 60:00}'{minutes % 60:00}");
    }

    internal static PdfMetadataDate? Parse(string value, bool pdfOnly = false)
    {
        if (value.Length is < 4 or > 128) return null;
        bool pdf = value.StartsWith("D:", StringComparison.Ordinal);
        if (!pdf && pdfOnly) return null;
        var match = (pdf ? Pdf : Iso).Match(value);
        if (!match.Success) return null;
        int? Get(string name) => match.Groups[name].Success
            ? int.Parse(match.Groups[name].Value, CultureInfo.InvariantCulture) : null;
        int year = Get("year")!.Value;
        int? month = Get("month"), day = Get("day"), hour = Get("hour"), minute = Get("minute"),
            second = Get("second"), hours = Get("hours"), minutes = Get("minutes");
        if (month is < 1 or > 12 || day < 1 || day > DateTime.DaysInMonth(Math.Max(1, year), month ?? 1)
            || hour > 23 || minute > 59 || second > 59 || hours > 23 || minutes > 59) return null;
        int? offset = match.Groups["utc"].Success ? 0 : !match.Groups["sign"].Success ? null :
            ((hours ?? 0) * 60 + (minutes ?? 0)) * (match.Groups["sign"].Value == "-" ? -1 : 1);
        // The 7.9.4 example in both editions omits seconds immediately
        // before a zone. Accept precisely that omission on input.
        if (offset.HasValue && minute == null) return null;
        return new(year, month, day, hour, minute, second,
            match.Groups["fraction"].Success ? match.Groups["fraction"].Value : null, offset)
            { EffectiveOffsetMinutes = pdf ? offset ?? 0 : offset };
    }
}

public sealed partial class PdfDocument
{
    const string DublinCore = "http://purl.org/dc/elements/1.1/";
    const int PacketLimit = 4 * 1024 * 1024;
    static readonly XNamespace RdfMetadata = "http://www.w3.org/1999/02/22-rdf-syntax-ns#";
    IReadOnlyList<PdfMetadataProperty>? metadataProperties;
    PdfXmpPacket? documentXmp;
    IReadOnlyDictionary<string, string>? documentInfo;

    public PdfMetadataDate? Created => PdfMetadataDate.Parse(CreationDate);
    public PdfMetadataDate? Modified => PdfMetadataDate.Parse(ModificationDate);

    IReadOnlyDictionary<string,string> InformationEntries(Dict? source,ref int budget,string scope)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        if (source is { Stream: null } info)
            foreach (var (key, raw) in info)
            {
                var value = file.Resolve(raw);
                if (value is not byte[] && !(key == "Trapped" && value is string)) continue;
                if ((budget -= key.Length + (value is byte[] bytes ? bytes.Length : 8)) < 0 || result.Count >= 65536)
                {
                    file.Warnings.Add(scope + " information limit");
                    break;
                }
                result[key] = file.Text(value);
            }
        return new ReadOnlyDictionary<string,string>(result);
    }

    /// <summary>Text entries from the trailer's Info dictionary including custom keys and the Trapped name.</summary>
    public IReadOnlyDictionary<string, string> DocumentInfo
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            if (documentInfo != null) return documentInfo;
            int budget = PacketLimit;
            return documentInfo = InformationEntries(file.Info,ref budget,"Document");
        }
    }

    /// <summary>Simple properties and ordered array entries from the catalog metadata stream.</summary>
    public IReadOnlyList<PdfMetadataProperty> MetadataProperties
    {
        get
        {
            if (file.Dictionary(file.Catalog.Get("Metadata")) is { Stream: not null } d) CheckMetadataGrant(d);
            return DescriptiveProperties;
        }
    }

    /// <summary>Full document graph, including nested fields and qualified values.</summary>
    public PdfXmpPacket? DocumentXmp
    {
        get
        {
            _ = MetadataProperties;
            return documentXmp;
        }
    }

    IReadOnlyList<PdfMetadataProperty> DescriptiveProperties
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            if (metadataProperties != null) return metadataProperties;
            try
            {
                if (DocumentPacket is { Length: > 0 } bytes)
                {
                    documentXmp = new XmpReader(null, default).Read(bytes);
                    metadataProperties = documentXmp.Scalars();
                }
            }
            catch (Exception ex) when (ex is XmlException or InvalidDataException or NotSupportedException)
            {
                file.Warnings.Add("Unreadable XMP metadata");
            }
            return metadataProperties ??= [];
        }
    }

    /// <summary>Find a simple XMP value with case-insensitive language fallback to a base
    /// language, x-default and the first available value, in that order.</summary>
    public string? XmpValue(string namespaceUri, string property, string? language = null)
    {
        bool descriptive = namespaceUri == DublinCore && property is "language" or "subject" ||
            namespaceUri == XmpBasic && property == "MetadataDate" ||
            Correspondence.Any(entry => entry.Ns == namespaceUri && entry.Property == property);
        var values = descriptive ? DescriptiveProperties : MetadataProperties;
        var items = values.Where(p => p.Namespace == namespaceUri && p.Name == property).ToArray();
        if (items.Length == 0) return null;
        if (language is { Length: > 0 })
        {
            var match = items.FirstOrDefault(p => string.Equals(p.Language, language, StringComparison.OrdinalIgnoreCase));
            string primary = language.Split('-', 2)[0];
            match ??= items.FirstOrDefault(p => string.Equals(p.Language, primary, StringComparison.OrdinalIgnoreCase));
            match ??= items.FirstOrDefault(p => p.Language?.StartsWith(primary + "-", StringComparison.OrdinalIgnoreCase) == true);
            if (match != null) return match.Value;
        }
        if (namespaceUri == DublinCore && property is "creator" or "subject")
            return string.Join(", ", items.Select(p => p.Value));
        return (items.FirstOrDefault(p => string.Equals(p.Language, "x-default", StringComparison.OrdinalIgnoreCase)) ?? items[0]).Value;
    }

    // ISO 32000, 14.3.2 and ISO 16684-1. Bound XML complexity before constructing the
    // tree. Only direct properties of descriptions are document properties. In particular
    // a title on a nested resource must never override the document title.
    static XDocument LoadPacket(ReadOnlyMemory<byte> packet, CancellationToken token)
    {
        if (packet.Length > PacketLimit) throw new InvalidDataException("XMP packet size limit.");
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = PacketLimit
        };
        using var buffer = new MemoryStream(packet.ToArray(), writable: false);
        using (var scan = XmlReader.Create(buffer, settings))
        {
            int nodes = 0;
            while (scan.Read())
            {
                token.ThrowIfCancellationRequested();
                if (scan.Depth > 64 || (nodes += 1 + scan.AttributeCount) > 100000)
                    throw new InvalidDataException("XMP XML nesting or node limit.");
            }
        }
        buffer.Position = 0;
        using var reader = XmlReader.Create(buffer, settings);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    internal void CheckMetadata(PdfDiagnostics report, CancellationToken token)
    {
        var saved = (report.Page, report.ObjectNumber);
        try
        {
            report.ObjectNumber = file.Info?.Number;
            var info = file.Info;
            // ISO 32000-2 EC3 #106 permits a direct dictionary in the trailer.
            if (file.Resolve(file.InfoEntry) != null && (info is not { Stream: null } ||
                file.Version != "2.0" && file.InfoEntry is not Reference))
                report.Add("7.5.5", "InfoDictionary", "Expected an information dictionary, indirect before PDF 2.0.");
            if (file.Resolve(file.Catalog.Get("PieceInfo")) != null && file.Resolve(info?.Get("ModDate")) == null)
                report.Add("14.3.3", "InfoModDate", "A catalog with PieceInfo requires an Info ModDate.");
            if (info is { Stream: null }) file.CheckInformationValues(info,report,token);
            CheckMetadataStreams(report, token);
            CheckMetadataChoices(report);
        }
        finally { (report.Page, report.ObjectNumber) = saved; }
    }
}
