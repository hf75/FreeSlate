using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// The history of a shared workbook as its parts keep it (ECMA-376 Part 1, 18.11): a list of the times it was saved
/// (revisionHeaders.xml), each with who saved it and with a log of what was changed since the time before
/// (revisionLogN.xml).
/// </summary>
sealed class ChangeLog
{
    public const string RelationshipTypes = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    /// <summary>The part of the headers, and what it holds.</summary>
    public required string Part { get; init; }
    public required XElement Root { get; init; }

    /// <summary>The times the workbook was saved, in the order of the file: the oldest first.</summary>
    public List<Save> Saves { get; } = [];

    public XNamespace Main => Root.Name.Namespace;

    /// <summary>One time the workbook was saved.</summary>
    public sealed class Save(XElement header, string? part)
    {
        public readonly XElement Header = header;

        /// <summary>The part of the log.</summary>
        public readonly string? Part = part;

        public string User => (string?)Header.Attribute("userName") ?? "";

        /// <summary>When the workbook was saved, by the clock of the machine that saved it (the file names no time zone).</summary>
        public readonly DateTime Time = DateTime.TryParse((string?)header.Attribute("dateTime"), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var time) ? time : default;

        /// <summary>The numbers of the changes that were accepted or rejected before this time.</summary>
        public readonly List<int> Reviewed = [.. header.Elements(header.Name.Namespace + "reviewedList").Elements().Select(e => Number(e, "rId"))];

        public List<Record> Records { get; } = [];
    }

    /// <summary>One change of a log.</summary>
    public sealed class Record(Save save, XElement element)
    {
        public readonly Save Save = save;
        public readonly XElement Element = element;

        /// <summary>What it is: rcc, rrc, rm, ris, rsnm, rdn, rcmt, rfmt, raf, rqt, rcv or rcft.</summary>
        public readonly string Name = element.Name.LocalName;

        /// <summary>The change's number; 0 for one that has none, as formats and notes.</summary>
        public readonly int Id = Number(element, "rId");

        public readonly int SheetId = Number(element, element.Name.LocalName is "rcc" or "rrc" ? "sId" : "sheetId");

        /// <summary>Whether the change came from rejecting another one, and whether taking a rejection back was refused.</summary>
        public readonly bool Undoes = Flag(element, "ua"), Refused = Flag(element, "ra");
    }

    /// <summary>Every record in the order of the file.</summary>
    public IEnumerable<Record> Records => Saves.SelectMany(s => s.Records);

    /// <summary>The most saves and records that are read: what a file has beyond them is left where it is.</summary>
    const int MostSaves = 100_000, MostRecords = 5_000_000;

    /// <summary>The history of a workbook; null for one that is not shared, or whose history cannot be read.</summary>
    /// <param name="logs">Whether the logs are read too, not only when and by whom the workbook was saved.</param>
    public static ChangeLog? Read(OpcPackage package, string book, bool logs = true)
    {
        if (Link(package, book) is not { } link || Parsed(package, link.Target) is not { } root || root.Name.LocalName != "headers")
            return null;
        var log = new ChangeLog { Part = link.Target, Root = root };
        var parts = package.Relationships(log.Part).Where(r => !r.External && package.Exists(r.Target)).ToLookup(r => r.Id, r => r.Target);
        var records = 0;
        foreach (var header in root.Elements(log.Main + "header").Take(MostSaves))
        {
            var id = header.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var save = new Save(header, id == null ? null : parts[id].FirstOrDefault());
            log.Saves.Add(save);
            if (!logs || save.Part == null || Parsed(package, save.Part) is not { } revisions)
                continue;
            foreach (var element in revisions.Elements().Where(e => e.Name.Namespace == log.Main))
            {
                if (++records > MostRecords)
                    break;
                save.Records.Add(new Record(save, element));
            }
        }
        return log;
    }

    /// <summary>The relationship of a workbook's history; null for a workbook without one.</summary>
    public static Relationship? Link(OpcPackage package, string book) =>
        package.Relationships(book).FirstOrDefault(r => r.Is("revisionHeaders") && !r.External && package.Exists(r.Target));

    static XElement? Parsed(OpcPackage package, string part)
    {
        try { return package.ReadXml(part).Root; }
        catch (Exception e) when (e is XmlException or InvalidDataException) { return null; }
    }

    public static int Number(XElement element, string name) =>
        int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0;

    public static bool Flag(XElement element, string name, bool otherwise = false) =>
        (string?)element.Attribute(name) is { } value ? value is "1" or "true" : otherwise;
}
