using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Writes a workbook as a file of Excel 97 to 2003 ([MS-XLS], BIFF8): a compound file with the workbook's records in the
/// stream "Workbook", first the globals (what all sheets share), then each sheet. What those versions do not know stands in
/// the records later versions added for themselves, which the older ones pass over, so that a workbook saved this way and
/// opened again has lost as little as with Excel. The sheets are written first, since what they use (texts, fonts of texts,
/// links to other sheets and books, names) makes up the globals.
/// </summary>
sealed partial class BookWriter
{
    /// <summary>The rows and columns a sheet of the format has.</summary>
    public const int Rows = 65_536, Columns = 256;

    readonly Workbook book;
    readonly string? password;
    readonly bool template;
    readonly Dictionary<string, byte[]?> parts;

    /// <summary>The root of the workbook part, as saving would write it.</summary>
    readonly XElement root;
    readonly StyleTable styles;
    readonly StringTable strings;
    readonly LinkTable links;
    readonly List<SheetRecords> sheets = [];

    /// <summary>The globals.</summary>
    readonly BiffWriter output = new();

    /// <summary>The differential formats of the workbook, by their numbers.</summary>
    readonly List<XElement> Differential;

    public BookWriter(Workbook book, string? password, bool template)
    {
        (this.book, this.password, this.template) = (book, password, template);
        parts = book.SavedParts(cells: false);
        root = Root(book.Part) ?? throw new InvalidDataException("The workbook has no part of its own.");
        var formats = Related(book.Part, "styles") is { } name ? Root(name) : null;
        styles = new StyleTable(book.Styles, formats);
        Differential = [.. Children(Child(formats, "dxfs"), "dxf")];
        strings = new StringTable(book.Styles, styles);
        links = new LinkTable(book, book.Part, root);
    }

    // ------------------------------------------------------------------------------------------------------------
    // The parts of the workbook

    bool Exists(string part) => parts.TryGetValue(part, out var data) ? data != null : book.Package.Exists(part);

    byte[] Bytes(string part) => parts.TryGetValue(part, out var data) ? data ?? [] : book.Package.ReadBytes(part);

    /// <summary>The root of a part as it would be saved; null for one the workbook does not have, or that is no markup.</summary>
    XElement? Root(string part)
    {
        if (!Exists(part))
            return null;
        try
        {
            using var stream = new MemoryStream(Bytes(part), false);
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            return XElement.Load(reader);
        }
        catch (XmlException)
        {
            return null;
        }
    }

    /// <summary>The part a part names by a relationship of a kind; null for none.</summary>
    string? Related(string part, string type) =>
        book.Package.FirstRelationship(part, type) is { External: false } relationship && Exists(relationship.Target) ? relationship.Target : null;

    // ------------------------------------------------------------------------------------------------------------
    // Reading markup, whose namespace depends on the package's kind (transitional or strict)

    public static XElement? Child(XElement? element, string name) => element?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    public static IEnumerable<XElement> Children(XElement? element, string name) => element?.Elements().Where(e => e.Name.LocalName == name) ?? [];

    public static string? Text(XElement? element, string name) => (string?)element?.Attribute(name);

    public static bool Flag(XElement? element, string name, bool usual = false) => Text(element, name) is { } text ? text is "1" or "true" or "on" : usual;

    public static double? Number(XElement? element, string name) =>
        double.TryParse(Text(element, name), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : null;

    /// <summary>A whole number of an attribute within bounds; what lies outside them is the nearest within.</summary>
    public static int? Whole(XElement? element, string name, int least = 0, int most = int.MaxValue) =>
        Number(element, name) is { } value ? (int)Math.Clamp(Math.Truncate(value), least, most) : null;

    /// <summary>The value of an attribute a part's relationships know a name for (r:id).</summary>
    public static string? RelationshipId(XElement? element, string name = "id") =>
        element?.Attributes().FirstOrDefault(a => a.Name.LocalName == name && a.Name.Namespace != XNamespace.None)?.Value;

    /// <summary>An extension of an element by the number of its kind.</summary>
    public static XElement? Extension(XElement? element, string uri) =>
        Children(Child(element, "extLst"), "ext").FirstOrDefault(e => string.Equals(Text(e, "uri"), uri, StringComparison.OrdinalIgnoreCase));

    // ------------------------------------------------------------------------------------------------------------
    // The file

    public byte[] Write()
    {
        for (var i = 0; i < book.Sheets.Count; i++)
        {
            var sheet = new SheetRecords(this, book.Sheets[i], i);
            sheets.Add(sheet);
            sheet.Write();
        }
        Globals();
        var length = output.Length;
        foreach (var sheet in sheets)
        {
            output.PutI32(sheet.Listed, length);
            sheet.Move(length);
            length += sheet.Output.Length;
        }
        var stream = new byte[length];
        output.Written.CopyTo(stream);
        var at = output.Length;
        foreach (var sheet in sheets)
        {
            sheet.Output.Written.CopyTo(stream.AsSpan(at));
            at += sheet.Output.Length;
        }
        return File(stream);
    }

    /// <summary>The compound file with everything.</summary>
    byte[] File(byte[] workbook)
    {
        // The class of workbooks since Excel 97.
        var file = new CompoundStorage { ClassId = new("00020820-0000-0000-C000-000000000046") };
        file.Set("Workbook", workbook);
        Storages(file);
        return file.ToArray();
    }
}
