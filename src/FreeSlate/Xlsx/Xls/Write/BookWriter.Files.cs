using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Xls;

// What the compound file holds beside the workbook's stream: its properties and its macros.
sealed partial class BookWriter
{
    /// <summary>The class of workbooks since Excel 97.</summary>
    static readonly Guid Class = new("00020820-0000-0000-C000-000000000046");

    CompoundStorage? project;

    /// <summary>
    /// Marks a workbook with macros, and says by which name they know it; one whose project has nothing but the empty
    /// modules of the workbook and its sheets opens without asking for them.
    /// </summary>
    void Macros(XElement? properties)
    {
        project = book.MacroStorage();
        if (project != null)
        {
            output.Record(Rt.ObProj);
            if (book.Macros is { } macros && macros.Modules.All(m => m.Kind == VbaModuleKind.Document && string.IsNullOrWhiteSpace(m.Code)))
                output.Record(Rt.ObNoMacros);
        }
        if (Text(properties, "codeName") is { Length: > 0 } name)
            output.Begin(Rt.CodeName).Text(SheetRecords.Cut(name, 255)).End();
    }

    /// <summary>The compound file with everything.</summary>
    byte[] File(byte[] workbook)
    {
        var root = new CompoundStorage { ClassId = Class };
        root.Set("Workbook", workbook);
        if (project != null)
            root.Add(project);
        PivotStreams(root);
        CustomXml(root);
        Storages(root);
        var maps = MapStream();
        if (maps != null)
            root.Set("XML", maps);
        // Excel says what the file is where it holds more than the workbook.
        if (root.Storages.Count > 0 || maps != null)
            root.Set("\u0001CompObj", Kind());
        var (core, app) = (Properties("core-properties"), Properties("extended-properties"));
        if (Summary(core, app) is { Values.Count: > 0 } summary)
            root.Set(PropertySet.SummaryStream, PropertySet.Write(summary));
        var (more, own) = (DocumentSummary(core, app), OwnProperties(app));
        if (own.Values.Count > 0)
            root.Set(PropertySet.DocumentSummaryStream, PropertySet.Write(more, own));
        else if (more.Values.Count > 0)
            root.Set(PropertySet.DocumentSummaryStream, PropertySet.Write(more));
        return root.ToArray();
    }

    /// <summary>What kind of document the file is, by name and class ([MS-OLEDS] 2.3.7), as programs that embed documents ask it.</summary>
    static byte[] Kind()
    {
        var data = new BiffWriter();
        void Name(string text) => data.I32(text.Length + 1).Characters(text, false).U8(0);
        data.U16(1).U16(0xFFFE).U32(0x0A03).I32(-1).Bytes(Class.ToByteArray());
        Name("Microsoft Excel 2003 Worksheet");
        Name("Biff8");
        Name("Excel.Sheet.8");
        // The mark that names in wide letters may follow; none do.
        return data.U32(0x71B239F4).Zeros(12).ToArray();
    }

    /// <summary>The root of a part of the package's own properties.</summary>
    XElement? Properties(string kind) => Related("/", kind) is { } part ? Root(part) : null;

    static object? Time(string? text) =>
        DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var time) ? time : null;

    static string? Given(XElement? root, string name) => Child(root, name)?.Value is { Length: > 0 } value ? value : null;

    /// <summary>What the workbook says of itself, by the numbers Office gives it ([MS-OSHARED] 2.3.3.2.1), in the order Excel writes them.</summary>
    static PropertySet Summary(XElement? core, XElement? app)
    {
        var set = new PropertySet(PropertySet.Summary);
        void Add(uint id, object? value)
        {
            if (value != null)
                set.Values.Add((id, value));
        }
        Add(2, Given(core, "title"));
        Add(3, Given(core, "subject"));
        Add(4, Given(core, "creator"));
        Add(5, Given(core, "keywords"));
        Add(6, Given(core, "description"));
        Add(8, Given(core, "lastModifiedBy"));
        Add(9, Given(core, "revision"));
        Add(18, Given(app, "Application"));
        Add(11, Time(Given(core, "lastPrinted")));
        Add(12, Time(Given(core, "created")));
        Add(13, Time(Given(core, "modified")));
        if (Given(app, "DocSecurity") is { } security && int.TryParse(security, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number))
            Add(19, number);
        return set;
    }

    PropertySet DocumentSummary(XElement? core, XElement? app)
    {
        var set = new PropertySet(PropertySet.DocumentSummary);
        void Add(uint id, object? value)
        {
            if (value != null)
                set.Values.Add((id, value));
        }
        void Logical(uint id, string name) => Add(id, Given(app, name) is { } text ? text is "true" or "1" : null);
        Add(2, Given(core, "category"));
        Add(14, Given(app, "Manager"));
        Add(15, Given(app, "Company"));
        // The version as two halves of a number: 16.0300 is 16, 300.
        if (Given(app, "AppVersion")?.Split('.') is [var major, var minor] && int.TryParse(major, NumberStyles.None, CultureInfo.InvariantCulture, out var high)
            && int.TryParse(minor, NumberStyles.None, CultureInfo.InvariantCulture, out var low) && high < 0x8000 && low <= 0xFFFF)
            Add(23, high << 16 | low);
        Logical(11, "ScaleCrop");
        Logical(16, "LinksUpToDate");
        Logical(19, "SharedDoc");
        Logical(22, "HyperlinksChanged");
        var parts = (Child(Child(app, "TitlesOfParts"), "vector")?.Elements() ?? []).Select(e => e.Value).ToArray();
        // Pairs of a heading and how many of the names after it are under it.
        var headings = (Child(Child(app, "HeadingPairs"), "vector")?.Elements() ?? []).Select(v => v.Elements().FirstOrDefault())
            .Select(v => v == null ? null : v.Name.LocalName is "i4" or "int" ? int.TryParse(v.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var count) ? count : null : (object?)v.Value).ToArray();
        if (parts.Length > 0 && headings.Length > 0 && Array.TrueForAll(headings, h => h != null))
        {
            Add(13, parts);
            Add(12, headings);
        }
        Add(26, Given(core, "contentType"));
        Add(27, Given(core, "contentStatus"));
        Add(28, Given(core, "language"));
        Add(29, Given(core, "version"));
        // The signatures of the macros stand here in files of this kind.
        foreach (var signature in project == null ? [] : book.Macros?.SignatureValues() ?? [])
            set.Values.Add(signature);
        return set;
    }

    /// <summary>The user's own properties, and the address links are counted from, which Office keeps among them.</summary>
    PropertySet OwnProperties(XElement? app)
    {
        var set = new PropertySet(PropertySet.Own);
        uint next = 2;
        foreach (var property in Properties("custom-properties")?.Elements() ?? [])
        {
            if (Text(property, "name") is not { Length: > 0 } name || property.Elements().FirstOrDefault() is not { } element)
                continue;
            var text = element.Value;
            object? value = element.Name.LocalName switch
            {
                "i1" or "i2" or "i4" or "int" or "ui1" or "ui2" or "ui4" or "uint" => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : null,
                "r4" or "r8" or "decimal" or "i8" or "ui8" => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : null,
                "bool" => text is "true" or "1",
                "filetime" or "date" => Time(text),
                "lpwstr" or "lpstr" or "bstr" => text,
                _ => null,
            };
            if (value == null)
                continue;
            set.Names[next] = name;
            set.Values.Add((next, value));
            // One that follows a name of the workbook says so under its own number with another bit.
            if (Text(property, "linkTarget") is { Length: > 0 } target)
                set.Values.Add((next | 0x100_0000, target));
            next++;
        }
        if (Given(app, "HyperlinkBase") is { } address)
        {
            set.Names[next] = "_PID_LINKBASE";
            set.Values.Add((next, System.Text.Encoding.Unicode.GetBytes(address + "\0")));
        }
        return set;
    }
}
