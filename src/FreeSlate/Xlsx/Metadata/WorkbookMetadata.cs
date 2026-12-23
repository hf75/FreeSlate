using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Calc.Cubes;

namespace FreeSlate.Xlsx.Metadata;

/// <summary>A structure of rich values: the name of its type (_error, _localImage, an entity's) and its keys in order, each with the type of its values.</summary>
sealed record RichStructure(string Type, string[] Keys, string[] KeyTypes);

/// <summary>A rich value: a structure and a value for each of its keys, as the markup writes them.</summary>
sealed class RichValue(RichStructure structure, string[] values)
{
    public RichStructure Structure { get; } = structure;
    public string[] Values { get; } = values;

    /// <summary>The value of a key, null where the structure has no such key.</summary>
    public string? this[string key]
    {
        get
        {
            var index = Array.IndexOf(Structure.Keys, key);
            return index >= 0 && index < Values.Length ? Values[index] : null;
        }
    }

    public int Integer(string key, int otherwise = 0) =>
        int.TryParse(this[key], NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : otherwise;
}

/// <summary>
/// What a workbook says about cells and values beside the cells themselves: the metadata part, which cells point into
/// by number (cm for the cell, vm for its value), and the rich values it leads to. Read here is what the engine acts
/// on: which formulas are dynamic arrays, which error a value is that older versions read as #VALUE! (#SPILL!,
/// #CALC!, #FIELD! and the like), and what stands behind the values of cube functions. Everything else in those parts
/// (data types, pictures in cells) stays in the file as it is; the cells keep their numbers. What the workbook did not
/// have before gets its entry at the end of each list, and saving writes the entries added.
/// </summary>
sealed partial class WorkbookMetadata
{
    const string RichData = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
    const string DynamicArrays = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
    const string RichRelationships = "http://schemas.microsoft.com/office/2017/06/relationships/";

    /// <summary>For the numbers cells write as cm, counted from one: whether the cell's formula is a dynamic array.</summary>
    readonly List<bool> dynamicArrays = [];

    /// <summary>For the numbers cells write as vm, counted from one: the rich value's index, -1 for none.</summary>
    readonly List<int> richValues = [];

    /// <summary>Adds a record for values: a rich value, or what a cube function gave.</summary>
    void AddValue(int richValue, CubeResult? cube)
    {
        richValues.Add(richValue);
        cubeValues.Add(cube);
    }

    readonly List<RichValue> values = [];
    readonly List<RichStructure> structures = [];

    /// <summary>How many entries of each list the file has; those beyond were added.</summary>
    int cellRecords, valueRecords, fileValues, fileStructures;

    /// <summary>Whether entries were added since the parts were read.</summary>
    public bool Changed => dynamicArrays.Count > cellRecords || richValues.Count > valueRecords;

    /// <summary>Forgets the entries added: the sheets written next ask for those they need, and one no cell needs any more is not written.</summary>
    public void Begin()
    {
        dynamicArrays.RemoveRange(cellRecords, dynamicArrays.Count - cellRecords);
        richValues.RemoveRange(valueRecords, richValues.Count - valueRecords);
        cubeValues.RemoveRange(valueRecords, cubeValues.Count - valueRecords);
        cubeNumbers = null;
        values.RemoveRange(fileValues, values.Count - fileValues);
        structures.RemoveRange(fileStructures, structures.Count - fileStructures);
    }

    /// <summary>Whether a number a cell writes stands for an entry the file does not have.</summary>
    public bool IsAdded(uint cellMetadata, uint valueMetadata) => cellMetadata > cellRecords || valueMetadata > valueRecords;

    /// <summary>The number a cell writes as cm to say that its formula is a dynamic array.</summary>
    public uint DynamicArray()
    {
        var at = dynamicArrays.IndexOf(true);
        if (at < 0)
        {
            dynamicArrays.Add(true);
            at = dynamicArrays.Count - 1;
        }
        return (uint)at + 1;
    }

    /// <summary>
    /// The number a cell writes as vm for an error value its own text cannot name (the cell says #VALUE!); 0 for the
    /// errors that need none.
    /// </summary>
    public uint ErrorValue(CellError error)
    {
        if (error.Stored() == error.Text())
            return 0;
        var type = (int)error - 37;
        for (var i = 0; i < richValues.Count; i++)
        {
            if ((uint)richValues[i] < (uint)values.Count && values[richValues[i]] is { Structure: { Type: "_error", Keys.Length: <= 2 } } value
                && value.Integer("errorType", -1) == type && value.Integer("subType") == 0)
                return (uint)i + 1;
        }
        var structure = structures.Find(s => s is { Type: "_error", Keys: ["errorType", "subType"] });
        if (structure == null)
            structures.Add(structure = new RichStructure("_error", ["errorType", "subType"], ["i", "i"]));
        values.Add(new RichValue(structure, [type.ToString(CultureInfo.InvariantCulture), "0"]));
        AddValue(values.Count - 1, null);
        return (uint)richValues.Count;
    }

    /// <summary>Whether a cell's metadata (cm) says its formula is a dynamic array: one that fills as many cells as its result has.</summary>
    public bool IsDynamicArray(uint cellMetadata) => cellMetadata - 1 < (uint)dynamicArrays.Count && dynamicArrays[(int)cellMetadata - 1];

    /// <summary>The rich value a value's metadata (vm) leads to, null for none.</summary>
    public RichValue? Value(uint valueMetadata) =>
        valueMetadata - 1 < (uint)richValues.Count && richValues[(int)valueMetadata - 1] is var index && (uint)index < (uint)values.Count ? values[index] : null;

    /// <summary>The error a value's metadata names, null where it names none: the cell itself says #VALUE! for the versions that know no better.</summary>
    public CellError? Error(uint valueMetadata) =>
        Value(valueMetadata) is { Structure.Type: "_error" } value ? ErrorOf(value.Integer("errorType", -1)) : null;

    /// <summary>
    /// The error a rich value's errorType stands for (measured with Excel 16.0.20625: one less than what ERROR.TYPE
    /// answers; from 8 on Excel's own code less 37). Types Excel shows as plain #VALUE! are none of ours.
    /// </summary>
    static CellError? ErrorOf(int type) => type switch
    {
        2 => CellError.Value,
        3 => CellError.Reference,
        4 => CellError.Name,
        6 => CellError.NotAvailable,
        >= 8 and <= 16 or 18 or 19 => (CellError)(type + 37),
        _ => null,
    };

    public static WorkbookMetadata Read(OpcPackage package, string workbook)
    {
        var metadata = new WorkbookMetadata();
        if (package.FirstRelationship(workbook, "sheetMetadata") is not { External: false } relationship || !package.Exists(relationship.Target))
            return metadata;
        XElement root;
        try
        {
            root = package.ReadXml(relationship.Target).Root!;
        }
        catch (XmlException)
        {
            // The values are there without it.
            return metadata;
        }
        var main = root.Name.Namespace;
        var types = root.Element(main + "metadataTypes")?.Elements(main + "metadataType").Select(t => (string?)t.Attribute("name") ?? "").ToList() ?? [];
        var future = new Dictionary<string, List<XElement>>(StringComparer.Ordinal);
        foreach (var block in root.Elements(main + "futureMetadata"))
            future[(string?)block.Attribute("name") ?? ""] = block.Elements(main + "bk").ToList();

        // A record (bk) points with each rc at a block of one metadata type: t is the type counted from one, v the block counted from zero.
        IEnumerable<XElement> Blocks(XElement record, string type)
        {
            foreach (var pointer in record.Elements(main + "rc"))
            {
                if (Integer(pointer.Attribute("t")) - 1 is var t && (uint)t < (uint)types.Count && types[t] == type
                    && future.TryGetValue(type, out var blocks) && Integer(pointer.Attribute("v")) is var v && (uint)v < (uint)blocks.Count)
                    yield return blocks[v];
            }
        }

        foreach (var record in root.Element(main + "cellMetadata")?.Elements(main + "bk") ?? [])
        {
            metadata.dynamicArrays.Add(Blocks(record, "XLDAPR").Any(block =>
                block.Descendants().FirstOrDefault(e => e.Name.LocalName == "dynamicArrayProperties") is { } properties && Flag(properties.Attribute("fDynamic"))));
        }
        var cubes = ReadCubes(root, main);
        foreach (var record in root.Element(main + "valueMetadata")?.Elements(main + "bk") ?? [])
        {
            // What a cube function gave is a record with nothing else; one that says more stays as it is.
            if (cubes.Length > 0 && record.Elements(main + "rc").ToList() is [var only] && Integer(only.Attribute("t")) - 1 is var kind && (uint)kind < (uint)types.Count
                && types[kind] == CubeType && Integer(only.Attribute("v"), -1) is var place && (uint)place < (uint)cubes.Length)
            {
                metadata.AddValue(-1, cubes[place]);
                continue;
            }
            var index = -1;
            foreach (var block in Blocks(record, "XLRICHVALUE"))
            {
                if (block.Descendants().FirstOrDefault(e => e.Name.LocalName == "rvb") is { } value)
                    index = Integer(value.Attribute("i"), -1);
            }
            metadata.AddValue(index, null);
        }
        metadata.ReadValues(package, workbook);
        (metadata.cellRecords, metadata.valueRecords) = (metadata.dynamicArrays.Count, metadata.richValues.Count);
        (metadata.fileValues, metadata.fileStructures) = (metadata.values.Count, metadata.structures.Count);
        return metadata;
    }

    /// <summary>
    /// The parts with the entries added since they were read, as parts a save writes in place of the package's own:
    /// the metadata part, and for new error values the rich values and their structures; parts the workbook did not
    /// have are added to it.
    /// </summary>
    public void Write(OpcPackage package, Dictionary<string, byte[]?> parts, string workbook, string mainNamespace)
    {
        if (!Changed)
            return;
        var name = Part(package, parts, workbook, "sheetMetadata", "metadata.xml", null, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
            out var document, () => new XElement((XNamespace)mainNamespace + "metadata"));
        var root = document.Root!;
        var main = root.Name.Namespace;
        XNamespace rich = RichData, dynamic = DynamicArrays;
        foreach (var (prefix, space) in new[] { ("xlrd", rich), ("xda", dynamic) })
        {
            if (root.GetPrefixOfNamespace(space) == null)
                root.Add(new XAttribute(XNamespace.Xmlns + prefix, space.NamespaceName));
        }

        // The children of the root in the order the format wants them.
        string[] order = ["metadataTypes", "metadataStrings", "mdxMetadata", "futureMetadata", "cellMetadata", "valueMetadata", "extLst"];
        XElement Child(string local, string? named = null)
        {
            var found = root.Elements(main + local).FirstOrDefault(e => named == null || (string?)e.Attribute("name") == named);
            if (found != null)
                return found;
            found = new XElement(main + local);
            if (named != null)
                found.SetAttributeValue("name", named);
            var rank = Array.IndexOf(order, local);
            var before = root.Elements().LastOrDefault(e => e.Name.Namespace == main && Array.IndexOf(order, e.Name.LocalName) is var r && r >= 0 && r <= rank);
            if (before != null)
                before.AddAfterSelf(found);
            else
                root.AddFirst(found);
            return found;
        }
        static void Count(XElement list) => list.SetAttributeValue("count", list.Elements().Count());

        int Type(string type, bool forCells)
        {
            var types = Child("metadataTypes");
            var all = types.Elements(main + "metadataType").ToList();
            var at = all.FindIndex(t => (string?)t.Attribute("name") == type);
            if (at >= 0)
                return at + 1;
            var added = new XElement(main + "metadataType", new XAttribute("name", type), new XAttribute("minSupportedVersion", "120000"));
            foreach (var flag in (ReadOnlySpan<string>)["copy", "pasteAll", "pasteValues", "merge", "splitFirst", "rowColShift", "clearFormats", "clearComments", "assign", "coerce"])
                added.SetAttributeValue(flag, "1");
            if (forCells)
                added.SetAttributeValue("cellMeta", "1");
            types.Add(added);
            Count(types);
            return all.Count + 1;
        }
        int Block(string type, string uri, XElement content)
        {
            var future = Child("futureMetadata", type);
            future.Add(new XElement(main + "bk", new XElement(main + "extLst", new XElement(main + "ext", new XAttribute("uri", uri), content))));
            Count(future);
            return future.Elements(main + "bk").Count() - 1;
        }
        void Record(string list, int type, int block)
        {
            var records = Child(list);
            records.Add(new XElement(main + "bk", new XElement(main + "rc", new XAttribute("t", type), new XAttribute("v", block))));
            Count(records);
        }

        for (var i = cellRecords; i < dynamicArrays.Count; i++)
        {
            var type = Type("XLDAPR", forCells: true);
            Record("cellMetadata", type, Block("XLDAPR", "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}",
                new XElement(dynamic + "dynamicArrayProperties", new XAttribute("fDynamic", "1"), new XAttribute("fCollapsed", "0"))));
        }
        Func<CubeResult, int>? addCube = null;
        for (var i = valueRecords; i < richValues.Count; i++)
        {
            if (cubeValues[i] is { } cube)
            {
                addCube ??= CubeWriter(list => Child(list), main);
                Record("valueMetadata", Type(CubeType, forCells: false), addCube(cube));
                continue;
            }
            var type = Type("XLRICHVALUE", forCells: false);
            Record("valueMetadata", type, Block("XLRICHVALUE", "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}", new XElement(rich + "rvb", new XAttribute("i", richValues[i]))));
        }
        parts[name] = PackageParts.Bytes(document);

        if (values.Count > fileValues)
        {
            var data = Part(package, parts, workbook, "rdRichValue", "richData/rdrichvalue.xml", RichRelationships + "rdRichValue", "application/vnd.ms-excel.rdrichvalue+xml",
                out var valuesDocument, () => new XElement(rich + "rvData"));
            var space = valuesDocument.Root!.Name.Namespace;
            for (var i = fileValues; i < values.Count; i++)
                valuesDocument.Root.Add(new XElement(space + "rv", new XAttribute("s", structures.IndexOf(values[i].Structure)), values[i].Values.Select(v => new XElement(space + "v", v))));
            Count(valuesDocument.Root);
            parts[data] = PackageParts.Bytes(valuesDocument);
        }
        if (structures.Count > fileStructures)
        {
            var shapes = Part(package, parts, workbook, "rdRichValueStructure", "richData/rdrichvaluestructure.xml", RichRelationships + "rdRichValueStructure",
                "application/vnd.ms-excel.rdrichvaluestructure+xml", out var shapesDocument, () => new XElement(rich + "rvStructures"));
            var space = shapesDocument.Root!.Name.Namespace;
            for (var i = fileStructures; i < structures.Count; i++)
            {
                shapesDocument.Root.Add(new XElement(space + "s", new XAttribute("t", structures[i].Type),
                    structures[i].Keys.Select((key, k) => new XElement(space + "k", new XAttribute("n", key), new XAttribute("t", structures[i].KeyTypes[k])))));
            }
            Count(shapesDocument.Root);
            parts[shapes] = PackageParts.Bytes(shapesDocument);
        }
    }

    /// <summary>A part the workbook names by a relationship of a kind, read as markup; where the workbook has none, a new one beside the workbook's part.</summary>
    static string Part(OpcPackage package, Dictionary<string, byte[]?> parts, string workbook, string kind, string file, string? type, string contentType,
        out XDocument document, Func<XElement> empty)
    {
        if (package.FirstRelationship(workbook, kind) is { External: false } relationship && package.Exists(relationship.Target))
        {
            try
            {
                using var stream = new MemoryStream(package.ReadBytes(relationship.Target), false);
                document = XDocument.Load(stream);
            }
            catch (XmlException)
            {
                document = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), empty());
            }
            return relationship.Target;
        }
        var name = PackageParts.Sibling(workbook, file);
        PackageParts.Add(package, parts, workbook, name, kind, contentType, type);
        document = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), empty());
        return name;
    }

    void ReadValues(OpcPackage package, string workbook)
    {
        if (package.FirstRelationship(workbook, "rdRichValue") is not { External: false } data || !package.Exists(data.Target)
            || package.FirstRelationship(workbook, "rdRichValueStructure") is not { External: false } shapes || !package.Exists(shapes.Target))
            return;
        foreach (var structure in package.ReadXml(shapes.Target).Root!.Elements().Where(e => e.Name.LocalName == "s"))
        {
            var keys = structure.Elements().Where(e => e.Name.LocalName == "k").ToList();
            structures.Add(new RichStructure((string?)structure.Attribute("t") ?? "",
                [.. keys.Select(k => (string?)k.Attribute("n") ?? "")], [.. keys.Select(k => (string?)k.Attribute("t") ?? "")]));
        }
        foreach (var value in package.ReadXml(data.Target).Root!.Elements().Where(e => e.Name.LocalName == "rv"))
        {
            var structure = Integer(value.Attribute("s"), -1) is var s && (uint)s < (uint)structures.Count ? structures[s] : new RichStructure("", [], []);
            values.Add(new RichValue(structure, [.. value.Elements().Where(e => e.Name.LocalName == "v").Select(v => v.Value)]));
        }
    }

    static int Integer(XAttribute? attribute, int otherwise = 0) =>
        int.TryParse(attribute?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : otherwise;

    static bool Flag(XAttribute? attribute) => attribute?.Value is "1" or "true" or "on";
}
