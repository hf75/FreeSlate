using System.Xml.Linq;
using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Metadata;

// What stands behind values cube functions gave: a value's metadata (vm) leads to a record of the kind XLMDX, and that names members, sets and formats
// by their places in a list of texts:
//   <metadataStrings><s v="ThisWorkbookDataModel"/><s v="[Measures].[Total]"/><s v="#,0.00"/>…
//   <mdxMetadata><mdx n="0" f="v"><t c="1" si="2"><n x="1"/></t></mdx>…
// Cells that stand for the same share a record (measured).
sealed partial class WorkbookMetadata
{
    const string CubeType = "XLMDX";

    /// <summary>The letters for how a set is sorted, by the numbers CUBESET takes.</summary>
    static readonly string[] setOrders = ["u", "a", "d", "aa", "ad", "na", "nd"];

    /// <summary>The letters for the parts of a key figure, by the numbers CUBEKPIMEMBER takes less one.</summary>
    const string FigureParts = "vgstwm";

    /// <summary>For the numbers cells write as vm, counted from one: what a cube function's value stands for; null for other values.</summary>
    readonly List<CubeResult?> cubeValues = [];

    /// <summary>The number of the first record for each thing cube functions gave; made when the first is asked for.</summary>
    Dictionary<CubeResult, uint>? cubeNumbers;

    /// <summary>What a value's metadata (vm) says a cube function gave, without the text the cell shows; null for other values.</summary>
    public CubeResult? Cube(uint valueMetadata) => valueMetadata - 1 < (uint)cubeValues.Count ? cubeValues[(int)valueMetadata - 1] : null;

    /// <summary>The number a cell writes as vm for what stands behind its value.</summary>
    public uint CubeValue(CubeResult result)
    {
        if (cubeNumbers == null)
        {
            cubeNumbers = new(CubeComparer.Instance);
            for (var i = 0; i < cubeValues.Count; i++)
            {
                if (cubeValues[i] is { } known)
                    cubeNumbers.TryAdd(known, (uint)i + 1);
            }
        }
        if (cubeNumbers.TryGetValue(result, out var number))
            return number;
        AddValue(-1, result);
        return cubeNumbers[result] = (uint)cubeValues.Count;
    }

    /// <summary>Takes up what the records say about cubes: for each value record the one it names, where it says nothing else.</summary>
    static CubeResult?[] ReadCubes(XElement root, XNamespace main)
    {
        var strings = root.Element(main + "metadataStrings")?.Elements(main + "s").Select(s => XString.Decode((string?)s.Attribute("v") ?? "")).ToArray() ?? [];
        return [.. root.Element(main + "mdxMetadata")?.Elements(main + "mdx").Select(Result) ?? []];

        CubeResult? Result(XElement mdx)
        {
            if ((string?)mdx.Attribute("f") is not { Length: 1 } letter || Text(mdx.Attribute("n")) is not { } connection || mdx.Elements().FirstOrDefault() is not { } said)
                return null;
            switch (letter[0])
            {
                case 'v' or 'm' or 'r' when said.Name.LocalName == "t" && Names(said) is { } names:
                {
                    var sets = said.Elements(main + "n").Select(n => Flag(n.Attribute("s"))).ToArray();
                    return new CubeResult((CubeKind)letter[0], connection)
                    {
                        Names = names, Sets = Array.IndexOf(sets, true) >= 0 ? sets : null,
                        Format = Text(said.Attribute("si")) is { } code ? new CubeFormat(code, -1) : new CubeFormat(null, Integer(said.Attribute("fi"), -1)),
                    };
                }
                case 's' or 'c' when said.Name.LocalName == "ms" && Text(said.Attribute("ns")) is { } set && Names(said) is { } by:
                    return new CubeResult((CubeKind)letter[0], connection) { Set = set, By = by, Order = Math.Max(0, Array.IndexOf(setOrders, (string?)said.Attribute("o") ?? "u")) };
                case 'p' when said.Name.LocalName == "p" && Text(said.Attribute("n")) is { } member && Text(said.Attribute("np")) is { } property:
                    return new CubeResult(CubeKind.Property, connection) { Names = [member], Set = property };
                case 'k' when said.Name.LocalName == "k" && Text(said.Attribute("n")) is { } member && Text(said.Attribute("np")) is { } figure
                    && (string?)said.Attribute("p") is { Length: 1 } part && FigureParts.Contains(part[0]):
                    return new CubeResult(CubeKind.Figure, connection) { Names = [member], Set = figure, Order = FigureParts.IndexOf(part[0]) + 1 };
                default:
                    return null;
            }
        }

        string? Text(XAttribute? index) => Integer(index, -1) is var i && (uint)i < (uint)strings.Length ? strings[i] : null;

        string[]? Names(XElement of)
        {
            var listed = of.Elements(main + "n").ToList();
            var names = listed.Select(n => Text(n.Attribute("x"))).OfType<string>().ToArray();
            return names.Length == listed.Count ? names : null;
        }
    }

    /// <summary>Writes the records of cube functions into the part, each text once.</summary>
    /// <param name="list">Finds or makes a list of the part.</param>
    static Func<CubeResult, int> CubeWriter(Func<string, XElement> list, XNamespace main)
    {
        var (strings, records) = (list("metadataStrings"), list("mdxMetadata"));
        var (places, count) = (new Dictionary<string, int>(StringComparer.Ordinal), 0);
        foreach (var text in strings.Elements(main + "s"))
            places.TryAdd(XString.Decode((string?)text.Attribute("v") ?? ""), count++);
        var written = records.Elements(main + "mdx").Count();
        return result =>
        {
            var connection = Place(result.Connection);
            XElement said;
            switch (result.Kind)
            {
                case CubeKind.Value or CubeKind.Member or CubeKind.Ranked:
                    said = new XElement(main + "t", new XAttribute("c", result.Names.Length));
                    if (result.Format.Code is { } code)
                        said.SetAttributeValue("si", Place(code));
                    else if (result.Format.Id >= 0)
                        said.SetAttributeValue("fi", result.Format.Id);
                    for (var i = 0; i < result.Names.Length; i++)
                        said.Add(new XElement(main + "n", new XAttribute("x", Place(result.Names[i])), result.Sets is { } sets && sets[i] ? new XAttribute("s", "1") : null));
                    break;
                case CubeKind.Set or CubeKind.Count:
                    said = new XElement(main + "ms", new XAttribute("ns", Place(result.Set)), new XAttribute("c", result.By.Length));
                    if (result.Order is > 0 and <= 6)
                        said.SetAttributeValue("o", setOrders[result.Order]);
                    said.Add(result.By.Select(name => new XElement(main + "n", new XAttribute("x", Place(name)))));
                    break;
                default:
                    said = new XElement(main + (result.Kind == CubeKind.Figure ? "k" : "p"), new XAttribute("n", Place(result.Names is [var member, ..] ? member : "")), new XAttribute("np", Place(result.Set)));
                    if (result.Kind == CubeKind.Figure)
                        said.SetAttributeValue("p", FigureParts[Math.Clamp(result.Order, 1, 6) - 1].ToString());
                    break;
            }
            records.Add(new XElement(main + "mdx", new XAttribute("n", connection), new XAttribute("f", ((char)result.Kind).ToString()), said));
            strings.SetAttributeValue("count", count);
            records.SetAttributeValue("count", ++written);
            return written - 1;
        };

        int Place(string text)
        {
            if (places.TryGetValue(text, out var place))
                return place;
            strings.Add(new XElement(main + "s", new XAttribute("v", XString.Encode(text))));
            return places[text] = count++;
        }
    }

    /// <summary>Finds records by what they stand for, not by what a cell shows.</summary>
    sealed class CubeComparer : IEqualityComparer<CubeResult>
    {
        public static readonly CubeComparer Instance = new();
        public bool Equals(CubeResult? a, CubeResult? b) => a != null && b != null && a.IsSame(b);
        public int GetHashCode(CubeResult result) => result.GetHashCode();
    }
}
