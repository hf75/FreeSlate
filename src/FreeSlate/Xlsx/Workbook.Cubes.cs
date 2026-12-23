using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate;

// Cubes that cube functions ask, beside the workbook's own data model.
public sealed partial class Workbook
{
    ICubeProvider? cubeProvider;

    /// <summary>What answers cube functions (CUBEVALUE, CUBEMEMBER, CUBESET) over connections to cubes outside the workbook; null for nobody: their cells keep the values the file has.</summary>
    public ICubeProvider? CubeProvider
    {
        get => cubeProvider;
        set
        {
            cubeProvider = value;
            RefreshCubes();
        }
    }

    /// <summary>
    /// Has the next calculation ask all cubes again, where one outside the workbook may say something else by now: what Excel does when their
    /// connections are refreshed. The workbook's own data model is asked again by itself when it changed.
    /// </summary>
    public void RefreshCubes()
    {
        Calculator.Cubes.Forget();
        Touched();
    }

    /// <summary>The connections to cubes as the part last read has them.</summary>
    (byte[] Part, Dictionary<string, CubeConnection> Cubes)? cubeConnections;

    /// <summary>The connection of a name to a cube outside the workbook; null where there is none.</summary>
    internal CubeConnection? CubeAt(string name)
    {
        if (Package.FirstRelationship(part, "connections") is not { External: false } relationship || !Package.Exists(relationship.Target))
            return null;
        var bytes = Package.ReadBytes(relationship.Target, keep: true);
        if (cubeConnections is not { } known || !ReferenceEquals(known.Part, bytes) && !known.Part.AsSpan().SequenceEqual(bytes))
        {
            var cubes = new Dictionary<string, CubeConnection>(StringComparer.OrdinalIgnoreCase);
            foreach (var connection in Package.ReadXml(relationship.Target).Root!.Elements().Where(e => e.Name.LocalName == "connection"))
            {
                // A cube is what an OLE DB connection (5) asks by name (1), and has a word on cubes beside.
                var source = connection.Elements().FirstOrDefault(e => e.Name.LocalName == "dbPr");
                if ((string?)connection.Attribute("type") == "5" && source != null && (string?)connection.Attribute("name") is { } called
                    && ((string?)source.Attribute("commandType") == "1" || connection.Elements().Any(e => e.Name.LocalName == "olapPr")))
                    cubes.TryAdd(XString.Decode(called), new CubeConnection(XString.Decode(called), Said(source, "connection"), Said(source, "command")));
            }
            cubeConnections = known = (bytes, cubes);
        }
        return known.Cubes.GetValueOrDefault(name);

        static string Said(XElement source, string attribute) => (string?)source.Attribute(attribute) is { } text ? XString.Decode(text) : "";
    }
}
