using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>What a diagram is read as where nobody has described it: the texts of its points and, in brackets, the name of its layout (as in Word's and PowerPoint's PDF files).</summary>
static class DiagramWords
{
    /// <summary>More of it helps nobody.</summary>
    const int Most = 2000;

    /// <summary>The words of the diagram in a drawing or a frame, or null where it holds none.</summary>
    /// <param name="load">Reads a part of the package.</param>
    public static string? Of(XElement drawing, OpcPackage package, string part, Func<string, XDocument?> load)
    {
        if (drawing.Descendants(DataModel.Dgm + "relIds").FirstOrDefault() is not { } diagram || Root("dm") is not { } data)
            return null;
        var words = new StringBuilder();
        var model = new DataModel(data);
        var (seen, waiting) = (new HashSet<DataPoint>(), new Stack<DataPoint>([model.Document]));
        while (waiting.TryPop(out var point) && words.Length < Most)
        {
            // What a damaged file has standing in itself is read once.
            if (!seen.Add(point))
                continue;
            foreach (var paragraph in point.IsNode ? point.Element.Element(DataModel.Dgm + "t")?.Elements(Ns.A + "p") ?? [] : [])
            {
                var said = string.Concat(paragraph.Descendants(Ns.A + "t").Select(t => t.Value)).Trim();
                if (said.Length > 0)
                    words.Append(words.Length > 0 ? ", " : "").Append(said);
            }
            for (var i = point.Children.Count - 1; i >= 0; i--)
                waiting.Push(point.Children[i]);
        }
        var name = Root("lo")?.Elements(DataModel.Dgm + "title").Select(t => (string?)t.Attribute("val")).FirstOrDefault(t => !string.IsNullOrWhiteSpace(t));
        if (name != null)
            words.Append(words.Length > 0 ? " (" : "(").Append(name.Trim()).Append(')');
        return words.Length > 0 ? words.ToString() : null;

        XElement? Root(string attribute) =>
            diagram.Attribute(Ns.R + attribute) is { } id && package.Relationship(part, id.Value) is { External: false, Target: var target } && package.Exists(target) ? load(target)?.Root : null;
    }
}
