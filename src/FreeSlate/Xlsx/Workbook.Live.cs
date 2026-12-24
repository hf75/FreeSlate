using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate;

public sealed partial class Workbook
{
    LiveValues? live;
    WorkbookPython? python;

    /// <summary>
    /// The values formulas get from other programs while these run, by the function RTD and by DDE links: a program that has prices,
    /// measurements or anything else that goes on changing answers here for what formulas ask, and tells of every new value.
    /// </summary>
    public LiveValues Live => live ??= new LiveValues(this);

    /// <summary>The cells whose values come from Python code, and who runs it.</summary>
    public WorkbookPython Python => python ??= new WorkbookPython(this);

    /// <summary>
    /// Calculates what changed (<see cref="Recalculate"/>), waits for the answers formulas asked the web for (WEBSERVICE, through
    /// the sources of <see cref="Connections"/>), for those of the program's own functions that take a while (<see cref="RegisterFunction(string, AsyncHostFunction, string?)"/>)
    /// and for the Python of cells (<see cref="Python"/>), and calculates again what shows them, until none is missing. After <see cref="Recalculate"/> alone such formulas are #BUSY! until a later one finds their answers there.
    /// </summary>
    public async Task RecalculateAsync(CancellationToken cancel = default)
    {
        cancel.ThrowIfCancellationRequested();
        Recalculate();
        while (Calculator.Waiting is { } answers)
        {
            try
            {
                await answers.WaitAsync(cancel);
            }
            catch (OperationCanceledException)
            {
                Calculator.StopWaiting();
                throw;
            }
            Recalculate();
        }
    }

    /// <summary>
    /// The file's list of what the function RTD asks for, with the values and the cells that show them (volatileDependencies), as Excel
    /// writes it: those known here, and of what the file said before the rest whose cells still have formulas.
    /// </summary>
    void SaveTopics(Dictionary<string, byte[]?> parts)
    {
        var relationship = Package.FirstRelationship(part, "volatileDependencies") is { External: false } named && Package.Exists(named.Target) ? named : null;
        var asked = live?.RealTime.ToList() ?? [];
        if (asked.Count == 0 && (relationship == null || !FormulasChanged))
            return;
        var main = markup.Root!.Name.Namespace;
        var numbers = SheetNumbers();
        var ids = numbers.ToDictionary(n => n.Value, n => n.Key);
        var known = asked.SelectMany(t => t.Cells).ToHashSet();
        var document = relationship == null ? new XDocument(new XElement(main + "volTypes")) : Package.ReadXml(relationship.Target);
        foreach (var cell in document.Descendants().Where(e => e.Name.LocalName == "tr").ToList())
        {
            if (!int.TryParse((string?)cell.Attribute("s"), NumberStyles.None, CultureInfo.InvariantCulture, out var number) || !numbers.TryGetValue(number, out var sheet)
                || !CellRef.TryParse((string?)cell.Attribute("r"), out var place) || sheet.Formula(place.Row, place.Column) == null || known.Contains((sheet, place)))
                cell.Remove();
        }
        // What nothing asks for any more goes, with the programs and the kinds that have nothing left.
        foreach (var (kind, held) in ((string, string)[])[("tp", "tr"), ("main", "tp"), ("volType", "main")])
            document.Descendants().Where(e => e.Name.LocalName == kind && !e.Elements().Any(c => c.Name.LocalName == held)).ToList().ForEach(e => e.Remove());
        if (asked.Count > 0)
        {
            var list = document.Root!.Elements().FirstOrDefault(e => (string?)e.Attribute("type") is null or "realTimeData");
            if (list == null)
                document.Root.AddFirst(list = new XElement(main + "volType", new XAttribute("type", "realTimeData")));
            foreach (var program in asked.GroupBy(t => t.Program, StringComparer.OrdinalIgnoreCase))
            {
                var topics = list.Elements().FirstOrDefault(e => string.Equals(XString.Decode((string?)e.Attribute("first") ?? ""), program.Key, StringComparison.OrdinalIgnoreCase));
                if (topics == null)
                    list.Add(topics = new XElement(main + "main", new XAttribute("first", XString.Encode(program.Key))));
                topics.Add(program.Select(Topic));
            }
        }
        if (!document.Root!.HasElements)
        {
            if (relationship != null)
                PackageParts.Remove(Package, parts, part, relationship);
            return;
        }
        var name = relationship?.Target ?? PackageParts.Sibling(part, "volatileDependencies.xml");
        if (relationship == null)
            PackageParts.Add(Package, parts, part, name, "volatileDependencies", "application/vnd.openxmlformats-officedocument.spreadsheetml.volatileDependencies+xml");
        parts[name] = PackageParts.Bytes(document);

        XElement Topic(LiveTopic topic)
        {
            var value = topic.Value;
            var (type, text) = value.Kind switch
            {
                ValueKind.Number => (null, value.Number.ToString("R", CultureInfo.InvariantCulture)),
                ValueKind.Logical => ("b", value.Logical ? "1" : "0"),
                ValueKind.Error => ("e", value.Error.Stored()),
                _ => ("s", XString.Encode(value.Text)),
            };
            return new XElement(main + "tp", type == null ? null : new XAttribute("t", type), new XElement(main + "v", text),
                ((string[])[topic.About, .. topic.Names]).Select(n => new XElement(main + "stp", XString.Encode(n))),
                topic.Cells.Where(c => ids.ContainsKey(c.Sheet)).Select(c => new XElement(main + "tr", new XAttribute("r", c.Cell.ToString()), new XAttribute("s", ids[c.Sheet]))));
        }
    }
}
