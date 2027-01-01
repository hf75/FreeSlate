using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Pptx;

/// <summary>
/// A chart of a slide in the workbook of its numbers, where what reads and changes charts on sheets does the same for it: the chart's part is put
/// on the sheet its references name, with all it names itself (its style and colors, pictures, the shapes drawn in it), and is taken back when the
/// change is made. The workbook goes back into the presentation only where something of it changed. One that is missing or cannot be read is made
/// anew of the values the chart keeps.
/// </summary>
sealed class ChartDesk : SheetDesk
{
    const string WorkbookContent = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    static readonly XNamespace C = ChartMarkup.C, Cx = ExtendedXml.Cx;

    readonly SheetDrawing drawing;

    /// <summary>The part the workbook comes from; null for one that was made.</summary>
    string? source;

    Workbook.State? before;

    ChartDesk(Workbook book, Func<ChartDesk, SheetDrawing> put) : base(book) => drawing = put(this);

    public Chart Chart => drawing.Chart ?? throw new InvalidOperationException("The chart was deleted: a chart leaves a slide by SlideShape.Delete.");

    /// <summary>Whether the chart that was taken back is one of the kinds Office 2016 brought, whose frame and part are others.</summary>
    public bool IsExtended { get; private set; }

    /// <summary>The kind of the chart that was taken back.</summary>
    public ChartKind Kind { get; private set; }

    // ---- To the desk

    /// <summary>Puts a chart of the presentation on the desk.</summary>
    /// <param name="edit">The change under way.</param>
    /// <param name="chart">The chart's part.</param>
    /// <param name="width">Its width on the slide in points.</param>
    /// <param name="height">Its height.</param>
    /// <param name="host">What the workbook is told of the slide.</param>
    /// <exception cref="InvalidDataException">The chart's part is damaged.</exception>
    public static ChartDesk Open(PresentationDocument.Edit edit, string chart, double width, double height, ChartHost host)
    {
        var root = Read(edit.Bytes(chart)).Root!;
        var link = WorkbookOf(root, edit.Relationships(chart));
        Workbook? book = null;
        if (link is { External: false } && edit.Exists(link.Target))
        {
            try
            {
                book = Workbook.Open(edit.Bytes(link.Target));
            }
            catch (Exception exception) when (exception is InvalidDataException or PasswordException or NotSupportedException or XmlException)
            {
                // The values the chart keeps are all there is then.
            }
        }
        var known = book != null;
        book ??= Kept(root);
        var sheet = SheetOf(book, root);
        book.Host = host;
        var desk = new ChartDesk(book, d => sheet.AddMade("Chart", 0, 0, Math.Max(width, 1), Math.Max(height, 1), (part, id, name) =>
        {
            var extended = root.Name.Namespace == Cx;
            var relationship = SheetParts.Relate(book.Package, part, d.Put(edit, chart), extended ? ExtendedMarkup.RelationshipType : ChartMarkup.PartType);
            return extended ? ExtendedMarkup.Frame(ExtendedXml.KindOf(root.Element(Cx + "chart")?.Element(Cx + "plotArea")?.Element(Cx + "plotAreaRegion")), id, name, relationship, (0, 0, 0, 0), book.Culture)
                : DrawingMarkup.Chart(id, name, relationship);
        })) { source = known ? link!.Target : null };
        desk.Note();
        return desk;
    }

    /// <summary>Makes a chart of cells in a workbook of its own.</summary>
    /// <param name="kind">Its kind.</param>
    /// <param name="fill">Writes the cells into the empty sheet and says which they are.</param>
    /// <param name="byRows">Whether the rows are the series; null for what Excel makes of the cells.</param>
    /// <param name="width">Its width in points.</param>
    /// <param name="height">Its height.</param>
    /// <param name="host">What the workbook is told of the slide.</param>
    public static ChartDesk Make(ChartKind kind, Func<Worksheet, string> fill, bool? byRows, double width, double height, ChartHost host)
    {
        var book = Workbook.Create();
        book.Host = host;
        var sheet = book.Sheets[0];
        var range = fill(sheet);
        return new ChartDesk(book, _ => sheet.AddChart(kind, range, 0, 0, width, height, byRows).Drawing);
    }

    /// <summary>Takes a chart of an open workbook, which stays as it is.</summary>
    /// <param name="chart">The chart.</param>
    /// <param name="whole">Whether the workbook comes along as it is, or only the cells the chart shows.</param>
    /// <param name="host">What the workbook is told of the slide.</param>
    public static ChartDesk Take(Chart chart, bool whole, ChartHost host)
    {
        var (from, sheet) = (chart.Drawing.Sheet.Workbook, chart.Drawing.Sheet);
        var place = sheet.Charts.TakeWhile(c => c.Part != chart.Part).Count();
        var book = Workbook.Open(from.ToArray(WorkbookFormat.OpenXml));
        var taken = book.Sheet(sheet.Name)?.Charts.ElementAtOrDefault(place) ?? throw new InvalidOperationException("The chart is no longer on its sheet.");
        var root = book.Parts.Read(taken.Part).Root!;
        Mend(root);
        // How a sheet is printed is nothing to a slide, whose colors count.
        root.Elements().Where(e => e.Name.LocalName is "printSettings" or "clrMapOvr").Remove();
        // A chart that says nothing of its area is white with a line round it on a sheet and has neither on a slide, but for the styles from 33 on (see ChartRenderer.LegacyChartArea): it says so then.
        var style = root.Descendants(C + "style").FirstOrDefault()?.Int("val") ?? 2;
        if (taken.Extended || style < 33)
        {
            var area = root.Element(root.Name.Namespace + "spPr");
            if (area == null)
                ChartXml.Put(root, area = new XElement(root.Name.Namespace + "spPr"), taken.Extended ? ExtendedXml.Space : ChartXml.Space);
            XElement Shade(string color, params (string Name, int Value)[] changes) => new(Ns.A + "solidFill", new XElement(Ns.A + "schemeClr", new XAttribute("val", color), changes.Select(c => new XElement(Ns.A + c.Name, new XAttribute("val", c.Value)))));
            if (!area.Elements().Any(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill"))
                Dml.Put(area, Shade("bg1"), Dml.ShapeOrder);
            if (area.Element(Ns.A + "ln") == null)
                Dml.Put(area, new XElement(Ns.A + "ln", new XAttribute("w", 9525), taken.Extended ? Shade("tx1", ("lumMod", 15000), ("lumOff", 85000)) : Shade("tx1", ("tint", 75000))), Dml.ShapeOrder);
        }
        book.Parts.Write(taken.Part, root.Document!);
        book.Host = host;
        return new ChartDesk(book, _ => taken.Drawing) { alone = !whole };
    }

    /// <summary>
    /// Puts the pieces of a chart in the order the format asks for, and takes away or writes what it cannot do without: some programs write charts less strictly, and PowerPoint refuses a presentation with one of these
    /// (measured with two of 380 charts out of the workbooks of other programs).
    /// </summary>
    static void Mend(XElement space)
    {
        foreach (var element in space.DescendantsAndSelf().Where(e => e.Name.Namespace == C).ToList())
        {
            if (element.Name.LocalName == "ser")
            {
                element.Elements().Where(e => e.Name.LocalName is "cat" or "val" or "xVal" or "yVal" or "bubbleSize" && e.Name.Namespace == C && !e.HasElements).Remove();
                foreach (var name in new[] { "order", "idx" })
                {
                    if (element.Element(C + name) == null)
                        element.AddFirst(new XElement(C + name, new XAttribute("val", element.ElementsBeforeSelf(element.Name).Count())));
                }
            }
            var order = element.Name.LocalName switch
            {
                "chartSpace" => ChartXml.Space, "chart" => ChartXml.Body, "title" => ChartXml.Title, "legend" => ChartXml.Legend, "catAx" or "valAx" or "dateAx" or "serAx" => ChartXml.Axis, "scaling" => ChartXml.Scaling,
                "ser" => ChartXml.Series, "dPt" => ChartXml.Point, "dLbls" => ChartXml.Labels, "marker" when element.HasElements => ChartXml.Marker, var name when ChartXml.Groups.Contains(name) => ChartXml.Group, _ => null,
            };
            var pieces = element.Elements().ToList();
            var ranks = order == null ? [] : pieces.Select(p => Array.IndexOf(order, p.Name.LocalName)).ToList();
            if (ranks.Contains(-1) || ranks.Zip(ranks.Skip(1)).All(p => p.First <= p.Second))
                continue;
            element.Nodes().Remove();
            element.Add(pieces.Zip(ranks).OrderBy(p => p.Second).Select(p => p.First));
        }
    }

    /// <summary>Whether only the cells the chart shows go along with it, and nothing else of their workbook.</summary>
    bool alone;

    /// <summary>A workbook of the cells a chart names and no others, as values in their places; formulas that name them by a name of the workbook say their places then, and a chart of a pivot table is a plain one.</summary>
    byte[] Shown(XElement root)
    {
        const int Most = 1 << 18;
        var (made, first, written) = (Workbook.Create(), true, 0);
        root.Elements(C + "pivotSource").Remove();
        root.Descendants(C + "pivotFmts").Remove();
        foreach (var formula in root.Descendants().Where(e => e.Name.LocalName is "f" or "nf" && (e.Name.Namespace == C || e.Name.Namespace == Cx)).ToList())
        {
            var text = formula.Value.Trim().TrimStart('=');
            var said = ChartValues.SheetOf(text);
            if (!RangeRef.TryParse(said.Address, out _) && ChartValues.Named(Book, (said.Sheet == null ? null : Book.Sheet(said.Sheet)) ?? Chart.Sheet, said.Address) is { } named)
                formula.Value = text = named.TrimStart('=');
            foreach (var area in ChartValues.Split(text.Trim('(', ')')))
            {
                var (name, address) = ChartValues.SheetOf(area);
                if (!RangeRef.TryParse(address, out var range) || (name == null ? Chart.Sheet : Book.Sheet(name)) is not { } source)
                    continue;
                if (first || made.Sheet(source.Name) is not { } target)
                {
                    if (first)
                        made.RenameSheet(target = made.Sheets[0], source.Name);
                    else
                        target = made.AddSheet(source.Name);
                    first = false;
                }
                var used = source.UsedRange;
                for (var row = range.Row; row <= Math.Min(range.LastRow, used?.LastRow ?? -1); row++)
                {
                    if (source.IsRowHidden(row))
                        target.HideRows(row, row);
                    for (var column = range.Column; column <= Math.Min(range.LastColumn, used?.LastColumn ?? -1); column++)
                    {
                        if (source[row, column] is { IsEmpty: false } value && written++ < Most)
                        {
                            target[row, column] = value;
                            if (source.Style(row, column).NumberFormatCode is { Length: > 0 } format && !format.Equals("General", StringComparison.OrdinalIgnoreCase))
                                target.Format(new RangeRef(row, column, row, column), new Xlsx.Styles.FormatChange { NumberFormat = format });
                        }
                    }
                }
                for (var column = range.Column; column <= Math.Min(range.LastColumn, used?.LastColumn ?? -1); column++)
                {
                    if (source.IsColumnHidden(column))
                        target.HideColumns(column, column);
                }
            }
        }
        return made.ToArray(WorkbookFormat.OpenXml);
    }

    static XDocument Read(byte[] bytes)
    {
        try
        {
            using var stream = new MemoryStream(bytes, writable: false);
            var read = BoundedXml.Load(stream);
            return read.Root != null ? read : throw new InvalidDataException("The chart's part holds no chart.");
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException("The chart's part is damaged.", exception);
        }
    }

    static XElement? Holder(XElement root) => root.Descendants().FirstOrDefault(e => e.Name.LocalName == "externalData" && (e.Name.Namespace == C || e.Name.Namespace == Cx));

    static Relationship? WorkbookOf(XElement root, IReadOnlyList<Relationship> links) => (string?)Holder(root)?.Attribute(Ns.R + "id") is { } id ? links.FirstOrDefault(l => l.Id == id) : null;

    /// <summary>The sheet the chart's references name, the first of them that is there.</summary>
    static Worksheet SheetOf(Workbook book, XElement root)
    {
        foreach (var formula in root.Descendants().Where(e => e.Name.LocalName == "f" && (e.Name.Namespace == C || e.Name.Namespace == Cx)))
        {
            if (ExtendedNames.Resolve(book, formula.Value) is { } reference && ChartValues.SheetOf(ChartValues.Split(reference.Trim('(', ')'))[0]).Sheet is { } name && book.Sheet(name) is { HasCells: true } named)
                return named;
        }
        return book.Sheets.FirstOrDefault(s => s.HasCells) ?? throw new InvalidDataException("The chart's workbook has no sheet of cells.");
    }

    /// <summary>A workbook made of the values a chart keeps of cells that are not at hand.</summary>
    static Workbook Kept(XElement root)
    {
        const int Most = 1 << 16;
        var book = Workbook.Create();
        var (first, written) = (true, 0);
        foreach (var formula in root.Descendants().Where(e => e.Name.LocalName == "f").ToList())
        {
            var (name, address) = ChartValues.SheetOf(ChartValues.Split(formula.Value.Trim('(', ')'))[0]);
            if (!RangeRef.TryParse(address, out var range) || name?.Contains('[', StringComparison.Ordinal) == true)
                continue;
            if (name != null && book.Sheet(name) == null)
            {
                try
                {
                    if (first)
                        book.RenameSheet(book.Sheets[0], name);
                    else
                        book.AddSheet(name);
                    first = false;
                }
                catch (Exception exception) when (exception is ArgumentException or InvalidOperationException)
                {
                    continue;
                }
            }
            var sheet = name == null ? book.Sheets[0] : book.Sheet(name)!;
            if (formula.ElementsAfterSelf().FirstOrDefault() is { } alone && alone.Name == Cx + "v")
                sheet[range.Row, range.Column] = CellValue.From(alone.Value);
            var levels = formula.ElementsAfterSelf().SelectMany(c => c.DescendantsAndSelf()).Where(e => e.Elements().Any(p => p.Name.LocalName == "pt")).ToList();
            var down = range.Rows >= range.Columns || levels.Count > 1;
            for (var level = 0; level < levels.Count; level++)
            {
                foreach (var point in levels[level].Elements().Where(p => p.Name.LocalName == "pt"))
                {
                    // Of several levels the first is the innermost, which stands last.
                    if (!int.TryParse((string?)point.Attribute("idx"), out var index) || index < 0 || written++ > Most)
                        continue;
                    var (row, column) = down ? (range.Row + index, range.LastColumn - level) : (range.LastRow - level, range.Column + index);
                    if (row > range.LastRow || column > range.LastColumn || row < range.Row || column < range.Column)
                        continue;
                    var said = point.Elements().FirstOrDefault(e => e.Name.LocalName == "v")?.Value ?? point.Value;
                    sheet[row, column] = levels[level].Name.LocalName is "numCache" or "numLit" || levels[level].Parent?.Name.LocalName == "numDim"
                        ? double.TryParse(said, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var number) ? number : default(CellValue) : CellValue.From(said);
                }
            }
        }
        return book;
    }

    // ---- What changed

    /// <summary>Notes what the workbook holds before the change.</summary>
    void Note()
    {
        Book.History.Begin();
        before = Book.Take(null);
    }

    /// <summary>The parts that belong to the chart, not to the cells.</summary>
    static bool IsChart(string part) => part.StartsWith("/xl/charts/", StringComparison.OrdinalIgnoreCase) || part.StartsWith("/xl/drawings/", StringComparison.OrdinalIgnoreCase)
        || part.StartsWith("/xl/media/", StringComparison.OrdinalIgnoreCase) || part.Contains("/themeOverride", StringComparison.OrdinalIgnoreCase) || part.Contains("/_rels/", StringComparison.OrdinalIgnoreCase)
        || part == OpcPackage.ContentTypesPart;

    /// <summary>Whether anything of the workbook is other than it was: its cells and their formats, its names, sheets and tables; the chart itself does not count.</summary>
    bool CellsChanged()
    {
        if (before is not { } had || Book.Keep().Edited)
            return true;
        var now = Book.Take(had);
        static IEnumerable<(string, string)> Names(Workbook.State state) => state.Names.Where(n => !ExtendedNames.Is(n.Called)).Select(n => (n.Called, n.Text));
        return !ReferenceEquals(now.Rest, had.Rest) || !now.Sheets.AsSpan().SequenceEqual(had.Sheets) || !Names(now).SequenceEqual(Names(had))
            || now.Contents.Any(c => had.Contents.TryGetValue(c.Key, out var content) && !c.Value.Holds(content))
            || now.Package.Replaced.Any(p => !IsChart(p.Key) && !(had.Package.Replaced.TryGetValue(p.Key, out var bytes) && ReferenceEquals(bytes, p.Value)))
            || now.Package.Removed.Any(p => !IsChart(p) && !had.Package.Removed.Contains(p));
    }

    // ---- Back into the presentation

    /// <summary>Takes the chart back into the presentation, with its workbook where that changed; gives the chart's part, which is another where the chart became one of the newer kinds, or no longer is one.</summary>
    /// <param name="edit">The change under way.</param>
    /// <param name="chart">The part it came from; null for a new chart.</param>
    public string Store(PresentationDocument.Edit edit, string? chart)
    {
        var (mine, extended, cells) = (Chart.Part, Chart.Extended, CellsChanged());
        (IsExtended, Kind) = (extended, Chart.Kind);
        var document = new XDocument(Book.Parts.Read(mine));
        var root = document.Root!;
        // The chart keeps the values of its cells: nothing else shows them on a slide.
        if (extended)
        {
            // PowerPoint leaves out that the names of one row are read across, which Excel says (seen in a presentation it saved).
            foreach (var row in root.Descendants(Cx + "f").Where(f => f.Attribute("dir") == null && RangeRef.TryParse(ChartValues.SheetOf(f.Value).Address, out var said) && said.Rows == 1 && said.Columns > 1))
                row.SetAttributeValue("dir", "row");
            ExtendedValues.Points(root, Chart.Sheet);
            foreach (var formula in root.Descendants().Where(e => e.Name == Cx + "f" || e.Name == Cx + "nf"))
                formula.Value = ExtendedNames.Resolve(Book, formula.Value) ?? formula.Value;
        }
        if (cells)
            ChartCaches.Renew(document, Chart.Sheet);
        var links = Links(mine);
        var had = chart == null ? [] : edit.Relationships(chart);
        var place = source == null ? null : had.FirstOrDefault(l => l is { External: false, Type: PackageType } && l.Target.Equals(source, StringComparison.OrdinalIgnoreCase));
        var data = WorkbookOf(root, links);
        if (data == null && (cells || place != null))
        {
            Holder(root)?.Remove();
            data = new Relationship(SlideList.NextRelationshipId(links.Select(l => l.Id)), PackageType, "", true);
            links.Add(data);
            var said = new XElement(root.Name.Namespace + "externalData", new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName), new XAttribute(Ns.R + "id", data.Id));
            if (extended)
            {
                said.SetAttributeValue(Cx + "autoUpdate", "0");
                root.Element(Cx + "chartData")!.AddFirst(said);
            }
            else
            {
                said.Add(new XElement(C + "autoUpdate", new XAttribute("val", "0")));
                ChartXml.Put(root, said, ChartXml.Space);
            }
        }
        var shown = alone ? Shown(root) : null;
        var bytes = PackageParts.Bytes(document);
        var known = Known(mine);
        string part;
        if (chart != null && known != null && known.Equals(chart, StringComparison.OrdinalIgnoreCase))
        {
            part = chart;
            if (!Same(mine))
                edit.Replace(part, bytes);
        }
        else
            part = edit.Add(extended ? "/ppt/charts/chartEx1.xml" : "/ppt/charts/chart1.xml", extended ? ExtendedMarkup.ContentType : ChartMarkup.PartContent, bytes);
        var given = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { [mine] = part };
        // A workbook outside of the presentation stays linked until cells change.
        Relate(edit, part, links.Where(l => l.Id != data?.Id || !cells && l is { External: true } && l.Type != PackageType), given);
        // The workbook keeps its part, unless another chart has the same one.
        if (data != null && cells)
        {
            var workbook = shown ?? Emptied();
            var shared = place != null && edit.Document.IsShared(edit, place.Target, chart!);
            var into = place != null && !shared && edit.Exists(place.Target) ? place.Target : null;
            if (into != null)
                edit.Replace(into, workbook);
            else
                into = edit.Add("/ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", WorkbookContent, workbook);
            if (part != chart || place?.Target != into || place.Id != data.Id)
            {
                edit.Unrelate(part, data.Id);
                edit.RelateAs(part, data.Id, PackageType, into);
            }
        }
        else if (data != null && part != chart && place != null)
            edit.RelateAs(part, data.Id, PackageType, place.Target);
        return part;

        bool Same(string name) => chart != null && Book.Package.ReadBytes(name).AsSpan().SequenceEqual(edit.Bytes(chart)) && !cells;
    }

    /// <summary>The workbook without the chart, whose place is the slide.</summary>
    byte[] Emptied()
    {
        // The names by which charts of the newer kinds name cells on sheets are told in full on slides.
        var host = Book.Host;
        Book.Host = null;
        drawing.Delete();
        foreach (var name in Book.Names.Where(n => n.Sheet == null && ExtendedNames.Is(n.Name)).ToList())
            Book.Names.Remove(name.Name);
        var bytes = Book.ToArray(source == null ? WorkbookFormat.OpenXml : Book.Format);
        Book.Host = host;
        return bytes;
    }
}
