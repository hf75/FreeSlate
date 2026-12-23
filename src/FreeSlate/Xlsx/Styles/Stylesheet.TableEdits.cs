using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// The workbook's own styles for tables and pivot tables made, changed and deleted. Saving writes the entries of those that
// changed; their formats join the end of the list of differential formats.
public sealed partial class Stylesheet
{
    /// <summary>Whether the styles of tables are others than the part says.</summary>
    bool tableStylesChanged;

    /// <summary>The names of the styles that were deleted.</summary>
    readonly List<string> deletedTableStyles = [];

    /// <summary>Counts the changes of table styles: what was drawn with one is drawn anew.</summary>
    internal int TableLooks { get; private set; }

    sealed class TableStylesChange : Cells.Change
    {
        readonly Stylesheet styles;
        ((TableStyle Style, Stylesheet? Owner, (bool, bool, DifferentialFormat?[], int[], Dictionary<TableStylePart, XElement?>, bool) State)[] Styles, string[] Deleted, string? Table, string? Pivot, bool Changed) kept;

        public TableStylesChange(Stylesheet styles) => (this.styles, kept) = (styles, Take(styles));

        static ((TableStyle, Stylesheet?, (bool, bool, DifferentialFormat?[], int[], Dictionary<TableStylePart, XElement?>, bool))[], string[], string?, string?, bool) Take(Stylesheet styles) =>
            ([.. styles.tableStyles.Select(s => (s, s.Owner, s.State))], [.. styles.deletedTableStyles], styles.DefaultTableStyle, styles.DefaultPivotStyle, styles.tableStylesChanged);

        public override void Exchange()
        {
            var had = Take(styles);
            styles.tableStyles.ForEach(s => s.Owner = null);
            styles.tableStyles.Clear();
            foreach (var (style, owner, state) in kept.Styles)
            {
                (style.Owner, style.State) = (owner, state);
                styles.tableStyles.Add(style);
            }
            styles.deletedTableStyles.Clear();
            styles.deletedTableStyles.AddRange(kept.Deleted);
            (styles.DefaultTableStyle, styles.DefaultPivotStyle, styles.tableStylesChanged) = (kept.Table, kept.Pivot, kept.Changed);
            kept = had;
            styles.Version++;
            styles.TableLooks++;
        }
    }

    /// <summary>The styles of tables are about to change.</summary>
    internal void KeepTableStyles()
    {
        Journal?.Add(new TableStylesChange(this));
        tableStylesChanged = true;
        Version++;
        TableLooks++;
    }

    bool IsSlicerStyle(string name) => slicerStyles.Concat(timelineStyles).Any(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    internal TableStyle AddTableStyle(string name, TableStyle? from)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Length > 255)
            throw new ArgumentException("A style's name has no more than 255 characters.", nameof(name));
        if (TableStyle(name) != null || SlicerStyle(name) != null || TimelineStyle(name) != null)
            throw new InvalidOperationException($"The workbook has a style {name} already.");
        KeepTableStyles();
        // Without a pattern a style for tables, as Excel's dialog makes one.
        var style = new TableStyle(name) { Owner = this, Changed = true }.Offered(from?.ForTables ?? true, from?.ForPivotTables ?? false);
        for (var p = (TableStylePart)0; from != null && (int)p < Styles.TableStyle.PartCount; p++)
        {
            if (from[p] is { } format)
                Set(style, p, DifferentialMarkup(Changes(format, this)));
            style.ReadStripeSize(p, from.StripeSize(p));
        }
        tableStyles.Add(style);
        return style;
    }

    void Set(TableStyle style, TableStylePart part, XElement? markup) => (style[part], style.Edited[part], style.Changed) = (markup == null ? null : ReadDifferential(markup), markup, true);

    internal void Format(TableStyle style, TableStylePart part, FormatChange? look)
    {
        if (look == null ? style[part] == null : look.Parts == FormatParts.None)
            return;
        KeepTableStyles();
        Set(style, part, look == null ? null : DifferentialMarkup(style[part] is { } before ? After(Changes(before, this), look) : look));
    }

    /// <summary>Deletes a style; where it was the one of new tables or pivot tables, that is Excel's again (measured).</summary>
    internal void RemoveTableStyle(TableStyle style)
    {
        KeepTableStyles();
        tableStyles.Remove(style);
        deletedTableStyles.Add(style.Name);
        style.Owner = null;
        if (string.Equals(style.Name, DefaultTableStyle, StringComparison.OrdinalIgnoreCase))
            DefaultTableStyle = Styles.TableStyle.Usual;
        if (string.Equals(style.Name, DefaultPivotStyle, StringComparison.OrdinalIgnoreCase))
            DefaultPivotStyle = Styles.TableStyle.UsualPivot;
    }

    internal void SetDefaultTableStyle(string name, bool pivot)
    {
        if (name == (pivot ? DefaultPivotStyle ?? Styles.TableStyle.UsualPivot : DefaultTableStyle ?? Styles.TableStyle.Usual))
            return;
        KeepTableStyles();
        if (pivot)
            DefaultPivotStyle = name;
        else
            DefaultTableStyle = name;
    }

    /// <summary>The styles part with the styles of tables as they are now: the entries of those that changed, their formats at the end of the list of differential ones.</summary>
    byte[] WithTableStyles(byte[] part)
    {
        using var stream = new MemoryStream(part, false);
        var document = XDocument.Load(stream);
        var root = document.Root!;
        var main = root.Name.Namespace;
        XElement List(string name, params string[] before)
        {
            if (Child(root, name) is { } known)
                return known;
            var made = new XElement(main + name, new XAttribute("count", "0"));
            if (root.Elements().FirstOrDefault(e => before.Contains(e.Name.LocalName)) is { } next)
                next.AddBeforeSelf(made);
            else
                root.Add(made);
            return made;
        }

        static string Text(int number) => number.ToString(CultureInfo.InvariantCulture);
        var tables = List("tableStyles", "colors", "extLst");
        var formats = List("dxfs", "tableStyles");
        bool Called(XElement element, string name) => string.Equals((string?)element.Attribute("name"), name, StringComparison.OrdinalIgnoreCase);
        tables.Elements().Where(e => deletedTableStyles.Exists(name => Called(e, name))).ToList().ForEach(e => e.Remove());
        foreach (var style in tableStyles.Where(s => s.Changed))
        {
            var entry = tables.Elements().FirstOrDefault(e => Called(e, style.Name));
            if (entry == null)
            {
                entry = new XElement(main + "tableStyle", new XAttribute("name", style.Name));
                if (tables.Elements().FirstOrDefault(e => string.Compare((string?)e.Attribute("name"), style.Name, StringComparison.OrdinalIgnoreCase) > 0) is { } next)
                    next.AddBeforeSelf(entry);
                else
                    tables.Add(entry);
            }
            entry.SetAttributeValue("pivot", style.ForPivotTables ? null : "0");
            entry.SetAttributeValue("table", style.ForTables ? null : "0");
            var known = new Dictionary<TableStylePart, XElement>();
            foreach (var element in entry.Elements().Where(e => e.Name.LocalName == "tableStyleElement").ToList())
            {
                if (Styles.TableStyle.PartOf((string?)element.Attribute("type")) is not { } of)
                    continue;
                known.TryAdd(of, element);
                element.Remove();
            }
            // The parts stand in Excel's order, a stripe also where it has a size alone.
            var written = new List<XElement>();
            for (var p = (TableStylePart)0; (int)p < Styles.TableStyle.PartCount; p++)
            {
                var number = known.GetValueOrDefault(p)?.Attribute("dxfId")?.Value;
                if (style.Edited.TryGetValue(p, out var markup))
                {
                    number = markup == null ? null : Text(formats.Elements().Count());
                    if (markup != null)
                        formats.Add(Into(markup, main));
                }
                var size = style.StripeSize(p);
                if (number != null || size > 1)
                    written.Add(new XElement(main + "tableStyleElement", new XAttribute("type", Styles.TableStyle.NameOf(p)), size > 1 ? new XAttribute("size", Text(size)) : null, number != null ? new XAttribute("dxfId", number) : null));
            }
            entry.AddFirst(written);
            entry.SetAttributeValue("count", Text(entry.Elements().Count()));
        }
        formats.SetAttributeValue("count", Text(formats.Elements().Count()));
        tables.SetAttributeValue("count", Text(tables.Elements().Count()));
        tables.SetAttributeValue("defaultTableStyle", DefaultTableStyle ?? Styles.TableStyle.Usual);
        tables.SetAttributeValue("defaultPivotStyle", DefaultPivotStyle ?? Styles.TableStyle.UsualPivot);
        return PackageParts.Bytes(document);
    }
}
