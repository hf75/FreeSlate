using System.Text;
using FreeSlate.Mashup.Html;

namespace FreeSlate.Mashup;

/// <summary>Pages of the web as tables (<c>Html.Table</c>), as Excel's answers show it (questions/m/sources-html.txt).</summary>
static class HtmlSource
{
    public static void Add(LibraryBuilder to) =>
        to.Function("Html.Table", "(html as any, columnNameSelectorPairs as list, optional options as nullable [optional RowSelector = nullable text]) as table", Table);

    /// <summary>A column: its name, which elements fill it, and what is made of them.</summary>
    readonly record struct Pair(string Name, string Selector, MFunction? Made);

    static MValue Table(Call call)
    {
        var text = call[0] switch
        {
            MText given => given.Text,
            MBinary bytes => TextCode.Text(bytes.Bytes),
            var other => throw MException.NotOfType(other, MType.Text),
        };
        Pair[] pairs = [.. call.List(1).Values.Select(Read)];
        string? rowSelector = null;
        if (call[2] is MRecord options)
        {
            foreach (var name in options.Names)
            {
                if (name != "RowSelector" || options.Find(name) is not (MNull or MText))
                    throw MException.Expression("Html.Table has one option, RowSelector, which is a text.", MNull.Value);
                rowSelector = (options.Find(name) as MText)?.Text;
            }
        }
        var names = MKeys.Of([.. pairs.Select(p => p.Name)]);
        var layout = MTableType.Of(MRecordType.Of(names, [.. pairs.Select(p => p.Made == null ? MType.Text.Nullable : MType.Any)]));
        if (rowSelector == null && pairs.Length > 1)
            throw MException.Expression("Several columns need a RowSelector, which tells what belongs to one row.", MNull.Value);

        var page = new HtmlPage(text, call.Engine.Culture.Name.Split('-')[0]);
        var columns = Array.ConvertAll(pairs, p => Selected(page, p.Selector));
        var rows = new List<MRecord>();
        if (rowSelector == null)
        {
            // One column alone has a row for each of its elements.
            for (var i = 0; pairs.Length > 0 && i < page.Elements.Length; i++)
            {
                if (columns[0][i])
                    rows.Add(new MRecord(names, Cell(page.Elements[i], pairs[0].Made)));
            }
        }
        else
        {
            // A row reaches from its element to that of the next, wherever that stands, and a column takes the first there is
            // of its elements (measured: a caption beside its row belongs to it, a row within a row ends the outer one).
            var starts = Selected(page, rowSelector);
            for (var from = Array.IndexOf(starts, true); from >= 0;)
            {
                var next = Array.IndexOf(starts, true, from + 1);
                var count = (next < 0 ? starts.Length : next) - from;
                rows.Add(new MRecord(names, [.. pairs.Select((p, i) => Array.IndexOf(columns[i], true, from, count) is var at && at >= 0 ? Cell(page.Elements[at], p.Made) : MNull.Value)]));
                from = next;
            }
        }
        return MTable.Of(layout, rows).WithMetadata(new MRecord(("ShouldInferTableType", MNull.Value), ("FirstRowMayContainHeaders", MNull.Value)));

        static Pair Read(MValue pair)
        {
            if (pair is not MList list)
                throw MException.NotOfType(pair, MType.List);
            MValue[] parts = [.. list.Values.Take(3)];
            if (parts.Length < 2)
                throw MException.Expression("A column has a name and a selector.", pair);
            return new Pair(Text(parts[0]), Text(parts[1]), parts.Length < 3 ? null : parts[2] as MFunction ?? throw MException.NotOfType(parts[2], MType.Function));
        }

        static string Text(MValue value) => (value as MText ?? throw MException.NotOfType(value, MType.Text)).Text;
    }

    static bool[] Selected(HtmlPage page, string selector)
    {
        try
        {
            return HtmlSelector.Read(selector).Of(page);
        }
        catch (FormatException error)
        {
            throw MException.Expression(error.Message, MText.Of(selector));
        }
    }

    /// <summary>
    /// The text of an element without that of scripts and styles and without the white space around it, or what a function
    /// makes of the element: of its name, all of its text as it stands there and its attributes.
    /// </summary>
    static MValue Cell(HtmlElement element, MFunction? made)
    {
        if (made == null)
            return MText.Of(Shown(element).Trim());
        var attributes = new List<(string, MReference)>();
        foreach (var (name, value) in element.Attributes)
        {
            var known = element.Space == HtmlSpace.Html ? name : HtmlSelector.LocalName(name);
            if (!attributes.Exists(a => a.Item1 == known))
                attributes.Add((known, MText.Of(value)));
        }
        return made.Invoke(new MRecord(("TagName", MText.Of(element.Space == HtmlSpace.Html ? element.Name.ToUpperInvariant() : element.Name)), ("TextContent", MText.Of(element.Text)),
            ("Attributes", new MRecord(MKeys.Unique([.. attributes.Select(a => a.Item1)]), [.. attributes.Select(a => a.Item2)]))));
    }

    static string Shown(HtmlElement element)
    {
        var text = new StringBuilder();
        foreach (var node in element.All)
        {
            if (node is HtmlText part && part.Parent is not { Name: "script" or "style" })
                text.Append(part.Text);
        }
        return text.ToString();
    }
}
