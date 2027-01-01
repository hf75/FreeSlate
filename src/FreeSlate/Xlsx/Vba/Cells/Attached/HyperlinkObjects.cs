using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a hyperlink object stands for: a link of cells, or one of a drawing.</summary>
abstract class HyperlinkSource
{
    public abstract Workbook Book { get; }

    /// <summary>The sheet the link is on.</summary>
    public abstract Worksheet Sheet { get; }

    /// <summary>What the link belongs to: some cells, or a shape. The Parent of the object.</summary>
    public abstract VbaObject Owner { get; }

    /// <summary>The cells the link leads from; an error for a drawing's.</summary>
    public abstract RangeObject Cells { get; }

    /// <summary>The drawing the link leads from; an error for cells.</summary>
    public abstract VbaObject Shape { get; }

    /// <summary>msoHyperlinkRange or msoHyperlinkShape.</summary>
    public abstract int Type { get; }

    /// <summary>Where the link leads and what it tells.</summary>
    /// <exception cref="VbaException">Error 424: it was deleted.</exception>
    public abstract (string? Address, string? Place, string? Tip) Target { get; set; }

    /// <summary>What the link shows; empty where that is no text.</summary>
    public abstract string Text { get; }

    /// <summary>The name of the link: what it shows.</summary>
    public virtual string Name => Text;

    public abstract ValueTask PutTextAsync(string text);

    public abstract void Delete();

    /// <summary>What tells the link from others.</summary>
    public abstract object Identity { get; }
}

/// <summary>A hyperlink of cells, which goes where they go.</summary>
sealed class CellLink(RangeObject cells) : HyperlinkSource
{
    public override Workbook Book => cells.Book;

    public override Worksheet Sheet => cells.Sheet;

    public override VbaObject Owner => Cells;

    public override RangeObject Cells => cells;

    public override VbaObject Shape => throw ExcelErrors.Failed();

    public override int Type => 0;

    Hyperlink Own => cells.Excel.LinksOf(cells.Sheet).FirstOrDefault(l => l.Range == cells.Area) ?? throw ExcelErrors.Deleted();

    public override (string? Address, string? Place, string? Tip) Target
    {
        get => Own is var own ? (own.Address, own.Location, own.Tip) : default;
        set => cells.Sheet.ChangeHyperlink(Own, value.Address, value.Place, value.Tip);
    }

    /// <summary>The text of the first cell; of a number and of a formula's result none is told (measured).</summary>
    public override string Text
    {
        get
        {
            var (sheet, at) = (Own is var _ ? cells.Sheet : cells.Sheet, cells.Area.First);
            return sheet[at.Row, at.Column] is { Kind: ValueKind.Text } value ? value.Text : "";
        }
    }

    /// <summary>Has the first cell show a text, also in place of a formula; where the text is empty, what the link leads to (measured).</summary>
    public override ValueTask PutTextAsync(string text)
    {
        var (sheet, at, own) = (cells.Sheet, cells.Area.First, Own);
        cells.Excel.CheckEditable(sheet, [new RangeRef(at)]);
        sheet.SetValue(at.Row, at.Column, text.Length > 0 ? text : own.Address ?? own.Location ?? "");
        return cells.Excel.Changed(sheet, new RangeRef(at));
    }

    public override void Delete() => cells.Sheet.RemoveHyperlinks(Own.Range);

    public override object Identity => cells.Exists ? (cells.Sheet, "Hyperlink", cells.Area) : cells;
}

/// <summary>A hyperlink.</summary>
sealed class HyperlinkObject(HyperlinkSource source) : BookPart(source.Book)
{
    public static readonly VbaType Described = VbaType.Of<HyperlinkObject>("Hyperlink", t =>
    {
        t.Property("Address As String", o => o.source.Target.Address ?? "", (o, value) => o.source.Target = o.source.Target with { Address = value.ToText() });
        t.Property("SubAddress As String", o => o.source.Target.Place ?? "", (o, value) => o.source.Target = o.source.Target with { Place = value.ToText() });
        t.Property("ScreenTip As String", o => o.source.Target.Tip ?? "", (o, value) => o.source.Target = o.source.Target with { Tip = value.ToText() });
        t.Property("TextToDisplay As String", o => o.source.Text, (o, value) => o.source.PutTextAsync(value.ToText()));
        t.Get("Name As String", o => o.source.Name);
        t.Get("Range As Range", o => o.source.Cells);
        t.Get("Shape As Shape", o => o.source.Shape);
        t.Get("Type As Long", o => o.source.Type);
        t.Property("EmailSubject As String", o => o.Subject, (o, value) => o.Subject = value.ToText());
        t.Method("Delete", o => o.source.Delete());
        t.Method("Follow([NewWindow], [AddHistory], [ExtraInfo], [Method], [HeaderInfo])", (o, a) =>
            o.Excel.FollowAsync(o.source.Sheet, o, o.source.Target.Address ?? "", o.source.Target.Place ?? "", a.Flag(0, false)));
        t.Refused("AddToFavorites", "the favorites of a browser are the user's own");
        t.Method("CreateNewDocument(Filename As String, EditNow As Boolean, Overwrite As Boolean)", (_, _) => throw ExcelErrors.NotDone("Hyperlink.CreateNewDocument is not done here"));
        t.Inherits(Shared);
    });

    readonly HyperlinkSource source = source;

    /// <summary>The subject a mail address names behind "subject=", up to the next "&amp;". A text is put there as it is, and one with such a sign is read back without what follows it (measured).</summary>
    string Subject
    {
        get => Mail(Mailed, out var at, out var end) ? Uri.UnescapeDataString(Mailed[at..end].Replace('+', ' ')) : "";
        set
        {
            var address = Mailed;
            source.Target = source.Target with { Address = Mail(address, out var at, out var end) ? address[..at] + value + address[end..] : address + (address.Contains('?') ? "&" : "?") + "subject=" + value };
        }
    }

    /// <summary>The mail address the link leads to.</summary>
    /// <exception cref="VbaException">An error without a number of its own (0x80004005): it leads elsewhere (measured).</exception>
    string Mailed => source.Target.Address is { } address && address.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? address : throw new VbaException(unchecked((int)0x80004005), "The hyperlink leads to no mail address.");

    /// <summary>Where the subject stands in a mail address.</summary>
    static bool Mail(string address, out int at, out int end)
    {
        at = address.IndexOf("subject=", StringComparison.OrdinalIgnoreCase);
        end = address.Length;
        if (at < 1 || address[at - 1] is not ('?' or '&'))
            return false;
        at += "subject=".Length;
        end = address.IndexOf('&', at) is >= 0 and var next ? next : address.Length;
        return true;
    }

    public override VbaType Type => Described;

    public override object Identity => source.Identity;

    public override VbaObject? Parent => source.Owner;
}

/// <summary>The hyperlinks of a sheet, or those of some of its cells.</summary>
sealed class HyperlinksObject(Worksheet sheet, RangeObject? cells) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<HyperlinksObject>("Hyperlinks", t =>
    {
        // A text names none of them, not even one that is a number (measured).

        t.Collection("Hyperlink", o => o.All.Count, (o, index) => !index.IsText && index.ToInt32() is >= 1 and var number && o.All is var all && number <= all.Count ? new HyperlinkObject(all[number - 1]) : throw ExcelErrors.OutOfRange());
        t.Get("Count As Long", o => o.Cells is { HasSeveral: true } ? throw ExcelErrors.CannotGet("Count", "Hyperlinks") : o.All.Count);
        t.Method("Add(Anchor As Object, Address As String, [SubAddress], [ScreenTip], [TextToDisplay]) As Object", (o, a) => o.AddAsync(a));
        t.Method("Delete", o =>
        {
            if (o.Cells is { } cells)
                ExcelApplication.CheckFreed(cells.Sheet, SheetAllowances.InsertHyperlinks);
            foreach (var link in o.All)
                link.Delete();
        });
        t.Inherits(Shared);
    });

    RangeObject? Cells => cells;

    /// <summary>The links: of a range those whose cells it has all of, and those that have all of its cells (measured: A1:A5 does not count the link of A2:B3, B3 alone does).</summary>
    IReadOnlyList<HyperlinkSource> All => cells != null ? [.. Excel.LinksOf(cells.Sheet).Where(l => cells.Areas.Any(a => a.Contains(l.Range) || l.Range.Contains(a))).Select(At)]
        : [.. Excel.LinksOf(Sheet).Select(At), .. Sheet.DrawingsLeft.Where(d => d.Link != null).Select(d => new ShapeLink(new ShapeObject(d)))];

    CellLink At(Hyperlink link) => new(new RangeObject(Sheet, link.Range));

    /// <summary>
    /// Lets cells lead somewhere: those given, wherever the list is of, each area with a link of its own. The first cell shows the text where one is told and it holds no number and no formula,
    /// else the address unless it holds something (all measured); the cells look as the style Hyperlink says.
    /// </summary>
    async ValueTask<VbaValue> AddAsync(VbaArguments a)
    {
        if (a[0].AsObject is not RangeObject anchor)
            return OnDrawing(a);
        var (there, areas) = (anchor.Sheet, anchor.Areas);
        Excel.CheckEditable(there, areas);
        var (address, place, tip, text) = (a[1].ToText(), a.Text(2), a.Text(3), a.Text(4));
        foreach (var area in areas)
        {
            if (text is { Length: > 0 } && !there.HasFormula(area.Row, area.Column) && there[area.Row, area.Column].Kind is ValueKind.Empty or ValueKind.Text)
                there.SetValue(area.Row, area.Column, text);
            there.SetHyperlink(area, address, text, place, tip);
        }
        await Excel.Changed(there, [.. areas]);
        return new HyperlinkObject(new CellLink(new RangeObject(there, areas[0])));
    }

    /// <summary>A link of a shape, which shows its own text and none of the link's.</summary>
    static VbaValue OnDrawing(VbaArguments a) => a[0].AsObject switch
    {
        ShapeObject shape => ShapeLink.Give(shape, a[1].ToText(), a.Text(2), a.Text(3)),
        null => throw ExcelErrors.Mismatch(),
        _ => throw ExcelErrors.Failed(),
    };

    public override VbaType Type => Described;

    public override object Identity => cells == null ? (OriginSheet, "Hyperlinks") : this;
}
