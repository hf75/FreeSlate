using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a hyperlink object stands for: a link of cells, or one of a drawing.</summary>
abstract class HyperlinkSource
{
    public abstract Workbook Book { get; }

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

    public abstract ValueTask PutTextAsync(string text);

    public abstract void Delete();

    /// <summary>What tells the link from others.</summary>
    public abstract object Identity { get; }
}

/// <summary>A hyperlink of cells, which goes where they go.</summary>
sealed class CellLink(RangeObject cells) : HyperlinkSource
{
    public override Workbook Book => cells.Book;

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

    public override ValueTask PutTextAsync(string text)
    {
        var (sheet, at) = (cells.Sheet, cells.Area.First);
        cells.Excel.CheckEditable(sheet, [new RangeRef(at)]);
        sheet.SetValue(at.Row, at.Column, text);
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
        t.Get("Name As String", o => o.source.Text);
        t.Get("Range As Range", o => o.source.Cells);
        t.Get("Shape As Shape", o => o.source.Shape);
        t.Get("Type As Long", o => o.source.Type);
        t.Property("EmailSubject As String", o => o.Subject, (o, value) => o.Subject = value.ToText());
        t.Method("Delete", o => o.source.Delete());
        t.Method("Follow([NewWindow], [AddHistory], [ExtraInfo], [Method], [HeaderInfo])", (o, a) =>
        {
            var (address, place, _) = o.source.Target;
            return o.Excel.FollowAsync(o.Book, address ?? "", place ?? "", a.Flag(0, false));
        });
        t.Refused("AddToFavorites", "the favorites of a browser are the user's own");
        t.Method("CreateNewDocument(Filename As String, EditNow As Boolean, Overwrite As Boolean)", (_, _) => throw ExcelErrors.NotDone("Hyperlink.CreateNewDocument is not done here"));
        t.Inherits(Shared);
    });

    readonly HyperlinkSource source = source;

    /// <summary>The subject a mail address names behind "subject=".</summary>
    string Subject
    {
        get => source.Target.Address is { } address && Mail(address, out var at, out var end) ? Uri.UnescapeDataString(address[at..end].Replace('+', ' ')) : "";
        set
        {
            var (address, place, tip) = source.Target;
            if (address?.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) != true)
                throw ExcelErrors.CannotSet("EmailSubject", "Hyperlink");
            var subject = Uri.EscapeDataString(value);
            source.Target = (Mail(address, out var at, out var end) ? address[..at] + subject + address[end..] : address + (address.Contains('?') ? "&" : "?") + "subject=" + subject, place, tip);
        }
    }

    /// <summary>Where the subject stands in a mail address.</summary>
    static bool Mail(string address, out int at, out int end)
    {
        at = address.IndexOf("subject=", StringComparison.OrdinalIgnoreCase);
        end = address.Length;
        if (!address.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) || at < 1 || address[at - 1] is not ('?' or '&'))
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
        t.Collection("Hyperlink", o => o.All.Count, (o, index) => ArgumentReading.Place(index, o.All.Count, i => o.At(i).Text) is >= 0 and var place ? new HyperlinkObject(o.At(place)) : throw ExcelErrors.OutOfRange());
        t.Method("Add(Anchor As Object, Address As String, [SubAddress], [ScreenTip], [TextToDisplay]) As Object", (o, a) => o.AddAsync(a));
        t.Method("Delete", o =>
        {
            foreach (var link in o.All.ToArray())
                o.Sheet.RemoveHyperlinks(link.Range);
        });
        t.Inherits(Shared);
    });

    /// <summary>The links: of a range those whose cells it has all of, and those that have all of its cells (measured: A1:A5 does not count the link of A2:B3, B3 alone does).</summary>
    IReadOnlyList<Hyperlink> All => cells == null ? Excel.LinksOf(Sheet) : [.. Excel.LinksOf(cells.Sheet).Where(l => cells.Areas.Any(a => a.Contains(l.Range) || l.Range.Contains(a)))];

    CellLink At(int place) => new(new RangeObject(Sheet, All[place].Range));

    /// <summary>
    /// Lets cells lead somewhere: those given, wherever the list is of (measured). The first cell shows the text where one is told, else the address unless it holds something; the cells look
    /// as the style Hyperlink says.
    /// </summary>
    async ValueTask<VbaValue> AddAsync(VbaArguments a)
    {
        if (a[0].AsObject is not RangeObject anchor)
            return await OnDrawing(a);
        var (there, area) = (anchor.Sheet, anchor.Area);
        if (anchor.HasSeveral)
            throw ExcelErrors.MethodFailed("Add", "Hyperlinks");
        Excel.CheckEditable(there, anchor.Areas);
        var (address, place, tip, text) = (a[1].ToText(), a.Text(2), a.Text(3), a.Text(4));
        if (text is { Length: > 0 })
            there.SetValue(area.Row, area.Column, text);
        there.SetHyperlink(area, address, text, place, tip);
        await Excel.Changed(there, area);
        return new HyperlinkObject(new CellLink(new RangeObject(there, area)));
    }

    /// <summary>A link of a drawing: its object knows how to give itself one.</summary>
    static ValueTask<VbaValue> OnDrawing(VbaArguments a) => throw (a[0].AsObject == null ? ExcelErrors.Mismatch() : ExcelErrors.NotDone("Hyperlinks.Add for a drawing is not done here"));

    public override VbaType Type => Described;

    public override object Identity => cells == null ? (OriginSheet, "Hyperlinks") : this;

    public override VbaObject? Parent => cells ?? base.Parent;
}
