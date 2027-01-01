using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// The look of one object given to others.
public sealed partial class SlideSteps
{
    void Painter()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[1].Part);
        SlideShape Of(string name) => At(deck, 1, name);
        var (title, list) = (deck.Objects(slide)[0].Name, deck.Objects(slide)[1].Name);
        (Of(title).Text, Of(list).Text) = ("Title", "One\nTwo\nThree");
        deck.Format(Of(list).Paragraphs[1], new ParagraphFormatting { ListLevel = 1 });
        void New(string name, string preset, double left, double top, string? text) => deck.AddShape(slide, preset, left, top, 150, 70, text).Name = name;
        New("From", "roundRect", 20, 300, "First\nOther");
        New("Plain", "rect", 190, 300, "One\nTwo words");
        New("Empty", "ellipse", 360, 300, null);
        deck.AddLine(slide, 530, 300, 680, 340).Name = "Line";
        deck.AddTextBox(slide, 530, 350, 150, 30, "A box").Name = "Box";
        deck.AddPicture(slide, Small, 700, 300, 60, 40).Name = "Picture";
        deck.AddPicture(slide, Small, 780, 300, 60, 40).Name = "Framed";
        deck.Together(() =>
        {
            var from = Of("From");
            (from.Look.Fill, from.Look.LineColor, from.Look.LineWidth, from.Look.LineDash) = (StyleColor.FromRgb(0xC00000), StyleColor.FromTheme(5), 4, LineDash.Dash);
            from.Look.Glow = new ShapeGlow(StyleColor.FromTheme(6), 8);
            (from.Room.Margins, from.Room.Anchor) = ((20, 4, 8, 4), TextAnchor.Top);
            deck.Format(from.Paragraphs[0], 0, 5, new TextFormatting { Bold = true, Size = 24, Font = "Georgia", Color = "FFFF00" });
            deck.Format(from.Paragraphs[0], new ParagraphFormatting { Alignment = "right", Before = 6 });
            deck.SetBullet(from.Paragraphs[0], SlideBullet.Of());
            deck.Format(Of("Plain").Paragraphs[1], 4, 5, new TextFormatting { Underline = "single" });
            deck.SetLink(Of("Plain").Paragraphs[0], 0, 3, SlideLink.Next);
            var framed = Of("Framed");
            (framed.Look.LineColor, framed.Look.LineWidth, framed.Preset) = (StyleColor.FromRgb(0x0000FF), 5, "ellipse");
            framed.PictureLook.Brightness = 0.7;
        });

        // What a shape looks like, its words and place among it, which stay.
        string Seen(PresentationDocument d, string name)
        {
            var shape = At(d, 1, name);
            string Written(int p) => d.FormatAt(p, 0) is var f && d.FormatOf(p) is var form ? $"{f.Font} {N(f.Size ?? 0)}{(f.Bold == true ? " bold" : "")}{(f.Underline != "none" ? " underlined" : "")} {f.Color} {form.Alignment} {N(form.Before ?? 0)} {d.BulletOf(p).Kind}" : "";
            return $"{shape.Preset} {Place(shape)} {(shape.Look.Filled ? Color(shape.Look.Fill) : "empty")} {Color(shape.Look.LineColor)} {N(shape.Look.LineWidth)} {shape.Look.LineDash} {N(shape.Look.Glow?.Radius ?? 0)}"
                + (shape.Text is { } text ? $" {N(shape.Room.Margins.Left)} {shape.Room.Anchor} '{text.Replace('\n', '/')}' {string.Join(" | ", shape.Paragraphs.Select(Written))}" : "");
        }
        const string Look = "C00000 theme 5 4 Dash 8", Letters = "Georgia 24 bold FFFF00 right 6 Sign", Linked = "Georgia 24 bold underlined 467886 right 6 Sign";
        Does("a look given to shapes, a line, a text box and a picture", deck, () => Of("From").CopyLookTo(Of("Plain"), Of("Empty"), Of("Line"), Of("Box"), Of("Picture")), d => string.Join("\n", new[] { "Plain", "Empty", "Line", "Box", "Picture" }.Select(n => Seen(d, n))),
            $"rect 190,300 150x70 {Look} 20 Top 'One/Two words' {Linked} | {Letters}\nellipse 360,300 150x70 {Look} 20 Top '' {Letters}\nline 530,300 150x40 {Look}\nrect 530,350 150x29.08 {Look} 20 Top 'A box' {Letters}\nrect 700,300 60x40 {Look}");
        Is("the letters in the middle of a paragraph", "none", deck.FormatAt(Of("Plain").Paragraphs[1], 5).Underline);
        Is("a link stays", "NextSlide", Link(deck.LinkAt(Of("Plain").Paragraphs[0], 1), deck));
        foreach (var name in new[] { "Plain", "Empty", "Line", "Box", "Picture" })
        {
            Asks($"Slides[2].Shapes[\"{name}\"].Line.DashStyle", 4);
            Asks($"Slides[2].Shapes[\"{name}\"].Glow.Radius", 8);
        }
        Asks("""Slides[2].Shapes["Plain"].Fill.ForeColor.RGB""", 0x0000C0);
        Asks("""Slides[2].Shapes["Plain"].AutoShapeType""", 1);
        Asks("""Slides[2].Shapes["Plain"].TextFrame.TextRange.Paragraphs(2).Font.Name""", "Georgia");
        Asks("""Slides[2].Shapes["Plain"].TextFrame.TextRange.Paragraphs(2).Font.Underline""", 0);
        Asks("""Slides[2].Shapes["Plain"].TextFrame.TextRange.Paragraphs(2).ParagraphFormat.Bullet.Visible""", -1);
        Asks("""Slides[2].Shapes["Plain"].TextFrame.MarginLeft""", 20);
        Keep("painter", deck);

        // A list has looks for each level, a plain text one that leaves the signs of a list as they are.
        Does("the look of a list given to a shape", deck, () => Of(list).CopyLookTo(Of("Plain")), d => At(d, 1, "Plain") is var s ? $"{Color(s.Look.Fill)} {s.Look.Filled} {d.BulletOf(s.Paragraphs[1]).Kind} {N(d.FormatAt(s.Paragraphs[1], 0).Size ?? 0)} {s.Style}" : "", "none False Sign 28 0");
        deck.Undo();
        deck.Undo();
        Does("the look of a text box given to a list", deck, () => Of("Box").CopyLookTo(Of(list)), d => string.Join(' ', At(d, 1, list).Paragraphs.Select(p => d.BulletOf(p).Kind)), "Sign Sign Sign");
        deck.Undo();
        Does("the look of a picture given to another", deck, () => Of("Framed").CopyLookTo(Of("Picture")), d => Seen(d, "Picture") + " " + N(At(d, 1, "Picture").PictureLook.Brightness), "ellipse 700,300 60x40 empty 0000FF 5 Solid 0 0.7");
        Refused<InvalidOperationException>("the look of a picture given to a shape", () => Of("Framed").CopyLookTo(Of("Plain")));

        // Groups hand it on, tables take none, and another presentation gets the pictures of a fill.
        var group = deck.Group(slide, Of("Empty"), Of("Line"));
        group.Name = "Group";
        deck.AddTable(slide, 2, 2, 20, 400, 200, 60).Name = "Table";
        Of("From").Look.SetPicture(Small);
        Does("a look given to a group and a table", deck, () => Of("From").CopyLookTo(Of("Group"), Of("Table")), d => string.Join(' ', At(d, 1, "Group").Members.Select(m => $"{N(m.Look.LineWidth)} {m.Look.Picture?.Length ?? 0}")), $"4 {Small.Length} 4 {Small.Length}");
        Refused<InvalidOperationException>("the look of a group", () => Of("Group").CopyLookTo(Of("Plain")));
        using var other = PresentationDocument.New();
        var there = other.AddShape(other.Slides[0].Id, "rect", 20, 20, 100, 60, "There");
        Does("a look given to a shape of another presentation", other, () => Of("From").CopyLookTo(there), d => d.Objects(d.Slides[0].Id)[^1] is var s ? $"{s.Look.Picture?.Length ?? 0} {N(s.Look.LineWidth)} {d.FormatAt(s.Paragraphs[0], 0).Font} '{s.Text}'" : "", $"{Small.Length} 4 Georgia 'There'");
        Asks("Slides[1].Shapes[3].Fill.Type", 6);
        Asks("Slides[1].Shapes[3].TextFrame.TextRange.Font.Name", "Georgia");
        Keep("painter-other", other);
    }
}
