using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Pptx;

namespace FreeSlate;

/// <summary>
/// The footer, the date and the number of a slide, as the Header and Footer dialog sets them (catalog: presentation.headerFooter). Each is a placeholder the slide has or has not; its place and look are its
/// layout's. For all slides ask each: foreach (var slide in deck.Slides) deck.Footers(slide).ShowsNumber = true.
/// </summary>
public sealed class SlideFooters
{
    readonly PresentationDocument deck;
    readonly uint slide;

    internal SlideFooters(PresentationDocument deck, uint slide) => (this.deck, this.slide) = (deck, slide);

    /// <summary>The text of the footer; null where the slide shows none, and given null it goes.</summary>
    /// <exception cref="InvalidOperationException">The slide's layout has no place for a footer.</exception>
    public string? Footer
    {
        get => deck.FooterOf(slide, "ftr") is { } shape ? SlideWords.Read(shape.Element(Ns.P + "txBody")) : null;
        set => deck.SetFooter(slide, "ftr", value == null ? null : body => SlideWords.WriteBody(body, value));
    }

    /// <summary>Whether the slide shows its number.</summary>
    /// <exception cref="InvalidOperationException">The slide's layout has no place for a number.</exception>
    public bool ShowsNumber
    {
        get => deck.FooterOf(slide, "sldNum") != null;
        set
        {
            if (value != ShowsNumber)
                deck.SetFooter(slide, "sldNum", !value ? null : body => deck.WriteField(body, "slidenum", deck.NumberOf(slide)));
        }
    }

    /// <summary>The date as the slide shows it; null where it shows none. A text given to it stays as it is given, null takes the date away; one that shows the day of the show is set by <see cref="DateFormat"/>.</summary>
    /// <exception cref="InvalidOperationException">The slide's layout has no place for a date.</exception>
    public string? Date
    {
        get => deck.FooterOf(slide, "dt") is { } shape ? SlideWords.Read(shape.Element(Ns.P + "txBody")) : null;
        set => deck.SetFooter(slide, "dt", value == null ? null : body => SlideWords.WriteBody(body, value));
    }

    /// <summary>
    /// How the date is written that shows the day the slides are shown on: 1 to 13 as PowerPoint's list has them (1 the short date, 2 the long one with the day of the week, 4 the day with the month's name,
    /// 8 date and time, 10 the time …); null for a date that stays, and where there is none.
    /// </summary>
    /// <exception cref="InvalidOperationException">The slide's layout has no place for a date.</exception>
    public int? DateFormat
    {
        get => deck.FooterOf(slide, "dt")?.Descendants(Ns.A + "fld").FirstOrDefault().Str("type") is { } type && type.StartsWith("datetime", StringComparison.Ordinal)
            ? int.TryParse(type["datetime".Length..], NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 1 : null;
        set
        {
            if (value is not (null or >= 1 and <= 13))
                throw new ArgumentOutOfRangeException(nameof(value), value, "Dates are written in the ways 1 to 13.");
            if (value is not { } format)
            {
                // What it showed stays.
                if (DateFormat != null)
                    Date = Date;
                return;
            }
            deck.SetFooter(slide, "dt", body => deck.WriteField(body, "datetime" + format.ToString(CultureInfo.InvariantCulture), null));
        }
    }
}

public sealed partial class PresentationDocument
{
    /// <summary>The footer, the date and the number of a slide.</summary>
    public SlideFooters Footers(uint slide)
    {
        _ = SlideOf(slide);
        return new SlideFooters(this, slide);
    }

    internal XElement? FooterOf(uint slide, string type) => PlacesOf(RootOf(PartOf(slide))).FirstOrDefault(p => Placeholders.Type(p.Ph) == type).Shape;

    internal string NumberOf(uint slide) => (At(slide).Number).ToString(CultureInfo.InvariantCulture);

    /// <summary>The language of a slide's texts, as the first of its letters or its layout's say it.</summary>
    string LanguageOf(uint slide)
    {
        var at = At(slide);
        return new[] { RootOf(PartOf(slide)), at.Layout?.Root, at.Master?.Root }.SelectMany(r => r?.Descendants().Where(e => e.Name.LocalName is "rPr" or "endParaRPr") ?? []).Select(e => (string?)e.Attribute("lang")).FirstOrDefault(l => !string.IsNullOrEmpty(l)) ?? "en-US";
    }

    /// <summary>Has a text be one field: the number of the slide or the date. What it reads now is written with it, as it is for programs that do not reckon it anew.</summary>
    internal void WriteField(XElement body, string type, string? reads)
    {
        SlideWords.WriteBody(body, "x");
        var run = body.Element(Ns.A + "p")!.Element(Ns.A + "r")!;
        var field = new XElement(Ns.A + "fld", new XAttribute("id", NewId()), new XAttribute("type", type), run.Element(Ns.A + "rPr"), new XElement(Ns.A + "t", reads ?? ""));
        if (reads == null)
            field.Element(Ns.A + "t")!.Value = TextRenderer.DateText(field);
        run.ReplaceWith(field);
    }

    /// <summary>Gives a slide the placeholder of its layout for a footer, a date or a number and has it written; takes it away where nothing is to be written.</summary>
    internal void SetFooter(uint slide, string type, Action<XElement>? write) => Edited(edit =>
    {
        var root = edit.Root(PartOf(slide));
        var shape = FooterOf(slide, type);
        if (write == null)
        {
            if (shape != null)
                Take(edit, slide, shape);
            return;
        }
        if (shape == null)
        {
            var places = At(slide).Layout is { } layout ? PlacesOf(layout.Root) : [];
            if (places.FirstOrDefault(p => Placeholders.Type(p.Ph) == type).Shape is not { } place)
                throw new InvalidOperationException($"The slide's layout has no place for {type switch { "ftr" => "a footer", "dt" => "a date", _ => "a number" }}.");
            shape = EmptyPlace(place, NextId(root));
            shape.Descendants(Ns.A + "endParaRPr").First().SetAttributeValue("lang", LanguageOf(slide));
            Lay(root, shape);
        }
        write(shape.Element(Ns.P + "txBody") ?? throw new InvalidOperationException("The placeholder holds no text."));
    });
}
