using System.Xml.Linq;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

/// <summary>When a film or a sound begins to play.</summary>
public enum MediaStart
{
    /// <summary>When it is clicked on.</summary>
    WhenClickedOn,
    /// <summary>With a click anywhere, in its place among the animations of the slide.</summary>
    OnClick,
    /// <summary>As soon as the slide shows.</summary>
    Automatically,
}

/// <summary>How a film or a sound on a slide plays (catalog: animation.media). Values and markup are those of PowerPoint's object model (PowerPoint 365).</summary>
public sealed partial class SlideMedia
{
    static readonly XNamespace P14 = SlideList.P14;
    const string Extension = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}";
    readonly SlideShape shape;
    readonly PresentationDocument deck;

    internal SlideMedia(SlideShape shape) => (this.shape, deck) = (shape, shape.Document);

    XElement Said => shape.Element.Elements().First().Element(Ns.P + "nvPr") ?? throw new InvalidOperationException("The object plays nothing.");

    /// <summary>What a film or sound of the file itself is and how it is cut (p14:media).</summary>
    XElement? Kept => Said.Element(Ns.P + "extLst")?.Elements(Ns.P + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Extension)?.Element(P14 + "media");

    XElement Slide => deck.RootOf(deck.PartOf(shape.Slide));

    /// <summary>The node that plays it; null where the slide has none.</summary>
    XElement? Node => SlideTiming.Media(Slide, shape.Id);

    /// <summary>Whether it is a film; else a sound.</summary>
    public bool IsVideo => shape.Kind == SlideShapeKind.Video;

    /// <summary>The file, where the presentation holds it; null for one that is only linked to.</summary>
    public byte[]? File => ((string?)Kept?.Attribute(Ns.R + "embed") ?? Said.Elements().Select(e => (string?)e.Attribute(Ns.R + "link")).FirstOrDefault(id => id != null)) is { } id ? deck.PartNamed(deck.PartOf(shape.Slide), id) : null;

    /// <summary>How long it lasts in seconds, uncut; null where the file does not say or is not there.</summary>
    public double? Length => File is { } file ? MediaFile.Read(file, IsVideo)?.Seconds : null;

    void Change(Action<XElement> change) => shape.Change(() =>
    {
        if (Node == null)
            new SlideTiming(Slide).Play(shape.Id, IsVideo, Length ?? 1);
        change(Node!);
    });

    static bool Flag(XElement? element, string name, bool usual) => (string?)element?.Attribute(name) is { } text ? text is "1" or "true" : usual;

    /// <summary>When it begins to play. One that begins by itself does so before all other animations of the slide, one that waits for a click anywhere after them.</summary>
    public MediaStart Start
    {
        get => SlideTiming.Playing(Slide, shape.Id) is not { } effect ? MediaStart.WhenClickedOn : SlideTiming.Start(effect) == "clickEffect" ? MediaStart.OnClick : MediaStart.Automatically;
        set
        {
            if (value != Start)
                shape.Change(() => new SlideTiming(Slide).Play(shape.Id, value switch { MediaStart.OnClick => "clickEffect", MediaStart.Automatically => "afterEffect", _ => null }, Length ?? 1));
        }
    }

    /// <summary>How loud it plays, from 0 to 1.</summary>
    public double Volume
    {
        get => Dml.Number(Node, "vol", 50000) / 100000;
        set
        {
            if (!(value is >= 0 and <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "The volume goes from 0 to 1.");
            Change(node => node.SetAttributeValue("vol", Dml.Text(value * 100000)));
        }
    }

    /// <summary>Whether it plays without a sound.</summary>
    public bool Muted { get => Flag(Node, "mute", false); set => Change(node => node.SetAttributeValue("mute", value ? "1" : null)); }

    /// <summary>Whether it begins again when it has ended, until it is stopped.</summary>
    public bool Loops
    {
        get => (string?)Node?.Element(Ns.P + "cTn")?.Attribute("repeatCount") == "indefinite";
        set => Change(node => node.Element(Ns.P + "cTn")!.SetAttributeValue("repeatCount", value ? "indefinite" : null));
    }

    /// <summary>Whether it stands at its beginning again when it has ended; else at its end.</summary>
    public bool Rewinds
    {
        get => (string?)Node?.Element(Ns.P + "cTn")?.Attribute("fill") == "remove";
        set => Change(node => node.Element(Ns.P + "cTn")!.SetAttributeValue("fill", value ? "remove" : "hold"));
    }

    /// <summary>Whether its picture is hidden while it does not play.</summary>
    public bool HiddenWhileStopped { get => !Flag(Node, "showWhenStopped", true); set => Change(node => node.SetAttributeValue("showWhenStopped", value ? "0" : null)); }

    /// <summary>How many slides it goes on playing over, counted from its own: 1 stops it with the slide, 999 plays it to the end of the show.</summary>
    public int Slides
    {
        get => (int)Dml.Number(Node, "numSld", 1);
        set
        {
            if (value is < 1 or > 999)
                throw new ArgumentOutOfRangeException(nameof(value), value, "It plays over 1 to 999 slides.");
            Change(node => node.SetAttributeValue("numSld", value == 1 ? null : value));
        }
    }

    /// <summary>Whether a film fills the screen while it plays.</summary>
    /// <exception cref="InvalidOperationException">It is a sound.</exception>
    public bool FullScreen
    {
        get => Flag(Node?.Parent, "fullScrn", false);
        set
        {
            if (!IsVideo)
                throw new InvalidOperationException("Only a film fills the screen.");
            Change(node => node.Parent!.SetAttributeValue("fullScrn", value ? "1" : null));
        }
    }

    double Time(string piece, string name) => Dml.Number(Kept?.Element(P14 + piece), name, 0) / 1000;

    void Time(string piece, string name, double seconds)
    {
        if (!(seconds is >= 0 and < 1e6))
            throw new ArgumentOutOfRangeException(nameof(seconds), seconds, "A time in seconds.");
        shape.Change(() =>
        {
            var media = Kept ?? throw new InvalidOperationException("Only a film or a sound the presentation holds itself is cut and faded.");
            var element = media.Element(P14 + piece);
            if (element == null)
            {
                element = new XElement(P14 + piece);
                // The order of the pieces: trim, fade, bookmarks.
                if (piece == "trim")
                    media.AddFirst(element);
                else if (media.Element(P14 + "trim") is { } trim)
                    trim.AddAfterSelf(element);
                else
                    media.AddFirst(element);
            }
            element.SetAttributeValue(name, Math.Round(seconds * 1000) == 0 ? null : Dml.Text(seconds * 1000));
            if (!element.HasAttributes)
                element.Remove();
        });
    }

    /// <summary>How many seconds are cut off its beginning.</summary>
    public double TrimStart { get => Time("trim", "st"); set => Time("trim", "st", value); }

    /// <summary>How many seconds are cut off its end.</summary>
    public double TrimEnd { get => Time("trim", "end"); set => Time("trim", "end", value); }

    /// <summary>Over how many seconds it fades in.</summary>
    public double FadeIn { get => Time("fade", "in"); set => Time("fade", "in", value); }

    /// <summary>Over how many seconds it fades out.</summary>
    public double FadeOut { get => Time("fade", "out"); set => Time("fade", "out", value); }

    /// <summary>The places in it that have a name, where an animation can begin, in seconds.</summary>
    public IReadOnlyList<(string Name, double Time)> Bookmarks => [.. (Kept?.Element(P14 + "bmkLst")?.Elements(P14 + "bmk") ?? []).Select(b => (b.Str("name") ?? "", Dml.Number(b, "time", 0) / 1000))];

    /// <summary>Gives a place in it a name.</summary>
    /// <exception cref="ArgumentException">There is one of that name.</exception>
    public void AddBookmark(string name, double time)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (!(time is >= 0 and < 1e6))
            throw new ArgumentOutOfRangeException(nameof(time), time, "A time in seconds.");
        if (Bookmarks.Any(b => b.Name == name))
            throw new ArgumentException($"There is a bookmark '{name}'.", nameof(name));
        shape.Change(() =>
        {
            var media = Kept ?? throw new InvalidOperationException("Only a film or a sound the presentation holds itself has bookmarks.");
            var list = media.Element(P14 + "bmkLst");
            if (list == null)
                media.Add(list = new XElement(P14 + "bmkLst"));
            var made = new XElement(P14 + "bmk", new XAttribute("name", name), new XAttribute("time", Dml.Text(time * 1000)));
            if (list.Elements(P14 + "bmk").FirstOrDefault(b => Dml.Number(b, "time", 0) > time * 1000) is { } later)
                later.AddBeforeSelf(made);
            else
                list.Add(made);
        });
    }

    /// <summary>Takes a bookmark away.</summary>
    public void RemoveBookmark(string name) => shape.Change(() =>
    {
        var found = Kept?.Element(P14 + "bmkLst")?.Elements(P14 + "bmk").FirstOrDefault(b => b.Str("name") == name) ?? throw new ArgumentException($"There is no bookmark '{name}'.", nameof(name));
        if (found.Parent!.Elements().Count() == 1)
            found.Parent.Remove();
        else
            found.Remove();
    });
}
