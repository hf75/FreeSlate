using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

// Pictures, films and sounds on slides (catalog: picture.basic, picture.crop, animation.media).
public sealed partial class SlideShape
{
    XElement? Blip => Element.Element(Ns.P + "blipFill")?.Element(Ns.A + "blip");

    /// <summary>The file of the picture the object shows, as it was put in; of a film or a sound the picture that stands for it while it does not play. Null for what shows none.</summary>
    public byte[]? Picture => Blip is { } blip && ((string?)blip.Descendants(Ns.Asvg + "svgBlip").FirstOrDefault()?.Attribute(Ns.R + "embed") ?? (string?)blip.Attribute(Ns.R + "embed")) is { } id ? deck.PartNamed(deck.PartOf(Slide), id) : null;

    /// <summary>How the picture shows: its brightness, its colors, how much is seen through it.</summary>
    /// <exception cref="InvalidOperationException">The object shows no picture.</exception>
    public PictureLook PictureLook => Blip != null ? new PictureLook(() => Blip, Change) : throw new InvalidOperationException("The object shows no picture.");

    /// <summary>The size of the picture itself in points, by its dots and their number to an inch; null for what shows none and where the file does not say.</summary>
    public (double Width, double Height)? OriginalSize => Picture is { } picture ? OdfPictures.Size(picture) : null;

    /// <summary>
    /// The part of the picture that shows: what is cut off at its sides as shares of its width and height, less than nothing for room left beside it. What is left stays where it is and as large as it is: the
    /// object gets smaller by what is cut off, turned and mirrored as it is.
    /// </summary>
    /// <exception cref="InvalidOperationException">The object shows no picture.</exception>
    public PictureCrop Crop
    {
        get
        {
            var cut = Element.Element(Ns.P + "blipFill")?.Element(Ns.A + "srcRect");
            double Side(string name) => Dml.Number(cut, name, 0) / 100000;
            return new PictureCrop(Side("l"), Side("t"), Side("r"), Side("b"));
        }
        set
        {
            if (Blip == null)
                throw new InvalidOperationException("Only a picture is cropped.");
            if (!(value.Wide is > 0.0001 and < 100 && value.High is > 0.0001 and < 100))
                throw new ArgumentOutOfRangeException(nameof(value), value, "Nothing would be left of the picture.");
            deck.Edited(edit =>
            {
                var (had, frame) = (Crop, Frame);
                var (wide, high) = (frame.Width / had.Wide, frame.Height / had.High);
                var (width, height) = (wide * value.Wide, high * value.High);
                // The middle of what is left, along the picture's own sides, which the slide sees mirrored and turned.
                var (across, down) = ((value.Left - had.Left) * wide + (width - frame.Width) / 2, (value.Top - had.Top) * high + (height - frame.Height) / 2);
                (across, down) = (frame.Across ? -across : across, frame.Down ? -down : down);
                var (sin, cos) = Math.SinCos(frame.Turn * Math.PI / 180);
                var (x, y) = (frame.X + frame.Width / 2 + across * cos - down * sin, frame.Y + frame.Height / 2 + across * sin + down * cos);
                Twins.ForEach(e => Cut(e, value));
                deck.PutFrame(Slide, Element, frame with { X = x - width / 2, Y = y - height / 2, Width = width, Height = height });
            });
        }
    }

    /// <summary>Writes the part of a picture that shows.</summary>
    internal static void Cut(XElement picture, PictureCrop crop)
    {
        if (picture.Element(Ns.P + "blipFill") is not { } fill)
            return;
        fill.Elements(Ns.A + "srcRect").Remove();
        var cut = new XElement(Ns.A + "srcRect");
        foreach (var (name, side) in new[] { ("l", crop.Left), ("t", crop.Top), ("r", crop.Right), ("b", crop.Bottom) })
        {
            if (Math.Round(side * 100000) != 0)
                cut.SetAttributeValue(name, Dml.Text(side * 100000));
        }
        if (cut.HasAttributes)
            fill.Element(Ns.A + "blip")!.AddAfterSelf(cut);
    }

    /// <summary>
    /// Shows a picture where the object is: another one in the frame of a picture, which it fills, cut at its middle where its proportions are others; or one in an empty placeholder, which becomes the picture:
    /// a place for pictures is filled by it, a place for anything holds it in its middle, as large as it is or as fits.
    /// </summary>
    /// <param name="picture">PNG, JPEG, GIF, BMP, TIFF, EMF, WMF or SVG.</param>
    /// <exception cref="InvalidOperationException">It is neither a picture nor an empty placeholder that takes one.</exception>
    public void SetPicture(byte[] picture)
    {
        ArgumentNullException.ThrowIfNull(picture);
        var size = OdfPictures.Size(picture) ?? throw new ArgumentException("The size of the picture cannot be read.", nameof(picture));
        deck.Edited(edit =>
        {
            var part = deck.PartOf(Slide);
            var frame = Frame;
            var filled = WordDocument.Filling(frame.Width, frame.Height, size.Width, size.Height);
            if (Blip != null)
            {
                foreach (var twin in Twins.Where(t => t.Element(Ns.P + "blipFill")?.Element(Ns.A + "blip") != null))
                {
                    var had = twin.Element(Ns.P + "blipFill")!.Element(Ns.A + "blip")!;
                    var made = PresentationDocument.Shown(edit, part, picture);
                    // What is done to the colors stays; what was made of the former picture's file goes.
                    made.Add(had.Elements().Where(e => e.Name.LocalName is not "extLst").Select(e => new XElement(e)));
                    if (made.Element(Ns.A + "extLst") is { } extensions)
                    {
                        extensions.Remove();
                        made.Add(extensions);
                    }
                    had.ReplaceWith(made);
                    Cut(twin, filled);
                }
                return;
            }
            if (Placeholder is not (PlaceholderKind.Picture or PlaceholderKind.Content or PlaceholderKind.ClipArt) || !string.IsNullOrEmpty(Text) || Element.Name.LocalName != "sp")
                throw new InvalidOperationException("A picture goes into the place of another, or into an empty placeholder for pictures or for anything.");
            var element = Element;
            var named = Named(element);
            var into = new XElement(Ns.P + "pic", new XElement(Ns.P + "nvPicPr", new XElement(named), new XElement(Ns.P + "cNvPicPr", new XElement(Ns.A + "picLocks", new XAttribute("noGrp", 1), new XAttribute("noChangeAspect", 1))),
                    new XElement(element.Elements().First().Element(Ns.P + "nvPr")!)),
                new XElement(Ns.P + "blipFill", PresentationDocument.Shown(edit, part, picture), new XElement(Ns.A + "stretch", new XElement(Ns.A + "fillRect"))),
                new XElement(element.Element(Ns.P + "spPr") ?? new XElement(Ns.P + "spPr")));
            var place = Placeholder;
            element.ReplaceWith(into);
            if (place == PlaceholderKind.Picture)
            {
                Cut(into, filled);
                return;
            }
            deck.PutFrame(Slide, into, Within(frame, size));
        });
    }

    /// <summary>Where a picture of a size in points stands in a place for anything. Measured: one of 225 by 150 points in its middle, one of 2250 by 1500 is made as high as the place.</summary>
    internal static ObjectFrame Within(ObjectFrame place, (double Width, double Height) size)
    {
        var scale = Math.Min(1, Math.Min(place.Width / Units.EmuPerPoint / size.Width, place.Height / Units.EmuPerPoint / size.Height));
        var (width, height) = (size.Width * scale * Units.EmuPerPoint, size.Height * scale * Units.EmuPerPoint);
        return new ObjectFrame(place.X + (place.Width - width) / 2, place.Y + (place.Height - height) / 2, width, height);
    }

    /// <summary>How a film or a sound plays.</summary>
    /// <exception cref="InvalidOperationException">The object plays nothing.</exception>
    public SlideMedia Media => Kind is SlideShapeKind.Video or SlideShapeKind.Audio ? new SlideMedia(this) : throw new InvalidOperationException("The object plays nothing.");
}
