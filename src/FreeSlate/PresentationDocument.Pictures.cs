using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Pptx;

namespace FreeSlate;

// Pictures, films and sounds put on slides (catalog: picture.basic, picture.svg, animation.media), as PowerPoint's object model puts them (PowerPoint 365).
public sealed partial class PresentationDocument
{
    /// <summary>
    /// Puts a picture on a slide, over all others. Without a size it is as large as it is by its dots and their number to an inch (96 where it says nothing), but no larger than the slide; given one side, the
    /// other keeps the proportions; without a place it stands in the middle. Into a placeholder it goes by <see cref="SlideShape.SetPicture"/>.
    /// </summary>
    /// <param name="slide">The slide's id.</param>
    /// <param name="picture">PNG, JPEG, GIF, BMP, TIFF, EMF, WMF, or SVG, which PowerPoint shows from 2016 on.</param>
    /// <exception cref="ArgumentException">The bytes are no picture a presentation takes.</exception>
    public SlideShape AddPicture(uint slide, byte[] picture, double? left = null, double? top = null, double? width = null, double? height = null)
    {
        ArgumentNullException.ThrowIfNull(picture);
        var size = OdfPictures.Size(picture) ?? throw new ArgumentException("The bytes are no picture a presentation takes: PNG, JPEG, GIF, BMP, TIFF, EMF, WMF or SVG.", nameof(picture));
        var box = Sized(size, left, top, width, height);
        return Added(slide, IsDrawn(picture) ? "Graphic" : "Picture", (edit, id, name) => Pictured(id, name, Shown(edit, PartOf(slide), picture), box));
    }

    static bool IsDrawn(byte[] picture) => OfficeParts.Kind(picture).Ending == "svg";

    /// <summary>Where something of a size of its own is put: made smaller where it is larger than the slide, in the slide's middle.</summary>
    (long X, long Y, long Width, long Height) Sized((double Width, double Height) size, double? left, double? top, double? width, double? height)
    {
        var (across, down) = (context.SlideWidth / Units.EmuPerPoint, context.SlideHeight / Units.EmuPerPoint);
        var scale = (width, height) switch
        {
            ({ } w, null) => w / size.Width,
            (null, { } h) => h / size.Height,
            _ => Math.Min(1, Math.Min(across / size.Width, down / size.Height)),
        };
        var (wide, high) = (width ?? size.Width * scale, height ?? size.Height * scale);
        return Box(left ?? (across - wide) / 2, top ?? (down - high) / 2, wide, high);
    }

    /// <summary>A picture's file as a slide names it (a:blip): a drawing (SVG) stands in the extension PowerPoint has for it.</summary>
    internal static XElement Shown(Edit edit, string part, byte[] picture) => IsDrawn(picture)
        ? new XElement(Ns.A + "blip", OdfPictures.Vector(edit.Relate(part, "image", edit.Medium(picture, ".svg", "image/svg+xml"))))
        : new XElement(Ns.A + "blip", new XAttribute(Ns.R + "embed", edit.Picture(part, picture)));

    static XElement Pictured(uint id, string name, XElement blip, (long X, long Y, long Width, long Height) box, XElement? click = null, params object[] plays) =>
        new(Ns.P + "pic",
            new XElement(Ns.P + "nvPicPr", new XElement(Ns.P + "cNvPr", new XAttribute("id", id), new XAttribute("name", name), click),
                new XElement(Ns.P + "cNvPicPr", new XElement(Ns.A + "picLocks", new XAttribute("noChangeAspect", 1))), new XElement(Ns.P + "nvPr", plays)),
            new XElement(Ns.P + "blipFill", blip, new XElement(Ns.A + "stretch", new XElement(Ns.A + "fillRect"))),
            new XElement(Ns.P + "spPr", new XElement(Ns.A + "xfrm", new XElement(Ns.A + "off", new XAttribute("x", box.X), new XAttribute("y", box.Y)), new XElement(Ns.A + "ext", new XAttribute("cx", box.Width), new XAttribute("cy", box.Height))),
                new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ns.A + "avLst"))));

    /// <summary>
    /// Puts a film on a slide, over all others; it plays when it is clicked on (<see cref="SlideShape.Media"/> says how, <see cref="SlideMedia.Start"/> when). Without a size it is as large as its pictures at 96
    /// dots to an inch, but no larger than the slide.
    /// </summary>
    /// <param name="video">MP4, MOV, WMV, AVI or MPEG; whether it can be played is up to PowerPoint and the player.</param>
    /// <param name="poster">The picture shown while it does not play; without one a dark screen with a triangle, since the engine decodes no films.</param>
    /// <exception cref="ArgumentException">The bytes are no film PowerPoint plays.</exception>
    public SlideShape AddVideo(uint slide, byte[] video, double? left = null, double? top = null, double? width = null, double? height = null, byte[]? poster = null)
    {
        ArgumentNullException.ThrowIfNull(video);
        if (MediaFile.Read(video, true) is not { IsVideo: true } file)
            throw new ArgumentException("The bytes are no film PowerPoint plays: MP4, MOV, WMV, AVI or MPEG.", nameof(video));
        var size = file is { Width: > 0, Height: > 0 } ? (file.Width * 0.75, file.Height * 0.75) : poster != null && OdfPictures.Size(poster) is { } shown ? shown : (480.0, 270.0);
        return Played(slide, video, file, Sized(size, left, top, width, height), poster ?? MediaPictures.Film(size.Item1, size.Item2));
    }

    /// <summary>Puts a sound on a slide, over all others: a loudspeaker of 48 by 48 points that plays when it is clicked on (<see cref="SlideShape.Media"/> says how, <see cref="SlideMedia.Start"/> when).</summary>
    /// <param name="audio">MP3, M4A, WAV, WMA, AIFF, AU or MIDI.</param>
    /// <param name="poster">The picture shown for it instead of the loudspeaker.</param>
    /// <exception cref="ArgumentException">The bytes are no sound PowerPoint plays.</exception>
    public SlideShape AddAudio(uint slide, byte[] audio, double? left = null, double? top = null, byte[]? poster = null)
    {
        ArgumentNullException.ThrowIfNull(audio);
        if (MediaFile.Read(audio, false) is not { IsVideo: false } file)
            throw new ArgumentException("The bytes are no sound PowerPoint plays: MP3, M4A, WAV, WMA, AIFF, AU or MIDI.", nameof(audio));
        return Played(slide, audio, file, Sized((48, 48), left, top, null, null), poster ?? MediaPictures.Sound());
    }

    SlideShape Played(uint slide, byte[] bytes, MediaFile file, (long X, long Y, long Width, long Height) box, byte[] poster) => Added(slide, file.IsVideo ? "Video" : "Audio", (edit, id, name) =>
    {
        var part = PartOf(slide);
        var medium = edit.Medium(bytes, file.Extension, file.ContentType, "media");
        XNamespace p14 = SlideList.P14;
        // Named twice, as PowerPoint does: for the versions before 2010 by what it is, for the others with how it is cut.
        var link = edit.Relate(part, file.IsVideo ? "video" : "audio", medium);
        var kept = edit.Relate(part, "http://schemas.microsoft.com/office/2007/relationships/media", medium);
        var click = new XElement(Ns.A + "hlinkClick", new XAttribute(Ns.R + "id", ""), new XAttribute("action", "ppaction://media"));
        var made = Pictured(id, name, Shown(edit, part, poster), box, click, new XElement(Ns.A + (file.IsVideo ? "videoFile" : "audioFile"), new XAttribute(Ns.R + "link", link)),
            new XElement(Ns.P + "extLst", new XElement(Ns.P + "ext", new XAttribute("uri", "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"), new XElement(p14 + "media", new XAttribute(XNamespace.Xmlns + "p14", p14.NamespaceName), new XAttribute(Ns.R + "embed", kept)))));
        new SlideTiming(edit.Root(part)).Play(id, file.IsVideo, file.Seconds ?? 1);
        return made;
    });
}
