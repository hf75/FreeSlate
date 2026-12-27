using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Models;
using FreeSlate.Opc;

namespace FreeSlate;

/// <summary>
/// 3D models in a document's text (catalog: picture.model3d): put there, turned and seen from elsewhere as Word does it,
/// each with the picture of it that programs show which know no models, drawn anew with every change. They stand among the
/// text as pictures do (<see cref="Format(int, int, DrawingFormatting)"/>).
/// </summary>
public sealed partial class WordDocument
{
    static readonly XName ModelNoted = MarkupCompatibility.Annotation + "model3d";

    /// <summary>
    /// Puts a 3D model into the line at a place of a paragraph's text, one change.
    /// </summary>
    /// <param name="model">A binary glTF 2.0 file (.glb).</param>
    /// <param name="width">How wide its frame is in points; without it as Word makes it, or as goes with the height given.</param>
    /// <param name="pose">How it stands (see <see cref="ModelConverter.Pose"/>); without it seen from the front.</param>
    /// <exception cref="ArgumentException">The bytes are no model file, or have nothing to see.</exception>
    /// <exception cref="NotSupportedException">The place is within what the document computes or keeps; nothing changes.</exception>
    public void InsertModel(int paragraph, int offset, byte[] model, double? width = null, double? height = null, ModelPose? pose = null)
    {
        // Word's own size: the room a new model may fill is three and a half inches.
        var stands = StandingModel.New(model, ModelMarkup.WordRoom);
        if (pose != null)
            stands.Set(pose);
        if (width != null || height != null)
            stands.Size(width * Units.EmuPerPoint, height * Units.EmuPerPoint);
        var id = NewDrawingId();
        var made = ModelMarkup.InWord(id, $"3D Model {id.ToString(CultureInfo.InvariantCulture)}", stands.View, "{model}", "{picture}", stands.Length);
        InsertMarkup(paragraph, offset, "<w:r>" + made.ToString(SaveOptions.DisableFormatting) + "</w:r>",
        [
            new NewPart("model", "/word/media/model3d1.glb", ModelMarkup.ContentType, ModelMarkup.Relationship, model),
            new NewPart("picture", "/word/media/image1.png", "image/png", ImageRelationship, stands.Picture()),
        ]);
    }

    /// <summary>How the 3D model at a place of a paragraph's text stands; null where there is none.</summary>
    public ModelPose? ModelOf(int paragraph, int offset) => ModelAt(paragraph, offset)?.Stands.Pose;

    /// <summary>The file (.glb) of the 3D model at a place of a paragraph's text; null where there is none.</summary>
    public byte[]? ModelFileOf(int paragraph, int offset) => ModelAt(paragraph, offset)?.File;

    /// <summary>
    /// Has the 3D model at a place of a paragraph's text stand otherwise, one change. Turned, it gets a frame that shows all
    /// of it; once its camera is moved the frame stays as it is and shows what the camera sees.
    /// </summary>
    /// <exception cref="NotSupportedException">No 3D model stands at the place.</exception>
    public void SetModel(int paragraph, int offset, ModelPose pose) => Remodel(paragraph, offset, m => m.Set(pose));

    /// <summary>Puts the 3D model at a place and its camera back as they were when it was new, on request its size too.</summary>
    /// <exception cref="NotSupportedException">No 3D model stands at the place.</exception>
    public void ResetModel(int paragraph, int offset, bool size = false) => Remodel(paragraph, offset, m => m.Reset(size ? ModelMarkup.WordRoom : null));

    (byte[] File, StandingModel Stands, XElement Own)? ModelAt(int paragraph, int offset)
    {
        var (p, top) = Find(paragraph);
        return DrawingAt(p, offset) is { } own && ModelIn(own, PartOf(top)) is var (file, stands) ? (file, stands, own) : null;
    }

    (byte[] File, StandingModel Stands)? ModelIn(XElement own, string part)
    {
        if (own.Descendants(ModelNoted).Elements().FirstOrDefault() is not { } markup || markup.Attribute(Ns.R + "embed")?.Value is not { } id
            || package.Relationship(part, id) is not { External: false } link || !package.Exists(link.Target))
            return null;
        var file = package.ReadBytes(link.Target);
        var (width, height) = Drawings.Extent(own);
        return StandingModel.Read(file, markup, width * Units.EmuPerPoint, height * Units.EmuPerPoint) is { } stands ? (file, stands) : null;
    }

    void Remodel(int paragraph, int offset, Action<StandingModel> change)
    {
        if (ModelAt(paragraph, offset) is not var (_, stands, own))
            throw new NotSupportedException("No 3D model that can be read stands at that place.");
        var (p, top) = Find(paragraph);
        var (width, height) = stands.View.Frame;
        change(stands);
        var drawn = new XElement(own);
        // One that floats at a place of its own keeps its middle.
        foreach (var (name, by) in new[] { ("positionH", width - stands.View.Frame.Width), ("positionV", height - stands.View.Frame.Height) })
        {
            if (drawn.Element(drawn.Name.Namespace + name)?.Element(drawn.Name.Namespace + "posOffset") is { } place && long.TryParse(place.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var at))
                place.Value = (at + (long)Math.Round(by / 2)).ToString(CultureInfo.InvariantCulture);
        }
        var changes = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        Show(drawn, stands, top, changes);
        Change(top, top, (stretch, _) => TextEdits.Redraw(stretch, p, offset, drawn), changes: changes);
    }

    /// <summary>Has a drawing show a model as it stands now: in its frame's size, with its picture anew.</summary>
    void Show(XElement drawn, StandingModel stands, Block top, Dictionary<string, byte[]?> changes)
    {
        var (width, height) = ((long)Math.Round(stands.View.Frame.Width), (long)Math.Round(stands.View.Frame.Height));
        var id = Added("{picture}", [new NewPart("picture", "/word/media/image1.png", "image/png", ImageRelationship, stands.Picture())], changes, PartOf(top));
        foreach (var size in drawn.Elements(drawn.Name.Namespace + "extent").Concat(drawn.Descendants().Where(e => e.Name.LocalName == "spPr" && e.Name.Namespace != Pptx.Model3D.Am3d).Elements(A + "xfrm").Elements(A + "ext")))
        {
            size.SetAttributeValue("cx", width);
            size.SetAttributeValue("cy", height);
        }
        foreach (var blip in drawn.Descendants().Where(e => e.Name.LocalName is "blip" && e.Attribute(Ns.R + "embed") != null))
            blip.SetAttributeValue(Ns.R + "embed", id);
        ModelMarkup.Set(drawn.Descendants(ModelNoted).Elements().First(), stands.View);
    }
}
