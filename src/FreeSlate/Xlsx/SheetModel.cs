using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Models;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

/// <summary>
/// The 3D model an object on a sheet is (<see cref="SheetDrawing.Model3D"/>): its file, how it stands and how its camera
/// sees it. The picture that programs show which know no models is drawn anew with every change.
/// </summary>
public sealed class SheetModel
{
    readonly SheetDrawing drawing;

    internal SheetModel(SheetDrawing drawing) => this.drawing = drawing;

    /// <summary>The model's file, a binary glTF 2.0 file (.glb).</summary>
    public byte[] File => drawing.ModelFile;

    /// <summary>
    /// How the model stands. Turned, it gets a frame that shows all of it about the same middle; once its camera is moved
    /// the frame stays as it is and shows what the camera sees.
    /// </summary>
    public ModelPose Pose
    {
        get => drawing.Standing().Pose;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            drawing.Stand(m => m.Set(value));
        }
    }

    /// <summary>Puts the model and its camera back as they were when it was new, on request its size too.</summary>
    public void Reset(bool size = false) => drawing.Stand(m => m.Reset(size ? ModelMarkup.ExcelRoom : null));
}

public sealed partial class SheetDrawing
{
    XElement? ModelElement => Kept == null ? ObjectFrame.Model(Shape) : null;

    string? ModelPart => ModelElement?.Attribute(R + "embed")?.Value is { } id && Home.Workbook.Package.Relationship(part, id) is { External: false } link && Home.Workbook.Package.Exists(link.Target) ? link.Target : null;

    /// <summary>The 3D model of an object that is one; null for others.</summary>
    public SheetModel? Model3D => ModelPart != null ? new SheetModel(this) : null;

    internal byte[] ModelFile => Home.Workbook.Package.ReadBytes(ModelPart ?? throw new InvalidOperationException("The object is no 3D model."));

    internal StandingModel Standing()
    {
        var (width, height) = Extent;
        return StandingModel.Read(ModelFile, ModelElement!, width, height) ?? throw new InvalidOperationException("The file of the 3D model cannot be read.");
    }

    /// <summary>Has the model stand otherwise, in a frame of the size that goes with it, about the same middle.</summary>
    internal void Stand(Action<StandingModel> change)
    {
        var (stands, now, degrees) = (Standing(), Now, Rotation);
        change(stands);
        var (width, height) = stands.View.Frame;
        var (x, y) = (now.X + (now.Width - width) / 2, now.Y + (now.Height - height) / 2);
        // What would reach over the sheet's edge is cut there, and the model goes into what is left (measured).
        if (Home.Canvas == null && (x < 0 || y < 0) && width + Math.Min(0, x) >= 1 && height + Math.Min(0, y) >= 1)
        {
            (width, height, x, y) = (width + Math.Min(0, x), height + Math.Min(0, y), Math.Max(0, x), Math.Max(0, y));
            if (!stands.View.Window)
                stands.Size(width, height);
        }
        Change(() =>
        {
            Show(stands);
            if (((long)Math.Round(width), (long)Math.Round(height)) != (now.Width, now.Height))
                Lay((long)Math.Round(x), (long)Math.Round(y), (long)Math.Round(width), (long)Math.Round(height), degrees);
            ObjectFrame.Settle(Shape);
        });
    }

    /// <summary>Has the model go with a frame of another size: larger with it as a whole, or as large as it can be with all of it to see, as Excel does (measured).</summary>
    void Refit(double wide, double high, long width, long height)
    {
        if (ModelElement == null || (wide, high) == (width, height) || wide <= 0 || high <= 0 || width <= 0 || height <= 0 || ModelPart == null || StandingModel.Read(ModelFile, ModelElement, wide, high) is not { } stands)
            return;
        stands.Size(width, height);
        Show(stands);
        ObjectFrame.Settle(Shape);
    }

    void Show(StandingModel stands)
    {
        ModelMarkup.Set(ModelElement!, stands.View);
        var package = Home.Workbook.Package;
        var blips = new[] { Shape, DrawingInk.Older(Shape) }.OfType<XElement>().SelectMany(e => e.Descendants()).Where(e => e.Name.LocalName == "blip" && e.Attribute(R + "embed") != null).ToList();
        var (old, link) = (blips.Select(b => b.Attribute(R + "embed")!.Value).ToHashSet(), DrawingMarkup.AddPicture(package, part, stands.Picture()));
        foreach (var blip in blips)
            blip.SetAttributeValue(R + "embed", link);
        // The picture before goes where nothing else shows it.
        var root = DrawingAnchors.Whole(Anchor).AncestorsAndSelf().Last();
        foreach (var id in old.Where(id => id != link && !root.Descendants().Attributes().Any(a => a.Name.Namespace == R && a.Value == id)))
        {
            if (package.Relationship(part, id) is { External: false } had)
                SheetParts.Remove(package, part, had);
        }
    }
}
