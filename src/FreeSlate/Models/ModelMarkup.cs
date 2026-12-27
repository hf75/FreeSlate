using System.Globalization;
using System.Numerics;
using System.Xml.Linq;

namespace FreeSlate.Models;

/// <summary>The markup of a model in a document (am3d:model3d), as Office writes it: the file, its frame, the camera, how the model stands, its picture, the viewport and the lights.</summary>
static class ModelMarkup
{
    static readonly XNamespace Am3d = Pptx.Model3D.Am3d;
    static readonly XNamespace A = Ns.A;
    static readonly XNamespace R = Ns.R;
    public const string Relationship = "http://schemas.microsoft.com/office/2017/06/relationships/model3d";
    public const string ContentType = "model/gltf.binary";

    /// <summary>The three lamps Office lights a model with that it takes in: their colors, strengths (candela) and places (EMU).</summary>
    public static readonly (Vector3 Color, double Strength, long X, long Y, long Z)[] Lamps =
    [
        (new(1, 0.75f, 0.5f), 9.765625, 21959998, 70920001, 16344003),
        (new(0.4f, 0.6f, 0.95f), 12.25, -37964106, 51130435, 57631972),
        (new(0.86837f, 0.727f, 1), 3.125, -37739122, 58056624, -34769649),
    ];

    /// <summary>The room a new model may fill in Word and in Excel, in EMU: 252 and 216 points.</summary>
    public const double WordRoom = 3_200_400, ExcelRoom = 2_743_200;

    static string Text(double value) => ((long)Math.Round(value)).ToString(CultureInfo.InvariantCulture);
    static string Emu(float meters) => Text(meters * ModelView.EmuPerMeter);

    static XElement Place(string name, Vector3 at, string prefix = "") =>
        new(Am3d + name, new XAttribute(prefix + "x", Emu(at.X)), new XAttribute(prefix + "y", Emu(at.Y)), new XAttribute(prefix + "z", Emu(at.Z)));

    // A number as a share of a million, or of more where it would lose its figures.
    static XElement Ratio(string name, double value)
    {
        var whole = 1_000_000L;
        while (value != 0 && Math.Abs(value) * whole < 100_000 && whole < 1_000_000_000_000)
            whole *= 10;
        return new(Am3d + name, new XAttribute("n", Text(value * whole)), new XAttribute("d", whole));
    }

    static XElement Color(Vector3 color)
    {
        static string Share(float value) => Text(value * 100_000);
        return new(Am3d + "clr", new XElement(A + "scrgbClr", new XAttribute("r", Share(color.X)), new XAttribute("g", Share(color.Y)), new XAttribute("b", Share(color.Z))));
    }

    static XElement Camera(ModelView view) => new(Am3d + "camera", Place("pos", view.Eye), Place("up", view.Up, "d"), Place("lookAt", view.LookAt),
        view.Field > 0 ? new XElement(Am3d + "perspective", new XAttribute("fov", Text(view.Field * 60000))) : new XElement(Am3d + "orthographic", Ratio("sz", view.Share)));

    static XElement Standing(ModelView view)
    {
        static XAttribute? Turn(string name, double degrees) => Math.Round(degrees * 60000) is var angle && angle != 0 ? new(name, Text(angle)) : null;
        return new(Am3d + "trans", Ratio("meterPerModelUnit", view.Unit), Place("preTrans", view.Before, "d"),
            new XElement(Am3d + "scale", Ratio("sx", view.Scale.X), Ratio("sy", view.Scale.Y), Ratio("sz", view.Scale.Z)),
            new XElement(Am3d + "rot", Turn("ax", view.Turn.X), Turn("ay", view.Turn.Y), Turn("az", view.Turn.Z)), Place("postTrans", view.After, "d"));
    }

    static XElement Viewport(ModelView view) => view.Window ? new(Am3d + "winViewport") : new(Am3d + "objViewport", new XAttribute("viewportSz", Text(view.Viewport)));

    /// <summary>A model as Office inserts it: with its first animation running, if it has one, and with Office's lights.</summary>
    /// <param name="file">The relationship of the model file.</param>
    /// <param name="picture">The relationship of its picture.</param>
    /// <param name="length">How long the animation runs in milliseconds; null for a model that does not move.</param>
    public static XElement Element(ModelView view, string file, string picture, long? length = null)
    {
        var anim = Pptx.Model3D.A3dAnim;
        var name = new XAttribute(XNamespace.Xmlns + "a3danim", anim.NamespaceName);
        return new XElement(Am3d + "model3d", new XAttribute(XNamespace.Xmlns + "am3d", Am3d.NamespaceName), new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", R.NamespaceName),
            new XAttribute(R + "embed", file),
            new XElement(Am3d + "spPr",
                Placed(view.Frame),
                new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))),
            Camera(view), Standing(view),
            new XElement(Am3d + "raster", new XAttribute("rName", "Office3DRenderer"), new XAttribute("rVer", "16.0.8326"), new XElement(Am3d + "blip", new XAttribute(R + "embed", picture))),
            length is { } time
                ? new XElement(Am3d + "extLst",
                    new XElement(A + "ext", new XAttribute("uri", "{9A65AA19-BECB-4387-8358-8AD5134E1D82}"),
                        new XElement(anim + "embedAnim", name, new XAttribute("animId", 0), new XElement(anim + "animPr", new XAttribute("length", time), new XAttribute("count", "indefinite")))),
                    new XElement(A + "ext", new XAttribute("uri", "{E9DE012E-A134-456F-84FE-255F9AAD75C6}"), new XElement(anim + "posterFrame", new XAttribute(name), new XAttribute("animId", 0))))
                : null,
            Viewport(view),
            new XElement(Am3d + "ambientLight", Color(new(0.5f)), Ratio("illuminance", 0.5)),
            Lamps.Select(l => new XElement(Am3d + "ptLight", new XAttribute("rad", 0), Color(l.Color), Ratio("intensity", l.Strength),
                new XElement(Am3d + "pos", new XAttribute("x", l.X), new XAttribute("y", l.Y), new XAttribute("z", l.Z)))));
    }

    static readonly string[] Locks = ["noGrp", "noRot", "noChangeAspect", "noMove", "noResize", "noEditPoints", "noAdjustHandles", "noChangeArrowheads", "noChangeShapeType", "noCrop"];

    static XElement Alternatives(XElement model, XElement picture)
    {
        XNamespace mc = Opc.MarkupCompatibility.Mc;
        return new(mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", mc.NamespaceName),
            new XElement(mc + "Choice", new XAttribute(XNamespace.Xmlns + "am3d", Am3d.NamespaceName), new XAttribute("Requires", "am3d"), model),
            new XElement(mc + "Fallback", picture));
    }

    static XElement Graphic(XNamespace uri, XElement content) => new(A + "graphic", new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XElement(A + "graphicData", new XAttribute("uri", uri.NamespaceName), content));

    /// <summary>The picture of a model, in the words of the document it stands in.</summary>
    static XElement Picture(XNamespace pic, XElement named, XElement place, string picture) => new(pic + "pic",
        new XElement(pic + "nvPicPr", new XElement(named), new XElement(pic + "cNvPicPr", new XElement(A + "picLocks", Locks.Select(l => new XAttribute(l, 1)))), pic == Ns.P ? new XElement(pic + "nvPr") : null),
        new XElement(pic + "blipFill", new XElement(A + "blip", new XAttribute(XNamespace.Xmlns + "r", R.NamespaceName), new XAttribute(R + "embed", picture)), new XElement(A + "stretch", new XElement(A + "fillRect"))),
        new XElement(pic + "spPr", new XElement(place), new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));

    static XElement Placed((double Width, double Height) frame, long x = 0, long y = 0) => new(A + "xfrm",
        new XElement(A + "off", new XAttribute("x", x), new XAttribute("y", y)), new XElement(A + "ext", new XAttribute("cx", Text(frame.Width)), new XAttribute("cy", Text(frame.Height))));

    /// <summary>A model in a line of a Word document's text: the model for programs that know them, and its picture for all others.</summary>
    /// <param name="length">How long its first animation runs in milliseconds; null for a model that does not move.</param>
    public static XElement InWord(int id, string name, ModelView view, string model, string picture, long? length)
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        XElement Inline(XElement graphic, XElement? locks) => new(w + "drawing", new XElement(wp + "inline", ((string[])["distT", "distB", "distL", "distR"]).Select(d => new XAttribute(d, 0)),
            new XElement(wp + "extent", new XAttribute("cx", Text(view.Frame.Width)), new XAttribute("cy", Text(view.Frame.Height))),
            new XElement(wp + "effectExtent", ((string[])["l", "t", "r", "b"]).Select(d => new XAttribute(d, 0))),
            new XElement(wp + "docPr", new XAttribute("id", id), new XAttribute("name", name)), new XElement(wp + "cNvGraphicFramePr", locks), graphic));
        return Alternatives(Inline(Graphic(Am3d, Element(view, model, picture, length)), null),
            Inline(Graphic(pic, Picture(pic, new XElement(pic + "cNvPr", new XAttribute("id", id), new XAttribute("name", name)), Placed(view.Frame), picture)),
                new XElement(A + "graphicFrameLocks", ((string[])["noGrp", "noDrilldown", "noSelect", "noChangeAspect", "noMove", "noResize"]).Select(l => new XAttribute(l, 1)))));
    }

    /// <summary>A model and the picture that stands for it, each as a drawing's graphic.</summary>
    public static (XElement Model, XElement Picture) Graphics(ModelView view, string model, string picture)
    {
        XNamespace pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        return (Graphic(Am3d, Element(view, model, picture)), Graphic(pic, Picture(pic, new XElement(pic + "cNvPr", new XAttribute("id", 0), new XAttribute("name", "")), Placed(view.Frame), picture)));
    }

    /// <summary>A model on a sheet: the model for programs that know them, and its picture for all others.</summary>
    public static XElement OnSheet(int id, string name, ModelView view, string model, string picture, long? length, long x, long y)
    {
        XNamespace xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        var named = new XElement(xdr + "cNvPr", new XAttribute("id", id), new XAttribute("name", name));
        return Alternatives(new XElement(xdr + "graphicFrame", new XAttribute("macro", ""),
                new XElement(xdr + "nvGraphicFramePr", named, new XElement(xdr + "cNvGraphicFramePr", new XElement(A + "graphicFrameLocks", new XAttribute("noChangeAspect", 1)))),
                new XElement(xdr + "xfrm", Placed((0, 0)).Elements()), Graphic(Am3d, Element(view, model, picture, length))),
            Picture(xdr, named, Placed(view.Frame, x, y), picture));
    }

    /// <summary>A model on a slide: the model for programs that know them, and its picture for all others.</summary>
    /// <param name="named">What names it (p:cNvPr).</param>
    /// <param name="place">Where it stands (a:xfrm).</param>
    public static XElement OnSlide(XElement named, XElement place, XElement model, string picture)
    {
        var p = Ns.P;
        return Alternatives(new XElement(p + "graphicFrame",
                new XElement(p + "nvGraphicFramePr", new XElement(named), new XElement(p + "cNvGraphicFramePr", new XElement(A + "graphicFrameLocks", new XAttribute("noChangeAspect", 1))), new XElement(p + "nvPr")),
                new XElement(p + "xfrm", place.Attributes(), place.Elements()), Graphic(Am3d, model)),
            Picture(p, named, place, picture));
    }

    /// <summary>Writes a view into the markup of a model that is there: its frame, the camera, how the model stands and the viewport; all else stays as it is.</summary>
    public static void Set(XElement model, ModelView view)
    {
        void Put(XElement element, params string[] after)
        {
            var old = model.Elements().Where(e => e.Name == element.Name || element.Name.LocalName is "objViewport" or "winViewport" && e.Name.LocalName is "objViewport" or "winViewport" && e.Name.Namespace == Am3d).ToList();
            if (old.Count > 0)
            {
                old[0].ReplaceWith(element);
                old.Skip(1).Remove();
            }
            else if (model.Elements().LastOrDefault(e => after.Contains(e.Name.LocalName)) is { } last)
                last.AddAfterSelf(element);
            else
                model.AddFirst(element);
        }
        if (model.Element(Am3d + "spPr")?.Element(A + "xfrm")?.Element(A + "ext") is { } ext)
        {
            ext.SetAttributeValue("cx", Text(view.Frame.Width));
            ext.SetAttributeValue("cy", Text(view.Frame.Height));
        }
        Put(Camera(view), "spPr");
        Put(Standing(view), "spPr", "camera");
        Put(Viewport(view), "spPr", "camera", "trans", "attrSrcUrl", "raster", "extLst");
    }

    /// <summary>How many points a picture of a frame has: two for each point of the page, as Office's.</summary>
    public static (int Width, int Height) Points((double Width, double Height) frame)
    {
        var scale = Math.Min(2 / 12700.0, 2400 / Math.Max(1, Math.Max(frame.Width, frame.Height)));
        return (Math.Max(1, (int)Math.Round(frame.Width * scale)), Math.Max(1, (int)Math.Round(frame.Height * scale)));
    }
}
