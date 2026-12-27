using System.Globalization;
using System.Numerics;
using FreeSlate;
using FreeSlate.Models;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// 3D models in workbooks, documents and presentations: how large their frames are and how they follow the models' turns and
/// cameras, beside the numbers Excel, Word and PowerPoint told of the same models; and that files keep them.
/// </summary>
public sealed class ModelSteps : SmallSteps
{
    public override string Name => "models";

    /// <summary>A plain box as a model file.</summary>
    static byte[] Box(Vector3 low, Vector3 high)
    {
        var (points, normals, corners) = (new List<Vector3>(), new List<Vector3>(), new List<int>());
        foreach (var axis in Enumerable.Range(0, 3))
        {
            foreach (var side in new[] { 1, -1 })
            {
                Vector3 Along(int which, float length) => new(which == 0 ? length : 0, which == 1 ? length : 0, which == 2 ? length : 0);
                var (n, u, v) = (Along(axis, side), Along((axis + (side > 0 ? 1 : 2)) % 3, 1), Along((axis + (side > 0 ? 2 : 1)) % 3, 1));
                var (at, middle, half) = (points.Count, (low + high) / 2, (high - low) / 2);
                foreach (var (a, b) in new[] { (-1, -1), (1, -1), (1, 1), (-1, 1) })
                {
                    points.Add(middle + (n + u * a + v * b) * half);
                    normals.Add(n);
                }
                corners.AddRange([at, at + 1, at + 2, at, at + 2, at + 3]);
            }
        }
        var red = ModelFile.Material.Plain with { Color = new(0.8f, 0.1f, 0.1f, 1), Metallic = 0, Roughness = 0.6f };
        return ModelWriter.Write([new([.. points], [.. normals], null, null, null, null, [.. corners], red)]);
    }

    static string Told(double value) => (Math.Round(value * 50) / 50 + 0.0).ToString("0.0#", CultureInfo.InvariantCulture);

    static string Told(SheetDrawing drawing) => drawing.Model3D!.Pose is var p
        ? $"{Told(drawing.Width)}x{Told(drawing.Height)} at {Told(drawing.Left)},{Told(drawing.Top)} eye {Told(p.Camera.Z)} sees {Told(p.FieldOfView)} turned {Told(p.RotationX)},{Told(p.RotationY)},{Told(p.RotationZ)}{(p.AutoFit ? "" : " free")}" : "";

    public override void Run(string folder)
    {
        var box = Box(new(-1, -0.5f, -0.25f), new(1, 0.5f, 0.25f));
        OnSheets(box);
        TurnedFlat(box);
        Files(box);
        InDocuments(box);
        OnSlides(box);
        Alone(box);
    }

    /// <summary>Every wanted line is what Excel said of the same model after the same step.</summary>
    void OnSheets(byte[] box)
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        SheetDrawing drawing = null!;
        void See(string what, string wanted, Func<ModelPose, ModelPose>? change = null)
        {
            if (change != null)
                drawing.Model3D!.Pose = change(drawing.Model3D.Pose);
            Is(what, wanted, Told(drawing));
        }

        drawing = sheet.AddModel(box, 200, 150);
        Is("a model's kind", DrawingKind.Model3D, drawing.Kind);
        Is("a model's name", "3D Model 1", drawing.Name);
        See("a new model", "190.06x95.04 at 200.0,150.0 eye 1.5 sees 45.0 turned 0.0,0.0,0.0");
        See("its camera further away", "190.06x95.04 at 200.0,150.0 eye 3.0 sees 20.66 turned 0.0,0.0,0.0 free", p => p with { Camera = (0, 0, 3) });
        See("fitted again", "190.06x95.04 at 200.0,150.0 eye 1.5 sees 45.0 turned 0.0,0.0,0.0", p => p with { AutoFit = true });
        book.History.Begin("Turning");
        See("turned about x", "206.34x98.3 at 191.86,148.36 eye 1.5 sees 45.0 turned 30.0,0.0,0.0", p => p with { RotationX = 30 });
        Is("undone", true, book.History.Undo());
        drawing = sheet.Drawings[0];
        See("before the turn", "190.06x95.04 at 200.0,150.0 eye 1.5 sees 45.0 turned 0.0,0.0,0.0");

        drawing = sheet.AddModel(box, 200, 150);
        See("a free frame", "190.06x95.04 at 200.0,150.0 eye 1.5 sees 20.66 turned 0.0,0.0,0.0 free", p => p with { AutoFit = false });
        See("turned in it", "190.06x95.04 at 200.0,150.0 eye 1.5 sees 20.66 turned 0.0,40.0,0.0 free", p => p with { RotationY = 40 });
        See("further about its own axis", "190.06x95.04 at 200.0,150.0 eye 1.5 sees 20.66 turned 20.0,40.0,0.0 free", p => p.Turned('X', 20));
        drawing.Width = 100;
        See("narrower", "100.0x95.04 at 200.0,150.0 eye 1.5 sees 20.66 turned 20.0,40.0,0.0 free");
        drawing.Place(200, 150, 200, 190.06);
        See("larger", "200.0x190.06 at 200.0,150.0 eye 1.5 sees 20.66 turned 20.0,40.0,0.0 free");
        See("fitted with its turn", "233.94x146.28 at 183.04,171.88 eye 1.5 sees 45.0 turned 20.0,40.0,0.0", p => p with { AutoFit = true });
        drawing.Model3D!.Reset();
        See("put back", "221.0x110.5 at 189.5,189.78 eye 1.5 sees 45.0 turned 0.0,0.0,0.0");

        drawing = sheet.AddModel(box, 200, 150);
        drawing.Place(200, 150, 100, 50);
        See("small", "100.0x50.0 at 200.0,150.0 eye 1.5 sees 45.0 turned 0.0,0.0,0.0");
        See("small and turned", "108.56x51.72 at 195.72,149.14 eye 1.5 sees 45.0 turned 30.0,0.0,0.0", p => p with { RotationX = 30 });
        drawing.Width = 150;
        See("a frame with room", "150.0x51.72 at 195.72,149.14 eye 1.5 sees 45.0 turned 30.0,0.0,0.0");
        See("turned back", "100.0x50.0 at 220.72,150.0 eye 1.5 sees 45.0 turned 0.0,0.0,0.0", p => p with { RotationX = 0 });
        drawing.Model3D!.Reset(size: true);
        See("as large as a new one", "190.06x95.04 at 175.68,127.48 eye 1.5 sees 45.0 turned 0.0,0.0,0.0");
        See("looked at beside", "190.06x95.04 at 175.68,127.48 eye 1.5 sees 20.66 turned 0.0,0.0,0.0 free", p => p with { LookAt = (0.2, 0, 0) });
        See("a wider look", "190.06x95.04 at 175.68,127.48 eye 1.5 sees 30.0 turned 0.0,0.0,0.0 free", p => p with { FieldOfView = 30 });
        See("turned before it", "190.06x95.04 at 175.68,127.48 eye 1.5 sees 30.0 turned 45.0,0.0,0.0 free", p => p with { RotationX = 45 });
        drawing.Model3D!.Reset();
        See("put back at last", "190.06x95.04 at 175.68,127.48 eye 1.5 sees 45.0 turned 0.0,0.0,0.0");

        // Over the sheet's edge there is no room (Excel cuts the frame there and has the model go into what is left).
        var inside = sheet.AddModel(box, 100, 0, 100, 50);
        inside.Model3D!.Pose = inside.Model3D.Pose with { RotationX = 90 };
        drawing = sheet.AddModel(box, 0, 0, 100, 50);
        drawing.Model3D!.Pose = drawing.Model3D.Pose with { RotationX = 90 };
        Is("at the sheet's edge", $"0.0 to {Told(inside.Left + inside.Width - 100)}", $"{Told(drawing.Left)} to {Told(drawing.Left + drawing.Width)}");

        Refused<ArgumentException>("no model file", () => sheet.AddModel([1, 2, 3, 4], 0, 0));
        Refused<ArgumentException>("a field without end", () => drawing.Model3D.Pose = drawing.Model3D.Pose with { FieldOfView = 180 });
        Refused<ArgumentException>("a camera in what it looks at", () => drawing.Model3D.Pose = drawing.Model3D.Pose with { Camera = (0, 0, 0) });
        Is("the model's file", true, drawing.Model3D.File.AsSpan().SequenceEqual(box));
        var picture = sheet.AddShape("rect", 0, 0, 10, 10);
        Is("no model of a shape", null, picture.Model3D);
    }

    /// <summary>A model turned in the plane, mirrored and in a group: its frame and the picture for older programs say the same.</summary>
    void TurnedFlat(byte[] box)
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        var drawing = sheet.AddModel(box, 200, 150);
        drawing.Rotation = 30;
        drawing.Flip();
        Is("turned flat", (330.0, true, false), (drawing.Rotation, drawing.Flipped.Across, drawing.Flipped.Down));
        drawing.Model3D!.Pose = drawing.Model3D.Pose with { RotationX = 30 };
        Is("both turns", "206.34x98.3 at 191.86,148.36 eye 1.5 sees 45.0 turned 30.0,0.0,0.0", Told(drawing));
        Is("still turned flat", 330.0, drawing.Rotation);
        var second = sheet.AddModel(box, 20, 20, 60);
        second.Model3D!.Pose = second.Model3D.Pose with { RotationY = 45 };
        var group = sheet.Group([drawing, second]);
        Is("a group of models", (DrawingKind.Group, 2), (group.Kind, group.Members.Count));
        var member = group.Members[1].Model3D!;
        member.Pose = member.Pose with { RotationY = 50 };
        Is("turned in the group", 50.0, group.Members[1].Model3D!.Pose.RotationY);
        var again = Workbook.Open(book.ToArray()).Sheets[0].Drawings[0];
        Is("read again", "30 50", string.Join(' ', again.Members.Select(m => Told(m.Model3D!.Pose.RotationX + m.Model3D.Pose.RotationY).TrimEnd('0').TrimEnd('.'))));
        Is("flat turn read again", 330.0, again.Members[0].Rotation);
    }

    /// <summary>What the formats keep: the model itself in the new ones, its picture in those that know no models.</summary>
    void Files(byte[] box)
    {
        using var book = Workbook.Create("Data");
        var drawing = book.Sheets[0].AddModel(box, 50, 40, pose: ModelConverter.Pose(box) with { RotationX = 20, RotationY = 30 });
        var copy = drawing.CopyTo(book.Sheets[0], 300, 40);
        copy.Model3D!.Pose = copy.Model3D.Pose with { RotationY = 60 };
        Is("a copy goes its own way", (30.0, 60.0), (drawing.Model3D!.Pose.RotationY, copy.Model3D.Pose.RotationY));
        foreach (var (format, keeps) in new[] { (WorkbookFormat.OpenXml, true), (WorkbookFormat.Binary, true), (WorkbookFormat.Excel97, false), (WorkbookFormat.OpenDocument, false) })
        {
            using var again = Workbook.Open(book.ToArray(format));
            var kept = again.Sheets[0].Drawings;
            Is($"{format}: how many", 2, kept.Count);
            Is($"{format}: the models", keeps ? "30.0 60.0" : "pictures", keeps ? string.Join(' ', kept.Select(d => Told(d.Model3D?.Pose.RotationY ?? -1))) : kept.All(d => d.Kind == DrawingKind.Picture) ? "pictures" : "");
            Is($"{format}: what is shown", true, kept.All(d => d.Picture is { Length: > 1000 }));
        }
        var parts = book.Package.PartNames.Count(n => n.EndsWith(".glb", StringComparison.Ordinal));
        drawing.Delete();
        copy.Delete();
        Is("models of nobody stay out", true, parts >= 1 && !Workbook.Open(book.ToArray()).Package.PartNames.Any(n => n.EndsWith(".glb", StringComparison.Ordinal)));
    }

    void InDocuments(byte[] box)
    {
        using var document = WordDocument.New("Arial");
        var paragraph = document.Beginning!.Value;
        document.Insert(paragraph, 0, "A model: here.");
        document.InsertModel(paragraph, 9, box);
        string Now() => document.DrawingOf(paragraph, 9) is { } d && document.ModelOf(paragraph, 9) is { } p ? $"{Told(d.Width ?? 0)}x{Told(d.Height ?? 0)} turned {Told(p.RotationX)},{Told(p.RotationY)}" : "none";
        // Word has 252 points of room for a new one, Excel 216.
        Is("in a line", "221.74x110.86 turned 0.0,0.0", Now());
        document.SetModel(paragraph, 9, document.ModelOf(paragraph, 9)! with { RotationX = 30 });
        Is("turned in the line", "240.74x114.68 turned 30.0,0.0", Now());
        Is("undone in the line", true, document.Undo());
        Is("as it was", "221.74x110.86 turned 0.0,0.0", Now());
        document.SetModel(paragraph, 9, document.ModelOf(paragraph, 9)! with { RotationX = 30 });
        using var bytes = new MemoryStream();
        document.Save(bytes);
        using var again = WordDocument.Open(bytes.ToArray());
        Is("read again in the line", 30.0, again.ModelOf(again.Beginning!.Value, 9)?.RotationX ?? -1);
        document.ResetModel(paragraph, 9, size: true);
        Is("put back in the line", "221.74x110.86 turned 0.0,0.0", Now());
        Is("no model in the words", null, document.ModelOf(paragraph, 2));
    }

    void OnSlides(byte[] box)
    {
        using var deck = PresentationDocument.Open(Path.Combine(Repo.Root, "tests", "corpus", "pptx", "generated", "text-basic.pptx"));
        var slide = deck.Slides[0].Id;
        var model = deck.AddModel(slide, box);
        string Now() => deck.Shapes(slide).FirstOrDefault(s => s.Id == model) is { Place: { } place } && deck.ModelOf(slide, model) is { } p ? $"{Told(place.Width)}x{Told(place.Height)} turned {Told(p.RotationX)},{Told(p.RotationY)}" : "none";
        // A new one has four ninths of the slide's width.
        Is("on a slide", "375.42x187.72 turned 0.0,0.0", Now());
        deck.SetModel(slide, model, deck.ModelOf(slide, model)! with { RotationX = 30 });
        Is("turned on the slide", "407.6x194.18 turned 30.0,0.0", Now());
        deck.PlaceShape(slide, model, 40, 40, 200, 100);
        Is("placed on the slide", "200.0x100.0 turned 30.0,0.0", Now());
        deck.Undo();
        deck.Undo();
        Is("undone on the slide", "375.42x187.72 turned 0.0,0.0", Now());
        deck.Redo();
        using var bytes = new MemoryStream();
        deck.Save(bytes);
        using var again = PresentationDocument.Open(bytes.ToArray());
        Is("read again from the slide", 30.0, again.ModelOf(again.Slides[0].Id, model)?.RotationX ?? -1);
        Is("the file on the slide", true, again.ModelFileOf(again.Slides[0].Id, model)!.AsSpan().SequenceEqual(box));
        foreach (var other in deck.Shapes(slide).Where(s => s.Id != model))
            Is("no model of a text", null, deck.ModelOf(slide, other.Id));
    }

    void Alone(byte[] box)
    {
        var pose = ModelConverter.Pose(box);
        Is("a model's first camera", "1.5 45.0", $"{Told(pose.Camera.Z)} {Told(pose.FieldOfView)}");
        Is("turned about its own axes", "30.0,330.0,0.0", pose.Turned('Y', -30).Turned('X', 30) is var t ? $"{Told(t.RotationX)},{Told(t.RotationY)},{Told(t.RotationZ)}" : "");
        var (width, height, pixels) = FreeSlate.Metafiles.Png.Decode(ModelConverter.ToPng(box, 200, 100, pose with { RotationY = 30 }))!.Value;
        Is("a picture of a model", (200, 100), (width, height));
        var (middle, corner) = ((50 * 200 + 100) * 4, 0);
        Is("the box is in its middle", true, pixels[middle] > pixels[middle + 1] + 40 && pixels[middle + 3] == 255);
        Is("and nothing around it", 0, (int)pixels[corner + 3]);
        Refused<ArgumentException>("a picture without a size", () => ModelConverter.ToPng(box, 0, 10));
    }
}
