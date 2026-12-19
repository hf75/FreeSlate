using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    static object[] MarkupVector(PdfPoint3 point) => [point.X, point.Y, point.Z];

    static byte[] MarkupString(string text, string edition, bool multiline = false)
    {
        if (string.IsNullOrWhiteSpace(text) || text.Length > (multiline ? 65536 : 4096) ||
            text.Any(c => char.IsControl(c) && !(multiline && c is '\r' or '\n' or '\t')))
            throw new ArgumentException("Expected bounded 3D comment text.");
        var data = PdfTextString.EncodeCore(text, PdfTextEncoding.Automatic, edition, null, multiline);
        if (edition != "2.0" && data.Length > 32767)
            throw new InvalidDataException("A PDF 1.7 comment exceeds the string size limit.");
        return data;
    }

    static void CheckMarkupGeometry(PdfArtworkMarkup edit)
    {
        var box = edit.Rectangle;
        double[] values = [box.Left, box.Bottom, box.Right, box.Top];
        double w = box.Right - box.Left, h = box.Top - box.Bottom;
        if (values.Any(v => !double.IsFinite(v) || Math.Abs(v) > 10_000_000) ||
            w is < 0 or > 1_000_000 || h is < 0 or > 1_000_000 ||
            !edit.Color.Finite || edit.Color != edit.Color.Rgb ||
            !double.IsFinite(edit.StrokeWidth) || edit.StrokeWidth is < .001 or > 10000 ||
            (edit.Kind is PdfArtworkMarkupKind.Line or PdfArtworkMarkupKind.Square or PdfArtworkMarkupKind.Circle
                && edit.StrokeWidth >= Math.Min(w, h)) ||
            ((w == 0 || h == 0) && edit.Kind != PdfArtworkMarkupKind.Projection))
            throw new ArgumentOutOfRangeException(nameof(edit), "Invalid 3D annotation geometry.");
        if (edit.Line is { } line)
        {
            bool Inside(double x, double y) => x >= box.Left && y >= box.Bottom && x <= box.Right && y <= box.Top;
            if (edit.Kind != PdfArtworkMarkupKind.Line ||
                !Inside(line.StartX, line.StartY) || !Inside(line.EndX, line.EndY) ||
                line.StartX == line.EndX && line.StartY == line.EndY)
                throw new ArgumentOutOfRangeException(nameof(edit), "Invalid 3D markup line.");
        }
        if ((edit.Anchor != null) != (edit.Kind == PdfArtworkMarkupKind.Projection))
            throw new ArgumentException("Only a projection comment requires a model anchor.", nameof(edit));
        if (edit.Anchor is { } anchor && (!anchor.Position.Finite || !anchor.TextPosition.Finite ||
            anchor.Position.Length > 1e15 || anchor.TextPosition.Length > 1e15 ||
            !double.IsFinite(anchor.TextSize) || anchor.TextSize is <= 0 or > 10000 ||
            (anchor.Columns == null) != (anchor.Rows == null) || anchor.Columns is <= 0 or > 100000 ||
            anchor.Rows is <= 0 or > 100000))
            throw new ArgumentOutOfRangeException(nameof(edit), "Invalid 3D comment anchor.");
    }

    static void SetMarkupAppearance(ObjectPlan plan, PdfArtworkMarkup edit, Dict note)
    {
        var box = edit.Rectangle;
        double w = box.Right - box.Left, h = box.Top - box.Bottom;
        note["Rect"] = new object[] { box.Left, box.Bottom, box.Right, box.Top };
        note["C"] = MarkupVector(edit.Color);
        if (w == 0 || h == 0)
        {
            // 12.5.6.24 forbids an appearance on a zero-area projection.
            // Its geometry and label remain part of the live 3D view.
            if (edit.Annotation != null) note["AP"] = null;
            return;
        }

        static string Number(double value) => value.ToString("0.########", CultureInfo.InvariantCulture);
        string color = $"{Number(edit.Color.X)} {Number(edit.Color.Y)} {Number(edit.Color.Z)}";
        var drawing = new StringBuilder("q ");
        if (edit.Kind is PdfArtworkMarkupKind.Text or PdfArtworkMarkupKind.Projection)
        {
            if (edit.Kind == PdfArtworkMarkupKind.Text) note["Name"] = "Note";
            // The note's full text is in Contents. The 3DC label has its
            // own camera-facing measurement text in the active model.
            drawing.Append(color).Append(" rg 0 0 0 RG 1 w 1 1 m 19 1 l 19 14 l 14 19 l 1 19 l h B ")
                .Append("1 1 1 rg 14 19 m 14 14 l 19 14 l h B ")
                .Append("4 13 m 11 13 l 4 9 m 16 9 l 4 5 m 13 5 l S ");
            w = h = 20;
        }
        else
        {
            double half = edit.StrokeWidth / 2;
            note["BS"] = new Dict { ["Type"] = "Border", ["W"] = edit.StrokeWidth, ["S"] = "S" };
            drawing.Append(color).Append(" RG ").Append(Number(edit.StrokeWidth)).Append(" w ");
            void Path(string op, params double[] numbers)
            {
                foreach (double value in numbers) drawing.Append(Number(value)).Append(' ');
                drawing.Append(op).Append(' ');
            }
            if (edit.Kind == PdfArtworkMarkupKind.Line)
            {
                var line = edit.Line ?? new(box.Left + half, box.Bottom + half, box.Right - half, box.Top - half);
                note["L"] = new object[] { line.StartX, line.StartY, line.EndX, line.EndY };
                Path("m", line.StartX - box.Left, line.StartY - box.Bottom);
                Path("l", line.EndX - box.Left, line.EndY - box.Bottom);
            }
            else if (edit.Kind == PdfArtworkMarkupKind.Square)
                Path("re", half, half, w - 2 * half, h - 2 * half);
            else
            {
                const double k = .5522847498307936;
                double x = w / 2, y = h / 2, dx = k * (x - half), dy = k * (y - half);
                Path("m", x, half);
                Path("c", x + dx, half, w - half, y - dy, w - half, y);
                Path("c", w - half, y + dy, x + dx, h - half, x, h - half);
                Path("c", x - dx, h - half, half, y + dy, half, y);
                Path("c", half, y - dy, x - dx, half, x, half);
                drawing.Append("h ");
            }
            drawing.Append("S ");
        }
        var normal = plan.Add(new Dict
        {
            ["Type"] = "XObject", ["Subtype"] = "Form", ["Resources"] = new Dict(),
            ["BBox"] = new object[] { 0, 0, w, h },
            Stream = Encoding.ASCII.GetBytes(drawing.Append("Q\n").ToString())
        });
        note["AP"] = new Dict { ["N"] = normal };
    }
}
