using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    readonly record struct ReplayCost(long Operations, long Data, int Levels);

    // Parsing counts each mark once, but playback may enter the same soft mask
    // many times. Compute the cost of each shared subscene once and charge it
    // on every use. A pattern records its cell once regardless of tile count.
    ReplayCost ValidateScene(VectorCanvas scene)
    {
        const int maxLevels = 256;
        const long maxOperations = 8_000_000;
        const long maxData = 4L * PdfFile.Limit;
        var shared = new Dictionary<List<VectorMark>, ReplayCost>(ReferenceEqualityComparer.Instance);

        static void Scalar(double value)
        {
            // Matrix products can overflow even though the input tokens were
            // finite doubles. Native drawing receives single-precision values.
            if (!float.IsFinite((float)value)) throw new InvalidDataException("Non-finite PDF drawing value.");
        }

        static void Transform(Matrix m)
        {
            Scalar(m.A); Scalar(m.B); Scalar(m.C); Scalar(m.D); Scalar(m.E); Scalar(m.F);
        }

        // A single-point fill or clip expands at replay into four coordinate
        // pairs (up to 24 round-trip characters per number) and path syntax.
        static long PathCost(VectorGeometry shape) =>
            shape.Data.Length + 208L * (shape.PixelPoints?.Length ?? 0);

        ReplayCost Visit(List<VectorMark> marks, int depth, bool reusable = false)
        {
            if (depth >= maxLevels) throw new InvalidDataException("PDF scene nesting limit.");
            if (reusable)
            {
                if (shared.TryGetValue(marks, out var saved))
                {
                    if (saved.Levels == 0) throw new InvalidDataException("Recursive PDF scene.");
                    if (depth + saved.Levels > maxLevels) throw new InvalidDataException("PDF scene nesting limit.");
                    return saved;
                }
                shared.Add(marks, default); // in progress
            }

            long operations = marks.Count, data = 0;
            int levels = 1;
            void Include(ReplayCost child)
            {
                operations += child.Operations;
                data += child.Data;
                levels = Math.Max(levels, 1 + child.Levels);
            }

            foreach (var mark in marks)
            {
                switch (mark)
                {
                    case VectorGroup group:
                        if (group.Blend is "color-dodge" or "color-burn") scene.ModernBlendEndpoints = ModernBlends;
                        Scalar(group.Opacity);
                        if (group.Clip != null)
                            foreach (var shape in group.Clip)
                            {
                                Transform(shape.Transform);
                                operations++;
                                data += PathCost(shape);
                            }
                        var members = Visit(group.Children, depth + 1);
                        Include(members);
                        if (group.Backdrop != null)
                        {
                            // Colour with backdrop, alpha without it, then backdrop removal.
                            var backdrop = Visit(group.Backdrop, depth + 1, true);
                            Include(members);
                            Include(backdrop);
                            Include(backdrop);
                        }
                        if (group.Mask != null) Include(Visit(group.Mask, depth + 1, true));
                        break;
                    case VectorTile tile:
                        Transform(tile.Transform);
                        Scalar(tile.X); Scalar(tile.Y); Scalar(tile.Width); Scalar(tile.Height);
                        Scalar(tile.X + tile.Width); Scalar(tile.Y + tile.Height);
                        Scalar(tile.CellWidth ?? tile.Width); Scalar(tile.CellHeight ?? tile.Height);
                        var content = Visit(tile.Cell, depth + 1, true);
                        // A shared cell is painted for every overlapping
                        // placement within the period, also in nested tiles.
                        int copies = VectorTileGrid.Fit(tile, Matrix.Identity, false).Cells.Length;
                        Include(new ReplayCost((content.Operations+1)*copies, content.Data*copies, content.Levels));
                        break;
                    case VectorImage image:
                        Transform(image.Transform);
                        Scalar(image.Opacity);
                        data += image.Bytes.LongLength;
                        break;
                    case VectorPath path:
                        Transform(path.Shape.Transform);
                        // Both backends cache text outlines by path data.
                        if (path.Text == null) data += PathCost(path.Shape);
                        if (path.Stroke is { } pen)
                        {
                            Scalar(pen.Width); Scalar(pen.Miter); Scalar(pen.Offset);
                            foreach (double dash in pen.Dash) Scalar(dash);
                            data += pen.Dash.LongLength * sizeof(double);
                        }
                        if (path.Gradient is { } gradient)
                        {
                            foreach (double coordinate in gradient.Coordinates) Scalar(coordinate);
                            operations += gradient.Colors.Length;
                        }
                        break;
                    case VectorLink link:
                        Transform(link.Area.Transform);
                        data += link.Area.Data.Length + (long)link.Target.Length;
                        break;
                }
                if (operations > maxOperations || data > maxData)
                    throw new InvalidDataException("PDF scene replay limit.");
            }

            var cost = new ReplayCost(operations, data, levels);
            if (reusable) shared[marks] = cost;
            return cost;
        }

        Scalar(scene.Width); Scalar(scene.Height);
        return Visit(scene.Marks, 0);
    }
}
