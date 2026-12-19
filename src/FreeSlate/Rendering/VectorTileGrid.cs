using FreeSlate.Html;

namespace FreeSlate.Rendering;

/// <summary>One replay period and the placements of the original cell that
/// intersect it. The PDF matrix stays unchanged in the retained scene.</summary>
internal readonly record struct VectorTileGrid(Matrix Transform, Matrix[] Cells)
{
    // ISO 32000, 8.7.3.1. Steps are vectors, so a scalar rounding of the
    // untransformed lengths would be wrong on a rotated or sheared device.
    public static VectorTileGrid Fit(VectorTile tile, Matrix viewport, bool device)
    {
        double w = tile.Width, h = tile.Height, x = tile.X, y = tile.Y;
        double width = tile.CellWidth ?? w, height = tile.CellHeight ?? h;
        var grid = tile.Transform;
        var cell = Matrix.Identity;
        if (device && tile.TilingType is 1 or 3 && w > 0 && h > 0)
        {
            var m = viewport.Then(grid);
            double a = m.A*w, b = m.B*w, c = m.C*h, d = m.D*h;
            double area = a*d - b*c;
            if (area != 0 && double.IsFinite(area) && Det(viewport) != 0)
            {
                var fit = Snap(a, b, c, d, area);
                // Keep the first corner fixed, including for a displaced BBox.
                var snapped = new Matrix(fit.A/w, fit.B/w, fit.C/h, fit.D/h, 0, 0);
                snapped = snapped with
                {
                    E = m.E + (m.A-snapped.A)*x + (m.C-snapped.C)*y,
                    F = m.F + (m.B-snapped.B)*x + (m.D-snapped.D)*y
                };
                grid = viewport.Invert().Then(snapped);
                if (tile.TilingType == 1)
                {
                    // A cell may span many periods. Limit distortion over
                    // the actual painted BBox, not just over one step.
                    double ux = (snapped.A-m.A)*width, uy = (snapped.B-m.B)*width;
                    double vx = (snapped.C-m.C)*height, vy = (snapped.D-m.D)*height;
                    double worst = MaxCorner(ux, uy, vx, vy);
                    if (worst > 1)
                    {
                        double t = 1 / Math.Sqrt(worst);
                        var source = new Matrix(m.A + (snapped.A-m.A)*t, m.B + (snapped.B-m.B)*t,
                            m.C + (snapped.C-m.C)*t, m.D + (snapped.D-m.D)*t, 0, 0);
                        var inverse = new Matrix(fit.D*w, -fit.B*h, -fit.C*w, fit.A*h, 0, 0);
                        double det = Det(fit);
                        var relative = Matrix.Scale(1/det,1/det).Then(inverse).Then(source);
                        cell = Matrix.Translate(x,y).Then(relative).Then(Matrix.Translate(-x,-y));
                    }
                }
            }
        }

        // Type 2 uses exact fractional vectors. Consecutive raster samples
        // therefore differ by floor(step) or ceil(step), without phase drift.
        // If a corner crosses the period boundary, include the adjacent
        // copy even when the authored XStep/YStep were larger than BBox.
        (int First, int Last) Range(double u, double v, double step)
        {
            double lo = (Math.Min(0,u) + Math.Min(0,v)) / step;
            double hi = (Math.Max(0,u) + Math.Max(0,v)) / step;
            if (!(hi-lo <= 4096)) throw new InvalidDataException("PDF pattern overlap limit.");
            return (Math.Min(0, 1-(int)Math.Ceiling(hi-1e-10)), Math.Max(0, -(int)Math.Floor(lo+1e-10)));
        }
        var (left, right) = Range(cell.A*width,cell.C*height,w);
        var (bottom, top) = Range(cell.B*width,cell.D*height,h);
        int count = (right-left+1)*(top-bottom+1);
        if (count > 4096) throw new InvalidDataException("PDF pattern overlap limit.");
        var copies = new Matrix[count];
        int n = 0;
        for (int j = bottom; j <= top; j++)
        for (int i = left; i <= right; i++)
        {
            double dx = (tile.ReverseX ? right+left-i : i)*w;
            double dy = (tile.ReverseY ? top+bottom-j : j)*h;
            copies[n++] = Matrix.Translate(dx,dy).Then(cell);
        }
        return new(grid,copies);
    }

    static double Det(Matrix m) => m.A*m.D-m.B*m.C;
    static double MaxCorner(double a, double b, double c, double d) =>
        Math.Max(Math.Max(a*a+b*b, c*c+d*d), (a+c)*(a+c) + (b+d)*(b+d));

    // Rounding both vectors independently can collapse a narrow cell
    // or reverse its orientation. Search the adjacent lattice points.
    // Map a device clip to the grid, including overlapping copies and
    // either sign of the authored steps. Used for device pixel coverage
    // and when a non-isolated pattern needs the backdrop of each cell.
    public static IEnumerable<Matrix> Placements(VectorTile tile, VectorTileGrid grid, Matrix viewport,
        (double Left,double Top,double Width,double Height) clip, int cells)
    {
        if (clip.Width <= 0 || clip.Height <= 0 || !(tile.Width > 0 && tile.Height > 0)) yield break;
        var toDevice = viewport.Then(grid.Transform);
        if (toDevice.A*toDevice.D == toDevice.B*toDevice.C) yield break;
        var inverse = toDevice.Invert();
        var cell = grid.Cells[0];
        double w = tile.CellWidth ?? tile.Width, h = tile.CellHeight ?? tile.Height;
        // Project both the device clip and the cell's actual BBox onto each lattice axis.
        (long First, long Last) Axis(double a, double c, double e, double u, double v, double z, double step)
        {
            double x = e + a*clip.Left + c*clip.Top;
            double p = x + Math.Min(0,a*clip.Width) + Math.Min(0,c*clip.Height);
            double q = x + Math.Max(0,a*clip.Width) + Math.Max(0,c*clip.Height);
            double origin = z + u*tile.X + v*tile.Y;
            double lo = origin + Math.Min(0,u*w) + Math.Min(0,v*h);
            double hi = origin + Math.Max(0,u*w) + Math.Max(0,v*h);
            double start = Math.Floor((p-hi)/step), end = Math.Ceiling((q-lo)/step);
            if (!(start >= -1e12 && end <= 1e12 && end-start <= cells+1))
                throw new InvalidDataException("PDF pattern placement limit.");
            return ((long)start+1,(long)end-1);
        }
        var (left,right) = Axis(inverse.A,inverse.C,inverse.E,cell.A,cell.C,cell.E,tile.Width);
        var (bottom,top) = Axis(inverse.B,inverse.D,inverse.F,cell.B,cell.D,cell.F,tile.Height);
        long count = (right-left+1)*(top-bottom+1);
        if (count > cells) throw new InvalidDataException("PDF pattern placement limit.");
        for (long j = bottom; j <= top; j++)
        for (long i = left; i <= right; i++)
        {
            var dx = (tile.ReverseX ? right+left-i : i)*tile.Width;
            var dy = (tile.ReverseY ? top+bottom-j : j)*tile.Height;
            yield return grid.Transform.Then(Matrix.Translate(dx,dy)).Then(cell);
        }
    }

    static Matrix Snap(double a, double b, double c, double d, double area)
    {
        double best = double.PositiveInfinity;
        var choice = new Matrix(a,b,c,d,0,0);
        for (int i = -1; i <= 1; i++)
        for (int j = -1; j <= 1; j++)
        for (int k = -1; k <= 1; k++)
        for (int l = -1; l <= 1; l++)
        {
            double u = Math.Round(a)+i, v = Math.Round(b)+j, s = Math.Round(c)+k, t = Math.Round(d)+l;
            if ((u*t-v*s)*area <= 0) continue;
            double da = u-a, db = v-b, dc = s-c, dd = t-d;
            double corner = MaxCorner(da,db,dc,dd);
            double score = da*da+db*db+dc*dc+dd*dd + 4*Math.Max(0,corner-1);
            if (score >= best) continue;
            best = score;
            choice = new(u,v,s,t,0,0);
        }
        return choice;
    }
}
