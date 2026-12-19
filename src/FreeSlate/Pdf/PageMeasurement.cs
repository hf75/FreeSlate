using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A measurement in the first (largest) declared unit, with the
/// complete display string built from the number format array.</summary>
public sealed record PdfScaledValue(double Value, string Unit, string Display);

/// <summary>ViewportIndex is zero-based in the VP array. Origins are default
/// user coordinates. Area describes the axis-aligned rectangle whose diagonal
/// is the measured segment. Angles are signed counterclockwise from positive X.
/// An absent result indicates missing units, incomparable axes or an undefined
/// value (vertical slope or direction of a zero-length segment).</summary>
public sealed record PdfPageMeasurement(int ViewportIndex, string Name, string Scale,
    double OriginX, double OriginY, int DirectionX, int DirectionY,
    PdfScaledValue StartX, PdfScaledValue StartY, PdfScaledValue EndX, PdfScaledValue EndY,
    PdfScaledValue DeltaX, PdfScaledValue DeltaY, PdfScaledValue? Distance,
    PdfScaledValue? Area, PdfScaledValue? Angle, PdfScaledValue? Slope);

public sealed record PdfPathMeasurement(int ViewportIndex,string Name,string Scale,
    int Vertices,bool Closed,PdfScaledValue? Distance,PdfScaledValue? Area);

public sealed partial class PdfDocument
{
    /// <summary>Measure a segment in default page user space (before the
    /// display transform). The last viewport containing the start point wins,
    /// even if it has no rectilinear measure. In that case return null.</summary>
    public PdfPageMeasurement? MeasurePage(int page, double x1, double y1, double x2, double y2)
    {
        CheckExtraction();
        if (!double.IsFinite(x1)) throw new ArgumentOutOfRangeException(nameof(x1));
        if (!double.IsFinite(y1)) throw new ArgumentOutOfRangeException(nameof(y1));
        if (!double.IsFinite(x2)) throw new ArgumentOutOfRangeException(nameof(x2));
        if (!double.IsFinite(y2)) throw new ArgumentOutOfRangeException(nameof(y2));
        if (RectilinearBasis(page,x1,y1) is not { } basis) return null;
        var (index,name,scale,origin,sx,sy,x,y,a,d,angle,slope,conversion)=basis;
        double dx = (x2-x1)*sx, dy = (y2-y1)*sy;
        var horizontal = x.Convert(dx);
        var vertical = y.Convert(dy);
        double u = horizontal.Value, v = vertical.Value * (conversion ?? 1);
        PdfScaledValue? length = null, area = null, direction = null;
        if (conversion != null)
        {
            length = d.Convert(double.Hypot(u,v));
            area = a.Convert(Math.Abs(u*v));
            if (u != 0 || v != 0) direction = angle?.Convert(Math.Atan2(v,u)*180/Math.PI);
        }
        // Unlike distance, angle and area, slope is meaningful with unlike
        // dimensions. Without CYX it is a rate expressed in Y per X.
        var gradient = u == 0 ? null : slope?.Convert(v/u);
        return new(index,name,scale,origin[0],origin[1],sx,sy,
            x.Convert((x1-origin[0])*sx),y.Convert((y1-origin[1])*sy),
            x.Convert((x2-origin[0])*sx),y.Convert((y2-origin[1])*sy),
            horizontal,vertical,length,area,direction,gradient);
    }

    sealed record MeasurementBasis(int Index,string Name,string Scale,double[] Origin,int SX,int SY,
        MeasurementFormats.Format X,MeasurementFormats.Format Y,MeasurementFormats.Format Area,
        MeasurementFormats.Format Distance,MeasurementFormats.Format? Angle,MeasurementFormats.Format? Slope,
        double? Conversion);

    MeasurementBasis? RectilinearBasis(int page,double x1,double y1)
    {
        var selected = MeasurementViewport(Page(page).Page,x1,y1);
        if (selected == null) return null;
        var (vp, index, box) = selected.Value;
        if (file.Dictionary(vp.Get("Measure")) is not { Stream:null } measure ||
            file.Resolve(measure.Get("Subtype")) is not (null or "RL")) return null;
        var units = new MeasurementFormats(file, measure);
        var x = units.Scale("X");
        var y = units.Optional("Y");
        var a = units.Scale("A");
        var d = units.Scale("D");
        var angle = units.Optional("T");
        var slope = units.Optional("S");
        double? conversion = y == null ? 1 : file.Resolve(measure.Get("CYX")) switch
        {
            double c => c,
            null => null,
            _ => throw new InvalidDataException("A measurement conversion factor must be numeric.")
        };
        y ??= x;
        int sx = box[2] >= box[0] ? 1 : -1;
        int sy = box[3] >= box[1] ? 1 : -1;
        var origin = file.Resolve(measure.Get("O")) == null ? box : MeasurementVector(measure.Get("O"),2);
        return new(index,units.Label(vp,"Name",""),units.Label(measure,"R"),origin,sx,sy,
            x,y,a,d,angle,slope,conversion);
    }

    /// <summary>Measure a polyline or polygon in default user coordinates.
    /// The first point selects a single viewport for every segment. Closed
    /// paths include the final edge and return the absolute signed area.
    /// Self-intersecting loops contribute according to their orientation.</summary>
    public PdfPathMeasurement? MeasurePath(int page,IReadOnlyList<(double X,double Y)> points,bool closed=false)
    {
        CheckExtraction();
        ArgumentNullException.ThrowIfNull(points);
        int count=points.Count;
        if (count<(closed ? 3 : 2) || count>100_000) throw new ArgumentOutOfRangeException(nameof(points));
        for (int i=0;i<count;i++)
        {
            var point=points[i];
            if (!double.IsFinite(point.X) || !double.IsFinite(point.Y))
                throw new ArgumentOutOfRangeException(nameof(points),"Invalid path position.");
        }
        var first=points[0];
        if (RectilinearBasis(page,first.X,first.Y) is not { } basis) return null;
        if (basis.Conversion is not double cyx)
            return new(basis.Index,basis.Name,basis.Scale,count,closed,null,null);
        double ux=basis.SX*basis.X.Factor,uy=basis.SY*basis.Y.Factor*cyx;
        double x=0,y=0,length=0,lengthError=0,twiceArea=0,areaError=0;
        // Translate before forming cross products so a small drawing at a
        // distant origin retains precision. Keep rounding corrections for
        // paths with large and small segments intermixed.
        for (int i=1;i<count;i++)
        {
            var point=points[i];
            double nextX=(point.X-first.X)*ux,nextY=(point.Y-first.Y)*uy;
            Sum(ref length,ref lengthError,double.Hypot(nextX-x,nextY-y));
            if (closed) Sum(ref twiceArea,ref areaError,x*nextY-y*nextX);
            (x,y)=(nextX,nextY);
        }
        if (closed) Sum(ref length,ref lengthError,double.Hypot(x,y));
        return new(basis.Index,basis.Name,basis.Scale,count,closed,basis.Distance.Convert(length),
            closed ? basis.Area.Convert(Math.Abs(twiceArea)*.5) : null);

        static void Sum(ref double sum,ref double error,double term)
        {
            double corrected=term-error,next=sum+corrected;
            error=(next-sum)-corrected;
            sum=next;
        }
    }

    (Dict Viewport, int Index, double[] Box)? MeasurementViewport(Dict page,double x,double y)
    {
        var views = file.Array(page.Get("VP"));
        if (views.Length > 100_000) throw new InvalidDataException("PDF viewport count limit.");
        for (int i=views.Length-1;i>=0;i--)
        {
            if (file.Dictionary(views[i]) is not { Stream:null } vp) continue;
            var bounds = file.Rectangle(vp.Get("BBox"));
            if (bounds.Length == 4 && x >= bounds[0] && x <= bounds[2] && y >= bounds[1] && y <= bounds[3])
                return (vp,i,MeasurementVector(vp.Get("BBox"),4));
        }
        return null;
    }

    double[] MeasurementVector(object? raw,int count)
    {
        var values = file.Array(raw);
        if (values.Length != count || values.Any(x => file.Resolve(x) is not double))
            throw new InvalidDataException("Invalid measurement coordinates.");
        return file.Numbers(values);
    }

    sealed class MeasurementFormats(PdfFile file,Dict measure)
    {
        int textBudget = 131_072;

        public string Label(Dict d,string key,string? fallback=null)
        {
            var raw = file.Resolve(d.Get(key));
            if (raw == null && fallback != null) return fallback;
            if (raw is not byte[] data || data.Length > 4096 || (textBudget -= data.Length) < 0)
                throw new InvalidDataException("Invalid or oversized measurement label.");
            return file.Text(data);
        }

        public Format? Optional(string key) => file.Resolve(measure.Get(key)) == null ? null : Scale(key);

        public Format Scale(string key)
        {
            var items = file.Array(measure.Get(key));
            if (items.Length is 0 or > 64) throw new InvalidDataException("Invalid or excessive measurement units.");
            var units = new Unit[items.Length];
            for (int i=0;i<items.Length;i++)
            {
                if (file.Dictionary(items[i]) is not { Stream:null } d || file.Resolve(d.Get("C")) is not double c ||
                    i != 0 && c <= 1) throw new InvalidDataException("Invalid measurement unit conversion.");
                string mode = file.Name(d.Get("F"),"D");
                int denominator = mode == "F" ? 16 : 100;
                if (file.Resolve(d.Get("D")) is { } r)
                {
                    if (!file.IntegerValue(r,1) || mode == "D" && (double)r % 10 != 0)
                        throw new InvalidDataException("Invalid measurement precision.");
                    denominator = (int)(double)r;
                }
                var label = Label(d,"U");
                var display = Label(d,"PS"," ") + label + Label(d,"SS"," ");
                string separator = Label(d,"RD",".");
                units[i] = new(c,label,display,file.Name(d.Get("O")) == "P",mode,
                    denominator,file.Resolve(d.Get("FD")) is true,Label(d,"RT",","),separator == "" ? "." : separator);
            }
            return new Format(units);
        }

        public sealed record Unit(double Factor,string Label,string Title,bool Prefix,
            string Mode,int Denominator,bool Fixed,string Group,string Point);

        public sealed class Format(Unit[] units)
        {
            static readonly CultureInfo Culture = CultureInfo.InvariantCulture;

            public double Factor => units[0].Factor;

            public PdfScaledValue Convert(double input)
            {
                double scaled = input * Factor;
                var text = new StringBuilder();
                double value = Math.Abs(scaled);
                for (int i=0;i<units.Length;i++)
                {
                    if (!double.IsFinite(value)) throw new InvalidDataException("PDF measurement overflow.");
                    var unit = units[i];
                    // Multiplication can turn an integral unit into 11.999... .
                    double nearest = Math.Round(value);
                    if (Math.Abs(nearest-value) <= 4 * (Math.BitIncrement(value)-value)) value = nearest;
                    double integer = Math.Truncate(value);
                    double fraction = value-integer;
                    string tail = "";
                    if (i == units.Length-1 && fraction > 0) tail = Fraction(unit,fraction,ref integer);
                    var whole = integer.ToString("F0",Culture);
                    if (unit.Prefix) text.Append(unit.Title);
                    if (i == 0 && scaled < 0) text.Append('-');
                    for (int j=0;j<whole.Length;j++)
                    {
                        if (j != 0 && (whole.Length-j)%3 == 0) text.Append(unit.Group);
                        text.Append(whole[j]);
                    }
                    text.Append(tail);
                    if (!unit.Prefix) text.Append(unit.Title);
                    if (text.Length > 65_536) throw new InvalidDataException("PDF measurement text limit.");
                    if (fraction == 0 || i == units.Length-1) break;
                    value = fraction*units[i+1].Factor;
                }
                return new(scaled,units[0].Label,text.ToString());
            }

            static string Fraction(Unit unit,double fraction,ref double integer)
            {
                if (unit.Mode == "T") return "";
                if (unit.Mode == "R")
                {
                    if (fraction >= .5) integer++;
                    return "";
                }
                int den = unit.Denominator;
                // Subtracting the whole part in binary can put an exact
                // decimal midpoint below the rounding threshold (1.005).
                // Resolve close ties using the round-trip decimal spelling.
                double step=fraction*den;
                int num=(int)Math.Round(step,MidpointRounding.AwayFromZero);
                if (Math.Abs(step-Math.Truncate(step)-.5)<1e-7 &&
                    decimal.TryParse((integer+fraction).ToString("R",Culture),NumberStyles.Float,Culture,out var exact))
                    num=(int)Math.Round(exact%1*den,MidpointRounding.AwayFromZero);
                if (num == den) { integer++; num = 0; }
                if (num == 0 && !unit.Fixed) return "";
                if (unit.Mode == "F")
                {
                    if (!unit.Fixed)
                    {
                        int a=num,b=den;
                        while (b != 0) (a,b) = (b,a%b);
                        num /= a;
                        den /= a;
                    }
                    return FormattableString.Invariant($" {num}/{den}");
                }
                if (unit.Mode != "D") throw new InvalidDataException("Invalid measurement fractional format.");
                // A decimal precision is any multiple of ten. For terminating
                // denominators display enough places for a full step. Bound
                // repeating decimal output to the precision of the operands.
                int twos = 0, fives = 0, rest = den;
                while (rest%2 == 0) { twos++; rest/=2; }
                while (rest%5 == 0) { fives++; rest/=5; }
                int digits = rest == 1 ? Math.Max(twos,fives) : 15;
                string result = ((decimal)num/den).ToString("F"+digits,Culture)[2..];
                if (!unit.Fixed) result = result.TrimEnd('0');
                return result.Length == 0 ? "" : unit.Point+result;
            }
        }
    }
}
