using System.Globalization;
using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Pdf;

// Convert the small path vocabulary used by widget frames and font outlines
// into PDF path operators. Quadratic curves are converted exactly. An ellipse
// uses one cubic per quadrant. The control hull encloses every Bézier curve.
static class WidgetPath
{
    internal static string N(double value)
    {
        if (!double.IsFinite(value) || Math.Abs(value) > 1e12) throw new InvalidDataException("PDF widget coordinate limit.");
        return value.ToString("0.##########",CultureInfo.InvariantCulture);
    }

    internal static string Transform(Matrix m) => $"{N(m.A)} {N(m.B)} {N(m.C)} {N(m.D)} {N(m.E)} {N(m.F)}";
    internal static string Color(uint ink) => $"{N((ink>>16&255)/255d)} {N((ink>>8&255)/255d)} {N((ink&255)/255d)}";

    internal static double[] Emit(StringBuilder output,string data,Matrix m)
    {
        int at = 0;
        double x = 0,y = 0,firstX = 0,firstY = 0;
        double minX = double.PositiveInfinity,minY = minX,maxX = -minX,maxY = maxX;
        void Skip() { while (at < data.Length && data[at] is ' ' or ',' or '\t' or '\r' or '\n') at++; }
        double Read()
        {
            Skip();
            int start = at;
            if (at < data.Length && data[at] is '-' or '+') at++;
            while (at < data.Length && (char.IsAsciiDigit(data[at]) || data[at] == '.')) at++;
            if (at < data.Length && data[at] is 'e' or 'E')
            {
                at++;
                if (at < data.Length && data[at] is '-' or '+') at++;
                while (at < data.Length && char.IsAsciiDigit(data[at])) at++;
            }
            if (!double.TryParse(data.AsSpan(start,at-start),NumberStyles.Float,CultureInfo.InvariantCulture,out double n))
                throw new InvalidDataException("Invalid widget path.");
            return n;
        }
        void Pair(double u,double v)
        {
            double a = m.A*u + m.C*v + m.E,b = m.B*u + m.D*v + m.F;
            minX = Math.Min(minX,a); maxX = Math.Max(maxX,a);
            minY = Math.Min(minY,b); maxY = Math.Max(maxY,b);
            output.Append(N(a)).Append(' ').Append(N(b)).Append(' ');
        }
        void Curve(double a,double b,double c,double d,double e,double f)
        {
            Pair(a,b); Pair(c,d); Pair(e,f);
            output.Append("c\n");
            (x,y) = (e,f);
        }
        char previous = '\0';
        while (true)
        {
            Skip();
            if (at >= data.Length) break;
            if (output.Length > 16_777_216) throw new InvalidDataException("PDF widget path limit.");
            char command = char.IsAsciiLetter(data[at]) ? data[at++] : previous;
            previous = command;
            double X() => Read()+(char.IsLower(command) ? x : 0);
            double Y() => Read()+(char.IsLower(command) ? y : 0);
            switch (char.ToUpperInvariant(command))
            {
                case 'M':
                    firstX = x = X(); firstY = y = Y(); Pair(x,y); output.Append("m\n");
                    previous = command == 'm' ? 'l' : 'L'; break;
                case 'L': x = X(); y = Y(); Pair(x,y); output.Append("l\n"); break;
                case 'H': x = X(); Pair(x,y); output.Append("l\n"); break;
                case 'V': y = Y(); Pair(x,y); output.Append("l\n"); break;
                case 'C': Curve(X(),Y(),X(),Y(),X(),Y()); break;
                case 'Q':
                    double a = X(),b = Y(),u = X(),v = Y();
                    Curve((x+2*a)/3,(y+2*b)/3,(u+2*a)/3,(v+2*b)/3,u,v);
                    break;
                case 'A':
                    double rx = Math.Abs(Read()),ry = Math.Abs(Read()),rotation = Read();
                    _ = Read();
                    bool increasing = Read() != 0;
                    double right = X(),bottom = Y();
                    if (rotation != 0 || bottom != y || Math.Abs(Math.Abs(right-x)-2*rx) > .005)
                        throw new InvalidDataException("Unexpected widget arc.");
                    const double k = .5522847498307936;
                    double half = (right-x)*.5, rise = (increasing == (half>0)) ? -ry : ry;
                    double mid = x+half,top = y+rise;
                    Curve(x,y+k*rise,mid-k*half,top,mid,top);
                    Curve(mid+k*half,top,right,bottom+k*rise,right,bottom);
                    break;
                case 'Z':
                    x = firstX; y = firstY; output.Append("h\n"); previous = '\0'; break;
                default: throw new InvalidDataException("Unsupported PDF widget drawing operation.");
            }
        }
        return maxX < minX ? [0,0,0,0] : [Math.Floor(minX),Math.Floor(minY),Math.Ceiling(maxX),Math.Ceiling(maxY)];
    }
}
