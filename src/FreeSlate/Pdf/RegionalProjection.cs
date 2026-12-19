namespace FreeSlate;

// Offline horizontal transformations. EPSG 3395 uses the WGS 84 ellipsoid,
// EPSG 5070 uses GRS 80 on its NAD83 datum. No change of datum is inferred.
public sealed partial record PdfCoordinateReference
{
    static double EccentricitySquared(double reciprocal)
    {
        double f=1/reciprocal;
        return f*(2-f);
    }

    static class WorldMercator
    {
        static readonly double E=Math.Sqrt(EccentricitySquared(298.257223563));
        static double Northing(double degrees)
        {
            double latitude=degrees*Radians;
            return Radius*(Math.Asinh(Math.Tan(latitude))-E*Math.Atanh(E*Math.Sin(latitude)));
        }

        public static PdfPoint3? Forward(PdfPoint3 point) =>
            point.X is >=-80 and <=84 && Math.Abs(point.Y)<=180
                ? new(Radius*point.Y*Radians,Northing(point.X),point.Z) : null;

        public static PdfPoint3? Inverse(PdfPoint3 point)
        {
            if (Math.Abs(point.X)>Math.PI*Radius+1e-7 || point.Y<Northing(-80)-1e-7 ||
                point.Y>Northing(84)+1e-7) return null;
            double north=point.Y/Radius,latitude=Math.Atan(Math.Sinh(north));
            for (int i=0;i<8;i++)
                latitude=Math.Atan(Math.Sinh(north+E*Math.Atanh(E*Math.Sin(latitude))));
            return new(Math.Clamp(latitude/Radians,-80,84),Math.Clamp(point.X/Radius/Radians,-180,180),point.Z);
        }
    }

    static class ConusAlbers
    {
        static readonly double E2=EccentricitySquared(298.257222101),E=Math.Sqrt(E2);
        // EPSG 5070 has a false origin at 23 N, 96 W and zero offsets.
        static readonly double N=(M2(29.5)-M2(45.5))/(Q(45.5)-Q(29.5));
        static readonly double C=M2(29.5)+N*Q(29.5);
        static readonly double Origin=Rho(23);

        static double M2(double degrees)
        {
            var (s,c)=Math.SinCos(degrees*Radians);
            return c*c/(1-E2*s*s);
        }

        static double Q(double degrees)
        {
            double s=Math.Sin(degrees*Radians);
            return (1-E2)*(s/(1-E2*s*s)+Math.Atanh(E*s)/E);
        }

        static double Rho(double degrees) => Radius*Math.Sqrt(C-N*Q(degrees))/N;

        static bool Inside(double latitude,double longitude) =>
            latitude is >=24.4099999999 and <=49.3800000001 && longitude is >=-124.7900000001 and <=-66.9099999999;

        public static PdfPoint3? Forward(PdfPoint3 point)
        {
            if (!Inside(point.X,point.Y)) return null;
            double r=Rho(point.X);
            var (s,c)=Math.SinCos(N*(point.Y+96)*Radians);
            return new(r*s,Origin-r*c,point.Z);
        }

        public static PdfPoint3? Inverse(PdfPoint3 point)
        {
            double y=Origin-point.Y;
            double longitude=Math.Atan2(point.X,y)/N/Radians-96;
            double rho=double.Hypot(point.X,y)*N/Radius;
            double q=(C-rho*rho)/N;
            if (!(q>=Q(24) && q<=Q(50))) return null;
            // Q is strictly increasing on the supported latitude interval.
            double low=24,high=50;
            for (int i=0;i<56;i++)
            {
                double midpoint=(low+high)*.5;
                if (Q(midpoint)<q) low=midpoint;
                else high=midpoint;
            }
            double latitude=(low+high)*.5;
            return Inside(latitude,longitude) ? new(latitude,longitude,point.Z) : null;
        }
    }
}
