namespace FreeSlate;

// Local transformation of the coordinates in GCS to the DCS selected by
// the author. All pairs in this file share their geodetic datum. There are
// no datum shifts, vertical transformations, URI lookups or EPSG guessing.
public sealed partial record PdfCoordinateReference
{
    const double Radians = Math.PI / 180, Radius = 6378137;
    static readonly Utm Wgs84 = new(298.257223563);
    static readonly Utm Grs80 = new(298.257222101);

    // Keep an identifier obtained from a top-level WKT authority separate
    // from the literal PDF EPSG field. Never read a nested datum ID as a CRS.
    internal int? WktEpsg { get; init; }
    int? Code => Epsg??WktEpsg;
    internal bool KnownMetres => Projected && Geographic!=0;
    internal bool Supports(PdfCoordinateReference target) => Geographic!=0 && target.Geographic==Geographic;

    int Geographic => (Projected,Code) switch
    {
        (false,4326 or 4979) or (true,3395 or 3857 or >=32601 and <=32660 or >=32701 and <=32760) => 4326,
        (false,4269) or (true,5070 or >=26901 and <=26923) => 4269,
        (false,4258 or 4937) or (true,>=25828 and <=25838) => 4258,
        _ => 0
    };

    /// <summary>Convert one position in PDF order. X and Y represent latitude
    /// and longitude in degrees or easting and northing in metres. Z is preserved.
    /// Returns null for a conversion outside the supported domains.</summary>
    public PdfPoint3? ConvertTo(PdfCoordinateReference target, PdfPoint3 position)
    {
        ArgumentNullException.ThrowIfNull(target);
        if (!position.Finite) return null;
        if (target == this) return position;
        if (!Supports(target)) return null;
        if (target.Code==Code) return position;
        var grid = Geographic == 4326 ? Wgs84 : Grs80;
        var point = GeographicPosition(grid,position);
        if (point is not { } p) return null;
        if (!target.Projected) return p;
        if (target.Code==3395) return WorldMercator.Forward(p);
        if (target.Code==5070) return ConusAlbers.Forward(p);
        if (target.Code == 3857)
            return Math.Abs(p.X) <= 85.06 && Math.Abs(p.Y) <= 180 ?
                new(Radius*p.Y*Radians,Radius*Math.Asinh(Math.Tan(p.X*Radians)),p.Z) : null;
        return grid.Forward(target.Code!.Value,p);
    }

    PdfPoint3? GeographicPosition(Utm grid, PdfPoint3 p)
    {
        if (!Projected) return Math.Abs(p.X) <= 90 && Math.Abs(p.Y) <= 180 ? p : null;
        if (Code==3395) return WorldMercator.Inverse(p);
        if (Code==5070) return ConusAlbers.Inverse(p);
        if (Code == 3857)
            return Math.Abs(p.X) <= Radius*Math.PI && Math.Abs(p.Y) <= Radius*Math.Asinh(Math.Tan(85.06*Radians)) ?
                new(Math.Atan(Math.Sinh(p.Y/Radius))/Radians,p.X/Radius/Radians,p.Z) : null;
        return grid.Inverse(Code!.Value,p);
    }

    // Krüger's rectifying series in third flattening, through order six.
    // The series acts on the complex spherical transverse Mercator coordinate.
    // See proj.org/en/stable/operations/projections/tmerc.html.
    sealed class Utm
    {
        readonly double eccentricity, scale;
        readonly double[] alpha;

        internal Utm(double reciprocalFlattening)
        {
            double f = 1/reciprocalFlattening, n = f/(2-f);
            double b = n*n, c = b*n, d = c*n, h = d*n, k = h*n;
            eccentricity = Math.Sqrt(f*(2-f));
            scale = .9996*Radius/(1+n)*(1 + b/4 + d/64 + k/256);
            alpha = [
                n/2 - 2*b/3 + 5*c/16 + 41*d/180 - 127*h/288 + 7891*k/37800,
                13*b/48 - 3*c/5 + 557*d/1440 + 281*h/630 - 1983433*k/1935360,
                61*c/240 - 103*d/140 + 15061*h/26880 + 167603*k/181440,
                49561*d/161280 - 179*h/168 + 6601661*k/7257600,
                34729*h/80640 - 3418889*k/1995840, 212378941*k/319334400
            ];
        }

        static double CentralMeridian(int code) => 6*(code%100)-183;
        static double FalseNorthing(int code) => code >= 32701 ? 10000000 : 0;

        static bool Inside(int code, double latitude, double longitude)
        {
            // Use the ordinary six-degree strips and the local exceptions
            // in Norway and Svalbard. Permit numerical noise on a boundary.
            const double tolerance = 1e-10;
            if (code >= 32701 ? latitude < -80-tolerance || latitude > tolerance :
                latitude < -tolerance || latitude > 84+tolerance) return false;
            if (Math.Abs(longitude-CentralMeridian(code)) <= 3+tolerance) return true;
            if (latitude >= 56-tolerance && latitude <= 64+tolerance && code%100 == 32)
                return longitude >= 3-tolerance && longitude <= 12+tolerance;
            if (latitude < 72-tolerance) return false;
            var (west,east) = (code%100) switch
            {
                31 => (0,9), 33 => (9,21), 35 => (21,33), 37 => (33,42), _ => (1,-1)
            };
            return longitude >= west-tolerance && longitude <= east+tolerance;
        }

        (double North,double East) Correction(double xi,double eta)
        {
            double north = 0, east = 0;
            for (int i = 0; i < alpha.Length; i++)
            {
                double m = 2*(i+1);
                var (sin,cos) = Math.SinCos(m*xi);
                north += alpha[i]*sin*Math.Cosh(m*eta);
                east += alpha[i]*cos*Math.Sinh(m*eta);
            }
            return (north,east);
        }

        public PdfPoint3? Forward(int code,PdfPoint3 p)
        {
            if (!Inside(code,p.X,p.Y)) return null;
            double lat = p.X*Radians, delta = (p.Y-CentralMeridian(code))*Radians;
            double tangent = Math.Sinh(Math.Asinh(Math.Tan(lat)) -
                eccentricity*Math.Atanh(eccentricity*Math.Sin(lat)));
            var (sin,cos) = Math.SinCos(delta);
            double xi = Math.Atan2(tangent,cos);
            double eta = Math.Asinh(sin/Math.Sqrt(tangent*tangent+cos*cos));
            var correction = Correction(xi,eta);
            return new(500000+scale*(eta+correction.East),FalseNorthing(code)+scale*(xi+correction.North),p.Z);
        }

        public PdfPoint3? Inverse(int code,PdfPoint3 p)
        {
            if (p.X is < 0 or > 1000000 || p.Y is < 0 or > 10000000) return null;
            double north = (p.Y-FalseNorthing(code))/scale, east = (p.X-500000)/scale;
            double xi = north, eta = east;
            // Invert the same small correction on the restricted UTM domain.
            for (int step = 0; step < 8; step++)
            {
                var shift = Correction(xi,eta);
                xi = north-shift.North;
                eta = east-shift.East;
            }
            var (sin,cos) = Math.SinCos(xi);
            double width = Math.Sinh(eta);
            double longitude = CentralMeridian(code)+Math.Atan2(width,cos)/Radians;
            double isometric = Math.Asinh(sin/Math.Sqrt(width*width+cos*cos));
            double lat = Math.Atan(Math.Sinh(isometric));
            for (int step = 0; step < 8; step++)
                lat = Math.Atan(Math.Sinh(isometric+eccentricity*Math.Atanh(eccentricity*Math.Sin(lat))));
            double latitude = lat/Radians;
            return Inside(code,latitude,longitude) ? new(latitude,Math.Clamp(longitude,-180,180),p.Z) : null;
        }
    }
}
