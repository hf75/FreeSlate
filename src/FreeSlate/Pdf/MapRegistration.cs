using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Optional local display transformation for a pair of coordinate
    /// systems outside the built-in set. CRS text is untrusted. A host should
    /// use an offline resolver and return null for an unsupported conversion.</summary>
    public delegate PdfPoint3? PdfMapTransform(PdfCoordinateReference source,PdfCoordinateReference target,
        PdfPoint3 position);

    /// <summary>A literal coordinate reference system declaration in a geospatial measure.</summary>
    public sealed partial record PdfCoordinateReference(bool Projected,int? Epsg,string? Wkt);

    /// <summary>Local points use unit coordinates in two dimensions, or the
    /// annotation view's world coordinates in three dimensions. Global X,Y
    /// are latitude,longitude or easting,northing, in PDF order.</summary>
    public sealed record PdfRegistrationPair(PdfPoint3 Local,PdfPoint3 Global);

    /// <summary>Numeric attributes of a point in a PDF 2.0 point data cloud.</summary>
    public sealed record PdfMapPoint(double? Latitude,double? Longitude,double? Altitude);

    /// <summary>Positions in the source CRS and, if supported, the display
    /// CRS. A null Display never silently relabels source coordinates.</summary>
    public sealed record PdfMapPosition(string Method,PdfPoint3 Local,PdfPoint3 Source,
        PdfCoordinateReference System,PdfCoordinateReference? DisplaySystem,PdfPoint3? Display)
    {
        /// <summary>Horizontal display coordinates in preferred units when
        /// the position and base units are known. Z is preserved.</summary>
        public PdfPoint3? PreferredDisplay { get; init; }
        public string? PreferredUnit { get; init; }
    }

    /// <summary>PDF 2.0 geospatial registration. Two-dimensional positions
    /// are normalised to the viewport or XObject bounds. Neither the WKT nor
    /// authority references initiate network or filesystem lookups.</summary>
    public sealed class PdfMapRegistration
    {
        public bool ThreeDimensional { get; }
        public PdfCoordinateReference System { get; }
        public PdfCoordinateReference? DisplaySystem { get; }
        public IReadOnlyList<string> PreferredUnits { get; }
        public PdfMapUnits? DisplayUnits { get; }
        public IReadOnlyList<PdfPoint3> Bounds { get; }
        public IReadOnlyList<PdfRegistrationPair> Points { get; }
        public IReadOnlyList<IReadOnlyList<PdfMapPoint>> Clouds { get; }
        public PdfMatrix3? ProjectedTransform { get; }
        readonly PdfMatrix3? fitted;

        internal PdfMapRegistration(bool volume,PdfCoordinateReference crs,PdfCoordinateReference? display,
            string[] units,PdfPoint3[] bounds,PdfRegistrationPair[] pairs,
            IReadOnlyList<PdfMapPoint>[] clouds,PdfMatrix3? matrix)
        {
            ThreeDimensional=volume;
            System=crs;
            DisplaySystem=display;
            PreferredUnits=Array.AsReadOnly(units);
            DisplayUnits=PdfMapUnits.Read(units);
            Bounds=Array.AsReadOnly(bounds);
            Points=Array.AsReadOnly(pairs);
            Clouds=Array.AsReadOnly(clouds);
            ProjectedTransform=crs.Projected ? matrix : null;
            if (ProjectedTransform==null) fitted=volume ? VolumeAffine(pairs) : Affine(pairs);
        }

        // Registration alone does not specify a warp. Only interpolate
        // when a single nondegenerate affine transform fits all controls.
        static PdfMatrix3? Affine(PdfRegistrationPair[] points)
        {
            if (points.Length < 3) return null;
            var a=points[0];
            var b=points.MaxBy(p => (p.Local-a.Local).Length)!;
            var u=b.Local-a.Local;
            var c=points.MaxBy(p => Math.Abs(u.Cross(p.Local-a.Local).Z))!;
            var v=c.Local-a.Local;
            double det=u.Cross(v).Z;
            if (Math.Abs(det)<1e-12) return null;
            var r=b.Global-a.Global;
            var s=c.Global-a.Global;
            var x=(r*v.Y-s*u.Y)*(1/det);
            var y=(s*u.X-r*v.X)*(1/det);
            if (x.Cross(y).Z == 0) return null;
            var transform=new PdfMatrix3(x,y,default,a.Global-x*a.Local.X-y*a.Local.Y);
            if (!transform.Finite) return null;
            foreach (var p in points)
            {
                var computed=transform.Point(p.Local);
                var error=computed-p.Global;
                if (!computed.Finite || Math.Abs(error.X)>1e-10*Math.Max(1,Math.Abs(p.Global.X)) ||
                    Math.Abs(error.Y)>1e-10*Math.Max(1,Math.Abs(p.Global.Y))) return null;
            }
            return transform;
        }

        // Three independent local directions determine a 3D affine map.
        // Coplanar or inconsistent control points only support exact lookups.
        static PdfMatrix3? VolumeAffine(PdfRegistrationPair[] points)
        {
            if (points.Length<4) return null;
            var a=points[0];
            var b=points.MaxBy(p=>(p.Local-a.Local).Length)!;
            var u=b.Local-a.Local;
            var c=points.MaxBy(p=>u.Cross(p.Local-a.Local).Length)!;
            var v=c.Local-a.Local;
            var normal=u.Cross(v);
            var d=points.MaxBy(p=>Math.Abs(normal.Dot(p.Local-a.Local)))!;
            var w=d.Local-a.Local;
            static bool Independent(PdfPoint3 x,PdfPoint3 y,PdfPoint3 z) =>
                Math.Abs(x.Normal.Cross(y.Normal).Dot(z.Normal))>1e-12;
            var i=b.Global-a.Global;
            var j=c.Global-a.Global;
            var k=d.Global-a.Global;
            if (!Independent(u,v,w) || !Independent(i,j,k)) return null;
            PdfMatrix3 local=new(u,v,w,a.Local);
            PdfMatrix3 inverse;
            try { inverse=local.Inverse(); }
            catch (InvalidDataException) { return null; }
            var result=inverse.Then(new(i,j,k,a.Global));
            if (!result.Finite) return null;
            foreach (var p in points)
            {
                var computed=result.Point(p.Local);
                var delta=computed-p.Global;
                if (!computed.Finite || Math.Abs(delta.X)>1e-10*Math.Max(1,Math.Abs(p.Global.X)) ||
                    Math.Abs(delta.Y)>1e-10*Math.Max(1,Math.Abs(p.Global.Y)) ||
                    Math.Abs(delta.Z)>1e-10*Math.Max(1,Math.Abs(p.Global.Z))) return null;
            }
            return result;
        }

        bool Contains(PdfPoint3 p)
        {
            if (p.X is < 0 or > 1 || p.Y is < 0 or > 1) return false;
            bool inside=false;
            var a=Bounds[^1];
            foreach (var b in Bounds)
            {
                double d=(b.X-a.X)*(p.Y-a.Y)-(b.Y-a.Y)*(p.X-a.X);
                if (Math.Abs(d)<=1e-14 && p.X>=Math.Min(a.X,b.X) && p.X<=Math.Max(a.X,b.X) &&
                    p.Y>=Math.Min(a.Y,b.Y) && p.Y<=Math.Max(a.Y,b.Y)) return true;
                if ((a.Y>p.Y)!=(b.Y>p.Y) && (d>0)==(b.Y>a.Y)) inside=!inside;
                a=b;
            }
            return inside;
        }

        /// <summary>Return null outside the neatline or when there is no
        /// unambiguous registration. A projected matrix takes precedence.</summary>
        public PdfMapPosition? Locate(double x,double y,double z=0) => Locate(x,y,z,null);

        /// <summary>Use the supplied host for CRS pairs outside the built-in
        /// set after establishing a valid source position within the map.</summary>
        public PdfMapPosition? Locate(double x,double y,double z,PdfMapTransform? fallback)
        {
            var local=new PdfPoint3(x,y,z);
            if (!local.Finite) throw new ArgumentOutOfRangeException(nameof(x),"Non-finite map coordinates.");
            if (!ThreeDimensional && (z != 0 || !Contains(local))) return null;
            PdfPoint3 position;
            string method;
            if (ProjectedTransform is { } matrix)
            {
                position=matrix.Point(local);
                if (!ThreeDimensional) position=position with { Z=0 };
                method="PCSM";
            }
            else
            {
                PdfPoint3? anchor=null;
                foreach (var p in Points)
                {
                    if (p.Local != local) continue;
                    if (anchor != null && anchor.Value != p.Global) return null;
                    anchor=p.Global;
                }
                if (anchor is { } point) { position=point; method="ControlPoint"; }
                else if (fitted is { } transform) { position=transform.Point(local); method="Affine"; }
                else return null;
            }
            if (!position.Finite) throw new InvalidDataException("PDF coordinate transform overflow.");
            PdfPoint3? display=DisplaySystem==null ? position : System.ConvertTo(DisplaySystem,position);
            if (display==null && DisplaySystem!=null && fallback!=null && !System.Supports(DisplaySystem))
                display=fallback(System,DisplaySystem,position);
            if (display is { Finite:false }) throw new InvalidDataException("Invalid geospatial display coordinate.");
            var result=new PdfMapPosition(method,local,position,System,DisplaySystem,display);
            if (DisplayUnits==null || result.Display is not { } target) return result;
            var crs=DisplaySystem??System;
            if (crs.Projected && !crs.KnownMetres) return result;
            double unit=crs.Projected ? DisplayUnits.MetresPerUnit : DisplayUnits.DegreesPerUnit;
            var preferred=new PdfPoint3(target.X/unit,target.Y/unit,target.Z);
            return !preferred.Finite ? result : result with
            {
                PreferredDisplay=preferred,PreferredUnit=crs.Projected ? DisplayUnits.Linear : DisplayUnits.Angular
            };
        }
    }

    public sealed partial class PdfDocument
    {
        /// <summary>Read geospatial registration from an image, form XObject,
        /// viewport or annotation in the current revision, by indirect object number.</summary>
        public PdfMapRegistration? MapRegistration(int objectNumber)
        {
            CheckExtraction();
            return file.MapRegistration(objectNumber);
        }

        /// <summary>Read a registration for an entry in the page's VP array.
        /// As in PdfPageMeasurement the viewport index is zero-based.</summary>
        public PdfMapRegistration? PageMapRegistration(int page,int viewportIndex)
        {
            CheckExtraction();
            var items=file.Array(Page(page).Page.Get("VP"));
            if ((uint)viewportIndex >= items.Length) throw new ArgumentOutOfRangeException(nameof(viewportIndex));
            return file.Dictionary(items[viewportIndex]) is { Stream:null } vp ? file.ReadMap(vp,false) : null;
        }

        /// <summary>Look up a map position in default page coordinates.</summary>
        public PdfMapPosition? MapPosition(int page,double x,double y) => MapPosition(page,x,y,null);

        /// <summary>Read a position and optionally supply a display transform
        /// for a coordinate reference pair outside the native set.</summary>
        public PdfMapPosition? MapPosition(int page,double x,double y,PdfMapTransform? fallback)
        {
            CheckExtraction();
            if (!double.IsFinite(x) || !double.IsFinite(y)) throw new ArgumentOutOfRangeException(nameof(x));
            if (MeasurementViewport(Page(page).Page,x,y) is not { } selection) return null;
            var b=selection.Box;
            if (b[0]==b[2] || b[1]==b[3]) return null;
            return file.ReadMap(selection.Viewport,false)?.Locate((x-b[0])/(b[2]-b[0]),(y-b[1])/(b[3]-b[1]),0,fallback);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal PdfMapRegistration? MapRegistration(int number)
        {
            if (!index.TryGetValue(number,out var location) || location.Offset<0 ||
                Dictionary(new Reference(number,location.Generation)) is not { } d) return null;
            if (d.Stream != null)
                return Name(d.Get("Subtype")) is "Image" or "Form" ? ReadMap(d,false) : null;
            if (Name(d.Get("Type"))=="Viewport" || Name(d.Get("Subtype")) is "Line" or "Polygon" or "PolyLine" ||
                Resolve(d.Get("Type"))==null && Resolve(d.Get("Subtype"))==null && Rectangle(d.Get("BBox")).Length==4)
                return ReadMap(d,false);
            return Name(d.Get("Subtype")) is "3D" or "RichMedia" ? ReadMap(d,true) : null;
        }

        internal PdfMapRegistration? ReadMap(Dict owner,bool volume)
        {
            if (Version != "2.0" || Dictionary(owner.Get(volume ? "GEO" : "Measure")) is not { Stream:null } measure ||
                Name(measure.Get("Subtype")) != "GEO") return null;
            static InvalidDataException Bad() => new("Invalid PDF map registration.");
            double Scalar(object? item) => Resolve(item) is double value ? value : throw Bad();

            PdfCoordinateReference ReferenceSystem(string key)
            {
                if (Dictionary(measure.Get(key)) is not { Stream:null } d) throw Bad();
                bool projected=Name(d.Get("Type")) switch
                {
                    "GEOGCS" => false, "PROJCS" => true, _ => throw Bad()
                };
                int? code=null;
                if (Resolve(d.Get("EPSG")) is { } value)
                    code=IntegerValue(value,1) ? (int)(double)value : throw Bad();
                string? definition=null;
                int? authority=null;
                if (Resolve(d.Get("WKT")) is { } text)
                {
                    if (text is not byte[] bytes || !CoordinateText.Matches(bytes,projected,out authority)) throw Bad();
                    definition=Encoding.ASCII.GetString(bytes);
                }
                if (definition == null && code == null || !projected && definition != null && code != null) throw Bad();
                if (code!=null && authority!=null && code!=authority) throw Bad();
                return new(projected,code,definition) { WktEpsg=authority };
            }

            PdfPoint3[] Table(string key,int stride,bool unit)
            {
                var values=Array(measure.Get(key));
                if (values.Length < stride || values.Length%stride != 0 || values.Length/stride > 100_000) throw Bad();
                var result=new PdfPoint3[values.Length/stride];
                for (int i=0,n=0;i<values.Length;i+=stride,n++)
                {
                    double x=Scalar(values[i]),y=Scalar(values[i+1]);
                    if (unit && (x is < 0 or > 1 || y is < 0 or > 1)) throw Bad();
                    result[n]=new(x,y,stride==3 ? Scalar(values[i+2]) : 0);
                }
                return result;
            }

            var system=ReferenceSystem("GCS");
            var display=Resolve(measure.Get("DCS")) == null ? null : ReferenceSystem("DCS");
            string[] preferred=[];
            if (Resolve(measure.Get("PDU")) is { } displayUnits)
            {
                if (displayUnits is not object?[] { Length:3 } list) throw Bad();
                preferred=list.Select(x=>Name(x)).ToArray();
                if (PdfMapUnits.Read(preferred)==null) throw Bad();
            }
            var local=Table("LPTS",volume ? 3 : 2,!volume);
            var global=Table("GPTS",volume ? 3 : 2,false);
            if (local.Length != global.Length) throw Bad();
            var pairs=new PdfRegistrationPair[local.Length];
            for (int i=0;i<pairs.Length;i++) pairs[i]=new(local[i],global[i]);
            PdfPoint3[] boundary=Resolve(measure.Get("Bounds")) == null ?
                [default,new(0,1,0),new(1,1,0),new(1,0,0)] : Table("Bounds",2,true);
            if (boundary.Length<3) throw Bad();
            PdfMatrix3? matrix=null;
            if (system.Projected && Resolve(measure.Get("PCSM")) != null)
            {
                if (Array(measure.Get("PCSM")).Length != 12) throw Bad();
                var rows=Table("PCSM",3,false);
                matrix=new(rows[0],rows[1],rows[2],rows[3]);
            }
            var data=Resolve(owner.Get("PtData"));
            object?[] clouds=data is null ? [] : data as object?[] ?? [data];
            if (clouds.Length>4096) throw Bad();
            var tables=new IReadOnlyList<PdfMapPoint>[clouds.Length];
            int remaining=1_000_000;
            for (int i=0;i<clouds.Length;i++)
            {
                if (Dictionary(clouds[i]) is not { Stream:null } set || Name(set.Get("Type")) != "PtData" ||
                    Name(set.Get("Subtype")) != "Cloud" || Resolve(set.Get("Names")) is not object?[] cols ||
                    Resolve(set.Get("XPTS")) is not object?[] values ||
                    (remaining-=cols.Length)<0 || values.Length>100_000 ||
                    (long)(cols.Length+1)*values.Length > remaining) throw Bad();
                remaining-=(cols.Length+1)*values.Length;
                var names=cols.Select(x => Resolve(x) is string s ? s : throw Bad()).ToArray();
                var rows=new PdfMapPoint[values.Length];
                for (int j=0;j<rows.Length;j++)
                {
                    if (Resolve(values[j]) is not object?[] row || row.Length != cols.Length) throw Bad();
                    double? lat=null,lon=null,alt=null;
                    for (int k=0;k<row.Length;k++)
                    {
                        switch (names[k])
                        {
                            case "LAT": lat=Scalar(row[k]); break;
                            case "LON": lon=Scalar(row[k]); break;
                            case "ALT": alt=Scalar(row[k]); break;
                        }
                    }
                    rows[j]=new(lat,lon,alt);
                }
                tables[i]=System.Array.AsReadOnly(rows);
            }
            return new(volume,system,display,preferred,boundary,pairs,tables,matrix);
        }
    }
}
