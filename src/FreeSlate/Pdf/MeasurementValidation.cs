namespace FreeSlate
{
    /// <summary>Counts of distinct measure dictionaries and point sets.
    /// No map coordinates, WKT, unit strings or point attributes are exposed.</summary>
    public sealed record PdfMeasurementInspection(int Viewports, int Rectilinear, int Geospatial2D,
        int Geospatial3D, int Geographic, int Projected, int RegistrationPoints,
        int PointSets, int PointRows, int NumberFormats);
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal void CheckMeasurements(CancellationToken token) => new MeasurementChecks(this,diagnostics!,token).Run();

        // 12.9 and PDF 2.0 12.10. One definition can occur under several
        // owners. Dimensionality depends on the owner, not just the measure.
        sealed class MeasurementChecks(PdfFile file, PdfDiagnostics report, CancellationToken token)
        {
            readonly HashSet<Dict> viewports = [], coordinates = [], pointSets = [], formats = [];
            readonly HashSet<(Dict Source,bool Volume)> definitions = [];
            readonly HashSet<(Dict Owner,bool Volume)> seen = [];
            readonly bool modern = file.Version == "2.0";
            int budget = 2_000_000, textBudget = 32_000_000;
            int rectilinear, geo2d, geo3d, geographic, projected, registrationPoints, pointRows;

            void Step(int n = 1)
            {
                token.ThrowIfCancellationRequested();
                if ((budget -= n) < 0) throw new InvalidDataException("PDF measurement inspection limit.");
            }

            object? Get(Dict source,string key) => file.Resolve(source.Get(key));

            void Error(Dict d, string code, string message, string clause = "12.9") =>
                file.ContentViolation(clause,"measure."+code,message,d.Number ?? report.ObjectNumber);

            void Limit(Dict d, string code, string message, string clause = "12.9") =>
                file.ContentViolation(clause,"measure."+code,message,d.Number ?? report.ObjectNumber,"Limitation");

            void Text(Dict d,string key,bool required = false)
            {
                var value = Get(d,key);
                if (value == null && !required) return;
                if (value is byte[] bytes) file.CheckedText(bytes,owner:d.Number);
                else Error(d,"text",$"{key} must be a text string.");
            }

            bool Vector(object? value, int size, int minimum = 0, bool local = false)
            {
                if (value is not object?[] items || items.Length < minimum || items.Length % size != 0) return false;
                Step(items.Length);
                return items.All(x => file.Resolve(x) is double v && (!local || v is >= 0 and <= 1));
            }

            bool Exact(object? value, int size) =>
                value is object?[] items && items.Length == size && Vector(items,size);

            public void Run()
            {
                int? previous = report.ObjectNumber, page = report.Page;
                void Visit(Dict d, int? number, Action check)
                {
                    report.ObjectNumber = d.Number ?? number;
                    try { check(); }
                    catch (Exception ex) when (PdfDiagnostics.CanReport(ex) && budget >= 0 && textBudget >= 0)
                    {
                        report.Failure(ex);
                    }
                }
                try
                {
                    foreach (var (leaf,number) in file.livePages)
                    {
                        Step();
                        report.Page = number;
                        Visit(leaf,null,() =>
                        {
                            foreach (var raw in file.Array(leaf.Get("VP")))
                            {
                                Step();
                                if (file.Resolve(raw) is Dict { Stream:null } viewport && viewports.Add(viewport))
                                    Visit(viewport,leaf.Number,() => Viewport(viewport));
                            }
                            foreach (var raw in file.Array(leaf.Get("Annots")))
                            {
                                Step();
                                if (file.Resolve(raw) is Dict { Stream:null } item)
                                    Visit(item,leaf.Number,() => Annotation(item));
                            }
                        });
                    }
                    report.Page = null;
                    foreach (var (id,location) in file.index)
                    {
                        Step();
                        if (location.Offset < 0 || file.cache.GetValueOrDefault(id) is not Dict d ||
                            !d.ContainsKey("Measure") && !d.ContainsKey("PtData") && !d.ContainsKey("GEO")) continue;
                        Visit(d,id,() =>
                        {
                            if (d.Stream != null)
                            {
                                if (modern && Get(d,"Subtype") is "Image" or "Form") Owner(d);
                            }
                            else Annotation(d);
                        });
                    }
                }
                finally
                {
                    report.Page = page;
                    report.ObjectNumber = previous;
                    report.Measurements = new(viewports.Count,rectilinear,geo2d,geo3d,geographic,projected,
                        registrationPoints,pointSets.Count,pointRows,formats.Count);
                }
            }

            void Viewport(Dict d)
            {
                if (Get(d,"Type") is not (null or "Viewport")) Error(d,"viewportType","Expected Type Viewport.");
                if (!Exact(Get(d,"BBox"),4)) Error(d,"viewportBounds","A viewport requires a BBox rectangle.");
                Text(d,"Name");
                Owner(d);
            }

            void Annotation(Dict d)
            {
                if (!d.ContainsKey("Measure") && !d.ContainsKey("GEO")) return;
                if (Get(d,"Subtype") is "Line" or "Polygon" or "PolyLine") Owner(d,points:false);
                else if (modern && Get(d,"Subtype") is "3D" or "RichMedia") Owner(d,volume:true,points:false);
            }

            void Owner(Dict owner, bool volume = false, bool points = true)
            {
                if (!seen.Add((owner,volume))) return;
                string key = volume ? "GEO" : "Measure";
                bool geo = false;
                if (Get(owner,key) is { } value)
                {
                    if (value is not Dict { Stream:null } d)
                        Error(owner,"dictionary",$"{key} must refer to a measure dictionary.");
                    else
                    {
                        var subtype = Get(d,"Subtype");
                        geo = modern && subtype is "GEO";
                        if (definitions.Add((d,volume)))
                        {
                            if (Get(d,"Type") is not (null or "Measure"))
                                Error(d,"type","Expected Type Measure.");
                            if (geo) Geographic(d,volume);
                            else if (volume)
                                Error(d,"geoType","A 3D registration requires a geospatial measure dictionary.","12.10.2");
                            else if (subtype is null or "RL") Rectilinear(d);
                            else if (subtype is string)
                                Limit(d,"subtype","The measurement system is not supported.");
                            else Error(d,"subtype","Measure Subtype must be a name.");
                        }
                    }
                }
                if (!modern || !points || Get(owner,"PtData") is not { } raw) return;
                if (!geo) Error(owner,"pointOwner","PtData requires a GEO measure on the same object.","12.10.5");
                // 12.10.5 permits a single dictionary or an array.
                foreach (var element in raw as object?[] ?? [raw])
                {
                    Step();
                    if (file.Resolve(element) is Dict { Stream:null } set)
                    {
                        if (pointSets.Add(set)) Points(set);
                    }
                    else Error(owner,"pointSet","PtData must specify point dictionaries.","12.10.5");
                }
            }

            void Rectilinear(Dict d)
            {
                rectilinear++;
                Text(d,"R",required:true);
                foreach (string key in new[] {"X","Y","D","A","T","S"})
                {
                    var value = Get(d,key);
                    if (value == null && key is "Y" or "T" or "S") continue;
                    if (value is not object?[] { Length:>0 } elements)
                    {
                        Error(d,"units",$"{key} must contain at least one number format.");
                        continue;
                    }
                    Step(elements.Length);
                    for (int i=0;i<elements.Length;i++)
                    {
                        if (file.Resolve(elements[i]) is not Dict { Stream:null } format)
                        {
                            Error(d,"format","A number format must be a dictionary.");
                            continue;
                        }
                        if (formats.Add(format)) Format(format);
                        if (i > 0 && Get(format,"C") is double factor && factor <= 1)
                            Error(format,"unitOrder","Successive units must have decreasing granularity.");
                    }
                }
                if (Get(d,"O") is { } origin && !Exact(origin,2)) Error(d,"origin","O must contain two numbers.");
                if (Get(d,"CYX") is not (null or double)) Error(d,"conversion","CYX must be numeric.");
            }

            void Format(Dict d)
            {
                if (Get(d,"Type") is not (null or "NumberFormat"))
                    Error(d,"formatType","Expected Type NumberFormat.");
                Text(d,"U",required:true);
                foreach (string key in new[] {"RT","RD","PS","SS"}) Text(d,key);
                if (Get(d,"C") is not double) Error(d,"factor","C must be a number.");
                var fraction = Get(d,"F");
                if (fraction is not (null or "D" or "F" or "R" or "T") || Get(d,"FD") is not (null or bool) ||
                    Get(d,"O") is not (null or "P" or "S"))
                    Error(d,"formatOptions","Invalid fractional mode, fixed precision or label position.");
                if (Get(d,"D") is { } denom && (!file.IntegerValue(denom,1) ||
                    fraction is null or "D" && (double)denom % 10 != 0))
                    Error(d,"precision","D must be positive and for decimal output must be a multiple of ten.");
            }

            void Geographic(Dict d,bool volume)
            {
                const string clause = "12.10.2";
                if (volume) geo3d++;
                else geo2d++;
                bool projectedInput = Coordinate(d,"GCS");
                if (Get(d,"DCS") != null) Coordinate(d,"DCS");
                if (Get(d,"Bounds") is { } bounds && !Vector(bounds,2,6,local:true))
                    Error(d,"bounds","Bounds must describe a polygon in local unit coordinates.",clause);
                if (Get(d,"PDU") is { } display && (display is not object?[] { Length:3 } p ||
                    PdfMapUnits.Read(p.Select(x=>file.Name(x)).ToArray())==null))
                    Error(d,"displayUnits","PDU must specify a linear, area and angular unit in order.",clause);

                int dimension = volume ? 3 : 2;
                var global = Get(d,"GPTS");
                var local = Get(d,"LPTS");
                if (!Vector(global,dimension,dimension))
                    Error(d,"globalPoints","GPTS requires numeric registration points in the owner's dimensionality.",clause);
                // Errata Collection 3, 533. The local point list is mandatory.
                if (!Vector(local,dimension,dimension,local:!volume))
                    Error(d,"localPoints","LPTS requires local registration points in the owner's dimensionality.",clause);
                if (global is object?[] points && local is object?[] localPoints)
                {
                    if (points.Length != localPoints.Length)
                        Error(d,"pointCount","The two lists must contain corresponding points.",clause);
                    else registrationPoints += points.Length/dimension;
                }
                if (Get(d,"PCSM") is { } transform)
                {
                    if (!Exact(transform,12)) Error(d,"matrix","PCSM requires twelve numbers.",clause);
                    if (!projectedInput)
                        file.Advise("GeographicMatrix","A geographic CRS uses GPTS instead of PCSM.",d.Number);
                }
            }

            bool Coordinate(Dict d,string key)
            {
                if (Get(d,key) is not Dict { Stream:null } crs)
                {
                    Error(d,"coordinates",$"{key} must refer to a coordinate system dictionary.","12.10.2");
                    return false;
                }
                bool isProjected = Get(crs,"Type") is "PROJCS";
                if (!coordinates.Add(crs)) return isProjected;
                string clause = isProjected ? "12.10.4" : "12.10.3";
                if (isProjected) projected++;
                else if (Get(crs,"Type") is "GEOGCS") geographic++;
                else Error(crs,"crsType","Type must specify GEOGCS or PROJCS.",clause);
                var code = Get(crs,"EPSG");
                var text = Get(crs,"WKT");
                if (code == null && text == null || !isProjected && code != null && text != null)
                    Error(crs,"crsDefinition","Specify EPSG or WKT. A geographic system cannot specify both.",clause);
                if (code != null && !file.IntegerValue(code,1))
                    Error(crs,"epsg","The EPSG reference must be a positive integer.",clause);
                if (text is byte[] bytes && (textBudget -= bytes.Length)<0)
                    throw new InvalidDataException("PDF coordinate text budget exceeded.");
                if (text!=null)
                {
                    if (text is not byte[] data || !CoordinateText.Matches(data,isProjected,out int? authority))
                        Error(crs,"wkt","Expected an ASCII WKT definition of the declared coordinate system kind.",clause);
                    else if (isProjected && authority is int id && code is double n && id!=n)
                        Error(crs,"crsMismatch","The EPSG and root WKT identifiers disagree.",clause);
                }
                return isProjected;
            }

            void Points(Dict d)
            {
                const string clause = "12.10.5";
                if (Get(d,"Type") is not "PtData" || Get(d,"Subtype") is not "Cloud")
                    Error(d,"pointType","Expected a PtData dictionary of subtype Cloud.",clause);
                if (Get(d,"Names") is not object?[] names || Get(d,"XPTS") is not object?[] values)
                {
                    Error(d,"pointColumns","Point data require Names and XPTS arrays.",clause);
                    return;
                }
                Step(names.Length);
                var numeric = new bool[names.Length];
                for (int i=0;i<names.Length;i++)
                {
                    if (file.Resolve(names[i]) is not string name)
                        Error(d,"pointName","Point column identifiers must be names.",clause);
                    else if (name is "LAT" or "LON" or "ALT") numeric[i]=true;
                    else Limit(d,"pointExtension","The type of a private point attribute cannot be verified.",clause);
                }
                foreach (var item in values)
                {
                    Step();
                    if (file.Resolve(item) is not object?[] row || row.Length != names.Length)
                    {
                        Error(d,"pointWidth","Each XPTS row requires one value per Names entry.",clause);
                        continue;
                    }
                    Step(row.Length);
                    pointRows++;
                    for (int i=0;i<row.Length;i++)
                        if (numeric[i] && file.Resolve(row[i]) is not double)
                            Error(d,"pointValue","LAT, LON and ALT require numeric data.",clause);
                }
            }
        }
    }
}
