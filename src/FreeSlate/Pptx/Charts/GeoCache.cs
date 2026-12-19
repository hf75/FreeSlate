using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The geography a region map keeps with it (cx:geography/cx:geoCache): either inline uncompressed XML (cx:clear) or
/// base64 of raw deflated XML (cx:binary -> cx:clear) with every region's name, bounds, polygons, location query
/// results and hierarchy aliases. A polygon's rings (pcaRings: the count of outer rings, then the rings) are
/// point-compressed like the Bing Maps point compression algorithm, in the base64url alphabet with "_-" last: each
/// point one number of 5-bit groups (the last below 32) pairing the zigzagged latitude and longitude steps in 1e-5
/// degrees diagonally.
/// </summary>
sealed class GeoCache
{
    const string Alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-";

    /// <summary>A region: its name, entity id, bounds and polygons, each an outer ring followed by its holes (latitude, longitude).</summary>
    public sealed record Region(
        string Name,
        string Id,
        List<List<(double Lat, double Lon)>> Rings,
        double East = 180,
        double West = -180,
        double North = 90,
        double South = -90);

    /// <summary>A resolved location query mapping an input label (e.g. country/state/postal code) to an entity name or point.</summary>
    public sealed record LocationMatch(string Query, string EntityName, string? IsoCode, double? Lat, double? Lon);

    public List<Region> Regions { get; } = [];

    /// <summary>The sources the cached geography credits (cx:copyright), in alphabetical order.</summary>
    public List<string> Copyrights { get; } = [];

    /// <summary>Query strings resolved by cx:geoLocationQueryResults (normalized query -> match).</summary>
    public Dictionary<string, LocationMatch> Locations { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Entity names mapped to entity IDs from cx:geoChildEntitiesQueryResults (alias -> entityId).</summary>
    public Dictionary<string, string> EntityAliases { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Point-to-entity mappings from cx:geoDataPointToEntityQueryResults ((lat, lon) -> entityId).</summary>
    public List<(double Lat, double Lon, string EntityId)> PointToEntity { get; } = [];

    /// <summary>True when the cache was supplied as inline uncompressed cx:clear XML.</summary>
    public bool IsClearCache { get; private set; }

    /// <summary>True when cx:geoLocationQueryResults contained at least one location mapping.</summary>
    public bool HasLocationQueries => Locations.Count > 0;

    public static GeoCache? Read(XElement? geography)
    {
        var geoCache = geography?.Element(ChartExModel.Cx + "geoCache");
        if (geoCache == null)
            return null;

        XElement? root = null;
        var isClear = false;
        if (geoCache.Element(ChartExModel.Cx + "clear") is { } inlineClear)
        {
            root = inlineClear;
            isClear = true;
        }
        else if (geoCache.Element(ChartExModel.Cx + "binary")?.Value is { } binary && !string.IsNullOrWhiteSpace(binary))
        {
            byte[] packed;
            try
            {
                packed = Convert.FromBase64String(binary.Trim());
            }
            catch (FormatException)
            {
                return null;
            }
            // Office ends the stream without a final block: whatever inflates is kept.
            var inflated = new MemoryStream();
            try
            {
                using var deflate = new DeflateStream(new MemoryStream(packed), CompressionMode.Decompress);
                deflate.CopyTo(inflated);
            }
            catch (InvalidDataException)
            {
            }
            try
            {
                root = XElement.Parse(Encoding.UTF8.GetString(inflated.ToArray()));
            }
            catch (System.Xml.XmlException)
            {
                return null;
            }
        }
        if (root == null)
            return null;

        var cx = ChartExModel.Cx;
        var cache = new GeoCache { IsClearCache = isClear };
        var copyrights = new SortedSet<string>(StringComparer.Ordinal);

        static double AttrDouble(XElement e, string name, double fallback) =>
            double.TryParse((string?)e.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : fallback;

        foreach (var data in root.Descendants(cx + "geoData"))
        {
            var rings = new List<List<(double, double)>>();
            foreach (var polygon in data.Descendants(cx + "geoPolygon"))
            {
                var parts = ((string?)polygon.Attribute("pcaRings") ?? "").Split(',');
                for (var i = 1; i < parts.Length; i++)
                {
                    if (Decode(parts[i]) is { Count: > 2 } ring)
                        rings.Add(ring);
                }
            }
            foreach (var copyright in data.Descendants(cx + "copyright"))
            {
                if (copyright.Value.Trim() is { Length: > 0 } source)
                    copyrights.Add(source);
            }
            var name = (string?)data.Attribute("entityName") ?? "";
            var id = (string?)data.Attribute("entityId") ?? "";
            cache.Regions.Add(new Region(name, id, rings,
                AttrDouble(data, "east", 180), AttrDouble(data, "west", -180),
                AttrDouble(data, "north", 90), AttrDouble(data, "south", -90)));
            if (name.Length > 0 && id.Length > 0)
                cache.EntityAliases.TryAdd(name, id);
        }

        // Parse hierarchy aliases (English / canonical names -> entityId).
        foreach (var entity in root.Descendants(cx + "geoHierarchyEntity"))
        {
            var name = (string?)entity.Attribute("entityName") ?? "";
            var id = (string?)entity.Attribute("entityId") ?? "";
            if (name.Length > 0 && id.Length > 0)
                cache.EntityAliases.TryAdd(name, id);
        }

        // Parse point-to-entity mappings.
        foreach (var res in root.Descendants(cx + "geoDataPointToEntityQueryResult"))
        {
            var q = res.Element(cx + "geoDataPointQuery");
            var to = res.Element(cx + "geoDataPointToEntityQuery");
            if (q != null && to != null
                && double.TryParse((string?)q.Attribute("latitude"), NumberStyles.Float, CultureInfo.InvariantCulture, out var lat)
                && double.TryParse((string?)q.Attribute("longitude"), NumberStyles.Float, CultureInfo.InvariantCulture, out var lon)
                && (string?)to.Attribute("entityId") is { Length: > 0 } eid)
            {
                cache.PointToEntity.Add((lat, lon, eid));
            }
        }

        // Parse location query results (data category string -> entity name / lat,lon / ISO code).
        foreach (var res in root.Descendants(cx + "geoLocationQueryResult"))
        {
            var q = res.Element(cx + "geoLocationQuery");
            var loc = res.Element(cx + "geoLocations")?.Element(cx + "geoLocation");
            if (q == null || loc == null)
                continue;
            var key = ((string?)q.Attribute("postalCode") ?? (string?)q.Attribute("adminDistrict2")
                ?? (string?)q.Attribute("adminDistrict1") ?? (string?)q.Attribute("countryRegion") ?? "").Trim();
            var entityName = (string?)loc.Attribute("entityName") ?? "";
            var iso = (string?)loc.Element(cx + "address")?.Attribute("isoCountryCode");
            double? lat = double.TryParse((string?)loc.Attribute("latitude"), NumberStyles.Float, CultureInfo.InvariantCulture, out var la) ? la : null;
            double? lon = double.TryParse((string?)loc.Attribute("longitude"), NumberStyles.Float, CultureInfo.InvariantCulture, out var lo) ? lo : null;
            if (key.Length > 0)
                cache.Locations.TryAdd(key, new LocationMatch(key, entityName, iso, lat, lon));
        }

        cache.Copyrights.AddRange(copyrights);
        return cache;
    }

    /// <summary>Resolves a region for a location query string using cached geoLocationQueryResults, point-to-entity results, and entity aliases.</summary>
    public Region? ResolveRegion(string? category, string? explicitEntityId, bool allowDirectNameMatch)
    {
        if (!string.IsNullOrWhiteSpace(explicitEntityId))
        {
            var byId = Regions.FirstOrDefault(r => string.Equals(r.Id, explicitEntityId.Trim(), StringComparison.OrdinalIgnoreCase));
            if (byId != null)
                return byId;
        }
        if (string.IsNullOrWhiteSpace(category))
            return null;
        var key = category.Trim();
        if (Locations.TryGetValue(key, out var match))
        {
            // Try matching via point-to-entity coordinates first, then entity name / aliases.
            if (match.Lat is { } mLat && match.Lon is { } mLon)
            {
                var p2e = PointToEntity.FirstOrDefault(p => Math.Abs(p.Lat - mLat) < 1e-4 && Math.Abs(p.Lon - mLon) < 1e-4);
                if (!string.IsNullOrEmpty(p2e.EntityId))
                {
                    var byPoint = Regions.FirstOrDefault(r => string.Equals(r.Id, p2e.EntityId, StringComparison.OrdinalIgnoreCase));
                    if (byPoint != null)
                        return byPoint;
                }
            }
            if (!string.IsNullOrEmpty(match.EntityName))
            {
                if (EntityAliases.TryGetValue(match.EntityName, out var aliasId))
                {
                    var byAlias = Regions.FirstOrDefault(r => string.Equals(r.Id, aliasId, StringComparison.OrdinalIgnoreCase));
                    if (byAlias != null)
                        return byAlias;
                }
                var byName = Regions.FirstOrDefault(r => string.Equals(r.Name, match.EntityName, StringComparison.OrdinalIgnoreCase));
                if (byName != null)
                    return byName;
            }
        }
        if (allowDirectNameMatch)
        {
            var directId = Regions.FirstOrDefault(r => string.Equals(r.Id, key, StringComparison.OrdinalIgnoreCase));
            if (directId != null)
                return directId;
            if (EntityAliases.TryGetValue(key, out var aliasId))
            {
                var byAlias = Regions.FirstOrDefault(r => string.Equals(r.Id, aliasId, StringComparison.OrdinalIgnoreCase));
                if (byAlias != null)
                    return byAlias;
            }
            return Regions.FirstOrDefault(r => string.Equals(r.Name, key, StringComparison.OrdinalIgnoreCase));
        }
        return null;
    }

    /// <summary>One point-compressed ring; null where it does not decode.</summary>
    public static List<(double Lat, double Lon)>? Decode(string value)
    {
        var points = new List<(double, double)>();
        long latitude = 0, longitude = 0;
        var index = 0;
        while (index < value.Length)
        {
            long n = 0;
            var shift = 0;
            while (true)
            {
                if (index >= value.Length || shift > 60)
                    return null;
                var b = Alphabet.IndexOf(value[index++]);
                if (b < 0)
                    return null;
                n |= (long)(b & 31) << shift;
                shift += 5;
                if (b < 32)
                    break;
            }
            var diagonal = (long)((Math.Sqrt(8.0 * n + 5) - 1) / 2);
            while (diagonal > 0 && diagonal * (diagonal + 1) / 2 > n)
                diagonal--;
            while ((diagonal + 1) * (diagonal + 2) / 2 <= n)
                diagonal++;
            n -= diagonal * (diagonal + 1) / 2;
            var dy = n;
            var dx = diagonal - dy;
            dx = (dx >> 1) ^ -(dx & 1);
            dy = (dy >> 1) ^ -(dy & 1);
            longitude += dx;
            latitude += dy;
            points.Add((latitude * 1e-5, longitude * 1e-5));
        }
        return points;
    }

    /// <summary>Encodes a ring of (latitude, longitude) degrees into Bing Maps point-compressed format.</summary>
    public static string Encode(IReadOnlyList<(double Lat, double Lon)> points)
    {
        var sb = new StringBuilder(points.Count * 4);
        long prevLat = 0, prevLon = 0;
        foreach (var (latDeg, lonDeg) in points)
        {
            var lat = (long)Math.Round(latDeg * 1e5);
            var lon = (long)Math.Round(lonDeg * 1e5);
            var dLat = lat - prevLat;
            var dLon = lon - prevLon;
            prevLat = lat;
            prevLon = lon;
            var x = (dLon << 1) ^ (dLon >> 63);
            var y = (dLat << 1) ^ (dLat >> 63);
            var diag = x + y;
            var n = diag * (diag + 1) / 2 + y;
            do
            {
                var chunk = (int)(n & 31);
                n >>= 5;
                if (n > 0)
                    chunk |= 32;
                sb.Append(Alphabet[chunk]);
            } while (n > 0);
        }
        return sb.ToString();
    }
}
