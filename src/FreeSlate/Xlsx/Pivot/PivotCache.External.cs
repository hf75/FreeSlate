using System.Globalization;

namespace FreeSlate.Xlsx.Pivot;

public sealed partial class PivotCache
{
    /// <summary>The number of the connection the cache takes its records from, -1 where it takes them from elsewhere.</summary>
    internal int ConnectionId => Root.Element(Main + "cacheSource") is { } source && (string?)source.Attribute("type") == "external" &&
        int.TryParse((string?)source.Attribute("connectionId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) ? id : -1;
}
