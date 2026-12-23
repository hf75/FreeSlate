using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Pivot;

public sealed partial class PivotCache
{
    const string IdentityUri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";

    XElement? Identity => Root.Child("extLst").Children("ext").Select(e => e.Child("pivotCacheDefinition")).FirstOrDefault(e => e != null);

    /// <summary>The number by which slicers and timelines name the cache; null where the file gives it none.</summary>
    internal uint? Identifier => Identity is { } element ? PivotMarkup.UInt(element, "pivotCacheId") : null;

    /// <summary>Gives the cache its number, where it has none yet, or takes it away with null; part of a change.</summary>
    internal void Identify(uint? id)
    {
        if (Identifier == id)
            return;
        PivotMarkup.SetExtension(Root, IdentityUri, "pivotCacheDefinition", "pivotCacheId", id?.ToString(CultureInfo.InvariantCulture), PivotMarkup.CacheOrder);
        Write();
    }

    /// <summary>A number no pivot cache of the workbook has: any, as Excel's are.</summary>
    internal static uint FreeIdentifier(Workbook book)
    {
        var taken = book.PivotCaches.Select(c => c.Identifier).ToHashSet();
        while (true)
        {
            var id = (uint)Random.Shared.Next(1 << 20, int.MaxValue);
            if (!taken.Contains(id))
                return id;
        }
    }
}
