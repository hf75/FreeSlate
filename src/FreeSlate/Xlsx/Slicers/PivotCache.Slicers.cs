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
}
