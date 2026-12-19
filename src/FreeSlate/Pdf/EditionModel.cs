using System.Globalization;
using System.IO.Compression;
using System.Text.Json;

namespace FreeSlate
{
    /// <summary>A version-specific deprecation, aggregated across matching objects.
    /// Key and Value identify standard entries only. These observations are advisory.</summary>
    public sealed record PdfDeprecatedFeature(string Role, string Key, string? Value, string Since,
        int? FirstObject, int? FirstPage, int Occurrences);

    /// <summary>A profile or vendor-specific feature outside the effective core edition.
    /// A candidate does not establish that the document conforms to the named profile.</summary>
    public sealed record PdfExtensionFeature(string Role, string Key, string Profile, string? BaseVersion,
        int? FirstObject, int? FirstPage, int Occurrences);
}

namespace FreeSlate.Pdf
{
    // Generated from the pinned Arlington object model with edition corrections.
    // Only schema names and fixed metadata are loaded. The XML expression language
    // is never evaluated against document data.
    static class EditionModel
    {
        internal sealed record Rule(string Key, string Earliest, string Deprecated, string Profile, string Floor,
            Dictionary<string,string[]> Links, string[] Selectors, Dictionary<string,string> OldValues,bool Mandatory);

        internal sealed class Role(string name)
        {
            internal string Name { get; } = name;
            internal readonly Dictionary<string,Rule> Rules = new(StringComparer.Ordinal);
            internal readonly List<Rule> Indicators = [];
            internal string Earliest = "";
            internal int RepeatAt = -1;
            internal Rule[] Repeated = [];
            internal Rule? Wildcard;
            internal bool PrimitiveSequence;
            internal Rule? Item(int position)
            {
                if (RepeatAt >= 0 && position >= RepeatAt)
                    return Repeated[(position - RepeatAt) % Repeated.Length];
                if (Rules.Count == 1 && Wildcard != null) return Wildcard;
                return Rules.TryGetValue(position.ToString(CultureInfo.InvariantCulture),out var rule) ? rule : Wildcard;
            }
        }

        internal static readonly Dictionary<string,Role> Roles = Load();

        internal static readonly Dictionary<string,string> Annotations = NamedRoles("Annot","Subtype");
        internal static readonly Dictionary<string,string> Actions = NamedRoles("Action","S");
        static Dictionary<string,string> NamedRoles(string prefix,string discriminant)
        {
            var names = new Dictionary<string,string>(StringComparer.Ordinal);
            foreach (var role in Roles.Values)
                if (role.Name.StartsWith(prefix,StringComparison.Ordinal) &&
                    role.Rules.TryGetValue(discriminant,out var rule) && rule.Selectors is [var selector])
                    names.TryAdd(selector,role.Name);
            return names;
        }

        static Dictionary<string,Role> Load()
        {
            using var compressed = typeof(EditionModel).Assembly.GetManifestResourceStream("PdfVersionMap.bin")
                ?? throw new InvalidOperationException("Missing PDF edition map.");
            using var stream = new ZLibStream(compressed, CompressionMode.Decompress);
            using var model = JsonDocument.Parse(stream);
            var result = new Dictionary<string,Role>(StringComparer.Ordinal);
            static string[] Names(JsonElement list) => list.EnumerateArray().Select(v=>v.GetString()!).ToArray();
            foreach (var node in model.RootElement.EnumerateObject())
            {
                var role = result[node.Name] = new Role(node.Name);
                var repeated = new SortedDictionary<int,Rule>();
                foreach (var field in node.Value.EnumerateObject())
                {
                    var v = field.Value;
                    var links = v[4].EnumerateObject().ToDictionary(p=>p.Name,p=>Names(p.Value),StringComparer.Ordinal);
                    var old = v[6].EnumerateObject().ToDictionary(p=>p.Name,p=>p.Value.GetString()!,StringComparer.Ordinal);
                    var rule = role.Rules[field.Name] = new Rule(field.Name, v[0].GetString()!, v[1].GetString()!,
                        v[2].GetString()!, v[3].GetString()!, links, Names(v[5]), old,v[7].GetBoolean());
                    if (rule.Selectors.Length > 0) role.Indicators.Add(rule);
                    if (rule.Key == "*") role.Wildcard = rule;
                    else if (rule.Key.EndsWith('*')) repeated.Add(int.Parse(rule.Key[..^1],CultureInfo.InvariantCulture),rule);
                    if (rule.Earliest.Length > 0 && (role.Earliest.Length == 0 ||
                        string.CompareOrdinal(rule.Earliest,role.Earliest) < 0)) role.Earliest = rule.Earliest;
                }
                role.PrimitiveSequence = role.Rules.Values.All(entry=>entry.Links.Count==0 &&
                    entry.OldValues.Count==0 && entry.Deprecated.Length==0 && entry.Profile.Length==0);
                if (repeated.Count > 0)
                {
                    role.RepeatAt = repeated.Keys.First();
                    role.Repeated = repeated.Values.ToArray();
                }
            }
            return result;
        }
    }
}
