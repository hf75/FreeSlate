namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        internal static bool StandardMarkupRole(string tag,bool modern) => StructureReader.StandardMarkupRole(tag,modern);
        sealed partial class StructureReader
        {
            internal static bool StandardMarkupRole(string tag,bool modern) =>
                LegacyType(tag) || modern && KnownRole(tag,PdfStructureElement.Pdf2Namespace);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        readonly HashSet<string> markupRoles = new(StringComparer.Ordinal);
        readonly Dictionary<(string Tag,string Key),byte> propertyShapes = [];
        readonly HashSet<(string Tag,Dict List)> namedProperties = [];
        int propertyWork = 500_000;
        long propertyBytes = 16*1024*1024;
        bool warnedTag, warnedProperty;

        // A tag can be defined by the logical structure including a scoped
        // RoleMapNS. It need not also carry a developer prefix (EC3 334).
        internal void MarkupRole(string role)
        {
            if (markupRoles.Count < 250_000) markupRoles.Add(role);
        }

        internal void CheckMarkedTag(string tag, int? owner)
        {
            bool modern = Version == "2.0";
            if (modern && warnedTag) return;
            bool standard = tag is "Artifact" or "OC" or "ReversedChars" or "Span" or "Tx" ||
                // Part 1, 14.6.3 names the outer clipping sequence and its
                // individual lines. EC3 Table 352a records their removal.
                (modern ? tag == "AF" : tag is "TagSuspect" or "Clip" or "Pgf") ||
                PdfDocument.StandardMarkupRole(tag,modern);
            if (modern)
            {
                if (standard || markupRoles.Contains(tag) || PdfDeveloperRegistry.Classify(tag,true) == "Second") return;
            }
            else
            {
                // In 1.7 a document's RoleMap can explain a tag locally.
                // Keep that case distinct from an externally registered name.
                var audit=diagnostics!.Registrations;
                string basis=standard ? "Standard" : audit.Registered(tag,false,true);
                if (basis=="Unverified" && markupRoles.Contains(tag)) basis="DocumentRole";
                var saved=diagnostics.ObjectNumber;
                diagnostics.ObjectNumber=owner ?? saved;
                try { audit.Record("LegacyMarkedTag",basis,diagnostics); }
                finally { diagnostics.ObjectNumber=saved; }
                if (basis!="Unverified" || warnedTag) return;
            }
            warnedTag = true;
            // Lack of a public listing is inconclusive for old registrations.
            diagnostics!.Advise("MarkedTagName",modern ?
                "Prefer a second-class name for a tag not defined by ISO or the document's logical structure." :
                "Check the registration of a nonstandard marked-content tag with the producer.",
                owner,"14.6.1");
        }

        internal void CheckPropertyUse(string tag, Dict? list, bool named, int? owner)
        {
            if (list==null) return;
            if (!named) CheckInlineRegistration(list,owner);
            if (warnedProperty || propertyWork <= 0 || propertyBytes <= 0) return;
            if (named)
            {
                if (--propertyWork < 0 || (propertyBytes -= tag.Length) < 0 ||
                    !namedProperties.Add((tag,list))) return;
            }
            // 14.6.2 asks processors to use consistent types in private
            // property lists. Known features have their own unions and
            // type checks. Look for changes within one private convention.
            foreach (var (key,raw) in list)
            {
                if (--propertyWork < 0 || (propertyBytes -= tag.Length+key.Length) < 0) break;
                if (key is "MCID" or "ActualText" or "Alt" or "E" or "Lang" or "Metadata" or "MCAF" ||
                    tag is "OC" or "AF" or "Artifact" or "TagSuspect") continue;
                if (Resolve(raw) is not { } value) continue;
                byte kind = value switch
                {
                    bool => 1, double => 2, string => 3, byte[] => 4, object?[] => 5,
                    Dict { Stream: null } => 6, Dict => 7, _ => 0
                };
                if (kind == 0) continue;
                if (propertyShapes.TryGetValue((tag,key),out var first) && first != kind)
                {
                    warnedProperty = true;
                    diagnostics!.Advise("MarkedPropertyTypes",
                        "Check that the different types used for the same property of a marked-content tag are intentional.",
                        owner,"14.6.2");
                    return;
                }
                propertyShapes[(tag,key)]=kind;
            }
        }
    }
}
