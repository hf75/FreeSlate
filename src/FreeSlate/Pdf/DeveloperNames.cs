namespace FreeSlate
{
    /// <summary>A group of candidate extensions from typed dictionary contexts
    /// in the effective graph. Only the prefix survives in the report.
    /// A declaration is a hint, not proof of the meaning of an extension.</summary>
    public sealed record PdfDeveloperName(string Class, string Prefix, string Registration, bool Declared,
        string Role, string Position, int? ObjectNumber, int? Page, int Occurrences);

    public static partial class PdfDeveloperRegistry
    {
        /// <summary>Classify an already decoded PDF name chosen by a developer.
        /// Callers exclude ISO names, resource identifiers and other contexts
        /// with explicit exceptions before calling. Each char is a byte.</summary>
        public static string Classify(string name, bool pdf20)
        {
            ArgumentNullException.ThrowIfNull(name);
            if (name.Length == 0 || name.AsSpan().IndexOfAnyExceptInRange((char)1,(char)255) >= 0)
                return "Invalid";
            if (name.StartsWith("XX",StringComparison.Ordinal)) return "Third";
            if (name.Length < 4) return "Unclassified";
            bool second = pdf20 ? name.AsSpan(0,Math.Min(5,name.Length)).IndexOfAny('_',':') >= 0
                : name.Length >= 5 && name[4] == '_';
            return second ? "Second" : "Unclassified";
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        sealed partial class EditionChecks
        {
            readonly Dictionary<(string Prefix, string Role, string Position),PdfDeveloperName> developerNames = [];
            readonly HashSet<(Dict Dictionary,string Selector)> developerValues = [];

            void DeveloperName(string name, string role, string position, int? number)
            {
                if (name.Length < 2) return;
                var kind = PdfDeveloperRegistry.Classify(name,file.Version=="2.0");
                if (kind is not ("Second" or "Third")) return;
                string prefix = kind == "Third" ? "XX" : name[..4];
                var key = (prefix,role,position);
                if (developerNames.TryGetValue(key,out var item))
                    developerNames[key] = item with { Occurrences=item.Occurrences+1 };
                else if (developerNames.Count < 2048)
                {
                    bool declared = kind == "Second" && file.Catalog.Get("Extensions") is Dict extensions &&
                        extensions.Get(prefix) is Dict or object?[];
                    developerNames[key] = new(kind,prefix,kind=="Third" ? "Private" : report.Registrations.Prefix(prefix),
                        declared,role,position,number,report.Page,1);
                }
                else report.DeveloperNamesOmitted++;
            }

            // E.1 and E.2 also apply to extension names used as values.
            // Limit classification to typed selectors. A resource name, a
            // role-map key or an arbitrary value inside private data is not
            // automatically a developer extension. Count only the prefix,
            // not the rest of the developer's name or any private payload.
            void ExtensionSelector(string role, string key, object target)
            {
                if (role=="SigFieldSeedValue" && key=="SubFilter" && target is object?[] values)
                {
                    foreach (var value in values)
                    {
                        Charge();
                        if (file.Resolve(value) is string handler)
                            DeveloperName(handler,role,key,report.ObjectNumber);
                    }
                    return;
                }
                if (target is not string name) return;
                if (role == "CertSeedValue" && key == "URLType" && name != "Browser")
                {
                    bool modern = file.Version == "2.0";
                    string clause = modern ? "12.7.5.5" : "12.7.4.5";
                    string kind = PdfDeveloperRegistry.Classify(name, modern);
                    DeveloperName(name, role, key, report.ObjectNumber);
                    if (kind == "Invalid")
                        report.Add(clause, "InvalidCertificateUrlType", "Expected a nonempty certificate URL type name.");
                    else if (kind == "Unclassified" || kind == "Second" &&
                        report.Registrations.Prefix(name[..4]) == "Unverified")
                    {
                        const string note = "No matching registration is available for this certificate URL selector.";
                        if (report.Registrations.Supplement?.RequireEvidence == true)
                            report.Add(clause, "CertificateUrlTypeUnknown", note, "Limitation");
                        else report.Advise("CertificateUrlTypeUnknown", note, clause: clause);
                    }
                    return;
                }
                if ((role,key) is ("FileSpecification","FS" or "AFRelationship") or
                    ("StructElem","S") or ("StructureAttributesDict","O") or
                    ("Signature" or "DocTimeStamp" or "EncryptionStandard" or "EncryptionPublicKey","Filter" or "SubFilter") or
                    ("SigFieldSeedValue","Filter") ||
                    role=="OutputIntents" && key=="S" && name is not ("GTS_PDFX" or "GTS_PDFA1" or "ISO_PDFE1"))
                    DeveloperName(name,role,key,report.ObjectNumber);
            }

            // A new action or annotation may be unknown to the model. Its
            // defining name is the value of S or Subtype. Do not treat other
            // name-valued entries such as font and colour identifiers as such.
            void UnknownSelector(Dict d, string[] candidates)
            {
                bool annotation = candidates[0].StartsWith("Annot",StringComparison.Ordinal);
                if (!annotation && !candidates[0].StartsWith("Action",StringComparison.Ordinal)) return;
                var selector = annotation ? "Subtype" : "S";
                if (file.Resolve(d.Get(selector)) is not string name ||
                    (annotation ? EditionModel.Annotations : EditionModel.Actions).ContainsKey(name) ||
                    !developerValues.Add((d,selector))) return;
                DeveloperName(name,annotation ? "Annotation":"Action",selector,d.Number ?? report.ObjectNumber);
            }
        }
    }
}
