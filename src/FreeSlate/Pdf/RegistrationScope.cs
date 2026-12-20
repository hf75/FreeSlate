using System.Globalization;
using System.Security.Cryptography;

namespace FreeSlate
{
    /// <summary>A key spelled Type can be a discriminator or an application-selected
    /// name in a map. The latter says nothing about dictionaries under the key.</summary>
    public enum PdfDictionaryTypeUse { TypeSelector = 1, NameMap }

    /// <summary>One dictionary in the effective revision. The path starts at
    /// the specified indirect object and crosses direct containers only.
    /// Use decoded byte keys in dictionaries and zero-based decimal indices in arrays.</summary>
    public readonly record struct PdfDictionaryTypeLocation(int ObjectNumber, PdfDictionaryTypeUse Usage,
        string[]? Path = null);

    /// <summary>Optional local evidence bound to one complete PDF. Role hints
    /// can resolve ambiguity but cannot grant ownership or change the ISO schema.</summary>
    public sealed class PdfRegistrationSource
    {
        readonly byte[] digest;
        internal readonly PdfDictionaryTypeLocation[] Roles;

        public PdfRegistrationSource(string sha256, IEnumerable<PdfDictionaryTypeLocation>? roles = null)
        {
            if (sha256 is not { Length:64 } || !sha256.All(char.IsAsciiHexDigit))
                throw new ArgumentException("Expected a PDF SHA-256 digest in hexadecimal.",nameof(sha256));
            digest=Convert.FromHexString(sha256);
            var locations=new List<PdfDictionaryTypeLocation>();
            var seen=new HashSet<(int,string)>();
            int bytes=1<<20, steps=65536;
            foreach (var role in roles ?? [])
            {
                if (locations.Count>=4096 || role.ObjectNumber<1 ||
                    role.Usage is not (PdfDictionaryTypeUse.NameMap or PdfDictionaryTypeUse.TypeSelector) ||
                    role.Path is { Length:>64 })
                    throw new ArgumentException("Invalid PDF dictionary role.",nameof(roles));
                var path=role.Path?.ToArray() ?? [];
                foreach (string key in path)
                    if (--steps<0 || key==null || (bytes-=key.Length)<0 ||
                        key.AsSpan().IndexOfAnyExceptInRange((char)1,(char)255)>=0)
                        throw new ArgumentException("Invalid dictionary location.",nameof(roles));
                // Preserve the difference between the root and a single empty name.
                if (!seen.Add((role.ObjectNumber,path.Length==0 ? "" : "\0"+string.Join('\0',path))))
                    throw new ArgumentException("Duplicate PDF dictionary location.",nameof(roles));
                locations.Add(role with { Path=path });
            }
            Roles=locations.ToArray();
        }

        internal bool Matches(ReadOnlySpan<byte> data) => SHA256.HashData(data).AsSpan().SequenceEqual(digest);
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        sealed partial class EditionChecks
        {
            // 7.3.5, 7.3.7 and Annex E.2. These standard keys name the
            // dictionary they introduce. Its own table has no Type entry.
            // Accept the same decoded name as a descriptive label only at
            // that exact edge. In particular Kids do not inherit ParentTree.
            Dictionary<Dict,string?> StandardKeyContexts()
            {
                var result=new Dictionary<Dict,string?>();
                // Catalog Tables 28/29, MarkInfo 321/353, preferences 150/147.
                Link(file.Catalog,"Catalog","MarkInfo");
                Link(file.Catalog,"Catalog","ViewerPreferences");
                // Structure root Tables 322/354 and number tree Table 37.
                Link(file.Dictionary(file.Catalog.Get("StructTreeRoot")),"StructTreeRoot","ParentTree",true);
                return result;

                void Link(Dict? owner,string role,string key,bool numberTree=false)
                {
                    if (owner==null || !EditionModel.Roles.TryGetValue(role,out var model) ||
                        !reached.Contains((owner,model)) || !model.Rules.TryGetValue(key,out var rule) ||
                        string.CompareOrdinal(file.Version,rule.Earliest)<0 ||
                        file.Dictionary(owner.Get(key)) is not { Stream:null } target || target.Get("Type")==null)
                        return;
                    if (numberTree ? !directories.Contains((target,rule)) :
                        !EditionModel.Roles.TryGetValue(key,out var child) || !reached.Contains((target,child)))
                        return;
                    // Null records conflicting incoming roles, never a match.
                    if (!result.TryAdd(target,key)) result[target]=null;
                }
            }

            // Keep the normal schema walk authoritative. A producer can explain
            // an otherwise ambiguous Type entry, never suppress an existing check.
            void CheckRemainingTypes(Dictionary<Dict,PdfDictionaryTypeUse> known,
                Dictionary<Dict,string?> labels, PdfNameRegistrations policy)
            {
                var roles=new Dictionary<Dict,PdfDictionaryTypeUse>();
                report.Page=null;
                foreach (var role in policy.Source?.Roles ?? [])
                {
                    report.ObjectNumber=role.ObjectNumber;
                    if (Locate(role) is not { } target || TypeValue(target)==null)
                        report.Add("7.3.7","DictionaryRoleUnavailable",
                            "The supplied role does not identify a dictionary with a Type entry.","Limitation");
                    else if (labels.ContainsKey(target) && role.Usage==PdfDictionaryTypeUse.NameMap)
                        report.Add("7.3.7","DictionaryRoleConflict",
                            "The supplied map role conflicts with a standard dictionary link.","Limitation");
                    else if (known.TryGetValue(target,out var usage))
                    {
                        if (usage!=role.Usage)
                            report.Add("7.3.7","DictionaryRoleConflict",
                                "The supplied Type role conflicts with a known dictionary role.","Limitation");
                    }
                    else roles.Add(target,role.Usage);
                }

                // CheckIndexedObjects has already tried every live entry. Never
                // retry a broken object stream for each member. Report the gap
                // and continue with the other successfully parsed dictionaries.
                foreach (var (id,location) in file.index)
                {
                    Charge();
                    if (location.Offset<0) continue;
                    report.ObjectNumber=id;
                    if (!file.cache.TryGetValue(id,out var value))
                    {
                        report.Add("7.3.7","RegistrationObjectUnreadable",
                            "An indexed object could not be inspected for Type entries.","Limitation");
                        continue;
                    }
                    if (!file.aliases.ContainsKey(id)) Visit(value,0);
                }
                report.ObjectNumber=null;
                Visit(file.trailer,0);

                void Visit(object? value,int depth)
                {
                    Charge();
                    if (depth>128) throw new InvalidDataException("PDF dictionary inspection depth limit.");
                    if (value is object?[] items)
                    {
                        foreach (var child in items) Visit(child,depth+1);
                    }
                    else if (value is Dict d)
                    {
                        bool labelled=labels.TryGetValue(d,out string? label);
                        if (labelled && label==null && TypeValue(d)!=null)
                        {
                            report.Registrations.Count("TypeCandidate","AmbiguousRole");
                            report.Add("7.3.7","DictionaryRoleConflict",
                                "The same Type entry is reached through conflicting dictionary roles.","Limitation");
                        }
                        else if (!known.ContainsKey(d) && TypeValue(d) is { } type)
                        {
                            if (type is string valueName && valueName==label)
                                report.Registrations.Count("TypeCandidate","StandardKey");
                            else if (roles.TryGetValue(d,out var role))
                            {
                                if (role==PdfDictionaryTypeUse.TypeSelector) CheckPayloadType(type,file,report);
                                else report.Registrations.Count("TypeCandidate","NameMap");
                            }
                            else
                            {
                                // A valid selector would pass either interpretation.
                                // A denial or a malformed selector needs its actual role
                                // before it can establish a file violation.
                                string basis=type is string name ? RegistrationBasis(name,file,report) : "Unverified";
                                if (basis=="Standard" && !labelled || basis=="CallerName" ||
                                    !policy.RequireExactNames && basis is "CallerPrefix" or "PublicListing")
                                    report.Registrations.Count("TypeCandidate",basis);
                                else
                                {
                                    report.Registrations.Count("TypeCandidate","UnknownRole");
                                    report.Add("7.3.7","DictionaryRoleUnknown",
                                        "The Type entry could be a discriminator or a name in a map.","Limitation");
                                }
                            }
                        }
                        foreach (var child in d.Values) Visit(child,depth+1);
                    }
                }
            }

            object? TypeValue(Dict dictionary)
            {
                var raw=dictionary.Get("Type");
                if (raw is not Reference r) return raw;
                // An unavailable live target is diagnosed at its own entry.
                if (!file.index.TryGetValue(r.Id,out var a) || a.Offset<0 || a.Generation!=r.Generation)
                    return null;
                return file.cache.GetValueOrDefault(r.Id);
            }

            Dict? Locate(PdfDictionaryTypeLocation role)
            {
                Charge();
                if (!file.index.TryGetValue(role.ObjectNumber,out var a) || a.Offset<0) return null;
                object? value=file.cache.GetValueOrDefault(role.ObjectNumber);
                if (file.aliases.ContainsKey(role.ObjectNumber)) return null;
                foreach (var step in role.Path!)
                {
                    Charge();
                    if (value is Dict dictionary) value=dictionary.Get(step);
                    else if (value is object?[] array && (step.Length==1 || !step.StartsWith('0')) &&
                        int.TryParse(step,NumberStyles.None,CultureInfo.InvariantCulture,out int i) &&
                        (uint)i<(uint)array.Length) value=array[i];
                    else return null;
                }
                return value as Dict;
            }
        }
    }
}
