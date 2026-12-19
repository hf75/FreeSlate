using Rule = FreeSlate.Pdf.EditionModel.Rule;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class EditionChecks
    {
        static readonly HashSet<string> legacyTypes = TypeNames(r=>r.Earliest.Length!=0 && r.Earliest!="2.0");
        static readonly HashSet<string> modernTypes = TypeNames(r=>r.Earliest=="2.0");
        static readonly HashSet<string> profileTypes = TypeNames(r=>r.Profile.Length!=0);

        static HashSet<string> TypeNames(Func<Rule,bool> eligible) => EditionModel.Roles.Values
            .SelectMany(role => role.Rules.TryGetValue("Type",out var entry) && eligible(entry) ? entry.Selectors : [])
            .ToHashSet(StringComparer.Ordinal);

        // A key named Type in an open resource map is a resource identifier.
        // Only a named schema entry or an identified private payload declares
        // a discriminator. Do not treat arbitrary maps as typed objects.
        void CheckDiscriminator(string role,Rule rule,object value)
        {
            if (value is not string name)
            {
                InvalidDiscriminator(rule.Key);
                return;
            }
            // Structure attribute Type depends on the owner and artifact
            // subtype. Its dedicated checks also cover edition additions.
            if (rule.Key=="Type" && role!="StructureAttributesDict" && rule.Selectors.Length!=0 &&
                !rule.Selectors.Contains(name,StringComparer.Ordinal))
                report.Add("7.3.7","DictionaryType",$"Unexpected Type for the {role} dictionary.");
        }

        void InvalidDiscriminator(string key) =>
            report.Add("7.3.7","Dictionary"+key,$"Expected a name as the value of {key}.");

        // Test an object only after its schema links are known. A private entry
        // can point back into the catalog, a resource-name directory, a name
        // tree or another standard object. The standard role wins in that case.
        readonly HashSet<object> privateObjects = [];
        readonly Queue<(object Value, int? Number, int? Page)> privateWork = [];

        void CheckPrivateType(object? raw)
        {
            Charge();
            var value=file.Resolve(raw);
            if (value is not (Dict or object?[]) || !privateObjects.Add(value)) return;
            if (privateObjects.Count>250000) throw new InvalidDataException("Private type inspection limit.");
            int? number=raw is Reference r ? r.Id : (value as Dict)?.Number ?? report.ObjectNumber;
            privateWork.Enqueue((value,number,report.Page));
        }

        void CheckPrivatePayloads()
        {
            if (privateWork.Count==0) return;
            var typed=new HashSet<object>();
            foreach (var (value,model) in reached)
            {
                Charge();
                if (model.Name is not ("_UniversalDictionary" or "_UniversalArray" or "Stream"))
                    typed.Add(value);
            }
            foreach (var (value,_) in directories)
            {
                Charge();
                typed.Add(value);
            }
            var saved=(report.ObjectNumber,report.Page);
            try
            {
                while (privateWork.TryDequeue(out var item))
                {
                    Charge();
                    if (typed.Contains(item.Value)) continue;
                    (report.ObjectNumber,report.Page)=(item.Number,item.Page);
                    if (item.Value is object?[] items)
                    {
                        foreach (var part in items) CheckPrivateType(part);
                        continue;
                    }
                    var d=(Dict)item.Value;
                    var type=file.Resolve(d.Get("Type"));
                    if (type is string name) PrivateTypeName(name);
                    else if (type!=null) InvalidDiscriminator("Type");
                    if (file.Resolve(d.Get("Subtype")) is not (null or string)) InvalidDiscriminator("Subtype");
                    foreach (var part in d.Values) CheckPrivateType(part);
                }
            }
            finally { (report.ObjectNumber,report.Page)=saved; }
        }

        void PrivateTypeName(string name)
        {
            bool modern=file.Version=="2.0";
            string basis=legacyTypes.Contains(name) || modern && modernTypes.Contains(name)
                ? "Standard" : report.Registrations.Registered(name,modern,false);
            if (basis=="Unverified" && profileTypes.Contains(name)) basis="KnownProfile";
            report.Registrations.Record("PrivateType",basis);
            if (basis=="Unverified")
                report.Advise("PrivateTypeUnverified",
                    "The private Type could not be verified against known types and supplied developer registrations.",
                    clause:"7.3.7");
        }
    }
}
