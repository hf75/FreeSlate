using Rule = FreeSlate.Pdf.EditionModel.Rule;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    int inlineRegistrationBudget=1_000_000;

    // Inline DP/BDC dictionaries are inside a content program and have no
    // object graph link from Resources. Walk their direct containers only.
    void CheckInlineRegistration(Dict list,int? owner)
    {
        var report=diagnostics!;
        int? saved=report.ObjectNumber;
        report.ObjectNumber=owner ?? saved;
        try
        {
            if (!list.Values.Any(v=>v is Dict or object?[]))
            {
                EditionChecks.CheckPayloadSelectors(list,this,report);
                return;
            }
            var pending=new Stack<object>();
            pending.Push(list);
            while (pending.TryPop(out var part))
            {
                if (part is Dict d)
                {
                    EditionChecks.CheckPayloadSelectors(d,this,report);
                    foreach (var value in d.Values) Visit(value);
                }
                else foreach (var value in (object?[])part) Visit(value);
            }

            void Visit(object? value)
            {
                if (--inlineRegistrationBudget<0)
                    throw new InvalidDataException("Inline registration inspection limit.");
                if ((inlineRegistrationBudget&4095)==0) report.Cancellation.ThrowIfCancellationRequested();
                if (value is Dict or object?[]) pending.Push(value);
            }
        }
        finally { report.ObjectNumber=saved; }
    }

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
            int? number=(value as Dict)?.Number ?? (raw is Reference r ? r.Id : report.ObjectNumber);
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
                    CheckPayloadSelectors(d,file,report);
                    foreach (var part in d.Values) CheckPrivateType(part);
                }
            }
            finally { (report.ObjectNumber,report.Page)=saved; }
        }

        // 7.3.7 requires a name for both selectors, but restricts the
        // registration of Type alone. Subtype belongs to its own type.
        internal static void CheckPayloadSelectors(Dict d,PdfFile file,PdfDiagnostics report)
        {
            if (file.Resolve(d.Get("Subtype")) is not (null or string))
                report.Add("7.3.7","DictionarySubtype","Expected a name as the value of Subtype.");
            if (file.Resolve(d.Get("Type")) is not { } type) return;
            if (type is not string name)
            {
                report.Add("7.3.7","DictionaryType","Expected a name as the value of Type.");
                return;
            }
            // Tables 330 / 363 also define artifact property-list types.
            bool modern=file.Version=="2.0";
            string basis=name is "Pagination" or "Layout" or "Background" ||
                legacyTypes.Contains(name) || modern && modernTypes.Contains(name)
                ? "Standard" : report.Registrations.Registered(name,modern,false);
            if (basis=="Unverified" && profileTypes.Contains(name)) basis="KnownProfile";
            report.Registrations.Record("PrivateType",basis,report);
            if (basis=="Unverified")
                report.Advise("PrivateTypeUnverified",
                    "The private Type could not be verified against known types and supplied developer registrations.",
                    clause:"7.3.7");
        }
    }
}
