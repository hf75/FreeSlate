using System.Globalization;
using Role = FreeSlate.Pdf.EditionModel.Role;
using Rule = FreeSlate.Pdf.EditionModel.Rule;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class EditionChecks
    {
        readonly record struct Item(object Value, Role Model, int? Number, int? Page);
        readonly Queue<Item> pending = [];
        readonly HashSet<(object Value, Role Model)> reached = [];
        readonly HashSet<(object Value,Rule Rule)> directories = [];
        readonly HashSet<(Dict Dictionary,string Feature)> notified = [];
        readonly Dictionary<(string Role,string Key,string? Value),PdfDeprecatedFeature> retired = [];
        readonly Dictionary<(string Role,string Key),PdfExtensionFeature> external = [];
        readonly HashSet<string> roles = new(StringComparer.Ordinal);

        // Visit only typed links from the effective trailer. A private entry
        // with a familiar spelling must not turn a vendor object into a page,
        // a signature, an action or a resource. Work is bounded across the graph.
        public void CheckLinkedFeatures()
        {
            // The linked walk charges dictionary entries and discriminators,
            // not just the shallow objects examined by Check(). Independently
            // bound the number of retained graph identities and rule visits.
            budget = 16_000_000;
            report.Page = null;
            report.ObjectNumber = null;
            PrepareClassicView();
            Enqueue(file.trailer,"FileTrailer");
            if (file.trailer.Get("Type") is "XRef") Enqueue(file.trailer,"XRefStream");
            try
            {
                while (pending.TryDequeue(out var item))
                {
                    Charge();
                    roles.Add(item.Model.Name);
                    report.Page = item.Page;
                    report.ObjectNumber = item.Number;
                    if (item.Value is Dict d)
                        DictionaryEntries(d,item.Model);
                    else
                    {
                        var values = (object?[])item.Value;
                        for (int i=0; i<values.Length; i++)
                        {
                            Charge();
                            if (item.Model.Item(i) is { } rule)
                                Entry(item.Model,rule,values[i],null);
                        }
                    }
                }
                CheckPrivatePayloads();
            }
            catch (Exception ex) when (report.Registrations.Supplement is { } policy &&
                (policy.InspectAllTypes || policy.Source?.Roles.Length>0 || policy.RequireEvidence ||
                 policy.RequireExactNames) && PdfDiagnostics.CanReport(ex))
            {
                report.Add("7.3.7","DictionaryInspectionIncomplete",
                    "The object graph could not be fully inspected for Type entries.","Limitation");
                throw;
            }
            finally
            {
                report.RolesExamined = roles.Count;
                report.DeprecatedFeatures = retired.Values.ToArray();
                report.ExtensionFeatures = external.Values.ToArray();
                report.DeveloperNames = developerNames.Values.ToArray();
            }
        }

        void Enqueue(object value, string role)
        {
            if (value is not (Dict or object?[]) || !EditionModel.Roles.TryGetValue(role,out var model) ||
                !reached.Add((value,model))) return;
            if (reached.Count > 1_000_000) throw new InvalidDataException("PDF version graph identity limit.");
            if (value is object?[] && model.PrimitiveSequence) return;
            int? number = (value as Dict)?.Number ?? report.ObjectNumber;
            int? pageNumber = report.Page;
            if (value is Dict page && file.livePages.TryGetValue(page,out int at)) pageNumber = at;
            pending.Enqueue(new(value,model,number,pageNumber));
        }

        void DictionaryEntries(Dict owner, Role role)
        {
            if (owner.Stream != null && file.Version != "2.0") Filters(owner);
            if (role.Name=="EncryptionPublicKey" && file.Name(owner.Get("SubFilter")) is string format)
            {
                // EC3 #219 distinguishes the three public-key formats.
                string? since=format switch
                {
                    "adbe.pkcs7.s3"=>"1.3", "adbe.pkcs7.s4"=>"1.4", "adbe.pkcs7.s5"=>"1.5", _=>null
                };
                if (since!=null) Require(owner,format,"7.6",since);
            }
            foreach (var (key,raw) in owner)
            {
                Charge();
                // Table 20: a file cannot override the built-in Identity
                // filter, even with a dictionary bearing a familiar Type.
                if (key=="Identity" && role.Name is "CryptFilterMap" or "CryptFilterPublicKeyMap") continue;
                // EC3 #619. The soft-mask table ignores the two entries
                // for imaging and marks them deprecated for PDF 2.0.
                if (role.Name == "XObjectImageSoftMask" && key is "ID" or "OPI")
                {
                    if (key=="ID") file.softMaskIdentifiers.Add(owner);
                    if (file.Resolve(raw) != null) Deprecation(role.Name,key,null,"2.0");
                    continue;
                }
                if (role.Rules.TryGetValue(key,out var rule)) Entry(role,rule,raw,owner);
                else if (role.Wildcard != null) Entry(role,role.Wildcard,raw,owner);
                // Open sets (e.g. resource maps and document information),
                // standardized fields and data under private keys are exempt.
                else if (raw != null && role.Name != "XRefStream")
                {
                    bool extension=PdfDeveloperRegistry.Classify(key,file.Version=="2.0") is "Second" or "Third";
                    if (!extension && report.Registrations.Supplement?.IsPayloadKey(key)!=true) continue;
                    if (raw is Reference && file.Resolve(raw)==null) continue;
                    if (extension) DeveloperName(key,role.Name,"Key",report.ObjectNumber);
                    CheckPrivateType(raw);
                }
            }
            if (role.Name == "AnnotWidget" && owner.Get("FT") != null)
                Enqueue(owner,FieldRole(owner));
            if (role.Name == "Field" && file.Name(owner.Get("Subtype"))=="Widget")
                Enqueue(owner,"AnnotWidget");
            // Table 7 short filter names are confined to inline content.
            // DecodeParms alone cannot discriminate the parameter dictionaries.
            if (owner.Stream != null)
            {
                FilterParameters(owner,"Filter","DecodeParms");
                FilterParameters(owner,"FFilter","FDecodeParms");
            }
        }

        void FilterParameters(Dict d, string filterKey, string parameterKey)
        {
            var parameters = file.Resolve(d.Get(parameterKey));
            if (parameters == null) return;
            var filter = file.Resolve(d.Get(filterKey));
            void Link(object? key,object? raw)
            {
                Charge();
                if (file.Dictionary(raw) is not { Stream:null } target) return;
                string role = file.Name(key) switch
                {
                    "FlateDecode" => "FilterFlateDecode", "LZWDecode" => "FilterLZWDecode",
                    "Crypt" => "FilterCrypt", "CCITTFaxDecode" => "FilterCCITTFaxDecode",
                    "JBIG2Decode" => "FilterJBIG2Decode", "DCTDecode" => "FilterDCTDecode", _ => ""
                };
                if (role.Length != 0) Enqueue(target,role);
            }
            if (parameters is object?[] items && filter is object?[] names)
                for (int i=0; i<Math.Min(items.Length,names.Length); i++) Link(names[i],items[i]);
            else Link(filter,parameters);
        }

        void Entry(Role model, Rule rule, object? raw, Dict? owner)
        {
            string name = model.Name;
            if (classicObjects!=null && owner!=null && raw is Reference link)
                CheckClassicEntry(name,rule,owner,link);
            // Table 125a in EC3 makes these optional in PDF 2.0. FontChecks
            // and the CMap parser check them against the program. The
            // older edition uses only UseCMap and the common stream keys.
            if (name == "ToUnicodeCMapStream" && rule.Key is "Type" or "CMapName" or "WMode" or "CIDSystemInfo") return;
            if (file.Resolve(raw) is not { } target) return;
            report.VersionEntriesExamined++;
            if (owner != null && target is string or object?[]) ExtensionSelector(name,rule.Key,target);
            // Table 47 (1.7) uses the name Subtype for a four-byte Mac OS
            // code stored as an integer, checked in AttachmentValidation.
            if (owner != null && (rule.Key == "Type" || rule.Key == "Subtype" && name != "Mac"))
                CheckDiscriminator(name,rule,target);
            // The Properties directory is keyed by resource identifiers.
            // Its values, unlike those keys, can declare a dictionary type.
            if ((name,rule.Key) is ("Data","Private" or "*") or ("DictionaryOfDictionaries","*") or
                ("UserProperty","V") or ("DPM","*")) CheckPrivateType(raw);
            // Procedure sets are obsolete for display, but if present the
            // linked resource entry may contain only these five names.
            if (name=="Resource" && rule.Key=="ProcSet")
            {
                bool valid=target is object?[];
                if (target is object?[] values)
                    foreach (var value in values)
                    {
                        Charge();
                        if (file.Resolve(value) is not ("PDF" or "Text" or "ImageB" or "ImageC" or "ImageI"))
                        {
                            valid=false;
                            break;
                        }
                    }
                if (!valid) file.ContentViolation("14.2","resource.procSet",
                    "Expected an array of predefined procedure set names.",report.ObjectNumber);
            }
            bool earlier = rule.Earliest.Length != 0 && string.CompareOrdinal(file.Version,rule.Earliest)<0;
            bool extension = rule.Profile.Length != 0 && (earlier || rule.Earliest.Length==0);
            if (extension)
            {
                var id = (name,rule.Key);
                external[id] = external.TryGetValue(id,out var feature)
                    ? feature with { Occurrences=feature.Occurrences+1 }
                    : new(name,rule.Key,rule.Profile,rule.Floor.Length==0 ? null : rule.Floor,
                        report.ObjectNumber, report.Page,1);
            }
            if (earlier && owner != null && rule.Key != "*")
            {
                // For an unsupported family report its selector once, instead
                // of repeating the same threshold for every basic entry.
                bool family = model.Earliest == rule.Earliest;
                string key = family && name.StartsWith("Annot",StringComparison.Ordinal)
                    ? file.Name(owner.Get("Subtype"),name)
                    : family && name.StartsWith("Action",StringComparison.Ordinal)
                    ? file.Name(owner.Get("S"),name)
                    : family && name.StartsWith("Font",StringComparison.Ordinal)
                    ? file.Name(owner.Get("Subtype"),name) : rule.Key;
                // The owner below the link may have a separate edition or
                // profile gate on its incoming entry (e.g. AF and DSS).
                if (!family || model.Name is "FileTrailer" or "Catalog" || key != rule.Key)
                    Require(owner,key,Clause(name),rule.Earliest,
                        extension && (rule.Profile != "ADBE_Extn3" || declared) &&
                        (rule.Floor.Length == 0 || string.CompareOrdinal(file.Version,rule.Floor)>=0));
            }
            if (rule.Deprecated.Length != 0) Deprecation(name,rule.Key,null,rule.Deprecated);
            // ISO 32000-2 corrections and entries absent from the model.
            // EC3 #619 covers ordinary image IDs as well as soft masks.
            // #117 applies to signature references under both MDP methods.
            else if (name=="PageObject" && rule.Key=="SeparationInfo" ||
                name is "XObjectImage" or "XObjectImageMask" && rule.Key=="ID" ||
                name=="SignatureReferenceFieldMDP" && rule.Key=="DigestMethod" ||
                name=="LegalAttestation" && rule.Key is "MovieActions" or "SoundActions" or "ExternalOPIdicts")
                Deprecation(name,rule.Key,null,"2.0");
            else if (name=="GraphicsStateParameter" && rule.Key=="BM" && target is object?[] preferences)
            {
                // 11.6.3 deprecates only the array form. Entries retain their
                // own retirement dates even if an earlier mode was chosen.
                Deprecation(name,rule.Key,null,"2.0");
                foreach (var mode in preferences)
                {
                    Charge();
                    if (file.Resolve(mode) is string option && rule.OldValues.TryGetValue(option,out string? since))
                        Deprecation(name,rule.Key,option,since);
                }
            }
            // The 2020 character collections are identified by their
            // registered byte strings. Vendor orderings are independent.
            if (name=="CIDSystemInfo" && rule.Key=="Ordering" && target is byte[] ordering &&
                owner!=null && file.Resolve(owner.Get("Registry")) is byte[] registry &&
                registry.AsSpan().SequenceEqual("Adobe"u8))
            {
                if (ordering.AsSpan().SequenceEqual("Japan2"u8))
                    Deprecation(name,rule.Key,"Japan2","2.0");
                else if (ordering.AsSpan().SequenceEqual("Korea1"u8))
                    Deprecation(name,rule.Key,"Korea1","2.0");
            }
            // EC3 #4 corrects the seed-value note. The detached CMS
            // subfilter remains current. PKCS #1 uses the x509 name.
            if (target is "adbe.x509.rsa_sha1" &&
                (name=="Signature" && rule.Key=="SubFilter" || name=="ArrayOfSignatureSubFilterNames"))
                Deprecation(name,rule.Key,"adbe.x509.rsa_sha1","2.0");
            if (rule.OldValues.Count > 0 && Scalar(target) is string scalar && rule.OldValues.TryGetValue(scalar,out string? old))
                Deprecation(name,rule.Key,scalar,old);
            if (rule.Links.Count == 0 || target is not (Dict or object?[])) return;
            foreach (var (kind,candidates) in rule.Links)
            {
                if (kind is "name-tree" or "number-tree")
                {
                    if (target is Dict directory) Directory(directory,rule,kind=="number-tree",candidates);
                }
                else if (kind switch
                {
                    "array" => target is object?[],
                    "dictionary" => target is Dict { Stream:null },
                    "stream" => target is Dict { Stream:not null },
                    _ => false
                })
                {
                    if (rule.Key is "DecodeParms" or "FDecodeParms" && target is Dict) continue;
                    // A deprecated scalar array such as ProcSet already
                    // contributes one advisory for its containing key.
                    if (target is object?[] && candidates is [var arrayRole] && rule.Deprecated.Length!=0 &&
                        EditionModel.Roles[arrayRole] is { Rules.Count:1, Wildcard: { } member } &&
                        member.Deprecated==rule.Deprecated && member.OldValues.Count==0 && member.Links.Count==0)
                        continue;
                    Follow(target,candidates,owner);
                }
            }
        }

        void Deprecation(string name,string key,string? value,string since)
        {
            if (string.CompareOrdinal(file.Version,since)<0) return;
            var id = (name,key,value);
            retired[id] = retired.TryGetValue(id,out var entry)
                ? entry with { Occurrences=entry.Occurrences+1 }
                : new(name,key,value,since,report.ObjectNumber,report.Page,1);
        }

        void Directory(Dict root, Rule rule, bool numeric, string[] candidates)
        {
            var nodes = new Stack<Dict>();
            nodes.Push(root);
            while (nodes.TryPop(out var node))
            {
                Charge();
                if (!directories.Add((node,rule))) continue;
                foreach (var raw in file.Array(node.Get("Kids")))
                {
                    Charge();
                    if (file.Dictionary(raw) is Dict child) nodes.Push(child);
                }
                var entries = file.Array(node.Get(numeric ? "Nums":"Names"));
                for (int i=1; i<entries.Length; i+=2)
                {
                    Charge();
                    var item=file.Resolve(entries[i]);
                    if (item is object?[] or Dict) Follow(item,candidates,null);
                }
            }
        }

        string FieldRole(Dict d)
        {
            // FT and Ff may be inherited independently, including from
            // different ancestors of a widget or terminal field.
            var type = file.FieldAttribute(d,"FT",()=>Charge());
            int f = type is "Btn" ? (int)file.Num(file.FieldAttribute(d,"Ff",()=>Charge())) : 0;
            return type switch
            {
                "Sig" => "FieldSig", "Tx" => "FieldTx", "Ch" => "FieldChoice",
                "Btn" => (f&65536)!=0 ? "FieldBtnPush" : (f&32768)!=0 ? "FieldBtnRadio" : "FieldBtnCheckbox",
                _ => "Field"
            };
        }

        static string? Scalar(object? value) => value switch
        {
            string s=>s, bool b=>b ? "true":"false",
            double n=>n.ToString(CultureInfo.InvariantCulture), _=>null
        };

        void Follow(object target,string[] candidates, Dict? owner)
        {
            if (candidates.Length==1) { Enqueue(target,candidates[0]); return; }
            bool Has(string role) => candidates.Contains(role);
            string? chosen = null;
            if (target is Dict d)
            {
                if (candidates[0].StartsWith("Annot",StringComparison.Ordinal) && !Has("Field") &&
                    EditionModel.Annotations.TryGetValue(file.Name(d.Get("Subtype")),out var annotation) && Has(annotation))
                    chosen=annotation;
                else if (candidates[0].StartsWith("Action",StringComparison.Ordinal) &&
                    EditionModel.Actions.TryGetValue(file.Name(d.Get("S")),out var action) && Has(action))
                    chosen=action;
                else if (Has("Field"))
                {
                    if (Has("AnnotWidget") && file.Name(d.Get("Subtype"))=="Widget") Enqueue(d,"AnnotWidget");
                    chosen=FieldRole(d);
                    if (!Has(chosen)) chosen="Field";
                }
                // The Type entry of a structure element is optional. Its K
                // siblings MCR and OBJR have a required Type, while S is
                // required on a structure element (including custom roles).
                else if (Has("StructElem") && Has("MarkedContentReference") &&
                    file.Resolve(d.Get("Type")) == null && file.Resolve(d.Get("S")) is string)
                    chosen="StructElem";
                else if (Has("PageTreeNodeRoot")) chosen = file.Resolve(d.Get("Parent"))==null ? "PageTreeNodeRoot":"PageTreeNode";
                else if (Has("EncryptionStandard")) chosen = file.UsesRecipientFormat(d) ? "EncryptionPublicKey":"EncryptionStandard";
                else if (Has("CryptFilterMap")) chosen = file.UsesRecipientFormat(owner) ? "CryptFilterPublicKeyMap":"CryptFilterMap";
                else if (Has("DocTimeStamp")) chosen = file.Name(d.Get("Type"))=="DocTimeStamp" ? "DocTimeStamp":"Signature";
                else if (Has("OPIVersion13")) chosen = d.Get("1.3")!=null ? "OPIVersion13":"OPIVersion20";
                else if (Has("BeadFirst")) chosen = d.Get("T")!=null ? "BeadFirst":"Bead";
                else if (Has("OutlineItem")) chosen = d.Get("Title")!=null ? "OutlineItem":"Outline";
                else if (Has("DestDict") && d.Get("S")==null) chosen="DestDict";
                else if (Has("ISO_DevExtensions")) chosen = "DevExtensions";
                else if (Has("XObjectImage") && file.Name(d.Get("Subtype"))=="Image")
                    chosen = file.Resolve(d.Get("ImageMask")) is true ? "XObjectImageMask":"XObjectImage";
                else if (Has("XObjectFormPSpassthrough") && file.Name(d.Get("Subtype"))=="Form")
                    chosen = file.Name(d.Get("Subtype2"))=="PS" ? "XObjectFormPSpassthrough":"XObjectFormType1";
            }
            // Prefer a concrete type/subtype or numeric selector. Never
            // interpret a multi-purpose dictionary as every candidate type.
            chosen ??= Select(target,candidates);
            if (chosen!=null) Enqueue(target,chosen);
            else if (target is Dict unknown) UnknownSelector(unknown,candidates);
        }

        string? Select(object target,string[] candidates)
        {
            string? chosen=null;
            int best=0;
            bool tie=false;
            foreach (string key in candidates)
            {
                var role=EditionModel.Roles[key];
                int score=0;
                foreach (var indicator in role.Indicators)
                {
                    Charge();
                    object? selector = target switch
                    {
                        Dict d=>d.Get(indicator.Key),
                        object?[] list when indicator.Key=="0" && list.Length>=1 => list[0],
                        object?[] list when indicator.Key=="1" && list.Length>=2 => list[1],
                        _=>null
                    };
                    if (selector==null || Scalar(file.Resolve(selector)) is not string literal) continue;
                    int weight = indicator.Key switch
                    {
                        "Subtype" or "S" or "FT" or "FunctionType" or "PatternType" or "ShadingType" or
                        "HalftoneType" or "TransformMethod" or "0" or "1" => 16,
                        "Type" => 8, _=>1
                    };
                    if (indicator.Selectors.Contains(literal)) score+=weight;
                    else if (weight>1) { score=-1; break; }
                }
                if (score>best) { best=score; chosen=key; tie=false; }
                else if (score==best) tie=true;
            }
            return tie ? null:chosen;
        }

        static string Clause(string role) => role switch
        {
            "Catalog"=>"7.7.2","PageObject"=>"7.7.3.3","PageTreeNode" or "PageTreeNodeRoot"=>"7.7.3.2",
            "FileTrailer"=>"7.5.5","XRefStream"=>"7.5.8","Name"=>"7.7.4","Resource"=>"7.8.3",
            "InteractiveForm"=>"12.7","ViewerPreferences"=>"12.2","GraphicsStateParameter"=>"8.4.5",
            "XObjectFormType1"=>"8.10","DocInfo"=>"14.3.3","Collection"=>"12.3.5",
            "StructTreeRoot" or "StructElem" or "MarkInfo"=>"14.7",
            _ when role.StartsWith("Field",StringComparison.Ordinal)=>"12.7",
            _ when role.StartsWith("Annot",StringComparison.Ordinal)=>"12.5",
            _ when role.StartsWith("Action",StringComparison.Ordinal)=>"12.6",
            _ when role.StartsWith("Font",StringComparison.Ordinal)=>"9",
            _ when role.StartsWith("XObjectImage",StringComparison.Ordinal)=>"8.9",
            _ when role.StartsWith("Signature",StringComparison.Ordinal)=>"12.8",
            _ when role.StartsWith("Filter",StringComparison.Ordinal)=>"7.4",
            _ when role.StartsWith("Encryption",StringComparison.Ordinal)=>"7.6",
            _ when role.Contains("FileSpec",StringComparison.Ordinal)=>"7.11",
            _ when role.StartsWith("OptContent",StringComparison.Ordinal)=>"8.11",
            _ when role.StartsWith("Collection",StringComparison.Ordinal)=>"12.3.5",
            _ when role.StartsWith("3D",StringComparison.Ordinal)=>"13.6",
            _ when role.StartsWith("RichMedia",StringComparison.Ordinal)=>"13.7",
            _ when role.StartsWith("Halftone",StringComparison.Ordinal)=>"10.5",
            _ when role.StartsWith("Shading",StringComparison.Ordinal)=>"8.7.4",
            _ when role.StartsWith("Pattern",StringComparison.Ordinal)=>"8.7",
            _ when role.StartsWith("Function",StringComparison.Ordinal)=>"7.10",
            _ when role.StartsWith("AddAction",StringComparison.Ordinal)=>"12.6.3",
            _ when role.StartsWith("Structure",StringComparison.Ordinal)=>"14.8",
            _=>"7.5.2"
        };
    }
}
