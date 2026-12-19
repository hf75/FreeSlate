namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Validate the stored form, before any viewer-side overrides, appearance
    // synthesis or XFDF changes. Never evaluate an action or report field data.
    internal void CheckFormFields(CancellationToken token)
    {
        var saved = (diagnostics!.Page, diagnostics.ObjectNumber);
        try { new FormChecks(this, token).Run(); }
        finally { (diagnostics.Page, diagnostics.ObjectNumber) = saved; }
    }

    sealed partial class FormChecks(PdfFile file, CancellationToken token)
    {
        readonly PdfDiagnostics report = file.diagnostics!;
        readonly HashSet<Dict> visited = [];
        readonly HashSet<Dict> calculated = [];
        bool signatureField;
        readonly HashSet<string> signatureLocations = new(StringComparer.Ordinal);
        readonly Dictionary<Dict, int> widgets = [];
        readonly HashSet<byte[]> checkedAppearances = [];
        readonly bool modern = file.Version == "2.0";
        int work = 2_000_000;
        long textBudget = 32_000_000;

        string Form => modern ? "12.7.3" : "12.7.2";
        string Field => modern ? "12.7.4" : "12.7.3";
        string Type => modern ? "12.7.5" : "12.7.4";

        void Step()
        {
            token.ThrowIfCancellationRequested();
            if (--work < 0) throw new InvalidDataException("PDF form validation work limit.");
        }

        string Text(byte[] bytes)
        {
            if ((textBudget -= bytes.Length) < 0) throw new InvalidDataException("PDF form text limit.");
            return file.CheckedText(bytes);
        }

        object? Get(Dict d, string key) => file.Resolve(d.Get(key));

        void Error(string clause, string code, string message) => report.Add(clause, "form." + code, message);

        public void Run()
        {
            var raw = Get(file.Catalog, "AcroForm");
            if (raw != null && raw is not Dict { Stream: null })
            {
                report.ObjectNumber = file.Catalog.Number;
                Error(Form, "dictionary", "AcroForm must be a dictionary.");
                return;
            }
            foreach (var (leaf, _) in file.validatedPages) IndexWidgets(leaf);
            if (raw is Dict form)
            {
                report.ObjectNumber = form.Number ?? file.Catalog.Number;
                needAppearances = Get(form, "NeedAppearances") is true;
                if (Get(form, "NeedAppearances") is not (null or bool))
                    Error(Form, "needAppearances", "NeedAppearances must be a boolean.");
                if (Get(form, "SigFlags") is { } flags && (!file.IntegerValue(flags) ||
                    Get(file.Catalog, "Extensions") is not Dict { Stream: null, Count: > 0 } && (double)flags > 3))
                    Error(Form, "sigFlags", "SigFlags must be a nonnegative integer with reserved bits clear.");
                if (Get(form, "XFA") is { } xfa) CheckXfa(xfa);
                if (Get(form, "DR") is { } dr)
                {
                    if (dr is not Dict { Stream: null } resources)
                        Error(Form, "resources", "DR must be a resource dictionary.");
                    else
                    {
                        defaultResources = resources;
                        if (Get(resources, "Font") is not Dict { Stream: null, Count: > 0 } names)
                            Error(Form, "fonts", "DR requires a Font dictionary specifying a default font.");
                        else foreach (var binding in names.Values)
                        {
                            Step();
                            if (file.Dictionary(binding) is { } face) file.CheckSelectableFont(face);
                        }
                    }
                }
                CheckTextEntries(form);
                var defaults = new Inherited(Appearance: Get(form, "DA"));
                if (Get(form, "Fields") is not object?[] fields)
                    Error(Form, "fields", "Fields must be an array of references to root field dictionaries.");
                else
                    file.WalkFields(fields, new Branch(null, defaults, null), Visit);
                CheckOrder(Get(form, "CO"));
                if (!signatureField && Get(form, "SigFlags") is double declared && file.IntegerValue(declared)
                    && ((int)declared & 1) != 0)
                    Error(Form, "signaturesExist", "SignaturesExist requires a signature field.");
            }
            foreach (var (widget, page) in widgets)
            {
                if (visited.Contains(widget)) continue;
                report.ObjectNumber = widget.Number;
                report.Page = page;
                Error("12.5.6.19", "orphanWidget", "Page widget is not reachable from AcroForm Fields.");
            }
        }

        void CheckXfa(object resource)
        {
            // Validate the PDF envelope only. Do not fetch XML resources, parse
            // scripts, or log identifiers or data from the XFA packets.
            if (resource is Dict { Stream: not null }) return;
            if (resource is not object?[] items || items.Length == 0 || items.Length % 2 != 0)
            {
                Error(Form, "xfa", "XFA must be a stream or an array of packet name and stream pairs.");
                return;
            }
            for (int i = 0; i < items.Length; i += 2)
            {
                Step();
                if (file.Resolve(items[i]) is not byte[] { Length: > 0 })
                    Error(Form, "xfaName", "Each XFA packet name must be a nonempty string.");
                if (items[i + 1] is not Reference || file.Resolve(items[i + 1]) is not Dict { Stream: not null })
                    Error(Form, "xfaStream", "Each XFA packet must reference a stream.");
            }
        }

        int pageNumber;
        void IndexWidgets(Dict d)
        {
            Step();
            pageNumber++;
            foreach (var annotation in file.Array(d.Get("Annots")))
            {
                Step();
                if (file.Dictionary(annotation) is not { } widget || Get(widget, "Subtype") is not "Widget") continue;
                if (widgets.TryAdd(widget, pageNumber)) continue;
                report.ObjectNumber = widget.Number;
                report.Page = pageNumber;
                Error("12.5.2", "reusedWidget", "A widget cannot be listed more than once in page annotation arrays.");
                report.Page = report.ObjectNumber = null;
            }
        }

        void CheckOrder(object? order)
        {
            if (order == null && calculated.Count == 0) return;
            if (order is not object?[] items)
            {
                Error(Form, "order", "Fields with calculation actions require a CO array.");
                return;
            }
            foreach (var item in items)
            {
                Step();
                if (item is not Reference || file.Dictionary(item) is not { } d || !calculated.Remove(d))
                    Error(Form, "orderEntry", "CO must refer to fields with calculation actions.");
            }
            if (calculated.Count != 0)
                Error(Form, "order", "CO is missing a field with a calculation action.");
        }

        readonly record struct Inherited(string? Kind = null, int Flags = 0, object? Value = null,
            object? Default = null, object? Options = null, object? Indices = null, object? Top = null,
            object? MaxLength = null, object? Appearance = null);

        readonly record struct Branch(Dict? Parent, Inherited Values, string? Prefix);

        Branch? Visit(object? node, Dict? d, Branch branch, bool several)
        {
            var (parent, inherited, prefix) = branch;
            Step();
            if (visited.Count > 250000) throw new InvalidDataException("PDF field tree limit.");
            if (node is not Reference)
                Error(Field, "reference", "Fields and Kids must contain indirect references.");
            if (d is not { Stream: null })
            {
                Error(Field, "field", "Expected a field or widget dictionary.");
                return null;
            }
            var saved = (report.Page, report.ObjectNumber);
            report.ObjectNumber = d.Number ?? report.ObjectNumber;
            report.Page = widgets.TryGetValue(d, out int page) ? page : null;
            try
            {
                if (!visited.Add(d))
                {
                    Error(Field, "repeated", "Repeated or cyclic field or widget reference.");
                    return null;
                }
                bool widget = Get(d, "Subtype") is "Widget";
                // A separate single widget can omit Parent. A merged child
                // field must still name its immediate parent in the field tree.
                bool separate = parent != null && widget && Get(d, "T") == null && Get(d, "FT") == null;
                if (Get(d, "Parent") is { }
                    ? d.Get("Parent") is not Reference || parent == null || file.Dictionary(d.Get("Parent")) != parent
                    : parent != null && (!separate || several))
                    Error(separate ? "12.5.6.19" : Field, "parent", "Parent does not match the field hierarchy.");
                if (widget)
                {
                    if (Get(d, "Kids") != null)
                        Error(Field, "mergedKids", "A merged field and widget cannot have Kids.");
                    CheckWidget(d);
                }
                if (Get(d, "AA") is { } aa)
                {
                    if (aa is not Dict { Stream: null } additional)
                        Error(Field, "actions", "AA must be a dictionary.");
                    else if (Get(additional, "C") != null)
                    {
                        if (separate) Error("12.6.3", "calculationOwner", "A calculation action must belong to a field.");
                        else calculated.Add(d);
                    }
                }
                if (separate)
                {
                    CheckWidgetOwner(d, inherited.Kind, inherited.Flags);
                    return null;
                }

                var fullName = FullName(prefix, Get(d, "T"));
                if (Get(d, "T") is not (null or byte[]) || Get(d, "TU") is not (null or byte[]) ||
                    Get(d, "TM") is not (null or byte[]))
                    Error(Field, "name", "T, TU and TM must be text strings.");
                CheckTextEntries(d);
                var kind = Get(d, "FT");
                if (kind is not (null or string))
                    Error(Field, "type", "FT must be a name.");
                var bits = Get(d, "Ff");
                if (bits != null && !file.IntegerValue(bits))
                    Error(Field, "flags", "Ff must be a nonnegative integer.");
                var current = new Inherited(kind as string ?? inherited.Kind,
                    bits is double f && file.IntegerValue(bits) ? (int)f : inherited.Flags,
                    Get(d, "V") ?? inherited.Value, Get(d, "DV") ?? inherited.Default,
                    Get(d, "Opt") ?? inherited.Options, Get(d, "I"),
                    Get(d, "TI"), Get(d, "MaxLen") ?? inherited.MaxLength,
                    Get(d, "DA") ?? inherited.Appearance);
                if (widget) CheckWidgetOwner(d, current.Kind, current.Flags);
                bool hasFields = false;
                int standalone = 0;
                if (Get(d, "Kids") is object?[] children)
                {
                    foreach (var child in children)
                    {
                        Step();
                        if (file.Dictionary(child) is { } kid && Get(kid, "Subtype") is "Widget" &&
                            Get(kid, "T") == null && Get(kid, "FT") == null) standalone++;
                        else hasFields = true;
                    }
                }
                else if (Get(d, "Kids") != null)
                    Error(Field, "kids", "Kids must be an array.");
                if (hasFields && standalone > 0)
                    Error(Field, "mixedKids", "A field cannot have both field children and separate widget children.");
                if (!hasFields)
                {
                    CheckIdentity(fullName, current);
                    CheckFlags(current);
                    int widgetCount = widget ? 1 : standalone;
                    if (modern && current.Kind == "Sig" && widgetCount > 0 &&
                        (widgetCount > 1 || fullName != null && !signatureLocations.Add(fullName)))
                        Error(Type + ".5","signatureWidgets","A signature field may refer to only one annotation in PDF 2.0.");
                    CheckTerminal(d, current, widgetCount);
                }
                return hasFields || standalone > 0 ? new Branch(d, current, fullName) : null;
            }
            finally { (report.Page, report.ObjectNumber) = saved; }
        }

        void CheckWidget(Dict widget)
        {
            if (Get(widget, "MK") is not { } value) return;
            const string clause = "12.5.6.19";
            if (value is not Dict { Stream: null } appearance)
            {
                Error(clause, "widgetAppearance", "MK must be an appearance characteristics dictionary.");
                return;
            }
            if (Get(appearance, "R") is { } rotation && (!file.IsInteger(rotation) || (double)rotation % 90 != 0))
                Error(clause, "widgetRotation", "Widget rotation must be a multiple of 90 degrees.");
            foreach (var key in new[] { "BG", "BC" })
                if (Get(appearance, key) is { } components && (components is not object?[] colors ||
                    colors.Length is not (0 or 1 or 3 or 4) || colors.Any(c => file.Resolve(c) is not (double and >= 0 and <= 1))))
                    Error(clause, "widgetColor", "BG and BC require zero, one, three or four components between 0 and 1.");
        }

        void CheckTextEntries(Dict d)
        {
            if (Get(d, "Q") is { } q && (!file.IntegerValue(q) || (double)q > 2))
                Error(Field + ".3", "quadding", "Q must be 0, 1 or 2.");
            if (Get(d, "DA") is byte[] program) CheckDefaultAppearance(program);
            else if (Get(d, "DA") != null)
                Error(Field + ".3", "appearance", "DA must be a byte string.");
        }

        void CheckDefaultAppearance(byte[] program)
        {
            if (!checkedAppearances.Add(program)) return;
            if ((textBudget -= program.Length) < 0) throw new InvalidDataException("PDF form appearance limit.");
            Interpreter.CheckDefaultAppearance(file, defaultResources ?? new(), program, Step);
        }

        void CheckText(Dict d, Inherited f)
        {
            string clause = Type + ".3";
            const int multiline = 1 << 12, password = 1 << 13, fileSelect = 1 << 20, comb = 1 << 24, rich = 1 << 25;
            if (f.MaxLength != null && !file.IntegerValue(f.MaxLength))
                Error(clause, "maxLength", "MaxLen must be a nonnegative integer.");
            if ((f.Flags & comb) != 0 && (f.MaxLength == null || (f.Flags & (multiline | password | fileSelect)) != 0))
                Error(clause, "comb", "Comb requires MaxLen and excludes Multiline, Password and FileSelect.");
            var styled = Get(d, "RV");
            var ds = Get(d, "DS");
            if (ds != null && (ds is not byte[] style || !PdfRichText.Declarations(Text(style))))
                Error(Field + ".3", "richStyle", "Expected a default style string in DS.");
            if (styled is byte[] or Dict { Stream: not null })
            {
                string section = modern ? Field + ".3" : Field + ".4";
                if (!modern && ds == null) Error(section, "richDefault", "A legacy rich text field requires DS.");
                byte[]? xml = styled is Dict stream ? file.Decode(stream) : null;
                if ((textBudget -= xml?.Length ?? 0) < 0) throw new InvalidDataException("PDF form XML limit.");
                PdfRichText.Validate(file.Version, styled is byte[] source ? Text(source) : null, xml, Step,
                    (code,message) => Error(section, code, message),
                    message => report.Add(section, "form.richExtension", message, "Limitation"));
            }
            if (styled is not (null or byte[] or Dict { Stream: not null }))
                Error(clause, "richValue", "RV must be a text string or stream.");
            if (f.Value != null && (f.Flags & rich) != 0 && styled == null)
                Error(clause, "richValue", "RichText requires an RV entry when the field has a value.");
            foreach (var value in new[] { f.Value, f.Default })
            {
                if (value is not (null or byte[] or Dict { Stream: not null }))
                    Error(clause, "textValue", "Expected a text string or stream for the text field.");
                if ((f.Flags & password) != 0 || value == null) continue;
                if (FieldText(value) is not { } text) continue;
                if ((f.Flags & multiline) == 0 && text.AsSpan().IndexOfAny('\r','\n') >= 0)
                    Error(clause, "singleLine", "A single-line text field contains a line break.");
                if (file.IntegerValue(f.MaxLength) &&
                    text.Replace("\r\n", "\n").EnumerateRunes().Count() > (double)f.MaxLength!)
                    Error(clause, "textLength", "Stored text exceeds MaxLen.");
            }
        }

        void CheckButton(Dict d, Inherited f, int widgetCount)
        {
            string clause = Type + ".2";
            const int radio = 1 << 15, push = 1 << 16;
            if ((f.Flags & (radio | push)) == (radio | push))
                Error(clause, "buttonFlags", "Radio and Pushbutton are mutually exclusive.");
            if ((f.Flags & radio) == 0 && (f.Flags & ((1 << 14) | (1 << 25))) != 0)
                Error(clause, "buttonFlags", "NoToggleToOff and RadiosInUnison require a radio field.");
            if ((f.Flags & push) != 0)
            {
                if (!modern && (f.Value != null || f.Default != null))
                    Error(clause, "pushValue", "A PDF 1.7 push-button cannot have V or DV.");
                return;
            }
            CheckButtonState(d, f);
            if (f.Value is not (null or string) || f.Default is not (null or string))
                Error(clause, "buttonValue", "A check box or radio button value must be a name.");
            if (f.Options is not { } raw) return;
            if (raw is not object?[] options || widgetCount != 0 && options.Length != widgetCount)
            {
                Error(clause, "buttonOptions", "Opt must contain one text string per child widget.");
                return;
            }
            foreach (var entry in options)
            {
                Step();
                if (file.Resolve(entry) is not byte[] option)
                    Error(clause, "buttonOptions", "Button options must be text strings.");
                else _ = Text(option);
            }
        }

        void CheckChoice(Inherited f)
        {
            string clause = Type + ".4";
            const int combo = 1 << 17, edit = 1 << 18, multi = 1 << 21, noSpellCheck = 1 << 22;
            bool editable = (f.Flags & (combo | edit)) == (combo | edit);
            bool multiple = (f.Flags & multi) != 0;
            if ((f.Flags & (edit | noSpellCheck)) != 0 && !editable)
                Error(clause, "choiceFlags", "Edit requires Combo. DoNotSpellCheck requires Combo and Edit.");
            var options = f.Options as object?[];
            if (f.Options != null && options == null)
                Error(clause, "options", "Opt must be an array.");
            var names = new Dictionary<string, string>(StringComparer.Ordinal);
            var labels = new HashSet<string>(StringComparer.Ordinal);
            bool duplicateExport = false;
            foreach (var raw in options ?? [])
            {
                Step();
                var entry = file.Resolve(raw);
                string export, display;
                if (entry is byte[] item) export = display = Text(item);
                else if (entry is object?[] { Length: 2 } pair && file.Resolve(pair[0]) is byte[] e &&
                         file.Resolve(pair[1]) is byte[] n)
                    (export, display) = (Text(e), Text(n));
                else
                {
                    Error(clause, "optionItem", "Expected a text string or an export and display string pair.");
                    continue;
                }
                if (!names.TryAdd(export, display) && names[export] != display) duplicateExport = true;
                labels.Add(display);
            }
            if (f.Top != null && (!file.IntegerValue(f.Top) || (double)f.Top >= Math.Max(1, options?.Length ?? 0)))
                Error(clause, "topIndex", "TI must be a nonnegative index into Opt.");

            if (f.Indices is object?[] indices)
            {
                if (!multiple && indices.Length > 1)
                    Error(clause, "indexCount", "More than one selected index requires MultiSelect.");
                int last = -1;
                foreach (var entry in indices)
                {
                    Step();
                    var value = file.Resolve(entry);
                    if (!file.IntegerValue(value) || (double)value! >= (options?.Length ?? 0) || (double)value! <= last)
                        Error(clause, "indices", "I must contain increasing zero-based indices into Opt.");
                    else last = (int)(double)value!;
                }
            }
            else if (f.Indices != null)
                Error(clause, "indices", "I must be an array.");
            else if (modern ? duplicateExport : multiple && (duplicateExport || f.Value is object?[]))
                Error(clause, "missingIndices", "The choice field requires an I array.");

            // The value takes precedence over stale indices. Accept both the
            // display name and its export string for paired options.
            foreach (var value in new[] { f.Value, f.Default })
            {
                if (value == null) continue;
                if (value is object?[] && !multiple)
                    Error(clause, "choiceMultiplicity", "An array of choice values requires MultiSelect.");
                foreach (var raw in value as object?[] ?? [value])
                {
                    Step();
                    if (file.Resolve(raw) is not byte[] bytes)
                    {
                        Error(clause, "choiceValue", "Expected text strings for choice values.");
                        continue;
                    }
                    string selected = Text(bytes);
                    if (editable || names.Count == 0) continue;
                    if (!names.ContainsKey(selected) && !labels.Contains(selected))
                        Error(clause, "choiceMember", "Selected value is missing from Opt.");
                }
            }
        }

        void CheckSignature(Dict d, Inherited f)
        {
            string clause = Type + ".5";
            if (f.Value is not (null or Dict { Stream: null }) || f.Default is not (null or Dict { Stream: null }))
                Error(clause, "signature", "Expected a signature dictionary.");

            void Inspect(string key, string kind, Action<Dict> inspect)
            {
                if (Get(d, key) is not { } entry) return;
                if (d.Get(key) is not Reference || entry is not Dict { Stream: null } dict)
                {
                    Error(clause, "signatureReference", $"{key} must reference a dictionary indirectly.");
                    return;
                }
                int? previous = report.ObjectNumber;
                report.ObjectNumber = dict.Number;
                try
                {
                    if (Get(dict, "Type") is { } type && type as string != kind)
                        Error(clause, "signatureType", $"Expected Type /{kind}.");
                    inspect(dict);
                }
                finally { report.ObjectNumber = previous; }
            }

            Inspect("Lock", "SigFieldLock", locked =>
            {
                object? action = Get(locked, "Action");
                if (action is not ("All" or "Include" or "Exclude"))
                    Error(clause, "lockAction", "Lock requires an Action of All, Include or Exclude.");
                if (Get(locked, "P") is not (null or 1.0 or 2.0 or 3.0))
                    Error(clause, "lockPermission", "Signature field lock P must be 1, 2 or 3.");
                if (Get(locked, "Fields") is object?[] fields)
                {
                    foreach (var field in fields)
                    {
                        Step();
                        if (file.Resolve(field) is not byte[] text)
                            Error(clause, "lockField", "Lock Fields entries must be text strings.");
                        else _ = Text(text);
                    }
                }
                else if (action is "Include" or "Exclude" || Get(locked, "Fields") != null)
                    Error(clause, "lockFields", "A field lock using Include or Exclude requires a Fields array.");
            });

            Inspect("SV", "SV", seed =>
            {
                CheckSeed(seed,clause);
                if (Get(seed, "Ff") is { } bits && !file.IntegerValue(bits) || Get(seed, "Filter") is not (null or string)
                    || Get(seed, "AddRevInfo") is not (null or bool))
                    Error(clause, "seedType", "Unexpected Ff, Filter or AddRevInfo type in SV.");
                foreach (string key in new[] { "SubFilter", "DigestMethod", "Reasons", "LegalAttestation" })
                {
                    if (Get(seed, key) is not { } raw) continue;
                    if (raw is not object?[] entries)
                    {
                        Error(clause, "seedArray", $"Expected an array for {key} in SV.");
                        continue;
                    }
                    bool names = key is "SubFilter" or "DigestMethod";
                    foreach (var entry in entries)
                    {
                        Step();
                        var value = file.Resolve(entry);
                        if (names ? value is not string : value is not byte[])
                            Error(clause, "seedEntry", $"Unexpected entry type for {key} in SV.");
                        else if (key == "DigestMethod" && value is string digest)
                        {
                            if (digest=="MD5") Error(clause,"seedDigest","MD5 is not a signature seed digest.");
                            else file.CheckSignatureDigestName(digest,clause);
                        }
                        else if (value is byte[] text) _=Text(text);
                    }
                }
            });
        }

        void CheckTerminal(Dict d, Inherited f, int widgetCount)
        {
            if (f.Kind is "Tx" or "Ch")
            {
                if (f.Appearance is byte[] da) CheckDefaultAppearance(da);
                else if (f.Appearance == null) Error(Field + ".3", "missingAppearance", "Missing default appearance for variable text.");
            }
            switch (f.Kind)
            {
                case "Tx":
                    CheckText(d, f);
                    break;
                case "Btn":
                    CheckButton(d, f, widgetCount);
                    break;
                case "Ch":
                    CheckChoice(f);
                    break;
                case "Sig":
                    signatureField = true;
                    CheckSignature(d, f);
                    break;
                default:
                    if (f.Kind != null && Get(file.Catalog, "Extensions") is Dict { Stream: null, Count: > 0 })
                        report.Add(Field, "form.extension", "Unknown field type in an extended document.", "Limitation");
                    else Error(Field, "type", "A terminal field must have a local or inherited field type.");
                    break;
            }
        }
    }
}
