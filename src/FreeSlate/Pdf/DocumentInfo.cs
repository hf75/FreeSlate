using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfLayer(int Index, string Name, bool Visible, bool Locked);
/// <summary>Declarations in the AcroForm dictionary, independent of signature verification.</summary>
[Flags]
public enum PdfFormSignatureFlags { None = 0, SignaturesExist = 1, AppendOnly = 2 }

public sealed record PdfFormField(string Name, string Type, int Flags, IReadOnlyList<string> Values,
    IReadOnlyList<string> Choices, IReadOnlyList<int> Pages, string Description)
{
    public IReadOnlyList<string> ExportValues { get; internal set; } = [];
    public int? MaxLength { get; internal set; }
    /// <summary>Selected Opt positions or button widget indices. Zero based.</summary>
    public IReadOnlyList<int> SelectedIndices { get; internal set; } = [];
    public string? FormattedValue { get; internal set; }
    public string? MappingName { get; internal set; }
    /// <summary>Use the alternate name for prompts and accessibility. Field operations use Name.</summary>
    public string DisplayName => Description.Length != 0 ? Description : Name;
}
public sealed partial record PdfStructureElement(string Role, string Title, string Language, string AlternateText,
    string? ActualText, int? Page, int? MarkedContentId, IReadOnlyList<PdfStructureElement> Children)
{
    internal Dict? Stream { get; init; }
}
public sealed record PdfPageInfo(string Label, int Rotation, double UserUnit, IReadOnlyList<double> MediaBox,
    IReadOnlyList<double> CropBox, IReadOnlyList<double> BleedBox, IReadOnlyList<double> TrimBox,
    IReadOnlyList<double> ArtBox, double? DurationSeconds, string? Transition)
{
    public bool LabelTruncated { get; init; }
    /// <summary>Display name of the named page from which this page was created, when supplied.</summary>
    public string? TemplateInstantiated { get; init; }
    /// <summary>Positive PZ magnification for the original Web Capture size, when specified.</summary>
    public double? PreferredZoom { get; init; }
}

public sealed partial class PdfDocument
{
    // All secondary trees are read on demand. A corrupt attachment should not prevent viewing a page.
    readonly SortedList<int, Dict> labels = [];
    readonly List<Dict> layerObjects = [];
    readonly HashSet<Dict> lockedLayers = [];
    readonly List<Dict> signatures = [];
    readonly List<string> signatureNames = [];
    IReadOnlyList<PdfFormField>? fieldList;
    bool labelsLoaded;

    /// <summary>Natural language of document text. Empty means unknown.
    /// Structure elements and marked content can override this value.</summary>
    public string CatalogLanguage => file.Resolve(file.Catalog.Get("Lang")) is byte[] lang
        ? PdfLanguage.Known(file.Text(lang)) : "";

    /// <summary>Descriptive language, allowing the metadata fallback
    /// when the catalog omits Lang. Use CatalogLanguage for reading text.</summary>
    public string Language => file.Resolve(file.Catalog.Get("Lang")) == null
        ? XmpValue(DublinCore, "language") ?? "" : CatalogLanguage;
    public string Subject => InfoOrXmp("Subject");
    public string Creator => InfoOrXmp("Creator");
    public string Producer => InfoOrXmp("Producer");
    public string Keywords => InfoOrXmp("Keywords") is { Length: > 0 } words
        ? words : XmpValue(DublinCore, "subject") ?? "";
    public string CreationDate => InfoOrXmp("CreationDate");
    public string ModificationDate => InfoOrXmp("ModDate");
    public bool HasXfa => file.Resolve(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("XFA")) != null;
    public PdfFormSignatureFlags FormSignatureFlags =>
        (PdfFormSignatureFlags)((int)file.Num(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("SigFlags")) & 3);
    public bool IsTagged => file.Resolve(file.Dictionary(file.Catalog.Get("MarkInfo"))?.Get("Marked")) is true;
    public IReadOnlyList<PdfStructureElement> Structure => ExportedStructure.Roots;
    public IReadOnlyList<PdfFormField> Fields
    {
        get
        {
            CheckExtraction();
            return CurrentFields();
        }
    }

    internal IReadOnlyList<PdfFormField> DisplayFields => CurrentFields();

    /// <summary>Raw decoded metadata bytes, never interpreted as an external resource.</summary>
    public ReadOnlyMemory<byte> Metadata
    {
        get
        {
            if (file.Dictionary(file.Catalog.Get("Metadata")) is not { Stream: not null } d)
                return ReadOnlyMemory<byte>.Empty;
            CheckMetadataGrant(d);
            return file.Decode(d).ToArray();
        }
    }

    ReadOnlyMemory<byte> DocumentPacket => file.Dictionary(file.Catalog.Get("Metadata")) is { Stream: not null } d
        ? file.Decode(d) : ReadOnlyMemory<byte>.Empty;

    // 7.9.6–7.9.7. Keys in number trees are zero-based, unlike the page API.
    IEnumerable<(object? Key, object? Value)> Pairs(object? root, string key, bool rawValues = false)
    {
        int remaining = 1_000_000;
        foreach (var step in file.LookupNodes(root))
        {
            var list = file.Array(step.Node.Get(key));
            for (int i = 0; i + 1 < list.Length; i += 2)
            {
                if (--remaining < 0) throw new InvalidDataException("PDF tree pair limit.");
                yield return (file.Resolve(list[i]),rawValues ? list[i+1] : file.Resolve(list[i+1]));
            }
        }
    }

    int LabelIndex(int number)
    {
        Page(number);
        if (!labelsLoaded)
        {
            foreach (var (index, item) in Pairs(file.Catalog.Get("PageLabels"), "Nums"))
                if (index is double start && start >= 0 && start < PageCount && start == Math.Truncate(start) &&
                    item is Dict { Stream: null } d) labels[(int)start] = d;
            labelsLoaded = true;
        }
        int lo = 0, hi = labels.Count;
        while (lo < hi)
        {
            int mid = (lo + hi) / 2;
            if (labels.Keys[mid] < number) lo = mid + 1;
            else hi = mid;
        }
        return lo-1;
    }

    /// <summary>Optional page-local magnification at the original size of captured content, per 14.10.6.</summary>
    public double? PreferredZoom(int number) =>
        file.Resolve(Page(number).Page.Get("PZ")) is double factor && factor>0 && double.IsFinite(factor) ? factor : null;

    /// <summary>Page boxes use normalized lower-left and upper-right coordinates in default user space.</summary>
    public PdfPageInfo PageInfo(int number)
    {
        var info = Page(number);
        double[] Box(string key, double[] fallback) => file.Rectangle(info.Page.Get(key)) is { Length: 4 } a ? a : fallback;
        var crop = info.CropBox.ToArray();
        var trans = file.Dictionary(info.Page.Get("Trans"));
        var pageLabel = ReadPageLabel(number);
        return new(pageLabel.Display(), info.Rotation, file.Num(info.Page.Get("UserUnit"), 1), info.MediaBox.ToArray(),
            crop, Box("BleedBox", crop), Box("TrimBox", crop), Box("ArtBox", crop),
            file.Resolve(info.Page.Get("Dur")) as double?, trans == null ? null : file.Name(trans.Get("S"), "R"))
        {
            LabelTruncated = pageLabel.Elided,
            TemplateInstantiated = file.Resolve(info.Page.Get("TemplateInstantiated")) is string name
                ? PdfNameText.Display(name) : null,
            PreferredZoom = PreferredZoom(number)
        };
    }

    public IReadOnlyList<PdfLayer> Layers
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return layerObjects.Select((d, i) => new PdfLayer(i, file.Text(d.Get("Name")),
                hidden.Ignored.Contains(d) || !hidden.Contains(d), lockedLayers.Contains(d))).ToArray();
        }
    }

    /// <summary>Changes future reads only. An already produced scene is independent of the document.</summary>
    public void SetLayerVisible(int index, bool visible)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        var layer = layerObjects[index];
        if (lockedLayers.Contains(layer)) throw new InvalidOperationException("The PDF layer is locked.");
        SetManualLayerState(layer, visible);
    }

    readonly record struct FieldDefaults(string? Prefix, string Type, int Flags, object? Value, object? Defaults,
        object? Choices, int MaxLength);

    IReadOnlyList<PdfFormField> ReadFields()
    {
        var result = new List<FieldBinding>();
        long characters = 32_000_000;
        int visits = 2_000_000;
        void Charge(int count)
        {
            if ((visits -= count) < 0) throw new InvalidDataException("PDF form record limit.");
        }
        string CountText(string s)
        {
            if ((characters -= s.Length+1) < 0) throw new InvalidDataException("PDF field text limit.");
            return s;
        }
        var seen = new HashSet<Dict>();
        var widgetPages = new Dictionary<Dict, int>();
        var form = file.Dictionary(file.Catalog.Get("AcroForm"));
        if (form == null) return [];
        if (HasXfa) _ = Dataset;
        for (int i = 0; i < pages.Count; i++)
            foreach (var item in file.Array(pages[i].Page.Get("Annots")))
                if (file.Dictionary(item) is { } widget && file.Name(widget.Get("Subtype")) == "Widget")
                    widgetPages[widget] = i + 1;
        FieldDefaults? Walk(object? node, Dict? d, FieldDefaults parent, bool several)
        {
            Charge(1);
            if (d is not { Stream: null } || !seen.Add(d)) return null;
            var part = file.Resolve(d.Get("T")) as byte[];
            string? prefix = part == null ? parent.Prefix :
                parent.Prefix == null ? file.Text(part) : parent.Prefix + "." + file.Text(part);
            var name = CountText(prefix ?? "");
            if (name.Length > 65536) throw new InvalidDataException("PDF field name limit.");
            string type = file.Name(d.Get("FT"), parent.Type);
            int flags = (int)file.Num(d.Get("Ff"), parent.Flags);
            object? value = file.Resolve(d.Get("V")) ?? parent.Value;
            object? defaults = file.Resolve(d.Get("DV")) ?? parent.Defaults;
            fieldNames[d] = name;
            object? choices = file.Resolve(d.Get("Opt")) ?? parent.Choices;
            int maxLength = parent.MaxLength;
            if (file.Resolve(d.Get("MaxLen")) is { } limit && file.IntegerValue(limit)) maxLength = (int)(double)limit;
            var rawKids = file.Array(d.Get("Kids"));
            Charge(rawKids.Length);
            var kids = rawKids.Select(file.Dictionary).OfType<Dict>().ToList();
            if (kids.Any(k => file.Resolve(k.Get("T")) != null || file.Resolve(k.Get("FT")) != null ||
                file.Name(k.Get("Subtype")) != "Widget"))
                return new(prefix, type, flags, value, defaults, choices, maxLength);
            var pageNumbers = kids.Append(d).Select(k => widgetPages.GetValueOrDefault(k)).Where(n => n > 0).Distinct().Order().ToArray();
            bool password = type == "Tx" && (flags & (1 << 13)) != 0;
            if (type == "Tx" && !password && value is Dict { Stream: not null } stringStream)
                value = file.Decode(stringStream);
            object? original = value;
            if (HasXfa && value == null && !password && type is "Tx" or "Ch") value = XfaValue(name);
            var rawChoices = file.Array(choices);
            var rawValues = password || value == null || type == "Sig" ? [] : value as object?[] ?? [value];
            if (rawValues.Length > 65536) throw new InvalidDataException("PDF field value count limit.");
            Charge(rawValues.Length);
            Charge(rawChoices.Length);
            Charge(file.Array(d.Get("I")).Length);
            if (defaults is object?[] many)
            {
                Charge(many.Length);
                foreach (var item in many) if (file.Resolve(item) is byte[] data) characters -= data.Length;
            }
            else if (defaults is byte[] bytes) characters -= bytes.Length;
            var values = rawValues.Select(v => CountText(file.Text(v))).ToArray();
            var options = ChoiceItems.Read(file,rawChoices);
            foreach (var option in options.Labels) CountText(option);
            foreach (var option in options.Exports) CountText(option);
            var field = new PdfFormField(name, type, flags, Array.AsReadOnly(values), options.Labels,
                Array.AsReadOnly(pageNumbers), CountText(file.Text(d.Get("TU"))))
            {
                MappingName = file.Resolve(d.Get("TM")) == null ? null : CountText(file.Text(d.Get("TM")))
            };
            result.Add(RegisterField(field, d, kids.Count > 0 ? kids.ToArray() : [d], options.Exports.ToArray(),
                maxLength, password ? null : original,defaults));
            if (type == "Sig" && value is Dict signature)
            {
                signatureOwners.Add(d);
                signatureNames.Add(name);
                signatures.Add(signature);
            }
            return null;
        }
        file.WalkFields(file.Array(form.Get("Fields")), new FieldDefaults(null, "", 0, null, null, null, -1), Walk);
        BindXfaControls(result);
        return CombineFields(result);
    }

    /// <summary>Extract a page in the document's declared reading order. Untagged pages fall back
    /// to content order. A tagged page can deliberately exclude running headers and decorations.</summary>
    public string LogicalText(int number) => LogicalText(number, expandAbbreviations: false);

    /// <summary>Optionally read abbreviations using their E expansion. ActualText remains authoritative.</summary>
    public string LogicalText(int number, bool expandAbbreviations)
    {
        CheckExtraction();
        return ReadingOrder(number, expandAbbreviations);
    }

    /// <summary>Text for an assistive reader. Does not grant access to
    /// page graphics, embedded files, fonts or reusable glyphs.</summary>
    public string AccessibilityText(int number, bool expandAbbreviations = true)
    {
        if (!AccessRights.CanExtractForAccessibility)
            throw new UnauthorizedAccessException("PDF permissions prohibit assistive extraction.");
        return ReadingOrder(number, expandAbbreviations,assistive:true);
    }

    string ReadingOrder(int number, bool expandAbbreviations,SpeechHints? hints = null,bool assistive = false)
    {
        var result = DisplayPage(number);
        var output = new StringBuilder();
        int found = 0;
        bool linked = false, pendingLine = false, previousReplacement = false;
        TextKind previous = TextKind.Plain;
        void Append(MarkedText run,string language,bool replacement = false)
        {
            found++;
            string value = run.Value;
            if (value.Length == 0) return;
            bool separate = output.Length != 0 && !char.IsWhiteSpace(output[^1]) && !char.IsWhiteSpace(value[0]);
            // Defer reading boundaries. Do not append a trailing break and
            // preserve CR/LF sequences explicitly provided by the author.
            if (pendingLine && !(previousReplacement && replacement) &&
                output[^1] is not ('\n' or '\r') && value[0] is not ('\n' or '\r')) output.AppendLine();
            else if (separate && MarkedText.Break(previous,run.First)) output.Append(' ');
            if (value.Length > 16_000_000 - output.Length) throw new InvalidDataException("Logical text limit.");
            if (hints?.FieldStart is < 0) hints.FieldStart = output.Length;
            hints?.Add(output.Length,value.Length,language,run.Languages);
            output.Append(value);
            previous = run.Last;
            previousReplacement = replacement;
            pendingLine = false;
        }
        var path = new Stack<(int Start,int Before,int? Field)>();
        int skip = -1;
        foreach (var (positionInTree,leaving) in WalkStructure(Tagged.Roots))
        {
            if (skip >= 0)
            {
                if (leaving && positionInTree.Index == skip) skip = -1;
                continue;
            }
            var item = positionInTree.Element;
            // Private suppresses the complete subtree. NonStruct
            // suppresses only the wrapper, preserving its descendants.
            if (item.IsStandard && item.Role=="NonStruct") continue;
            bool artifact = item.IsStandard && item.Role is "Artifact" or "Private";
            bool textField = assistive && item.PrintField?.Role is "tv" or "lb";
            string? substitution = item.ActualText ?? (expandAbbreviations ? item.Expansion : null)
                ?? (assistive && !textField && item.AlternateText.Length > 0 ? item.AlternateText : null);
            MarkedText Property(string key,string value,TextKind kind,byte[]? source=null)
            {
                List<PdfTextLanguageRange>? languages = null;
                if (hints != null && (source ?? file.Resolve(item.Source?.Get(key))) is byte[] data &&
                    data.AsSpan().Contains((byte)27))
                    file.DecodeTextString(data,ranges:languages=[]);
                return new(value,kind) { Languages = languages };
            }
            var field = hints != null && item.Page == number ? item.PrintField : null;
            int start, before;
            int? previousField;
            if (!leaving)
            {
                if (artifact || substitution != null && item.Page != number)
                {
                    if (WalkStructure([item]).Any(step => step.Position.Element.Page == number)) linked = true;
                    skip = positionInTree.Index;
                    continue;
                }
                start = output.Length;
                before = found;
                previousField = hints?.FieldStart;
                if (field != null) hints!.FieldStart = -1;
                if (substitution != null)
                {
                    bool actual = item.ActualText != null;
                    bool expanded = expandAbbreviations && item.Expansion != null;
                    Append(Property(actual ? "ActualText" : expanded ? "E" : "Alt",substitution,
                        actual ? TextKind.Actual : expanded ? TextKind.Expansion : TextKind.Alternate),item.Language,actual);
                }
                else if (item.Page == number && item.MarkedContentId is int id)
                {
                    if (result.AlternateSpans.TryGetValue((item.Stream,id),out var variants))
                    {
                        linked = true;
                        var run = expandAbbreviations ? variants.Expanded : variants.Normal;
                        if (run.Value.Length > 0 || run.First != TextKind.Plain) Append(run,item.Language);
                    }
                }
                else
                {
                    // Resume after the last child to decide whether to use a
                    // fallback and complete any field or pronunciation span.
                    path.Push((start,before,previousField));
                    continue;
                }
                skip = positionInTree.Index;
            }
            else
            {
                (start,before,previousField) = path.Pop();
                if (found == before)
                {
                    if (!textField && item.Page == number && item.AlternateText.Length != 0) Append(Property("Alt",item.AlternateText,TextKind.Alternate),item.Language);
                    // A Link or Annot may hold both the marked label and its
                    // annotation. Use the latter only if no label supplied text.
                    else foreach (var child in item.Children)
                        if (child.Page == number && child.ObjectReference?.Description is { Length: > 0 } description)
                            Append(Property("Contents",description,TextKind.Alternate,child.DescriptionBytes),child.Language);
                }
            }
            if (hints != null && field != null)
            {
                if (hints.PrintFields.Count >= 100_000) throw new InvalidDataException("PDF print field limit.");
                int position = hints.FieldStart is >= 0 and int p ? p : output.Length;
                int length = output.Length-position;
                if ((hints.RemainingFieldText -= length) < 0) throw new InvalidDataException("PDF print field text limit.");
                string name = field.Description.Length != 0 ? field.Description :
                    item.AlternateText.Length != 0 ? item.AlternateText : item.Title;
                hints.PrintFields.Add(new(item.ObjectNumber,field,name,output.ToString(position,length),position,length));
                hints.FieldStart = previousField == -1 && length != 0 ? position : previousField;
            }
            if (hints != null && output.Length > start && item.Phoneme is { } phoneme)
            {
                while (start < output.Length && char.IsWhiteSpace(output[start])) start++;
                if (start < output.Length)
                    hints.Pronunciations.Add(new(start,output.Length-start,item.PhoneticAlphabet ?? "ipa",phoneme));
            }
            if (output.Length > start && item.EndsReadingLine) pendingLine = true;
        }
        if (linked || found != 0 || IsTagged && file.Version == "2.0" && Tagged.Roots.Count != 0)
            return output.ToString();
        bool useExpansion = expandAbbreviations && result.ExpandedText != null;
        string fallback = useExpansion ? result.ExpandedText! : result.SemanticText ?? result.Text;
        hints?.Add(0,fallback.Length,CatalogLanguage,useExpansion ? result.ExpandedLanguages : result.SemanticLanguages);
        return fallback;
    }
}
