using System.Globalization;
using System.Text.RegularExpressions;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class XmpReader
    {
        static readonly Regex LanguagePattern = new(@"\A[A-Za-z]{1,8}(?:-[A-Za-z0-9]{1,8})*\z",
            RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);
        internal static bool ValidLanguage(string tag) => tag.Length <= 255 && LanguagePattern.IsMatch(tag);

        // Part 1 describes the XMP framework in a note. Part 2 requires the
        // ISO 16684-1 grammar. Keep the two levels visible to callers.
        void Rule(string key, string reason) => Check(key, reason, report?.Effective != "2.0");

        void CheckArray(PdfXmpNode p)
        {
            if (p.Kind != "Alt" || !p.Children.Any(i => i.Language != null)) return;
            var langs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in p.Children)
            {
                if (item.Kind != "Text" || item.Language is not string tag || !langs.Add(tag))
                    Rule("Language", "Language alternatives need distinct language tags on each text item.");
                else if (tag.Equals("x-default", StringComparison.OrdinalIgnoreCase) && langs.Count > 1)
                    Rule("LanguageOrder", "The default language alternative must come first.");
            }
        }

        static PdfMetadataDate? XmpDate(string? text) => text != null &&
            !text.StartsWith("D:", StringComparison.Ordinal) ? PdfMetadataDate.Parse(text) : null;

        IReadOnlyList<PdfXmpEvent> Schema(IReadOnlyList<PdfXmpNode> properties)
        {
            var history = new List<PdfXmpEvent>();
            PdfMetadataDate? modified = null, stamp = null;
            foreach (var p in properties)
            {
                token.ThrowIfCancellationRequested();
                bool Array(string kind, string fieldKind = "Text")
                {
                    if (p.Kind == kind && p.Children.All(i => i.Kind == fieldKind)) return true;
                    Rule("Container", $"Expected {kind} with {fieldKind} members for this XMP property.");
                    return false;
                }
                void Simple(string kind = "Text")
                {
                    if (p.Kind != kind) Rule("Scalar", $"Expected a simple XMP {kind} property.");
                }
                switch (p.Namespace, p.Name)
                {
                    case (DublinCore, "title" or "description" or "rights"):
                        if (Array("Alt") && p.Children.Any(i => i.Language == null))
                            Rule("Language", "A language alternative requires xml:lang on each value.");
                        break;
                    case (DublinCore, "creator"):
                        Array("Seq");
                        break;
                    case (DublinCore, "date"):
                        if (Array("Seq") && p.Children.Any(i => XmpDate(i.Value) == null))
                            Rule("Date", "Invalid XMP date in the Dublin Core sequence.");
                        break;
                    case (DublinCore, "contributor" or "publisher" or "relation" or "subject" or "type"):
                    case (XmpBasic, "Identifier"):
                        Array("Bag");
                        break;
                    case (DublinCore, "language"):
                        if (Array("Bag") && p.Children.Any(i => !ValidLanguage(i.Value!)))
                            Rule("Language", "Invalid Dublin Core locale.");
                        break;
                    case (DublinCore, "coverage" or "format" or "identifier" or "source"):
                    case (XmpPdf, "Producer" or "PDFVersion" or "Keywords"):
                    case (XmpBasic, "CreatorTool" or "Label" or "Nickname"):
                    case (XmpMm, "InstanceID" or "DocumentID" or "OriginalDocumentID" or "VersionID" or
                                "Manager" or "ManagerVariant" or "RenditionClass" or "RenditionParams"):
                        Simple();
                        break;
                    case (XmpPdf, "Trapped"):
                        if (p.Kind != "Text" || p.Value is not ("True" or "False"))
                            Rule("Boolean", "Expected an XMP Boolean for pdf:Trapped.");
                        break;
                    case (XmpBasic, "CreateDate" or "MetadataDate" or "ModifyDate"):
                        var date = XmpDate(p.Value);
                        if (p.Kind != "Text" || date == null) Rule("Date", "Invalid XMP timestamp.");
                        if (p.Name == "MetadataDate") stamp = date;
                        if (p.Name == "ModifyDate") modified = date;
                        break;
                    case (XmpBasic, "Rating"):
                        if (p.Kind != "Text" || p.Value!.EndsWith('.') ||
                            !double.TryParse(p.Value, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                                CultureInfo.InvariantCulture, out var r) || !(r == -1 || r is >= 0 and <= 5))
                            Rule("Rating", "Expected an XMP rating of minus one or a number from zero to five.");
                        break;
                    case (XmpBasic, "Thumbnails"):
                        Array("Alt", "Struct");
                        break;
                    case (XmpMm, "DerivedFrom" or "ManagedFrom"):
                        if (p.Kind != "Struct") Rule("Reference", "Expected a resource reference structure.");
                        break;
                    case (XmpMm, "Ingredients" or "Pantry"):
                        Array("Bag", "Struct");
                        break;
                    case (XmpMm, "Versions"):
                        Array("Seq", "Struct");
                        break;
                    case (XmpMm, "History"):
                        if (Array("Seq", "Struct"))
                            foreach (var item in p.Children)
                            {
                                string? Field(string key)
                                {
                                    var field = item.Field(XmpEvent, key);
                                    if (field != null && field.Kind != "Text")
                                        Rule("Event", "Expected a simple history event field.");
                                    return field?.Value;
                                }
                                var action = Field("action");
                                var when = XmpDate(Field("when"));
                                if (action == null || when == null)
                                    Rule("Event", "A resource event needs an action and timestamp.");
                                history.Add(new(action, when, Field("instanceID"), Field("softwareAgent"),
                                    Field("parameters"), System.Array.AsReadOnly((Field("changed") ?? "").Split(';',
                                        StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))));
                            }
                        break;
                }
            }
            if (PdfMetadataDate.CompareClock(stamp, modified) == -1)
                Check("Order", "The XMP metadata date precedes the last modification.", advisory: true);
            return history.AsReadOnly();
        }
    }
}
