using System.Text;
using System.Xml;

namespace FreeSlate.Opc;

/// <summary>
/// Which relationships of an Office file have to be signed, with the parts they lead to, for a signature to cover the file.
/// Word, Excel and PowerPoint have one list for it, whatever program made the file and wherever the relationship starts, and
/// it holds single types: of those Office does not know none counts, nor of its own some (measured with 383 types and kinds of
/// parts, each put into signed files of all three programs, version 16.0.20625: questions/signatures-kinds.tsv). What the
/// signature says of the version it was made with changes nothing of it.
/// </summary>
static class SignedKinds
{
    const string Transitional = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/", Strict = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
    const string Microsoft = "http://schemas.microsoft.com/office/";

    /// <summary>
    /// The types of ISO/IEC 29500 that count, in the names of both conformance classes. Not among them are the document's
    /// properties and its picture (they may be changed in a signed file), the parts beside data of the document's own
    /// (customXmlProps), subdocuments, frames, and the history of a shared workbook.
    /// </summary>
    static readonly HashSet<string> Both = new(StringComparer.Ordinal)
    {
        "aFChunk", "attachedTemplate", "audio", "calcChain", "chart", "chartUserShapes", "chartsheet", "commentAuthors", "comments", "connections",
        "control", "customProperty", "diagramColors", "diagramData", "diagramLayout", "diagramQuickStyle", "dialogsheet", "drawing", "endnotes",
        "externalLink", "externalLinkPath", "font", "fontTable", "footer", "footnotes", "glossaryDocument", "handoutMaster", "header", "hyperlink",
        "image", "mailMergeHeaderSource", "mailMergeSource", "notesMaster", "notesSlide", "numbering", "officeDocument", "oleObject", "package",
        "pivotCacheDefinition", "pivotCacheRecords", "pivotTable", "presProps", "printerSettings", "queryTable", "settings", "sharedStrings",
        "sheetMetadata", "slide", "slideLayout", "slideMaster", "slideUpdateInfo", "slideUpdateUrl", "styles", "table", "tableSingleCells",
        "tableStyles", "tags", "theme", "themeOverride", "transform", "video", "viewProps", "volatileDependencies", "webSettings", "worksheet", "xmlMaps",
    };

    /// <summary>The types that count in the names of one class alone; the drawings of old (vmlDrawing) a strict file has none of.</summary>
    static readonly HashSet<string> OfTransitional = new(StringComparer.Ordinal) { "ctrlProp", "customData", "diagram", "powerPivotData", "recipientData", "vmlDrawing" };
    static readonly HashSet<string> OfStrict = new(StringComparer.Ordinal) { "mailMergeRecipientData" };

    /// <summary>
    /// Microsoft's own that count, without the common beginning. The signatures of the macros are not among them: a document may
    /// be signed before its macros are.
    /// </summary>
    static readonly HashSet<string> OfMicrosoft = new(StringComparer.Ordinal)
    {
        "2006/relationships/activeXControlBinary", "2006/relationships/attachedToolbars", "2006/relationships/downRev", "2006/relationships/graphicFrameDoc",
        "2006/relationships/keyMapCustomizations", "2006/relationships/legacyDiagramText", "2006/relationships/legacyDocTextInfo", "2006/relationships/smartTags",
        "2006/relationships/ui/extensibility", "2006/relationships/ui/userCustomization", "2006/relationships/vbaProject", "2006/relationships/wordVbaData",
        "2006/relationships/wsSortMap", "2006/relationships/xlBinaryIndex", "2006/relationships/xlExternalLinkPath/xlAlternateStartup",
        "2006/relationships/xlExternalLinkPath/xlLibrary", "2006/relationships/xlExternalLinkPath/xlPathMissing", "2006/relationships/xlExternalLinkPath/xlStartup",
        "2006/relationships/xlIntlMacrosheet", "2006/relationships/xlMacrosheet",
        "2007/relationships/diagramDrawing", "2007/relationships/hdphoto", "2007/relationships/media", "2007/relationships/slicer", "2007/relationships/slicerCache",
        "2007/relationships/stylesWithEffects", "2007/relationships/ui/extensibility",
        "2011/relationships/chartColorStyle", "2011/relationships/chartStyle", "2011/relationships/commentsExtended", "2011/relationships/people",
        "2011/relationships/survey", "2011/relationships/timeline", "2011/relationships/timelineCache", "2011/relationships/webextension",
        "2011/relationships/webextensiontaskpanes", "2014/relationships/chartEx", "2015/10/relationships/revisionInfo", "2016/09/relationships/commentsIds",
        "2016/11/relationships/changesInfo", "2017/04/relationships/track",
        "2017/06/relationships/model3d", "2017/06/relationships/rdArray", "2017/06/relationships/rdRichValue", "2017/06/relationships/rdRichValueStructure",
        "2017/06/relationships/rdRichValueTypes", "2017/06/relationships/rdSupportingPropertyBag", "2017/06/relationships/rdSupportingPropertyBagStructure",
        "2017/06/relationships/richStyles", "2017/10/relationships/person", "2017/10/relationships/threadedComment", "2018/08/relationships/commentsExtensible",
        "2018/10/relationships/authors", "2018/10/relationships/comments",
        "2019/04/relationships/externalLinkLongPath", "2019/04/relationships/namedSheetView", "2019/04/relationships/xlExternalLinkLongPath/xlAlternateStartup",
        "2019/04/relationships/xlExternalLinkLongPath/xlLibrary", "2019/04/relationships/xlExternalLinkLongPath/xlPathMissing",
        "2019/04/relationships/xlExternalLinkLongPath/xlStartup", "2019/05/relationships/documenttasks", "2020/02/relationships/classificationlabels",
        "2020/07/relationships/rdRichValueWebImage", "2020/10/relationships/intelligence", "2022/10/relationships/richValueRel",
        "2022/11/relationships/FeaturePropertyBag", "2023/09/relationships/Python",
    };

    /// <summary>
    /// The kinds of parts Office knows, in the letters it wants them in. In a file they may be written in any: Office opens it. In a signature only
    /// these are right, and the file's own of a kind that is not known (measured with 438 kinds, those of the specifications, of the files of the test corpora and of
    /// the engine; Word, PowerPoint and Excel have the same list: questions/signatures-letters.tsv). Not all stand so in the specifications.
    /// </summary>
    static readonly HashSet<string> Known = new(
    [
        .. Of(Standard + "wordprocessingml.", "comments+xml commentsExtended+xml commentsExtensible+xml commentsIds+xml document document.glossary+xml document.main+xml endnotes+xml fontTable+xml footer+xml footnotes+xml "
            + "frame+xml header+xml mailMergeRecipientData+xml numbering+xml people+xml printerSettings settings+xml styles+xml template.main+xml webSettings+xml"),
        .. Of(Standard + "spreadsheetml.", "calcChain+xml chartsheet+xml comments+xml connections+xml customProperty dialogsheet+xml externalLink+xml pivotCacheDefinition+xml pivotCacheRecords+xml pivotTable+xml "
            + "printerSettings queryTable+xml revisionHeaders+xml revisionLog+xml sharedStrings+xml sheet.main+xml sheetMetadata+xml styles+xml table+xml tableSingleCells+xml template.main+xml userNames+xml "
            + "volatileDependencies+xml worksheet+xml"),
        .. Of(Standard + "presentationml.", "commentAuthors+xml comments+xml handoutMaster+xml notesMaster+xml notesSlide+xml presProps+xml presentation.main+xml slide+xml slideLayout+xml slideMaster+xml "
            + "slideUpdateInfo+xml slideshow.main+xml tableStyles+xml tags+xml template.main+xml viewProps+xml"),
        .. Of(Standard, "custom-properties+xml customXmlProperties+xml drawing+xml drawingml.chart+xml drawingml.chartshapes+xml drawingml.diagramColors+xml drawingml.diagramData+xml drawingml.diagramLayout+xml "
            + "drawingml.diagramStyle+xml extended-properties+xml model+data obfuscatedFont oleObject package theme+xml themeManager+xml themeOverride+xml vmlDrawing"),
        .. Of("application/vnd.openxmlformats-package.", "core-properties+xml digital-signature-origin digital-signature-xmlsignature+xml relationships+xml"),
        .. Of("application/vnd.ms-excel.", "addin.macroEnabled.main+xml attachedToolbars binIndexMs binIndexWs calcChain chartsheet comments connections controlproperties+xml customDataProperties+xml dialogsheet "
            + "externalLink featurepropertybag+xml intlmacrosheet intlmacrosheet+xml macrosheet macrosheet+xml namedsheetviews+xml person+xml pivotCacheDefinition pivotCacheRecords pivotTable python+xml queryTable "
            + "rdarray+xml rdrichvalue+xml rdrichvaluestructure+xml rdrichvaluetypes+xml rdrichvaluewebimage+xml rdsupportingpropertybag+xml rdsupportingpropertybagstructure+xml revisionHeaders revisionLog "
            + "richstyles+xml richvaluerel+xml sharedStrings sheet.binary.macroEnabled.main sheet.macroEnabled.main+xml sheetMetadata slicer slicer+xml slicerCache slicerCache+xml styles survey+xml table "
            + "tableSingleCells template.macroEnabled.main+xml threadedcomments+xml timeline+xml timelineCache+xml userNames volatileDependencies worksheet wsSortMap wsSortMap+xml"),
        .. Of("application/vnd.ms-word.", "attachedToolbars document.macroEnabled.main+xml keyMapCustomizations+xml mailMergeRecipientData+xml stylesWithEffects+xml template.macroEnabledTemplate.main+xml vbaData+xml"),
        .. Of("application/vnd.ms-powerpoint.", "addin.macroEnabled.main+xml authors+xml changesinfo+xml comments+xml presentation.macroEnabled.main+xml revisioninfo+xml slideshow.macroEnabled.main+xml smartTags "
            + "template.macroEnabled.main+xml"),
        .. Of("application/vnd.ms-office.", "DrsDownRev+xml DrsE2oDoc+xml activeX activeX+xml chartcolorstyle+xml chartex+xml chartlegacypb+xml chartstyle+xml classificationlabels+xml documenttasks+xml "
            + "drawingml.diagramDrawing+xml inkAction+xml intelligence2+xml legacyDiagramText legacyDocTextInfo vbaProject vbaProjectSignature vbaProjectSignatureAgile vbaProjectSignatureV3 webextension+xml "
            + "webextensiontaskpanes+xml"),
        .. Of("application/", "binary inkml+xml movie octet-stream rtf x-font-ttf x-fontdata xhtml+xml xml"),
        .. Of("image/", "avif bmp gif heic heif jpeg pict png svg+xml tiff unknown vnd.ms-photo webp x-emf x-emz x-icon x-pcx x-wmf x-wmz"),
        .. Of("audio/", "3gpp aac basic mid mp4 mpeg ogg unknown wav webm x-aiff x-ms-wma x-wav"),
        .. Of("video/", "3gpp mp4 mpeg ogg quicktime unknown webm x-flv x-ms-asf x-ms-wm x-ms-wmv x-msvideo"),
        .. Of("", "text/html text/plain text/xml message/rfc822 model/gltf.binary"),
    ], StringComparer.OrdinalIgnoreCase);

    const string Standard = "application/vnd.openxmlformats-officedocument.";

    static IEnumerable<string> Of(string beginning, string kinds) => kinds.Split(' ').Select(kind => beginning + kind);

    /// <summary>The kind of a part as a signature has to write it. One of them has an older name, which Office takes for the newer one (measured; a presentation LibreOffice made has it).</summary>
    public static string Spelled(string kind) => kind == "application/vnd.ms-office.legacyDrawing" ? Standard + "vmlDrawing" : Known.TryGetValue(kind, out var known) ? known : kind;

    /// <summary>Whether a relationship of the package has to be signed.</summary>
    public static bool Counts(OpcPackage package, Relationship link)
    {
        var type = link.Type;
        if (type.StartsWith(Microsoft, StringComparison.Ordinal))
            return OfMicrosoft.Contains(type[Microsoft.Length..]);
        var strict = type.StartsWith(Strict, StringComparison.Ordinal);
        if (!strict && !type.StartsWith(Transitional, StringComparison.Ordinal))
            return false;
        var name = type[(strict ? Strict : Transitional).Length..];
        // Data of the document's own (Document.CustomXMLParts) may be changed in a signed file. What goes by the same type and is
        // something else, ink for one, may not.
        if (name == "customXml")
            return !link.External && !string.Equals(package.ContentType(link.Target), "application/xml", StringComparison.OrdinalIgnoreCase);
        return Both.Contains(name) || (strict ? OfStrict : OfTransitional).Contains(name);
    }

    /// <summary>The last words of the types that count.</summary>
    static readonly HashSet<string> Words = new(Both.Concat(OfTransitional).Concat(OfStrict).Concat(OfMicrosoft.Select(static t => t[(t.LastIndexOf('/') + 1)..])), StringComparer.Ordinal);

    /// <summary>
    /// Whether the engine takes a relationship for one that counts, though Office does not. The engine knows relationships by the last word of
    /// their type (see <see cref="Relationship.Is"/>), since files of other programs have types that begin otherwise; to Office they are
    /// unknown. So one that is not signed could take the place of what is, of the whole document even, and Office would not tell. Of the
    /// 6,000 files of the test corpora three have such a relationship.
    /// </summary>
    public static bool Resembles(OpcPackage package, Relationship link)
    {
        var name = link.Type[(link.Type.LastIndexOf('/') + 1)..];
        return name == "customXml" ? !link.External && !string.Equals(package.ContentType(link.Target), "application/xml", StringComparison.OrdinalIgnoreCase) : Words.Contains(name);
    }

    /// <summary>
    /// Tells of the relationships of a part whether one of a type that is unknown would fill a place in the part, which names it by its id, though it was signed as an
    /// empty one: with a picture, another part of Office's kinds, or a link to the outside.
    /// </summary>
    public static Func<Relationship, bool> Filled(OpcPackage package, string source)
    {
        HashSet<string>? named = null;
        return link =>
        {
            // Office signs these neither, and has them named by their ids.
            if (link.Is("subDocument") || link.Is("frame") || source == "/" || !package.Exists(source))
                return false;
            if (!link.External && !(package.ContentType(link.Target) is var kind && (kind.StartsWith("image/", StringComparison.OrdinalIgnoreCase)
                || kind.StartsWith("application/vnd.openxmlformats-officedocument.", StringComparison.OrdinalIgnoreCase) || kind.StartsWith("application/vnd.ms-", StringComparison.OrdinalIgnoreCase))))
                return false;
            return (named ??= Named(package.ReadBytes(source), package.Relationships(source).Select(static r => r.Id).ToHashSet(StringComparer.Ordinal))).Contains(link.Id);
        };
    }

    /// <summary>
    /// Which ids of relationships a part names, as who reads it finds them: in XML an id may be written by the numbers of its signs, and the part in any encoding.
    /// Of a part that begins like XML and is none nobody can say it, so that it names them all. The records of a binary workbook have them as they are.
    /// </summary>
    static HashSet<string> Named(byte[] part, HashSet<string> ids)
    {
        var named = new HashSet<string>(StringComparer.Ordinal);
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(part, false), BoundedXml.Rules(System.Xml.Linq.LoadOptions.None));
            while (reader.Read())
            {
                while (reader.NodeType is XmlNodeType.Element or XmlNodeType.Attribute && reader.MoveToNextAttribute())
                {
                    if (ids.Contains(reader.Value))
                        named.Add(reader.Value);
                }
            }
            return named;
        }
        catch (XmlException)
        {
            var start = part.AsSpan().IndexOfAnyExcept((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF, 0xFE, 0xFF, 0, 9, 10, 13, 32]);
            if (start >= 0 && part[start] == '<' || (long)part.Length * ids.Count > 1L << 33)
                return ids;
            return ids.Where(id => part.AsSpan().IndexOf(Encoding.Unicode.GetBytes(id)) >= 0).ToHashSet(StringComparer.Ordinal);
        }
    }
}
