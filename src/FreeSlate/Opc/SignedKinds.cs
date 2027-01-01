using System.Text;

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
    /// Whether a relationship of a type that is unknown would fill a place in a part that names it by its id, though it was signed as an empty one: with
    /// a picture, another part of Office's kinds, or a link to the outside.
    /// </summary>
    public static bool Fills(OpcPackage package, string source, Relationship link)
    {
        // Office signs these neither, and has them named by their ids.
        if (link.Is("subDocument") || link.Is("frame") || source == "/" || !package.Exists(source))
            return false;
        if (!link.External && !(package.ContentType(link.Target) is var kind && (kind.StartsWith("image/", StringComparison.OrdinalIgnoreCase)
            || kind.StartsWith("application/vnd.openxmlformats-officedocument.", StringComparison.OrdinalIgnoreCase) || kind.StartsWith("application/vnd.ms-", StringComparison.OrdinalIgnoreCase))))
            return false;
        var bytes = package.ReadBytes(source).AsSpan();
        return bytes.IndexOf(Encoding.UTF8.GetBytes($"\"{link.Id}\"")) >= 0 || bytes.IndexOf(Encoding.UTF8.GetBytes($"'{link.Id}'")) >= 0;
    }
}
