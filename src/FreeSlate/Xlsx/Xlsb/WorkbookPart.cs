using System.Globalization;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The workbook part ([MS-XLSB] 2.1.7.61) as the workbook.xml Excel writes for it: file version and properties, the
/// views, the sheets, the external references, the defined names, the calculation's properties, the pivot caches and
/// the extensions of newer versions.
/// </summary>
static class WorkbookPart
{
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>
    /// Reads what formulas refer to by number: the sheets, the supporting links with the sheet ranges, the defined names;
    /// the relationships of the external links, by their places among the links.
    /// </summary>
    public static void Gather(byte[] part, Book book)
    {
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            switch (reader.Type)
            {
                case Brt.BundleSh:
                    {
                        var data = reader.Data;
                        data.Skip(8);
                        book.SheetRelationships.Add(data.NullableText());
                        book.Sheets.Add(data.Text());
                        break;
                    }
                case Brt.SupSelf:
                    book.Links.Add(new SupportingLink(LinkKind.Self));
                    break;
                case Brt.SupSame:
                    book.Links.Add(new SupportingLink(LinkKind.Same));
                    break;
                case Brt.SupAddin:
                    book.Links.Add(new SupportingLink(LinkKind.Addin));
                    break;
                case Brt.PlaceholderName:
                    if (book.Links.Count > 0 && book.Links[^1].Kind == LinkKind.Addin)
                        book.Links[^1].Names.Add(new ExternalName(reader.Data.Text(), -1));
                    break;
                case Brt.SupBookSrc:
                    {
                        var link = new SupportingLink(LinkKind.External) { RelId = reader.Data.NullableText() };
                        link.Number = book.Links.Count(l => l.Kind == LinkKind.External) + 1;
                        book.Links.Add(link);
                        break;
                    }
                case Brt.ExternSheet:
                    {
                        var data = reader.Data;
                        var count = data.Count(12);
                        for (var i = 0; i < count; i++)
                            book.Xtis.Add(new Xti(data.I32(), data.I32(), data.I32()));
                        break;
                    }
                case Brt.Name:
                    {
                        var name = ReadName(reader.Data);
                        book.Names.Add(new DefinedName(name.Name, name.Scope, name.Future));
                        break;
                    }
            }
        }
    }

    /// <summary>A defined name's record: flags, shortcut, scope, name, formula and its texts.</summary>
    ref struct NameRecord
    {
        public uint Flags;
        public int Key;
        public int Scope;
        public string Name;
        public ReadOnlySpan<byte> Rgce, Extra;
        public string? Comment, Menu, Description, Help, Status;

        public readonly bool Future => (Flags & 0x20000) != 0;
    }

    static NameRecord ReadName(Fields data)
    {
        var name = new NameRecord { Flags = data.U32(), Key = data.U8(), Scope = data.I32(), Name = data.Text() };
        var cce = data.Count();
        name.Rgce = data.Bytes(cce);
        var cb = data.Count();
        name.Extra = data.Bytes(cb);
        name.Comment = data.NullableText();
        if ((name.Flags & 0x8) != 0 && data.Left > 0)
        {
            data.NullableText();
            name.Menu = data.NullableText();
            name.Description = data.NullableText();
            name.Help = data.NullableText();
            if (data.Left > 0)
                name.Status = data.NullableText();
        }
        return name;
    }

    public static byte[] ToXml(byte[] part, Book book, Diagnostics diagnostics)
    {
        var xml = new Markup();
        xml.Start("workbook").Attr("xmlns", Main)
            .Attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            .Attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
            .Attr("mc:Ignorable", "x15 xr xr6 xr10 xr2")
            .Attr("xmlns:x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main")
            .Attr("xmlns:xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
            .Attr("xmlns:xr6", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6")
            .Attr("xmlns:xr10", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10")
            .Attr("xmlns:xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2");
        var extensions = new List<string>();
        var names = new List<(string Key, string Markup)>();
        var externals = new List<string>();
        var caches = new List<(uint Id, string? RelId)>();
        string? uid = null;
        var sheetIndex = 0;
        var nameIndex = 0;
        var inViews = false;
        var inSheets = false;
        var wroteNames = false;
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.BeginBook:
                case Brt.EndBook:
                case Brt.ACBegin:
                case Brt.ACEnd:
                case Brt.FRTBegin:
                case Brt.FRTEnd:
                case Brt.BeginBookViews:
                    break;
                case Brt.FileVersion:
                    {
                        var guid = new Guid(data.Bytes(16));
                        xml.Start("fileVersion").Attr("appName", data.Text()).Attr("lastEdited", data.Text()).Attr("lowestEdited", data.Text()).Attr("rupBuild", data.Text());
                        if (guid != Guid.Empty)
                            xml.Attr("codeName", GuidText(guid));
                        xml.End();
                        break;
                    }
                case Brt.FileSharing:
                    {
                        var readOnly = data.U16() != 0;
                        var password = data.U16();
                        var user = data.NullableText();
                        xml.Start("fileSharing").Flag("readOnlyRecommended", readOnly).Attr("userName", user);
                        if (password != 0)
                            xml.Attr("reservationPassword", password.ToString("X4", CultureInfo.InvariantCulture));
                        xml.End();
                        break;
                    }
                case Brt.WbProp:
                    {
                        var flags = data.U32();
                        var theme = data.U32();
                        var codeName = data.Left > 0 ? data.Text() : "";
                        xml.Start("workbookPr")
                            .Flag("date1904", (flags & 1) != 0)
                            .Attr("showObjects", ((flags >> 13) & 3) switch { 1 => "placeholders", 2 => "none", _ => null })
                            .Flag("showBorderUnselectedTables", (flags & 4) == 0, true)
                            .Flag("filterPrivacy", (flags & 8) != 0)
                            .Flag("promptedSolutions", (flags & 0x10) != 0)
                            .Flag("showInkAnnotation", (flags & 0x20) != 0, true)
                            .Flag("backupFile", (flags & 0x40) != 0)
                            .Flag("saveExternalLinkValues", (flags & 0x80) == 0, true)
                            .Attr("updateLinks", ((flags >> 8) & 3) switch { 1 => "never", 2 => "always", _ => null })
                            .Attr("codeName", codeName.Length > 0 ? codeName : null)
                            .Flag("hidePivotFieldList", (flags & 0x400) != 0)
                            .Flag("showPivotChartFilter", (flags & 0x8000) != 0)
                            .Flag("publishItems", (flags & 0x800) != 0)
                            .Flag("checkCompatibility", (flags & 0x1000) != 0)
                            .Flag("autoCompressPictures", (flags & 0x10000) != 0, true)
                            .Flag("refreshAllConnections", (flags & 0x40000) != 0)
                            .Attr("defaultThemeVersion", theme, 0u)
                            .End();
                        break;
                    }
                case Brt.AbsPath15:
                    xml.Raw("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"x15\">")
                        .Start("x15ac:absPath").Attr("url", data.Text()).Attr("xmlns:x15ac", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac").End()
                        .Raw("</mc:Choice></mc:AlternateContent>");
                    break;
                case Brt.RevisionPtr:
                    {
                        var revision = data.U32();
                        data.Skip(4);
                        var document = data.Text();
                        var last = data.U32();
                        var max = data.U32();
                        var save = data.Left >= 16 ? new Guid(data.Bytes(16)) : System.Guid.Empty;
                        xml.Start("xr:revisionPtr").Attr("revIDLastSave", revision).Attr("documentId", document)
                            .Attr("xr6:coauthVersionLast", last).Attr("xr6:coauthVersionMax", max).Attr("xr10:uidLastSave", GuidText(save)).End();
                        break;
                    }
                case Brt.BookProtection:
                    {
                        var book1 = data.U16();
                        var revisions = data.U16();
                        var flags = data.U16();
                        xml.Start("workbookProtection");
                        if (book1 != 0)
                            xml.Attr("workbookPassword", book1.ToString("X4", CultureInfo.InvariantCulture));
                        if (revisions != 0)
                            xml.Attr("revisionsPassword", revisions.ToString("X4", CultureInfo.InvariantCulture));
                        xml.Flag("lockStructure", (flags & 1) != 0).Flag("lockWindows", (flags & 2) != 0).Flag("lockRevision", (flags & 4) != 0).End();
                        break;
                    }
                case Brt.Uid:
                    uid = GuidText(new Guid(data.Bytes(16)));
                    break;
                case Brt.BookView:
                    {
                        if (!inViews)
                        {
                            xml.Start("bookViews");
                            inViews = true;
                        }
                        int x = data.I32(), y = data.I32(), width = data.I32(), height = data.I32();
                        var ratio = data.U32();
                        var first = data.U32();
                        var active = data.U32();
                        var flags = data.U8();
                        xml.Start("workbookView")
                            .Attr("visibility", (flags & 2) != 0 ? "veryHidden" : (flags & 1) != 0 ? "hidden" : null)
                            .Flag("minimized", (flags & 4) != 0)
                            .Flag("showHorizontalScroll", (flags & 8) != 0, true)
                            .Flag("showVerticalScroll", (flags & 0x10) != 0, true)
                            .Flag("showSheetTabs", (flags & 0x20) != 0, true)
                            .Attr("xWindow", x).Attr("yWindow", y).Attr("windowWidth", width).Attr("windowHeight", height)
                            .Attr("tabRatio", ratio, 600u).Attr("firstSheet", first, 0u).Attr("activeTab", active, 0u)
                            .Flag("autoFilterDateGrouping", (flags & 0x40) != 0, true)
                            .Attr("xr2:uid", uid).End();
                        uid = null;
                        break;
                    }
                case Brt.EndBookViews:
                    if (inViews)
                        xml.End();
                    inViews = false;
                    break;
                case Brt.BeginBundleShs:
                    xml.Start("sheets");
                    inSheets = true;
                    break;
                case Brt.BundleSh:
                    {
                        var state = data.U32();
                        var id = data.U32();
                        var relId = data.NullableText();
                        var name = data.Text();
                        xml.Start("sheet").Escaped("name", name).Attr("sheetId", id)
                            .Attr("state", state switch { 1 => "hidden", 2 => "veryHidden", _ => null }).Attr("r:id", relId).End();
                        sheetIndex++;
                        break;
                    }
                case Brt.EndBundleShs:
                    if (inSheets)
                        xml.End();
                    inSheets = false;
                    break;
                case Brt.BeginExternals:
                case Brt.EndExternals:
                case Brt.SupSelf:
                case Brt.SupSame:
                case Brt.SupAddin:
                case Brt.PlaceholderName:
                case Brt.ExternSheet:
                    break;
                case Brt.SupBookSrc:
                    if (data.NullableText() is { } link)
                        externals.Add(link);
                    break;
                case Brt.Name:
                    {
                        var name = ReadName(data);
                        nameIndex++;
                        if (name.Future || name.Rgce.Length == 0 && (name.Flags & 0x8) == 0)
                            break;
                        book.Sheet = name.Scope;
                        string text;
                        try
                        {
                            text = name.Rgce.Length == 0 ? "" : FormulaReader.Read(name.Rgce, name.Extra, book, 0, 0, FormulaPlace.Name);
                        }
                        catch (InvalidDataException e)
                        {
                            diagnostics.Note("workbook", "name " + name.Name + ": " + e.Message);
                            text = "#REF!";
                        }
                        finally
                        {
                            book.Sheet = -1;
                        }
                        var markup = new Markup();
                        markup.Start("definedName").Escaped("name", name.Name).Escaped("comment", name.Comment).Escaped("customMenu", name.Menu)
                            .Escaped("description", name.Description).Escaped("help", name.Help).Escaped("statusBar", name.Status);
                        if (name.Scope >= 0)
                            markup.Attr("localSheetId", name.Scope);
                        var flags = name.Flags;
                        // fProc: a macro, fOB: one of VBA, fFunc: one of the macro language.
                        markup.Flag("hidden", (flags & 1) != 0).Flag("function", (flags & 8) != 0).Flag("vbProcedure", (flags & 4) != 0)
                            .Flag("xlm", (flags & 2) != 0)
                            .Attr("functionGroupId", (int)((flags >> 6) & 0x1FF), 0);
                        if (name.Key != 0)
                            markup.Attr("shortcutKey", ((char)name.Key).ToString());
                        markup.Flag("publishToServer", (flags & 0x8000) != 0).Flag("workbookParameter", (flags & 0x10000) != 0);
                        if (text.Length > 0)
                            markup.Raw(FormulaContent(text));
                        markup.End();
                        names.Add((SortKey(name.Name, name.Scope), Fragment(markup)));
                        break;
                    }
                case Brt.CalcProp:
                    {
                        Names();
                        var id = data.U32();
                        var mode = data.U32();
                        var count = data.U32();
                        var delta = data.F64();
                        var threads = data.I32();
                        var flags = data.U16();
                        xml.Start("calcPr").Attr("calcId", id)
                            .Attr("calcMode", mode switch { 0 => "manual", 2 => "autoNoTable", _ => null })
                            .Flag("fullCalcOnLoad", (flags & 1) != 0)
                            .Attr("refMode", (flags & 2) == 0 ? "R1C1" : null)
                            .Flag("iterate", (flags & 4) != 0)
                            .Attr("iterateCount", count, 100u)
                            .Attr("iterateDelta", delta, 0.001)
                            .Flag("fullPrecision", (flags & 8) != 0, true)
                            .Flag("calcCompleted", (flags & 0x10) == 0, true)
                            .Flag("calcOnSave", (flags & 0x20) != 0, true)
                            .Flag("concurrentCalc", (flags & 0x40) != 0, true);
                        if ((flags & 0x80) != 0)
                            xml.Attr("concurrentManualCount", threads);
                        xml.Flag("forceFullCalc", (flags & 0x100) != 0).End();
                        break;
                    }
                case Brt.OleSize:
                    Names();
                    xml.Element("oleSize", "ref", Rfx(data));
                    break;
                case Brt.BeginPivotCacheIDs:
                case Brt.EndPivotCacheIDs:
                case Brt.EndPivotCacheID:
                    break;
                case Brt.BeginPivotCacheID:
                    caches.Add((data.U32(), data.NullableText()));
                    break;
                case Brt.WbFactoid:
                    {
                        Names();
                        var flags = data.U8();
                        xml.Start("smartTagPr").Flag("embed", (flags & 1) != 0)
                            .Attr("show", ((flags >> 1) & 3) switch { 1 => "none", 2 => "noIndicator", _ => null }).End();
                        break;
                    }
                case Brt.FileRecover:
                    {
                        Caches();
                        var flags = data.U8();
                        if ((flags & 0x0F) != 0)
                            xml.Start("fileRecoveryPr").Flag("autoRecover", (flags & 1) == 0, true).Flag("crashSave", (flags & 2) != 0)
                                .Flag("dataExtractLoad", (flags & 4) != 0).Flag("repairLoad", (flags & 8) != 0).End();
                        break;
                    }
                case Brt.WorkBookPr15:
                    {
                        data.Skip(Math.Max(0, data.Left - 1));
                        var flags = data.Left > 0 ? data.U8() : 0;
                        extensions.Add("<ext uri=\"{140A7094-0E35-4892-8432-C4D2E57EDEB5}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:workbookPr"
                            + ((flags & 1) != 0 ? " chartTrackingRefBase=\"1\"" : "") + "/></ext>");
                        break;
                    }
                case Brt.BeginCalcFeatures:
                    extensions.Add("<ext uri=\"{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}\" xmlns:xcalcf=\"http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures\"><xcalcf:calcFeatures>");
                    break;
                case Brt.CalcFeature:
                    data.Skip(4);
                    extensions[^1] += "<xcalcf:feature name=\"" + XmlOut.Escape(data.Text(), attribute: true) + "\"/>";
                    break;
                case Brt.EndCalcFeatures:
                    extensions[^1] += "</xcalcf:calcFeatures></ext>";
                    break;
                case Brt.WorkbookCompatibilityVersion:
                    {
                        data.Skip(4);
                        var warn = data.U32();
                        var set = data.U32();
                        extensions.Add("<ext uri=\"{D14903EA-33C4-47F7-8F05-3474C54BE107}\" xmlns:xlwcv=\"http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion\"><xlwcv:version"
                            + (warn != 0 ? " warnBelowVersion=\"" + warn.ToString(CultureInfo.InvariantCulture) + "\"" : "")
                            + " setVersion=\"" + set.ToString(CultureInfo.InvariantCulture) + "\"/></ext>");
                        break;
                    }
                case Brt.WbProp14:
                    {
                        data.Skip(4);
                        var flags = data.U8();
                        var dpi = data.U32();
                        var accuracy = data.Left >= 4 ? data.U32() : 0;
                        extensions.Insert(0, "<ext uri=\"{79F54976-1DA5-4618-B147-4CDE4B953A38}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:workbookPr"
                            + (dpi != 220 ? " defaultImageDpi=\"" + dpi.ToString(CultureInfo.InvariantCulture) + "\"" : "")
                            + ((flags & 1) != 0 ? " discardImageEditData=\"1\"" : "")
                            + (accuracy != 0 ? " accuracyVersion=\"" + accuracy.ToString(CultureInfo.InvariantCulture) + "\"" : "") + "/></ext>");
                        break;
                    }
                default:
                    diagnostics.Skipped("workbook", reader.Type);
                    break;
            }
        }
        Names();
        Caches();
        if (extensions.Count > 0)
        {
            xml.Start("extLst");
            foreach (var extension in extensions)
                xml.Raw(extension);
            xml.End();
        }
        return xml.ToArray();

        void Names()
        {
            if (externals.Count > 0)
            {
                xml.Start("externalReferences");
                foreach (var relId in externals)
                    xml.Start("externalReference").Attr("r:id", relId).End();
                xml.End();
                externals.Clear();
            }
            if (wroteNames)
                return;
            wroteNames = true;
            if (names.Count == 0)
                return;
            xml.Start("definedNames");
            foreach (var (_, markup) in names.OrderBy(n => n.Key, StringComparer.OrdinalIgnoreCase))
                xml.Raw(markup);
            xml.End();
        }

        void Caches()
        {
            Names();
            if (caches.Count == 0)
                return;
            xml.Start("pivotCaches");
            foreach (var (id, relId) in caches)
                xml.Start("pivotCache").Attr("cacheId", id).Attr("r:id", relId).End();
            xml.End();
            caches.Clear();
        }
    }

    /// <summary>The order Excel writes defined names in: by name, a name of the workbook before those of sheets.</summary>
    static string SortKey(string name, int scope) => name + "\u0001" + (scope + 1).ToString("D5", CultureInfo.InvariantCulture);

    /// <summary>The markup of one element written alone, without the declaration.</summary>
    internal static string Fragment(Markup markup)
    {
        var text = System.Text.Encoding.UTF8.GetString(markup.ToArray());
        return text[XmlOut.Declaration.Length..];
    }

    /// <summary>A formula's text as an element's content: ST_Xstring's escapes, then the markup's.</summary>
    internal static string FormulaContent(string text) => XmlOut.Escape(Strings.XString.Encode(text), attribute: false);

    /// <summary>A GUID as the markup writes it: in braces, capital letters.</summary>
    internal static string GuidText(Guid guid) => guid.ToString("B").ToUpperInvariant();

    /// <summary>An UncheckedRfX: the first and last row, the first and last column, as a reference.</summary>
    internal static string Rfx(Fields data)
    {
        var (r1, r2, c1, c2) = (data.I32(), data.I32(), data.I32(), data.I32());
        return Range(r1, c1, r2, c2);
    }

    internal static string Range(int r1, int c1, int r2, int c2)
    {
        var first = new CellRef(Math.Clamp(r1, 0, Grid.Rows - 1), Math.Clamp(c1, 0, Grid.Columns - 1));
        if (r1 == r2 && c1 == c2)
            return first.ToString();
        return new RangeRef(first.Row, first.Column, Math.Clamp(r2, 0, Grid.Rows - 1), Math.Clamp(c2, 0, Grid.Columns - 1)).ToMarkup();
    }
}
