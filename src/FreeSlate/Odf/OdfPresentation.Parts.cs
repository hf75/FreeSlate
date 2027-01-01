using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>The parts around the slides: masters and layouts, notes, comments, themes, the presentation itself and what it says of its show.</summary>
sealed partial class OdfPresentation
{
    static readonly string[] Outline = ["First level", "Second level", "Third level", "Fourth level", "Fifth level"];

    /// <summary>The placeholder a class of shape is one of, each once: a page's second text takes the second place for texts.</summary>
    static Func<string, Holder?> Places(List<Holder> holders)
    {
        var taken = new HashSet<Holder>();
        return kind =>
        {
            string[] wanted = kind switch
            {
                "title" => ["title", "ctrTitle"], "subtitle" => ["subTitle", "body", "obj"], "outline" => ["obj", "body"], "text" => ["body", "obj"], "object" => ["obj"], "chart" => ["chart", "obj"],
                "table" => ["tbl", "obj"], "graphic" => ["pic", "obj"], "orgchart" => ["dgm", "obj"], "date-time" => ["dt"], "footer" => ["ftr"], "header" => ["hdr"], "page-number" => ["sldNum"], "notes" => ["body"], "page" => ["sldImg"],
                _ => [],
            };
            foreach (var type in wanted)
            {
                if (holders.FirstOrDefault(h => h.Type == type && !taken.Contains(h)) is { } holder)
                {
                    taken.Add(holder);
                    return holder;
                }
            }
            return null;
        };
    }

    /// <summary>The levels of a placeholder's text that differ from those below it, as a list style.</summary>
    static XElement ListStyle((XElement Paragraph, XElement Run)[]? levels, (XElement Paragraph, XElement Run)[]? below, int count = 9)
    {
        var result = new XElement(A + "lstStyle");
        if (levels == null || ReferenceEquals(levels, below))
            return result;
        for (var i = 0; i < count; i++)
        {
            var own = (OdfText.Less(new XElement(levels[i].Paragraph), below?[i].Paragraph), OdfText.Less(new XElement(levels[i].Run), below?[i].Run));
            var level = Joined(i + 1, own);
            if (level.HasAttributes || level.Elements().Any(e => e.Name != A + "defRPr" || e.HasAttributes || e.HasElements))
                result.Add(level);
        }
        return result;
    }

    static XElement Mapping() => new(P + "clrMap", new[] { "bg1=lt1", "tx1=dk1", "bg2=lt2", "tx2=dk2", "accent1=accent1", "accent2=accent2", "accent3=accent3", "accent4=accent4", "accent5=accent5", "accent6=accent6", "hlink=hlink", "folHlink=folHlink" }
        .Select(m => new XAttribute(m[..m.IndexOf('=')], m[(m.IndexOf('=') + 1)..])));

    XElement TextStyles(Master master)
    {
        XElement Levelled(string name, (XElement Paragraph, XElement Run)[]? levels) => new(P + name, (levels ?? common).Select((l, i) => Joined(i + 1, l)));
        return new XElement(P + "txStyles", Levelled("titleStyle", master.Holders.FirstOrDefault(h => h.Type == "title")?.Levels), Levelled("bodyStyle", master.Holders.FirstOrDefault(h => h.Type == "body")?.Levels),
            Levelled("otherStyle", common));
    }

    /// <summary>The masters with their layouts, and everything the presentation says of itself.</summary>
    void Finish(List<XElement> pages)
    {
        const string Main = "/ppt/presentation.xml";
        parts.Relate("/", "officeDocument", Main);
        long id = 2147483648;
        var list = new XElement(P + "sldMasterIdLst");
        foreach (var master in masters)
        {
            list.Add(new XElement(P + "sldMasterId", new XAttribute("id", id++), new XAttribute(R + "id", parts.Relate(Main, "slideMaster", master.Part))));
            var sheet = new Sheet { Part = master.Part, Master = true, Page = master.Page, Look = OdfLook.Empty, Family = master.Name, Ground = master.Ground, Holds = Places(master.Holders), Masters = true };
            var own = Background(master.Page, true, master.Name, Paint(sheet)) is { } fill && fill.Name.LocalName != "noFill" ? fill : null;
            var background = own ?? new XElement(A + "solidFill", OdfPaint.Color("FFFFFF"));
            var shapes = Shapes(master.Page.Elements(), sheet, null).ToList();
            if (own != null && (string?)own.Element(A + "srgbClr")?.Attribute("val") != "FFFFFF" && Framed(sheet, master.Page, true, own) is { } framed)
            {
                shapes.Insert(0, framed);
                master.Framed = true;
                background = new XElement(A + "solidFill", OdfPaint.Color("FFFFFF"));
            }
            // Titles and texts of a master without them have their places all the same.
            foreach (var holder in master.Holders.Where(h => h.Source == null))
                shapes.Add(Empty(sheet, holder, new OdfPlace(width * 0.05, height * (holder.Type == "title" ? 0.04 : 0.24), width * 0.9, height * (holder.Type == "title" ? 0.17 : 0.66)), null));
            var ids = new XElement(P + "sldLayoutIdLst");
            foreach (var layout in master.Layouts)
            {
                ids.Add(new XElement(P + "sldLayoutId", new XAttribute("id", id++), new XAttribute(R + "id", parts.Relate(master.Part, "slideLayout", layout.Part))));
                AddLayoutPart(master, layout, shapes);
            }
            parts.Relate(master.Part, "theme", master.Theme);
            parts.Add(master.Theme, ThemeKind, Theme(master));
            parts.Add(master.Part, Kind + "slideMaster+xml", Root("sldMaster", new XAttribute(OdfMarks.Called, master.Name), new XElement(P + "cSld", Painted(background), Tree(shapes)), Mapping(), ids, TextStyles(master)));
        }
        var root = Root("presentation", FirstNumber(pages) is var first && first != 1 ? new XAttribute("firstSlideNum", first) : null, new XAttribute("saveSubsetFonts", 1), list);
        if (notesMaster != null)
            root.Add(new XElement(P + "notesMasterIdLst", new XElement(P + "notesMasterId", new XAttribute(R + "id", parts.Relate(Main, "notesMaster", notesMaster)))));
        if (HandoutMaster() is { } handouts)
            root.Add(new XElement(P + "handoutMasterIdLst", new XElement(P + "handoutMasterId", new XAttribute(R + "id", parts.Relate(Main, "handoutMaster", handouts)))));
        var ordered = new XElement(P + "sldIdLst");
        long number = 256;
        foreach (var slide in slides)
            ordered.Add(new XElement(P + "sldId", new XAttribute("id", number++), new XAttribute(R + "id", parts.Relate(Main, "slide", slide.Part))));
        if (slides.Count > 0)
            root.Add(ordered);
        var notes = PageSize(styles.MasterPages[0].Element(OdfNs.Presentation + "notes")) ?? (540, 720);
        // PowerPoint opens slides from one to fifty-six inches alone: a larger or smaller drawing says its size in the engine's own words.
        const long Inch = 914400;
        static long Taken(long size) => Math.Clamp(size, Inch, 56 * Inch);
        var (cx, cy) = (OdfUnits.Emu(width), OdfUnits.Emu(height));
        root.Add(new XElement(P + "sldSz", new XAttribute("cx", Taken(cx)), new XAttribute("cy", Taken(cy)), cx != Taken(cx) ? new XAttribute(Docx.Wml.Own + "cx", cx) : null, cy != Taken(cy) ? new XAttribute(Docx.Wml.Own + "cy", cy) : null, document.Kind is OdfKind.Drawing ? new XAttribute(Docx.Wml.Own + "drawing", "1") : null), new XElement(P + "notesSz", new XAttribute("cx", OdfUnits.Emu(notes.Width)), new XAttribute("cy", OdfUnits.Emu(notes.Height))));
        AddFonts(root);
        var settings = document.Body.Element(OdfNs.Presentation + "settings");
        var shows = settings?.Elements(OdfNs.Presentation + "show").ToList() ?? [];
        if (shows.Count > 0)
        {
            root.Add(new XElement(P + "custShowLst", shows.Select((show, i) => new XElement(P + "custShow", new XAttribute("name", (string?)show.Attribute(OdfNs.Presentation + "name") ?? ""), new XAttribute("id", i),
                new XElement(P + "sldLst", ((string?)show.Attribute(OdfNs.Presentation + "pages") ?? "").Split(',').Select(n => slides.FirstOrDefault(s => (string?)s.Page.Attribute(OdfNs.Draw + "name") == n.Trim())).Where(s => s != null)
                    .Select(s => new XElement(P + "sld", new XAttribute(R + "id", parts.Relate(Main, "slide", s!.Part)))))))));
        }
        root.Add(new XElement(P + "defaultTextStyle", common.Select((l, i) => Joined(i + 1, l))));
        if (!document.ByOffice && !document.Ours)
        {
            var own = Docx.Wml.Own;
            var instead = styles.Named.DistinctBy(f => f.Family, StringComparer.OrdinalIgnoreCase).Select(f => (f.Family, Names: string.Join(',', OdfFonts.StandIns(f)))).Where(f => f.Names.Length > 0)
                .Select(f => new XElement(own + "font", new XAttribute("name", f.Family), new XAttribute("instead", f.Names))).ToList();
            root.Add(new XElement(P + "extLst", new XElement(P + "ext", new XAttribute("uri", Pptx.PresentationContext.StandInFonts), new XElement(own + "fonts", new XAttribute(XNamespace.Xmlns + "fs", own.NamespaceName), new XAttribute("lines", "own"), instead))));
        }
        parts.Add(Main, Kind + "presentation.main+xml", root);
        parts.Relate(Main, "presProps", "/ppt/presProps.xml");
        parts.Add("/ppt/presProps.xml", Kind + "presProps+xml", Root("presentationPr", Show(settings, shows)));
        parts.Relate(Main, "theme", masters[0].Theme);
        parts.Relate(Main, "tableStyles", "/ppt/tableStyles.xml");
        parts.Add("/ppt/tableStyles.xml", Kind + "tableStyles+xml", new XElement(A + "tblStyleLst", new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XAttribute("def", "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")));
        AddProperties();
    }

    void AddLayoutPart(Master master, Layout layout, List<XElement> behind)
    {
        parts.Relate(layout.Part, "slideMaster", master.Part);
        var sheet = new Sheet { Part = layout.Part, Master = true, Page = layout.Page ?? master.Page, Look = OdfLook.Empty, Family = master.Name, Ground = layout.Ground, Holds = Places(layout.Holders), Masters = true };
        var shapes = new List<XElement>();
        XElement? background = null;
        var hides = false;
        if (layout.Page != null)
        {
            shapes.AddRange(Shapes(layout.Page.Elements(), sheet, null));
            // Office writes what the master shows into every layout once more.
            static string Said(XElement shape) => string.Join('|', shape.Descendants().Where(d => d.Name == P + "cNvPr" || d.Name == A + "off" || d.Name == A + "ext" || d.Name == A + "t")
                .Select(d => d.Name.LocalName + (string?)d.Attribute("name") + (string?)d.Attribute("x") + "," + (string?)d.Attribute("y") + "," + (string?)d.Attribute("cx") + "," + (string?)d.Attribute("cy") + (d.HasElements ? "" : d.Value)));
            static bool Free(XElement shape) => !shape.Descendants(P + "ph").Any();
            var shown = behind.Where(Free).Select(Said).ToList();
            var own = shapes.Where(Free).ToLookup(Said);
            if (shown.All(own.Contains))
            {
                foreach (var said in shown)
                    shapes.Remove(own[said].First());
            }
            else
                hides = true;
            background = Background(layout.Page, true, "", Paint(sheet));
            if (background != null && Background(master.Page, true, master.Name, Paint(sheet)) is { } below && XNode.DeepEquals(background, below) || background?.Name.LocalName == "noFill")
                background = null;
        }
        else
        {
            foreach (var holder in layout.Holders)
            {
                var below = master.Holders.FirstOrDefault(h => h.Type == (holder.Type is "title" or "ctrTitle" ? "title" : "body"));
                shapes.Add(Empty(sheet, holder, holder.Place ?? below?.Place, below?.Levels));
            }
            foreach (var holder in master.Holders.Where(h => h.Type is "dt" or "ftr" or "sldNum"))
                shapes.Add(Empty(sheet, new Holder { Type = holder.Type, Index = holder.Type switch { "dt" => 10, "ftr" => 11, _ => 12 }, Levels = holder.Levels }, null, holder.Levels));
        }
        parts.Add(layout.Part, Kind + "slideLayout+xml", Root("sldLayout", layout.Type != null ? new XAttribute("type", layout.Type) : null, new XAttribute("preserve", 1), hides ? new XAttribute("showMasterSp", 0) : null,
            new XAttribute(OdfMarks.Called, (string?)layout.Page?.Attribute(OdfNs.Style + "name") ?? master.Name), new XAttribute(OdfMarks.Masters, layout.Arrangement ?? ""),
            new XElement(P + "cSld", new XAttribute("name", layout.Name), background != null ? Painted(background) : null, Tree(shapes)), new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping"))));
    }

    static XElement Held(Holder holder) => new(P + "ph", holder.Type is "obj" ? null : new XAttribute("type", holder.Type), holder.Type is "dt" or "ftr" or "sldNum" or "hdr" ? new XAttribute("sz", "quarter") : null,
        holder.Index is { } index ? new XAttribute("idx", index) : null);

    /// <summary>A placeholder of a master or layout that no shape of the file is.</summary>
    XElement Empty(Sheet sheet, Holder holder, OdfPlace? place, (XElement Paragraph, XElement Run)[]? below)
    {
        var name = holder.Type switch { "title" or "ctrTitle" => "Title", "subTitle" => "Subtitle", "dt" => "Date Placeholder", "ftr" => "Footer Placeholder", "sldNum" => "Slide Number Placeholder", "body" => "Text Placeholder", _ => "Content Placeholder" };
        IEnumerable<XElement> Shown()
        {
            if (holder.Type == "sldNum")
            {
                yield return new XElement(A + "p", new XElement(A + "fld", new XAttribute("id", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}"), new XAttribute("type", "slidenum"), new XElement(A + "rPr"), new XElement(A + "t", "‹#›")));
                yield break;
            }
            if (holder.Type is "dt" or "ftr")
            {
                yield return new XElement(A + "p");
                yield break;
            }
            if (holder.Type is "title" or "ctrTitle" or "subTitle")
            {
                yield return new XElement(A + "p", new XElement(A + "r", new XElement(A + "rPr"), new XElement(A + "t", holder.Type == "subTitle" ? "Subtitle" : "Title")));
                yield break;
            }
            for (var i = 0; i < Outline.Length; i++)
                yield return new XElement(A + "p", new XElement(A + "pPr", new XAttribute("lvl", i)), new XElement(A + "r", new XElement(A + "rPr"), new XElement(A + "t", Outline[i])));
        }
        return new XElement(P + "sp",
            new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", sheet.Next()), new XAttribute("name", name)), new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", 1))), new XElement(P + "nvPr", Held(holder))),
            new XElement(P + "spPr", place is { Width: > 0 } box ? box.Transform() : null), new XElement(P + "txBody", new XElement(A + "bodyPr"), ListStyle(holder.Levels, below), Shown()));
    }

    /// <summary>A theme for a master: the file's own where it has one, else plain colors with the fonts of its titles and texts.</summary>
    XElement Theme(Master master)
    {
        var own = master.Page.Element(OdfNs.Loext + "theme") ?? master.Page.Element(OdfNs.Office + "theme");
        var theme = Drawing.Theme.Part((string?)own?.Attribute(OdfNs.Loext + "name") ?? OdfStyles.Decode(OfficeMaster().Match(master.Name) is { Success: true } match ? match.Groups[2].Value : master.Name), "Liberation Sans", "Liberation Sans");
        var scheme = theme.Descendants(A + "clrScheme").First();
        // Links are dark blue in LibreOffice, and dark red once followed.
        if (!document.ByOffice)
        {
            foreach (var (link, color) in new[] { ("hlink", "000080"), ("folHlink", "800000") })
                scheme.Element(A + link)?.ReplaceNodes(new XElement(A + "srgbClr", new XAttribute("val", color)));
        }
        foreach (var color in own?.Descendants().Where(e => e.Name.LocalName == "color") ?? [])
        {
            var name = (string?)color.Attribute(OdfNs.Loext + "name") switch { "dark1" => "dk1", "light1" => "lt1", "dark2" => "dk2", "light2" => "lt2", "hyperlink" => "hlink", "followed-hyperlink" => "folHlink", var other => other };
            if (name != null && OdfUnits.Color((string?)color.Attribute(OdfNs.Loext + "color")) is { } value && scheme.Element(A + name) is { } slot)
                slot.ReplaceNodes(new XElement(A + "srgbClr", new XAttribute("val", value)));
        }
        foreach (var (kind, type) in new[] { ("majorFont", "title"), ("minorFont", "body") })
        {
            var run = master.Holders.FirstOrDefault(h => h.Type == type)?.Levels?[0].Run;
            var font = theme.Descendants(A + kind).First();
            foreach (var side in new[] { "latin", "ea", "cs" })
            {
                if ((string?)run?.Element(A + side)?.Attribute("typeface") is { Length: > 0 } face)
                    font.Element(A + side)!.SetAttributeValue("typeface", face);
            }
        }
        return theme;
    }

    /// <summary>How the presentation is shown.</summary>
    static XElement? Show(XElement? settings, List<XElement> shows)
    {
        if (settings == null)
            return null;
        string? Said(string name) => (string?)settings.Attribute(OdfNs.Presentation + name);
        var pr = new XElement(P + "showPr", Said("endless") == "true" ? new XAttribute("loop", 1) : null, Said("animations") == "disabled" ? new XAttribute("showAnimation", 0) : null, Said("force-manual") == "true" ? new XAttribute("useTimings", 0) : null);
        if (Said("full-screen") == "false")
            pr.Add(new XElement(P + "browse"));
        else
            pr.Add(new XElement(P + "present"));
        if (Said("show") is { Length: > 0 } name && shows.FindIndex(s => (string?)s.Attribute(OdfNs.Presentation + "name") == name) is >= 0 and var index)
            pr.Add(new XElement(P + "custShow", new XAttribute("id", index)));
        return pr.HasAttributes || pr.Elements().Any(e => e.Name.LocalName != "present") ? pr : null;
    }

    /// <summary>The fonts the file carries with it.</summary>
    void AddFonts(XElement root)
    {
        var families = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var font in styles.Fonts.Values)
        {
            foreach (var uri in font.Element.Descendants(OdfNs.Svg + "font-face-uri"))
            {
                if (document.Bytes(uri) is not { Length: > 12 } bytes)
                    continue;
                var (bold, italic) = ((string?)uri.Attribute(OdfNs.Loext + "font-weight") is "bold" or "700", (string?)uri.Attribute(OdfNs.Loext + "font-style") is "italic" or "oblique");
                if (!families.TryGetValue(font.Family, out var entry))
                    families[font.Family] = entry = new XElement(P + "embeddedFont", new XElement(P + "font", new XAttribute("typeface", font.Family)));
                var name = (bold, italic) switch { (true, true) => "boldItalic", (true, _) => "bold", (_, true) => "italic", _ => "regular" };
                if (entry.Element(P + name) != null)
                    continue;
                var part = parts.Media(bytes, "font", "fntdata", "application/x-fontdata");
                entry.Add(new XElement(P + name, new XAttribute(R + "id", parts.Relate("/ppt/presentation.xml", "font", part))));
            }
        }
        if (families.Count > 0)
            root.Add(new XElement(P + "embeddedFontLst", families.Values));
    }

    void AddProperties() => OdfProperties.Add(document, parts, "Slides", slides.Count);

    string? notesMaster;

    /// <summary>The notes of a page: its pages of notes hold a picture of it and a text, which most leave empty.</summary>
    void AddNotes(Slide slide)
    {
        var notes = slide.Page.Element(OdfNs.Presentation + "notes");
        if (notes == null || !notes.Descendants(OdfNs.Text + "p").Any(p => p.Value.Trim().Length > 0) && !notes.Elements().Any(e => (string?)e.Attribute(OdfNs.Presentation + "class") == null && e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is not "page-thumbnail"))
            return;
        var master = NotesMaster(slide.Master);
        var part = slide.Part.Replace("/slides/slide", "/notesSlides/notesSlide", StringComparison.Ordinal);
        parts.Relate(part, "notesMaster", master);
        parts.Relate(part, "slide", slide.Part);
        parts.Relate(slide.Part, "notesSlide", part);
        var look = styles.Look("drawing-page", (string?)notes.Attribute(OdfNs.Draw + "style-name"), "drawing-page");
        var sheet = new Sheet { Part = part, Page = notes, Look = look, Family = slide.Master.Name, Number = slide.Sheet.Number, Holds = Places([.. notesHolders]), Field = field => Said(field, slide.Page, slide.Sheet.Number) };
        parts.Add(part, Kind + "notesSlide+xml", Root("notes", new XElement(P + "cSld", Tree(Shapes(notes.Elements(), sheet, null))), new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping"))));
    }

    readonly List<Holder> notesHolders = [];

    string NotesMaster(Master master)
    {
        if (notesMaster != null)
            return notesMaster;
        notesMaster = "/ppt/notesMasters/notesMaster1.xml";
        var theme = $"/ppt/theme/theme{(masters.Count + 1).ToString(CultureInfo.InvariantCulture)}.xml";
        parts.Relate(notesMaster, "theme", theme);
        parts.Add(theme, ThemeKind, Theme(master));
        var page = master.Page.Element(OdfNs.Presentation + "notes") ?? new XElement(OdfNs.Presentation + "notes");
        var levels = styles.Find("presentation", master.Name + "-notes", true) != null ? Levels(master, "notes") ?? common : common;
        foreach (var shape in page.Elements())
        {
            if ((string?)shape.Attribute(OdfNs.Presentation + "class") is not { } kind || Placeholder(kind) is not { } type)
                continue;
            // A page of notes has no other place for a text: PowerPoint does not open a file whose notes stand in one for any object.
            if (type is "title" or "subTitle" or "obj")
                type = "body";
            if (notesHolders.Any(h => h.Type == type))
                continue;
            // The picture first, then the text, as PowerPoint counts them.
            notesHolders.Add(new Holder { Type = type, Index = type switch { "body" => 1, "sldImg" => null, "hdr" => 3, "dt" => 4, "ftr" => 5, "sldNum" => 6, _ => 7 }, Place = OdfPlace.Of(shape), Source = shape, Levels = type == "body" ? levels : Levels(shape, true, master.Name, notesMaster, null) });
        }
        if (notesHolders.All(h => h.Type != "body"))
            notesHolders.Add(new Holder { Type = "body", Index = 1, Levels = levels, Place = new OdfPlace(54, 342, 432, 324) });
        if (notesHolders.All(h => h.Type != "sldImg"))
            notesHolders.Add(new Holder { Type = "sldImg", Place = new OdfPlace(90, 54, 360, 270) });
        var sheet = new Sheet { Part = notesMaster, Master = true, Page = page, Look = OdfLook.Empty, Family = master.Name, Holds = Places([.. notesHolders]), Masters = true };
        var shapes = Shapes(page.Elements(), sheet, null).ToList();
        foreach (var holder in notesHolders.Where(h => h.Source == null))
            shapes.Add(holder.Type == "sldImg" ? Thumbnail(sheet, holder, holder.Place) : Empty(sheet, holder, holder.Place, levels));
        parts.Add(notesMaster, Kind + "notesMaster+xml", Root("notesMaster", new XElement(P + "cSld", Painted(new XElement(A + "solidFill", OdfPaint.Color("FFFFFF"))), Tree(shapes)), Mapping(),
            new XElement(P + "notesStyle", levels.Select((l, i) => Joined(i + 1, l)))));
        return notesMaster;
    }

    /// <summary>The page handouts are printed on, where the file says anything of it but the places of the slides.</summary>
    string? HandoutMaster()
    {
        if (styles.Handout is not { } page || !page.Elements().Any(e => e.Name.Namespace == OdfNs.Draw && e.Name.LocalName != "page-thumbnail"))
            return null;
        const string Part = "/ppt/handoutMasters/handoutMaster1.xml";
        var theme = $"/ppt/theme/theme{(masters.Count + 2).ToString(CultureInfo.InvariantCulture)}.xml";
        parts.Relate(Part, "theme", theme);
        parts.Add(theme, ThemeKind, Theme(masters[0]));
        var holders = new List<Holder>();
        foreach (var shape in page.Elements())
        {
            if ((string?)shape.Attribute(OdfNs.Presentation + "class") is { } kind && Placeholder(kind) is ("hdr" or "dt" or "ftr" or "sldNum") and var type && holders.All(h => h.Type != type))
                holders.Add(new Holder { Type = type, Index = type switch { "dt" => 1, "ftr" => 2, "sldNum" => 3, _ => 0 }, Place = OdfPlace.Of(shape), Source = shape, Levels = Levels(shape, true, masters[0].Name, Part, null) });
        }
        var sheet = new Sheet { Part = Part, Master = true, Page = page, Look = OdfLook.Empty, Family = masters[0].Name, Holds = Places([.. holders]), Masters = true };
        parts.Add(Part, Kind + "handoutMaster+xml", Root("handoutMaster", new XElement(P + "cSld", Painted(new XElement(A + "solidFill", OdfPaint.Color("FFFFFF"))),
            Tree(Shapes(page.Elements().Where(e => e.Name.LocalName != "page-thumbnail"), sheet, null).ToList())), Mapping()));
        return Part;
    }

    static XElement Thumbnail(Sheet sheet, Holder holder, OdfPlace? place) => new(P + "sp",
        new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", sheet.Next()), new XAttribute("name", "Slide Image Placeholder")), new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", 1), new XAttribute("noRot", 1), new XAttribute("noChangeAspect", 1))),
            new XElement(P + "nvPr", Held(holder))),
        new XElement(P + "spPr", place is { Width: > 0 } box ? box.Transform() : null, new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst")), new XElement(A + "noFill"),
            new XElement(A + "ln", new XAttribute("w", 12700), new XElement(A + "solidFill", OdfPaint.Color("000000")))));

    readonly List<(string Name, string Initials, int Last)> authors = [];

    /// <summary>The comments on a page, by their authors.</summary>
    void AddComments(Slide slide)
    {
        var notes = slide.Page.Elements(OdfNs.Office + "annotation").ToList();
        if (notes.Count == 0)
            return;
        var part = slide.Part.Replace("/slides/slide", "/comments/comment", StringComparison.Ordinal);
        parts.Relate(slide.Part, "comments", part);
        var list = Root("cmLst");
        foreach (var note in notes)
        {
            var name = ((string?)note.Element(OdfNs.Dc + "creator") ?? "").Trim();
            var index = authors.FindIndex(a => a.Name == name);
            if (index < 0)
            {
                index = authors.Count;
                var initials = (string?)note.Element(OdfNs.Meta + "creator-initials") ?? (string?)note.Element(OdfNs.Loext + "sender-initials") ?? string.Concat(name.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(n => n[0]));
                authors.Add((name, initials, 0));
            }
            var number = authors[index].Last + 1;
            authors[index] = authors[index] with { Last = number };
            var place = OdfPlace.Of(note);
            var date = OdfProperties.Date((string?)note.Element(OdfNs.Dc + "date"));
            // PowerPoint counts a comment's place in 576ths of an inch.
            list.Add(new XElement(P + "cm", new XAttribute("authorId", index), date != null ? new XAttribute("dt", date) : null, new XAttribute("idx", number),
                new XElement(P + "pos", new XAttribute("x", (long)Math.Round(place.X * 8)), new XAttribute("y", (long)Math.Round(place.Y * 8))),
                new XElement(P + "text", string.Join('\n', note.Descendants(OdfNs.Text + "p").Select(p => p.Value)))));
        }
        parts.Add(part, Kind + "comments+xml", list);
        parts.Relate("/ppt/presentation.xml", "commentAuthors", "/ppt/commentAuthors.xml");
        parts.Add("/ppt/commentAuthors.xml", Kind + "commentAuthors+xml", Root("cmAuthorLst", authors.Select((a, i) => new XElement(P + "cmAuthor", new XAttribute("id", i), new XAttribute("name", a.Name), new XAttribute("initials", a.Initials), new XAttribute("lastIdx", a.Last), new XAttribute("clrIdx", i)))));
    }

    /// <summary>What a click on a link of a part does: the element DrawingML says it with; null for an address that leads nowhere.</summary>
    XElement? Click(string part, string href)
    {
        var link = new XElement(A + "hlinkClick");
        const string jump = "#action?jump=";
        if (href.StartsWith(jump, StringComparison.Ordinal))
        {
            // A step of the show, as LibreOffice writes PowerPoint's.
            link.Add(new XAttribute(R + "id", ""), new XAttribute("action", "ppaction://hlinkshowjump?jump=" + href[jump.Length..]));
        }
        else if (href.StartsWith('#') && goes != null)
        {
            if (goes(href) is not { } place)
                return null;
            link.Add(new XAttribute(R + "id", parts.Relate(part, "hyperlink", place)));
        }
        else if (href.StartsWith('#') || Page(href) != null)
        {
            var target = Page(Uri.UnescapeDataString(href.TrimStart('#')));
            if (target == null)
                return null;
            link.Add(new XAttribute(R + "id", parts.Relate(part, "slide", target.Part)), new XAttribute("action", "ppaction://hlinksldjump"));
        }
        else
        {
            if (!Uri.TryCreate(href, UriKind.RelativeOrAbsolute, out _))
                return null;
            link.Add(new XAttribute(R + "id", parts.Relate(part, "hyperlink", href, external: true)));
            // The letters keep their own color.
            XNamespace ahyp = "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor";
            link.Add(new XElement(A + "extLst", new XElement(A + "ext", new XAttribute("uri", "{A12FA001-AC4F-418D-AE19-62706E023703}"), new XElement(ahyp + "hlinkClr", new XAttribute(XNamespace.Xmlns + "ahyp", ahyp.NamespaceName), new XAttribute("val", "tx")))));
        }
        return link;
    }

    /// <summary>A slide by the name or number links call it by ("page3", "Slide 3", its own name).</summary>
    Slide? Page(string name)
    {
        if (name.Length == 0)
            return null;
        if (slides.FirstOrDefault(s => (string?)s.Page.Attribute(OdfNs.Draw + "name") == name) is { } named)
            return named;
        foreach (var start in new[] { "page", "Slide ", "Slide", "slide", "Folie ", "Page " })
        {
            if (name.StartsWith(start, StringComparison.Ordinal) && int.TryParse(name.AsSpan(start.Length), NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number >= 1 && number <= slides.Count)
                return slides[number - 1];
        }
        return null;
    }
}
