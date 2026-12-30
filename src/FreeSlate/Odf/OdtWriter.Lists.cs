using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

// Numbering: Word's definitions as list styles, and its numbered paragraphs as lists.
sealed partial class OdtWriter
{
    readonly Dictionary<string, string?> listStyles = new(StringComparer.Ordinal);
    readonly Dictionary<string, string> listNames = new(StringComparer.Ordinal);

    /// <summary>The level of the list a paragraph's format puts it in; null for one in none.</summary>
    /// <param name="styleId">The style whose own numbering it is: a level may name the style that has it.</param>
    int? LevelOf(ParagraphFormat format, string? styleId)
    {
        if (context.Numbering.Find(format.NumberingId) is not { } instance)
            return null;
        var level = format.NumberingLevel ?? (styleId != null ? Array.FindIndex(instance.Levels, l => l?.ParagraphStyle == styleId) is >= 0 and var named ? named : 0 : 0);
        return level is >= 0 and <= 8 && instance.Levels[level] != null ? level : null;
    }

    /// <summary>The list style of a numbering of Word; null where there is none.</summary>
    string? ListOf(string? num)
    {
        if (num == null || context.Numbering.Find(num) is not { } instance)
            return null;
        if (listStyles.TryGetValue(num, out var known))
            return known;
        var levels = Enumerable.Range(0, 9).Select(i => Level(instance.Levels[i], i, instance)).ToList();
        levels.Add(new XElement(Text("list-level-style-number"), new XAttribute(Text("level"), 10), new XAttribute(Style("num-format"), ""), new XElement(Style("list-level-properties"),
            new XAttribute(Text("list-level-position-and-space-mode"), "label-alignment"), new XElement(Style("list-level-label-alignment"), new XAttribute(Text("label-followed-by"), "nothing")))));
        // Lists of Word that look alike and count apart share a style: what counts on is said where they stand.
        var key = instance.AbstractId + "\n" + string.Concat(levels.Select(l => l.ToString(SaveOptions.DisableFormatting)));
        if (!listNames.TryGetValue(key, out var name))
        {
            listNames[key] = name = "WWNum" + (listNames.Count + 1).ToString(CultureInfo.InvariantCulture);
            output.Common.Add(new XElement(Text("list-style"), new XAttribute(Style("name"), name), CalledOf(Definition(instance.AbstractId)),
                // What fields call the list by (LISTNUM).
                Definition(instance.AbstractId).Child("name").Val() is { Length: > 0 } called ? new XAttribute(W + "name", called) : null, levels));
        }
        return listStyles[num] = name;
    }

    /// <summary>The numbers of the fields that count themselves, by the elements that begin them.</summary>
    Dictionary<XElement, string> Counted
    {
        get
        {
            if (counted == null)
            {
                counted = [];
                void Read(IEnumerable<Block> blocks)
                {
                    foreach (var block in blocks)
                    {
                        foreach (var text in (block as ParagraphBlock)?.Content.OfType<TextInline>() ?? [])
                        {
                            if (text.Xml is { Name.LocalName: "fldChar" or "fldSimple" } begins)
                                counted.TryAdd(begins, text.Text);
                        }
                        foreach (var cell in (block as TableBlock)?.Table.Rows.SelectMany(r => r.Cells) ?? [])
                            Read(cell.Blocks);
                    }
                }
                Read(new ModelReader(context).Body());
            }
            return counted;
        }
    }
    Dictionary<XElement, string>? counted;

    /// <summary>The definition of a numbering as the document says it.</summary>
    XElement? Definition(string id)
    {
        definitions ??= (context.Numbering.Part is { } part ? context.Load(part).Root?.Elements(W + "abstractNum") : null)?.Where(a => a.Attr("abstractNumId") != null)
            .GroupBy(a => a.Attr("abstractNumId")!, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal) ?? [];
        return definitions.GetValueOrDefault(id);
    }
    Dictionary<string, XElement>? definitions;

    /// <summary>Where a level puts a paragraph's lines, as a part of its look.</summary>
    OdfSaid IndentsOf(string num, int level)
    {
        var (left, first) = StandOf(context.Numbering.Find(num)!.Levels[level]!);
        var said = new OdfSaid();
        SayIndents(said, left, first);
        return said;
    }

    static (double Left, double First) StandOf(NumberingLevel level)
    {
        var format = new ParagraphFormat();
        format.Apply(level.ParagraphProperties);
        return (format.Left ?? 0, format.FirstLine ?? 0);
    }

    [GeneratedRegex("%([1-9])")]
    private static partial Regex Places();

    XElement Level(NumberingLevel? level, int index, NumberingDefinitions.Instance instance)
    {
        var at = new XAttribute(Text("level"), index + 1);
        if (level == null)
            return new XElement(Text("list-level-style-number"), at, new XAttribute(Style("num-format"), ""), new XElement(Style("list-level-properties"),
                new XAttribute(Text("list-level-position-and-space-mode"), "label-alignment"), new XElement(Style("list-level-label-alignment"), new XAttribute(Text("label-followed-by"), "nothing"))));
        var (left, first) = StandOf(level);
        var paragraph = new ParagraphFormat();
        paragraph.Apply(level.ParagraphProperties);
        var stop = level.Suffix is "space" or "nothing" ? null : paragraph.Tabs?.FirstOrDefault(t => t.Align is "num" or "left" or "list")?.Position;
        // A label that shows nothing: for Word its tab stops where the paragraph begins if there is a stop, for others only behind that.
        var bytes = level.PictureBullet is { } picture && context.Numbering.PictureBullet(picture) is { } drawn ? PictureOf(drawn, context.Numbering.Part) : null;
        var empty = bytes == null && (level.PictureBullet != null || (level.Text ?? "").Length == 0);
        var stays = empty && stop is { } near && Math.Abs(near - left - first) < 0.05;
        var stands = new XElement(Style("list-level-label-alignment"), new XAttribute(Text("label-followed-by"), level.Suffix switch { "space" => "space", "nothing" => "nothing", _ => stays ? "nothing" : "listtab" }), stays ? new XAttribute(W + "suff", "tab") : null,
            stop is { } tab ? new XAttribute(Text("list-tab-stop-position"), Points(tab)) : null, new XAttribute(Fo("text-indent"), Points(first)), new XAttribute(Fo("margin-left"), Points(left)));
        var properties = new XElement(Style("list-level-properties"), new XAttribute(Text("list-level-position-and-space-mode"), "label-alignment"),
            // How far the text stands from its number in lists of Word 6, which a level says for its label only in the older way that has other indents.
            level.Legacy is var (room, gap) ? new XAttribute(W + "legacy", Points(gap) + " " + Points(room)) : null,
            level.Justification switch { "center" => new XAttribute(Fo("text-align"), "center"), "right" or "end" => new XAttribute(Fo("text-align"), "end"), _ => null });

        // A label is set in the letters of its paragraph's end, but for what the level says.
        var letters = new RunFormat();
        letters.Apply(level.RunProperties);
        var looks = LevelLetters(letters);
        var named = looks != null ? LabelStyle(looks, level.Suffix != "nothing") : null;
        if (bytes != null)
        {
            // Word sets the picture as high as the label's letters, less two points.
            var size = letters.Size ?? styles.Run(styles.DefaultParagraphStyle, null, null).Size ?? 10;
            var height = Math.Max(1, 0.996 * size - 1.97);
            var (wide, high) = OdfPictures.Size(bytes) is var (w, h) && h > 0 ? (height * w / h, height) : (height, height);
            properties.Add(new XAttribute(Fo("width"), Points(wide)), new XAttribute(Fo("height"), Points(high)), new XAttribute(Style("vertical-pos"), "bottom"), new XAttribute(Style("vertical-rel"), "baseline"), stands);
            return new XElement(Text("list-level-style-image"), at, OdfOutput.Link(output.Picture(bytes)), properties);
        }
        properties.Add(stands);
        if (level.Format == "bullet")
            // The font of a bullet, and nothing else, LibreOffice reads from the level itself.
            return empty ? new XElement(Text("list-level-style-number"), at, named, new XAttribute(Style("num-format"), ""), new XAttribute(W + "numFmt", "bullet"), properties)
                : new XElement(Text("list-level-style-bullet"), at, named, new XAttribute(Text("bullet-char"), level.Text!), properties, looks);
        var shown = level.Text ?? "";
        var counts = level.Format != "none";
        if (!counts && !shown.Contains('%', StringComparison.Ordinal))
            shown = shown.Trim().Length > 0 ? shown : "";
        // The pattern says it all to newer programs; the older words say what they can.
        var places = Places().Matches(shown).Select(m => m.Groups[1].Value[0] - '1').ToList();
        var (before, after) = places.Count == 0 ? (shown, "") : (shown[..shown.IndexOf('%', StringComparison.Ordinal)], shown[(shown.LastIndexOf('%') + 2)..]);
        var plain = places.Count > 0 && places[^1] == index && places.Zip(places.Skip(1)).All(p => p.Second == p.First + 1) && Places().Replace(shown[before.Length..^after.Length], "%").Replace("%.%", "%%", StringComparison.Ordinal)
            .Replace("%.%", "%%", StringComparison.Ordinal).Trim('%').Length == 0;
        var format = counts && places.Contains(index) ? FormatOf(level.Legal && level.Format != "decimalZero" ? "decimal" : level.Format) : "";
        return new XElement(Text("list-level-style-number"), at, named, places.Count > 0 ? new XAttribute(Loext("num-list-format"), Places().Replace(shown, "%$1%")) : null,
            before.Length > 0 ? new XAttribute(Style("num-prefix"), before) : null, after.Length > 0 ? new XAttribute(Style("num-suffix"), after) : null, new XAttribute(Style("num-format"), format),
            format.Length > 0 ? Beside(level.Format) : null, level.Start > 0 || counts ? new XAttribute(Text("start-value"), Math.Max(0, level.Start)) : null,
            plain && places.Count > 1 ? new XAttribute(Text("display-levels"), places.Count) : null, level.Legal ? new XAttribute(Loext("is-legal"), "true") : null, properties);
    }

    /// <summary>The styles of labels by what they say.</summary>
    readonly Dictionary<string, string> labelStyles = new(StringComparer.Ordinal);

    /// <summary>
    /// The style a level names for the letters of its labels: LibreOffice and Word go by a common one, not by what stands in the level itself. It belongs to
    /// the level and is none of the document's.
    /// </summary>
    /// <param name="parted">Whether a tab or blank follows the label. LibreOffice draws the lines of the label on under it, Word does not.</param>
    XAttribute LabelStyle(XElement looks, bool parted)
    {
        looks = new XElement(looks);
        if (looks.Attribute(Style("text-position")) is { } raise && Raises(raise))
        {
            looks.SetAttributeValue(W + "position", raise.Value);
            raise.Remove();
        }
        if (parted && (string?)looks.Attribute(Style("text-underline-style")) is not (null or "none"))
            looks.SetAttributeValue(Style("text-underline-mode"), "skip-white-space");
        if (parted && (string?)looks.Attribute(Style("text-line-through-type")) is not (null or "none"))
            looks.SetAttributeValue(Style("text-line-through-mode"), "skip-white-space");
        var said = looks.ToString(SaveOptions.DisableFormatting);
        if (!labelStyles.TryGetValue(said, out var name))
        {
            var shown = Sole("ListLabel " + (labelStyles.Count + 1).ToString(CultureInfo.InvariantCulture), usedByLetters);
            labelStyles[said] = name = OdfStyles.Encode(shown);
            output.Common.Add(new XElement(Style("style"), new XAttribute(Style("name"), name), new XAttribute(Style("display-name"), shown), new XAttribute(Style("family"), "text"),
                new XAttribute(Wml.Own + "sign", "label"), marking ? new XAttribute(OdfMarks.Called, "label:" + said) : null, looks));
        }
        return new XAttribute(Text("style-name"), name);
    }

    /// <summary>
    /// Whether letters stand higher or lower than the line by a share of their size. Where the style of a level says so Word raises all text of the document
    /// (measured with its version of 2026), so that only a word of our own tells it there, and for LibreOffice every paragraph's own style of its label.
    /// </summary>
    static bool Raises(XAttribute position) => position.Value.Split(' ')[0] is not ("super" or "sub" or "0%");

    readonly Dictionary<NumberingLevel, XAttribute?> raises = [];

    /// <summary>How far a level raises its labels; null where it does not.</summary>
    XAttribute? RaiseOf(NumberingLevel level)
    {
        if (raises.TryGetValue(level, out var known))
            return known;
        var letters = new RunFormat();
        letters.Apply(level.RunProperties);
        return raises[level] = letters.Position is null or 0 || LevelLetters(letters)?.Attribute(Style("text-position")) is not { } position || !Raises(position) ? null : position;
    }

    /// <summary>
    /// A style of letters the document has in common, for labels: only from such a one LibreOffice knows the letters of a level, but for the font of a bullet
    /// (measured: 40 lists).
    /// </summary>
    XAttribute LabelStyle(XElement looks)
    {
        var key = looks.ToString(SaveOptions.DisableFormatting);
        if (!labels.TryGetValue(key, out var name))
            output.Common.Add(new XElement(Style("style"), CalledSign("ListLabel", out name), new XAttribute(Style("family"), "text"), new XAttribute(W + "sign", 1), new XElement(looks)));
        labels[key] = name;
        return new XAttribute(Text("style-name"), name);
    }
    readonly Dictionary<string, string> labels = [];

    /// <summary>The names of a style of our own for signs, which no style of the text has.</summary>
    XAttribute[] CalledSign(string usual, out string name)
    {
        var (called, count) = (usual, 1);
        while (letters.Values.Any(l => string.Equals(l.Name, OdfStyles.Encode(called), StringComparison.OrdinalIgnoreCase)) || labels.ContainsValue(OdfStyles.Encode(called)))
            called = usual + " " + (++count).ToString(CultureInfo.InvariantCulture);
        name = OdfStyles.Encode(called);
        return [new(Style("name"), name), new(Style("display-name"), called)];
    }

    /// <summary>What a level says of its labels' letters, whatever paragraph they stand in.</summary>
    XElement? LevelLetters(RunFormat level)
    {
        // Word has no small capitals in labels.
        if (!context.Profile.OpenDocument)
            level.SmallCaps = null;
        OdfSaid On(RunFormat ground)
        {
            var format = ground.Clone();
            format.Overlay(level);
            return Letters(format);
        }
        var (odd, strange, plain, upon) = (Letters(Odd), On(Odd), Letters(styles.DefaultRun), On(styles.DefaultRun));
        // What it switches off shows over letters that have it.
        var (loud, still) = (Letters(Loud), On(Loud));
        return upon.Where(part => !strange.Alike(odd, part) || !upon.Alike(plain, part) || !still.Alike(loud, part)).Element(Style("text-properties"));
    }

    /// <summary>
    /// What stands beside the word for a way to write numbers: that Word's letters go on after z as AA, BB, CC, and Word's own name where this engine would come
    /// to another by the word.
    /// </summary>
    static XAttribute? Beside(string? format) => format switch
    {
        null or "" or "lowerAlphabet" or "upperAlphabet" => null,
        "lowerLetter" or "upperLetter" => new XAttribute(Style("num-letter-sync"), "true"),
        _ => OdfWords.FormatOf(FormatOf(format)) is { Custom: null } read && read.Format != format ? new XAttribute(W + "numFmt", format) : null,
    };

    /// <summary>
    /// OpenDocument's word for a way to write numbers. Beyond the digits, letters and Roman numbers a program goes by the first of them,
    /// and knows them only as LibreOffice writes them, to the letter.
    /// </summary>
    static string FormatOf(string? format) => format switch
    {
        null or "decimal" or "decimalHalfWidth" or "numberInDash" => "1",
        "none" or "bullet" => "",
        "lowerLetter" or "lowerAlphabet" => "a", "upperLetter" or "upperAlphabet" => "A", "lowerRoman" => "i", "upperRoman" => "I",
        "ordinal" => "1st", "cardinalText" => "One", "ordinalText" => "First", "chicago" => "*, †, ‡, §, **, ††, ...",
        "decimalZero" => "01, 02, 03, ...", "decimalZero3" => "001, 002, 003, ...", "decimalZero4" => "0001, 0002, 0003, ...", "decimalZero5" => "00001, 00002, 00003, ...",
        "decimalEnclosedCircle" or "decimalEnclosedCircleChinese" => "①, ②, ③, ...", "decimalEnclosedFullstop" => "⒈, ⒉, ⒊, ...", "decimalEnclosedParen" => "⑴, ⑵, ⑶, ...",
        "decimalFullWidth" or "decimalFullWidth2" => "１, ２, ３, ...",
        "ideographDigital" or "japaneseCounting" or "japaneseDigitalTenThousand" or "chineseCounting" or "chineseCountingThousand" or "taiwaneseCounting" or "taiwaneseCountingThousand" or "taiwaneseDigital" => "一, 二, 三, ...",
        "chineseLegalSimplified" => "壹, 贰, 叁, ...", "ideographLegalTraditional" => "壹, 貳, 參, ...", "japaneseLegal" => "壱, 弐, 参, ...",
        "ideographTraditional" => "甲, 乙, 丙, ...", "ideographZodiac" => "子, 丑, 寅, ...", "ideographEnclosedCircle" => "㊀, ㊁, ㊂, ...",
        "aiueoFullWidth" => "ア, イ, ウ, ...", "aiueo" => "ｱ, ｲ, ｳ, ...", "irohaFullWidth" => "イ, ロ, ハ, ...", "iroha" => "ｲ, ﾛ, ﾊ, ...",
        "ganada" => "가, 나, 다, ...", "chosung" => "ㄱ, ㄴ, ㄷ, ...", "koreanCounting" => "일, 이, 삼, ...", "koreanDigital" => "일, 이, 삼, ... (ko-x-digital)",
        "koreanDigital2" => "一, 二, 三, ... (ko)", "koreanLegal" => "하나, 둘, 셋, ...",
        "hebrew1" => "א, י, ק, ...", "hebrew2" => "א, ב, ג, ...", "arabicAlpha" => "أ, ب, ت, ...", "arabicAbjad" => "ا, ب, ج, ...",
        "thaiLetters" => "ก, ข, ค, ...", "thaiNumbers" or "thaiCounting" => "๑, ๒, ๓, ...",
        "hindiVowels" => "अ, आ, इ, ...", "hindiConsonants" => "क, ख, ग, ...", "hindiNumbers" or "hindiCounting" => "१, २, ३, ...",
        "russianLower" => "а, б, .., аа, аб, ... (ru)", "russianUpper" => "А, Б, .., Аа, Аб, ... (ru)",
        _ => "1",
    };

    /// <summary>The numbers of one flow of text: how Word counts, and how a reader of the file will.</summary>
    sealed class Count(NumberingDefinitions numbering)
    {
        public ListCounter Word { get; } = new(numbering);

        /// <summary>The numbers a reader has come to, by Word's lists that count on together, and the last list written of each.</summary>
        public Dictionary<string, (int[] Numbers, string Id)> Lists { get; } = new(StringComparer.Ordinal);
    }

    int listIds;
}
