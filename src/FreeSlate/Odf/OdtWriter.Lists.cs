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
            output.Common.Add(new XElement(Text("list-style"), new XAttribute(Style("name"), name), CalledOf(Definition(instance.AbstractId)), levels));
        }
        return listStyles[num] = name;
    }

    /// <summary>The definition of a numbering as the document says it, where that is asked for.</summary>
    XElement? Definition(string id)
    {
        if (!marking)
            return null;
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
        var stands = new XElement(Style("list-level-label-alignment"), new XAttribute(Text("label-followed-by"), level.Suffix switch { "space" => "space", "nothing" => "nothing", _ => "listtab" }),
            stop is { } tab ? new XAttribute(Text("list-tab-stop-position"), Points(tab)) : null, new XAttribute(Fo("text-indent"), Points(first)), new XAttribute(Fo("margin-left"), Points(left)));
        var properties = new XElement(Style("list-level-properties"), new XAttribute(Text("list-level-position-and-space-mode"), "label-alignment"),
            level.Justification switch { "center" => new XAttribute(Fo("text-align"), "center"), "right" or "end" => new XAttribute(Fo("text-align"), "end"), _ => null });

        // A label is set in the letters of its paragraph's end, but for what the level says.
        var letters = new RunFormat();
        letters.Apply(level.RunProperties);
        var looks = LevelLetters(letters);
        if (level.PictureBullet is { } picture && context.Numbering.PictureBullet(picture) is { } drawn && PictureOf(drawn, context.Numbering.Part) is { } bytes)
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
        {
            var sign = level.Text is { Length: > 0 } text ? text : "\u200B";
            return new XElement(Text("list-level-style-bullet"), at, new XAttribute(Text("bullet-char"), sign), properties, looks);
        }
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
        return new XElement(Text("list-level-style-number"), at, places.Count > 0 ? new XAttribute(Loext("num-list-format"), Places().Replace(shown, "%$1%")) : null,
            before.Length > 0 ? new XAttribute(Style("num-prefix"), before) : null, after.Length > 0 ? new XAttribute(Style("num-suffix"), after) : null, new XAttribute(Style("num-format"), format),
            format.Length > 0 ? Synchronous(level.Format) : null, level.Start > 0 || counts ? new XAttribute(Text("start-value"), Math.Max(0, level.Start)) : null,
            plain && places.Count > 1 ? new XAttribute(Text("display-levels"), places.Count) : null, level.Legal ? new XAttribute(Loext("is-legal"), "true") : null, properties, looks);
    }

    /// <summary>What a level says of its labels' letters, whatever paragraph they stand in.</summary>
    XElement? LevelLetters(RunFormat level)
    {
        OdfSaid On(RunFormat ground)
        {
            var format = ground.Clone();
            format.Overlay(level);
            return Letters(format);
        }
        var (odd, strange, plain, upon) = (Letters(Odd), On(Odd), Letters(styles.DefaultRun), On(styles.DefaultRun));
        return upon.Where(part => !strange.Alike(odd, part) || !upon.Alike(plain, part)).Element(Style("text-properties"));
    }

    /// <summary>
    /// OpenDocument's word for a way to write numbers. Beyond the digits, letters and Roman numbers a program goes by the first of them,
    /// and knows them only as LibreOffice writes them, to the letter.
    /// </summary>
    /// <summary>Word's letters go on after z as AA, BB, CC.</summary>
    static XAttribute? Synchronous(string? format) => format is "lowerLetter" or "upperLetter" ? new XAttribute(Style("num-letter-sync"), "true") : null;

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
