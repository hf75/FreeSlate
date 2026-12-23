using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Strings;

/// <summary>The letters a phonetic guide is shown in (Excel's Phonetic.CharacterType; ECMA-376 Part 1, 18.18.57).</summary>
public enum PhoneticCharacters
{
    /// <summary>Katakana as wide as other Japanese letters.</summary>
    Katakana,

    /// <summary>Katakana half as wide.</summary>
    KatakanaHalf,

    Hiragana,

    /// <summary>The letters the guide was entered in.</summary>
    NoConversion,
}

/// <summary>Where a guide stands over the characters it belongs to (Excel's Phonetic.Alignment; ECMA-376 Part 1, 18.18.56).</summary>
public enum PhoneticAlignment
{
    /// <summary>Each over the first of its characters.</summary>
    Left,

    /// <summary>All of them one after the other from the text's left end, whatever they belong to.</summary>
    NoControl,

    /// <summary>Each over the middle of its characters.</summary>
    Center,

    /// <summary>Each spread over the width of its characters.</summary>
    Distributed,
}

/// <summary>How some characters of a cell's text are read: from the character at Start, counted from 0, so many of them.</summary>
public readonly record struct PhoneticRun(int Start, int Length, string Text);

/// <summary>
/// The phonetic guides of a cell's text, small letters over its characters that say how they are read (furigana), as Japanese
/// workbooks have them: <see cref="Worksheet.Phonetic(int, int)"/>.
/// </summary>
/// <param name="Runs">The guides in the order of the characters they belong to; no character has two.</param>
public sealed record PhoneticGuide(IReadOnlyList<PhoneticRun> Runs)
{
    public PhoneticCharacters Characters { get; init; }

    public PhoneticAlignment Alignment { get; init; }

    /// <summary>The font of the guides, null for the workbook's first.</summary>
    public CellFont? Font { get; init; }

    /// <summary>All guides one after the other, as the function PHONETIC gives them where Excel knows them.</summary>
    public string Text => string.Concat(Runs.Select(run => run.Text));

    /// <summary>The guides a text's markup has (rPh, phoneticPr), those that belong to none of its characters left out; null where it has none.</summary>
    internal static PhoneticGuide? Of(RichText text, IReadOnlyList<CellFont> fonts)
    {
        var runs = new List<PhoneticRun>();
        XElement? look = null;
        foreach (var element in text.Elements())
        {
            if (element.Name.LocalName == "phoneticPr")
                look = element;
            else if (element.Name.LocalName == "rPh" && Number(element, "sb") is { } from && Number(element, "eb") is { } to
                     && from >= (runs.Count > 0 ? runs[^1].Start + runs[^1].Length : 0) && to > from && to <= text.Text.Length)
                runs.Add(new PhoneticRun(from, to - from, string.Concat(element.Elements().Where(e => e.Name.LocalName == "t").Select(e => XString.Decode(e.Value)))));
        }
        if (runs.Count == 0)
            return null;
        return new PhoneticGuide(runs)
        {
            Characters = (string?)look?.Attribute("type") switch
            {
                "halfwidthKatakana" => PhoneticCharacters.KatakanaHalf,
                "Hiragana" => PhoneticCharacters.Hiragana,
                "noConversion" => PhoneticCharacters.NoConversion,
                _ => PhoneticCharacters.Katakana,
            },
            Alignment = (string?)look?.Attribute("alignment") switch
            {
                "noControl" => PhoneticAlignment.NoControl,
                "center" => PhoneticAlignment.Center,
                "distributed" => PhoneticAlignment.Distributed,
                _ => PhoneticAlignment.Left,
            },
            Font = look != null && Number(look, "fontId") is { } font and > 0 && font < fonts.Count ? fonts[font] : null,
        };
    }

    static int? Number(XElement element, string name) =>
        int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>A cell's text with other guides, or without any, as the cell stores it.</summary>
    /// <param name="space">The namespace of the workbook's elements.</param>
    /// <param name="fontId">The number of a font in the workbook.</param>
    internal static object With(object text, PhoneticGuide? guide, string space, Func<CellFont, int> fontId)
    {
        XNamespace main = space.Length > 0 ? space : "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var characters = text.ToString()!;
        XElement Characters(string part) => new(main + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), XString.Encode(part));
        var elements = text is RichText rich ? rich.Elements().Where(e => e.Name.LocalName is "t" or "r").ToList() : [Characters(characters)];
        if (guide == null)
        {
            if (elements.TrueForAll(e => e.Name.LocalName == "t"))
                return characters;
        }
        else
        {
            var end = 0;
            foreach (var run in guide.Runs)
            {
                if (run.Start < end || run.Length < 1 || run.Length > characters.Length - run.Start || run.Text == null)
                    throw new ArgumentException("Phonetic guides belong to characters of the text, one after the other and none to the same.", nameof(guide));
                end = run.Start + run.Length;
                elements.Add(new XElement(main + "rPh", new XAttribute("sb", run.Start), new XAttribute("eb", end), Characters(run.Text)));
            }
            elements.Add(new XElement(main + "phoneticPr", new XAttribute("fontId", guide.Font is { } font ? fontId(font) : 0),
                guide.Characters switch
                {
                    PhoneticCharacters.KatakanaHalf => new XAttribute("type", "halfwidthKatakana"),
                    PhoneticCharacters.Hiragana => new XAttribute("type", "Hiragana"),
                    PhoneticCharacters.NoConversion => new XAttribute("type", "noConversion"),
                    _ => null,
                },
                guide.Alignment switch
                {
                    PhoneticAlignment.NoControl => new XAttribute("alignment", "noControl"),
                    PhoneticAlignment.Center => new XAttribute("alignment", "center"),
                    PhoneticAlignment.Distributed => new XAttribute("alignment", "distributed"),
                    _ => null,
                }));
        }
        return new RichText(characters, string.Concat(elements.Select(e => e.ToString(SaveOptions.DisableFormatting))));
    }

    /// <summary>The letters of half width in the order of their code points, U+FF65 to U+FF9D, as Unicode decomposes them; two marks of sound follow them.</summary>
    const string Halves = "・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン";

    /// <summary>A guide's text in the letters it is shown in, Hiragana and Katakana changed into one another.</summary>
    internal string Shown(string text)
    {
        if (Characters == PhoneticCharacters.NoConversion)
            return text;
        // Katakana of full width first, a mark of half width joined to its letter.
        var shown = new StringBuilder(text.Length);
        foreach (var c in text)
        {
            if (c is '\uFF9E' or '\uFF9F' && shown.Length > 0 && Voiced(shown[^1], c == '\uFF9F') is { } voiced)
                shown[^1] = voiced;
            else
                shown.Append(c is >= '\uFF65' and <= '\uFF9D' ? Halves[c - '\uFF65'] : c is >= '\u3041' and <= '\u3096' ? (char)(c + 0x60) : c);
        }
        if (Characters == PhoneticCharacters.Katakana)
            return shown.ToString();
        var full = shown.ToString();
        shown.Clear();
        foreach (var c in full)
        {
            if (Characters == PhoneticCharacters.Hiragana)
                shown.Append(c is >= '\u30A1' and <= '\u30F6' ? (char)(c - 0x60) : c);
            else if (Halves.IndexOf(c) is var at and >= 0)
                shown.Append((char)('\uFF65' + at));
            else if (Halves.AsSpan().IndexOfAny(Bare(c, false), Bare(c, true)) is var bare and >= 0)
                shown.Append((char)('\uFF65' + bare)).Append(Voiced(Halves[bare], false) == c ? '\uFF9E' : '\uFF9F');
            else
                shown.Append(c);
        }
        return shown.ToString();
    }

    /// <summary>A Katakana letter with a mark of its sound, the two strokes or the ring: Unicode has them one and two places after the letter.</summary>
    static char? Voiced(char c, bool ring) => c switch
    {
        'ウ' when !ring => 'ヴ',
        >= 'カ' and <= 'チ' when !ring && (c - 'カ') % 2 == 0 => (char)(c + 1),
        'ツ' or 'テ' or 'ト' when !ring => (char)(c + 1),
        >= 'ハ' and <= 'ホ' when (c - 'ハ') % 3 == 0 => (char)(c + (ring ? 2 : 1)),
        _ => null,
    };

    /// <summary>The letter that has this one's sound with a mark; none (a null character) where there is no such.</summary>
    static char Bare(char c, bool ring)
    {
        foreach (var letter in Halves)
        {
            if (Voiced(letter, ring) == c)
                return letter;
        }
        return '\0';
    }
}
