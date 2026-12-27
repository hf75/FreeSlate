using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Font2: how letters drawn on a sheet look.</summary>
sealed class Font2Object(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    static readonly string[] Underlines = ["none", "words", "sng", "dbl", "heavy", "dotted", "dottedHeavy", "dash", "dashHeavy", "dashLong", "dashLongHeavy", "dotDash", "dotDashHeavy", "dotDotDash", "dotDotDashHeavy", "wavy", "wavyHeavy", "wavyDbl"];
    static readonly string[] Strikes = ["noStrike", "sngStrike", "dblStrike"], Caps = ["none", "small", "all"];

    public static readonly VbaType Described = VbaType.Of<Font2Object>("Font2", t =>
    {
        Switch("Bold", "b");
        Switch("Italic", "i");
        Switch("Equalize", "normalizeH");
        Choice("UnderlineStyle As MsoTextUnderlineType", "u", Underlines);
        Choice("Strike As MsoTextStrike", "strike", Strikes);
        Choice("Caps As MsoTextCaps", "cap", Caps);
        // One of the choices as something that is on or off.
        foreach (var (name, attribute, words, place) in new[] { ("StrikeThrough", "strike", Strikes, 1), ("DoubleStrikeThrough", "strike", Strikes, 2), ("Smallcaps", "cap", Caps, 1), ("Allcaps", "cap", Caps, 2) })
        {
            t.Property(name + " As MsoTriState", o => o.FirstIs(p => Said(p, attribute) == words[place]), (o, value) =>
            {
                var on = Flag(value);
                o.Say(p => attribute, p => on ? words[place] : words[0]);
            });
        }
        t.Property("BaselineOffset As Single", o => o.First(p => (Number(p, "baseline") ?? 0) / 100000), (o, value) =>
        {
            var part = Within(value, -4, 4);
            o.Say(p => "baseline", p => Dml.Text(part * 100000));
        });
        foreach (var (name, offset) in new[] { ("Superscript", 30000), ("Subscript", -25000) })
        {
            t.Property(name + " As MsoTriState", o => o.FirstIs(p => Math.Sign(Number(p, "baseline") ?? 0) == Math.Sign(offset)), (o, value) =>
            {
                var on = Flag(value);
                o.Say(p => "baseline", p => Dml.Text(on ? offset : 0));
            });
        }
        t.Property("Size As Single", o => o.First(p => p.Size), (o, value) =>
        {
            var points = Within(value, 1, 4000);
            o.Say(p => "sz", p => Dml.Text(((LetterPlace)p).SizeIn(points)));
        });
        t.Property("Spacing As Single", o => o.First(p => (Number(p, "spc") ?? 0) / 100), (o, value) => { var points = Within(value, -1584, 1584); o.Say(p => "spc", p => Dml.Text(points * 100)); });
        t.Property("Kerning As Single", o => o.Number(p => (Number(p, "kern") ?? 0) / 100), (o, value) => { var points = Within(value, 0, 4000); o.Say(p => "kern", p => Dml.Text(points * 100)); });

        // Fonts. That of the latin letters is told by its name, the others as the text has them.
        foreach (var (name, part, usual) in new[] { ("Name", "latin", ""), ("NameAscii", "latin", ""), ("NameFarEast", "ea", "+mn-ea"), ("NameComplexScript", "cs", "+mn-cs"), ("NameOther", "sym", "") })
        {
            t.Property(name + " As String", o => o.Same(p => part == "latin" ? p.FontName : (string?)p.Part(part)?.Attribute("typeface") ?? usual), (o, value) =>
            {
                var font = value.ToText();
                o.Each(p => p.Change(() => SayFont((LetterPlace)p, part, font)));
            });
        }

        // Looks.
        t.Get("Fill As FillFormat", o => new FillObject(o, o.Places));
        t.Get("Line As LineFormat", o => new LineObject(o, o.Places));
        t.Get("Shadow As ShadowFormat", o => new ShadowObject(o, o.Places));
        t.Get("Glow As GlowFormat", o => new GlowObject(o, o.Places));
        t.Get("Reflection As ReflectionFormat", o => new ReflectionObject(o, o.Places));
        // Letters without a ground of their own tell black for it, whose kind is none (measured).
        t.Get("Highlight As ColorFormat", o => new ColorObject(o, new LookPlaces(o.Book, changes => changes || o.Places.Find(false) is not [.., LetterPlace last] ? o.Places.Find(changes)
            : [o.Places.Find(false).OfType<LetterPlace>().First(p => p.Text == last.Text)]), p => Colored(p, "highlight"), automatic: p => (Colored(p, "highlight").Element == null, null)));
        t.Get("UnderlineColor As ColorFormat", o => new ColorObject(o, o.Places, p => Colored(p, "uFill")));
        t.Property("SoftEdgeFormat As MsoSoftEdgeType", o => o.Choice(p => new EffectFormat(p).SoftEdgeNumber), (o, value) =>
        {
            var number = Whole(value, 0, EffectFormat.SoftEdgeCount);
            o.Each(p => new EffectFormat(p).SoftEdgeNumber = number);
        });

        t.Kept("AutorotateNumbers As MsoTriState", 0);
        t.Get("Embedded As MsoTriState", _ => 0);
        t.Get("Embeddable As MsoTriState", _ => -1);
        t.Get("WordArtformat As MsoPresetTextEffect", _ => MixedChoice);
        t.Let("WordArtformat As MsoPresetTextEffect", (_, _) => throw ExcelErrors.NotDone("the presets of WordArt"));
        t.Inherits(Shared);

        void Switch(string name, string attribute) => t.Property(name + " As MsoTriState", o => o.Tri(p => Said(p, attribute) is "1" or "true"), (o, value) =>
        {
            var on = Flag(value);
            o.Say(p => attribute, p => on ? "1" : "0");
        });

        void Choice(string signature, string attribute, string[] words) => t.Property(signature, o => o.OfFirst(p => Math.Max(0, Array.IndexOf(words, Said(p, attribute))), MixedChoice), (o, value) =>
        {
            var word = words[Whole(value, 0, words.Length - 1)];
            o.Say(p => attribute, p => word);
        });
    });

    /// <summary>
    /// What the first of the letters says, of several shapes that of the last one: so are sizes, spaces, lines beneath and through letters, capitals and raised letters told, however many there are of them
    /// (measured: vbaexcel3/31-textplaces, Mixed).
    /// </summary>
    VbaValue OfFirst(Func<LetterPlace, VbaValue> read, VbaValue none)
    {
        var found = Places.Find(false);
        return found is [.., LetterPlace last] ? read(found.OfType<LetterPlace>().First(p => p.Text == last.Text)) : none;
    }

    VbaValue First(Func<LetterPlace, double> read) => OfFirst(p => (float)read(p), MixedNumber);

    VbaValue FirstIs(Func<LetterPlace, bool> read) => OfFirst(p => read(p) ? -1 : 0, MixedChoice);

    static string? Said(FormatPlace place, string name) => ((LetterPlace)place).Said(name);

    static double? Number(FormatPlace place, string name) => ((LetterPlace)place).Number(name);

    void Say(Func<FormatPlace, string> name, Func<FormatPlace, string> value) => Each(p => ((LetterPlace)p).Say(name(p), value(p)));

    VbaValue Same(Func<LetterPlace, string> read) => Places.Find(false).Cast<LetterPlace>().Select(read).Distinct(StringComparer.Ordinal).ToArray() is [var one] ? one : "";

    /// <summary>The color of the letters' ground or of the line beneath them.</summary>
    static ColorSlot Colored(FormatPlace place, string part)
    {
        var fills = part == "uFill";
        return new ColorSlot(place, () => Dml.Color(fills ? Dml.Fill(((LetterPlace)place).Part(part)) : ((LetterPlace)place).Part(part)), color => place.Change(() =>
            Dml.Put(place.Made, new XElement(Dml.A + part, fills ? new XElement(Dml.A + "solidFill", color) : color), Dml.LetterOrder)), null);
    }

    /// <summary>Names a font of letters; called within a change.</summary>
    public static void SayFont(LetterPlace place, string part, string font) => Dml.Put(place.Made, new XElement(Dml.A + part, new XAttribute("typeface", font)), Dml.LetterOrder);

    public override VbaType Type => Described;
}
