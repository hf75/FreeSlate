using System.Globalization;

namespace FreeSlate.Xlsx;

public sealed partial class Culture
{
    /// <summary>
    /// The scripts in Excel's order, which is one in all regions (measured in all that Windows knows): a Latin word comes
    /// before a Russian one in Russia too, where the system begins with the region's own script. Each is the blocks its
    /// letters stand in, from the first to the last character.
    /// </summary>
    static readonly string[] scripts =
    [
        "Azªªºº\u00C0\u02B8\u1D00\u1DBF\u1E00\u1EFF\u2C60\u2C7F\uA720\uA7FF\uAB30\uAB6F\uFB00\uFB06\uFF21\uFF5A\u2071\u209C\u2102\u2125\u2128\u2134\u2139\u214E", // Latin
        "\u0370\u03FF\u1F00\u1FFF", // Greek
        "\u0400\u052F\u1C80\u1C8F\u2DE0\u2DFF\uA640\uA69F", // Cyrillic
        "\u0531\u058F\uFB13\uFB17", // Armenian
        "\u10A0\u10FF\u1C90\u1CBF\u2D00\u2D2F", // Georgian
        "\u2C00\u2C5F", // Glagolitic
        "\u3041\u30FF\u31F0\u31FF\uFF66\uFF9F", // Kana
        "\u05D0\u05F4\uFB1D\uFB4F", // Hebrew
        "\u0620\u06FF\u0750\u077F\u08A0\u08FF\uFB50\uFDFF\uFE70\uFEFE", // Arabic
        "\u0710\u074F", // Syriac
        "\u0780\u07BF", // Thaana
        "\u0900\u097F\uA8E0\uA8FF", // Devanagari
        "\u0980\u09FF", // Bengali
        "\u0A00\u0A7F", // Gurmukhi
        "\u0A80\u0AFF", // Gujarati
        "\u0B00\u0B7F", // Oriya
        "\u0B80\u0BFF", // Tamil
        "\u0C00\u0C7F", // Telugu
        "\u0C80\u0CFF", // Kannada
        "\u0D00\u0D7F", // Malayalam
        "\u0D80\u0DFF", // Sinhala
        "\u0E01\u0E7F", // Thai
        "\u1000\u109F\uA9E0\uA9FF\uAA60\uAA7F", // Burmese
        "\u1800\u18AF", // Mongolian
        "\u0F00\u0FFF", // Tibetan
        "\u0E80\u0EFF", // Lao
        "\u1780\u17FF", // Khmer
        "\u1400\u167F\u18B0\u18FF", // The syllables of Canada
        "\u13A0\u13FF\uAB70\uABBF", // Cherokee
        "\u16A0\u16FF", // Runes
        "\u1680\u169F", // Ogham
        "\u1900\u194F", // Limbu
        "\u1950\u197F", // Tai Le
        "\u2D30\u2D7F", // Tifinagh
        "\u1200\u139F\u2D80\u2DDF\uAB00\uAB2F", // Ethiopic
        "\uA840\uA87F", // Phags-pa
        "\u07CA\u07FF", // N'Ko
        "\u1B00\u1B7F", // Balinese
        "\uA000\uA4CF", // Yi
        "\u1C00\u1C4F", // Lepcha
        "\u1C50\u1C7F", // Ol Chiki
        "\uA500\uA63F", // Vai
        "\uA880\uA8DF", // Saurashtra
        "\uAA00\uAA5F", // Cham
        "\uA980\uA9DF", // Javanese
        "\uABC0\uABFF", // Meetei
        "\u3105\u312F\u31A0\u31BF", // Bopomofo
        "\u3300\u3357", // Squares of kana (㌔)
        "\u1100\u11FF\u3131\u318F\uA960\uA97F\uAC00\uD7FF\uFFA1\uFFDC", // Hangul
        "\u3220\u3247\u3280\u32B0\u32FF\u32FF\u337B\u337F", // Signs of Han, where they do not stand with their characters (㈱)
        "\u3007\u3007\u3400\u4DBF\u4E00\u9FFF\uF900\uFAFF", // Han
    ];

    /// <summary>The place of a letter's script among <see cref="scripts"/>, from 1; 0 for what is no letter of one.</summary>
    static int Script(char c)
    {
        if (c < 0x80)
            return char.IsAsciiLetter(c) ? 1 : 0;
        // The signs for vowels of the scripts of India and its neighbours are letters too.
        if (!char.IsLetter(c) && c is < '\u0900' or > '\u1CFF' and < '\u3220' or > '\u337F')
            return 0;
        for (var i = 0; i < scripts.Length; i++)
        {
            var blocks = scripts[i];
            for (var k = 0; k < blocks.Length; k += 2)
            {
                if (c >= blocks[k] && c <= blocks[k + 1])
                    return i + 1;
            }
        }
        return 0;
    }

    /// <summary>What stands for letters whose order is none of the system's: syllables of Hangul, which it orders by their characters.</summary>
    static char StandIn(int place) => (char)('가' + 28 * place);

    /// <summary>What the system orders behind all letters.</summary>
    const char Last = '\uFFFF';

    /// <summary>
    /// The order of two texts by the scripts of the first letters they differ in; 0 where these are of one script or no
    /// letters, and the alphabet tells.
    /// </summary>
    /// <param name="alphabet">The alphabet.</param>
    /// <param name="a">A text.</param>
    /// <param name="b">Another.</param>
    /// <param name="first">The letters of the first as they are compared (<see cref="Bare"/>).</param>
    /// <param name="second">Those of the other.</param>
    static int ByScripts(CompareInfo alphabet, string a, string b, string first, string second)
    {
        var seen = 0;
        if (!Mixed(a, first) && !Mixed(b, second))
            return 0;
        for (int i = 0, j = 0; ; i++, j++)
        {
            var (from, to) = (i, j);
            while (i < a.Length && IsPassedOver(first[i]))
                i++;
            while (j < b.Length && IsPassedOver(second[j]))
                j++;
            if (i >= a.Length || j >= b.Length)
                return 0;
            var (x, y) = (ScriptOf(a[i], first[i]), ScriptOf(b[j], second[j]));
            if (x != y && (x == 0 || y == 0))
                return 0;
            // Two letters that are one of the alphabet stand behind all that begins with the first ("ch" in Czech, "aa" in
            // Danish) or before it (a vowel of Thai that is written before its consonant and read after it).
            if (x != y && (i == from ? Joined(first, i) : 0) is var one && (j == to ? Joined(second, j) : 0) is var other && one != other)
                return one.CompareTo(other);
            if (x != y)
                return x.CompareTo(y);
            // Letters the alphabet tells apart: with what follows them, as they may be part of another; syllables of Hangul
            // and characters by themselves, for the system goes on in the middle of a syllable ("주A" is before "중" to Excel).
            if (first[i] != second[j] && alphabet.Compare(first.AsSpan(i, 1), second.AsSpan(j, 1), LettersAlone) is var order && order != 0)
                return first[i] is >= '\u3400' and < '\uE000' && second[j] is >= '\u3400' and < '\uE000' ? order : 0;
        }

        // Two letters or, as Hungarian's nny, three.
        int Joined(string letters, int at)
        {
            if (at == 0 || letters[at] == Last)
                return 0;
            var joined = letters.AsSpan(at - 1, Math.Min(3, letters.Length - at + 1));
            return alphabet.Compare(joined, [letters[at - 1], Last], LettersAlone) > 0 ? 1 : alphabet.Compare(joined, [letters[at - 1]], LettersAlone) < 0 ? -1 : 0;
        }

        bool IsPassedOver(char c) => c != Last && !char.IsLetterOrDigit(c) && alphabet.Compare(['a', c], ['a'], LettersAlone) == 0;

        // Whether there is a letter of another script than those before it.
        bool Mixed(string text, string letters)
        {
            for (var i = 0; i < text.Length; i++)
            {
                var script = ScriptOf(text[i], letters[i]);
                if (script != 0 && script != seen && seen != 0)
                    return true;
                if (script != 0)
                    seen = script;
            }
            return false;
        }

        // That of the letter it is compared as, unless that only stands in for it.
        static int ScriptOf(char c, char letter) => letter == Last ? int.MaxValue : letter is >= '가' and <= '힣' or >= 'ක' and <= 'ඞ' && Script(c) is var own && own != 0 ? own : Script(letter);
    }

    /// <summary>
    /// The letter a sign stands with that is made of letters, their first (measured: ℃ is next to c, ㈱ to 株 where the
    /// characters of Chinese have a language's order and before them all elsewhere); the sign itself where it is none.
    /// </summary>
    static char SignLetter(CompareInfo region, char c) => c switch
    {
        >= '\u3220' and <= '\u32B0' when Script(c) != 0 && LanguageOf(region) is not ("ja" or "ko" or "zh") => StandIn(0xD8 + (c - '\u3220')),
        >= '\u337B' and <= '\u337F' when LanguageOf(region) is not ("ja" or "ko" or "zh") => StandIn(0x169 + (c - '\u337B')),
        >= '\u3280' and <= '\u32B0' => "一二三四五六七八九十月火水木金土日株有社名特財祝労秘男女適優印注項休写正上中下左右医宗学監企資協夜"[c - '\u3280'],
        '\u2100' or '\u2101' => 'a',
        '\u2103' or '\u2105' or '\u2106' => 'c',
        '\u2109' or '\u213B' => 'f',
        '\u2120' => 's',
        >= '\u249C' and <= '\u24B5' => (char)('ａ' + (c - '\u249C')),
        >= 'Ⓐ' and <= 'ⓩ' => (char)('ａ' + (c - 'Ⓐ') % 26),
        >= '\u3200' and <= '\u321E' => "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ가나다라마바사아자차카타파하주오오"[c - '\u3200'],
        >= '\u3220' and <= '\u3243' => "一二三四五六七八九十月火水木金土日株有社名特財祝労代呼学監企資協祭休自至"[c - '\u3220'],
        // The months, the hours from nought and the days: the numbers beyond nine behind it.
        >= '\u32C0' and <= '\u32CB' => (char)('0' + Math.Min(c - '\u32BF', 9)),
        >= '\u3358' and <= '\u3370' => (char)('0' + Math.Min(c - '\u3358', 9)),
        >= '\u33E0' and <= '\u33FE' => (char)('0' + Math.Min(c - '\u33DF', 9)),
        >= '\u32CC' and <= '\u32CF' => "heel"[c - '\u32CC'],
        >= '\u32D0' and <= '\u32FE' => "あいうえおかきくけこさしすせそたちつてとなにぬねのはひふへほまみむめもやゆよらりるれろわゐゑを"[c - '\u32D0'],
        '\u32FF' => '令',
        >= '\u3300' and <= '\u3357' => StandIn(0x80 + (c - '\u3300')),
        >= '\u3371' and <= '\u337F' => "hdabopdddi平昭大明株"[c - '\u3371'],
        >= '\u3380' and <= '\u33DF' => "pnμmkkmgckpnμμmkhkmgtμmdkfnμmckmcmkmcmkmmpkmgrrrpnμmpnμmkmpnμmkmkmabccccdghhikkkllllmmmppppsswva"[c - '\u3380'],
        _ => c,
    };

    /// <summary>
    /// The letters of Arabic in the order of Windows: those that stand together are one letter with other accents, each at
    /// the place of its weight (a point is a weight that none has). أ and إ are an alef with one, ؤ is a waw and ئ a yeh,
    /// where the system has five letters. Measured in all regions; those that have another order are the next ones.
    /// </summary>
    const string Arabic =
        "ء ٱٳٲ ا...إأ.آ ٵ ب ٻ ڀ پ ةۃ ت ٺ ٿ ټٽ ٹ ث ج ڃ ڄ چڿ ڇ حځڂڅ خ دۮڋ ڈډڊ ڍ ڎڏڐ ذ ڌ رڕڒۯڔږڗ ڑړ ز ڙ ژ سڛښڜ شۺ صڝڞ ضۻ طڟ ظ عڠ غۼ "
        + "ڡفڢڣ ڤ ڥ ڦ قڧڨ كګڮڬ ڭ ک ڪ گڰ ڱ ڳ ڲڴ لڵڸڶڷ م ںنڼ ڻ ڹڽ هۿہھۂ وۄۏۊ.ؤ ٶ ۆ ۅ ۇٷ ۈ ۉ ۋ ې ۍ ى يێۑےیئۓ ٸ ەۀ";

    /// <summary>What Persian, Urdu, Pashto, Sindhi and Uyghur have elsewhere: "a>b" makes b a letter behind that with a, ">b" the first one.</summary>
    static readonly string[] arabicMoves =
    [
        "",
        "ٵ>آ ڨ>ک ڽ>و و>ٶ ۍ>ی",
        "ٵ>آ ړ>ڙ ۂ>ة ة>ء",
        "ٵ>آ ج>ځ ڿ>څ ژ>ږ ۺ>ښ ڨ>ک ٶ>ه ۍ>ي ي>ٸ",
        "پ>ڦ ټ>ٺ ۂ>ء",
        ">ئ ٵ>ە ڱ>ڭ ٷ>ۆ",
    ];

    static readonly (byte Letter, byte Accent)[]?[] arabicLetters = new (byte, byte)[]?[arabicMoves.Length];

    /// <summary>The places of the letters from U+0600 on in a region's order, from 1, and the weights of their accents.</summary>
    static (byte Letter, byte Accent)[] ArabicLetters(CompareInfo region)
    {
        var kind = LanguageOf(region) switch
        {
            "fa" when region.Name != "fa-AF" => 1,
            "ur" => 2,
            "ps" or "fa" => 3,
            "sd" => 4,
            "pa" when region.Name.StartsWith("pa-Arab", StringComparison.Ordinal) => 4,
            "ug" => 5,
            _ => 0,
        };
        if (arabicLetters[kind] is { } known)
            return known;
        var order = Arabic.Split(' ').ToList();
        foreach (var move in arabicMoves[kind].Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            var moved = move[^1];
            for (var i = 0; i < order.Count; i++)
                order[i] = order[i].Replace(moved.ToString(), "", StringComparison.Ordinal);
            order.RemoveAll(letter => letter.Length == 0);
            order.Insert(move[0] == '>' ? 0 : order.FindIndex(letter => letter.Contains(move[0])) + 1, moved.ToString());
        }
        var letters = new (byte, byte)[0x100];
        for (var i = 0; i < order.Count; i++)
        {
            for (var k = 0; k < order[i].Length; k++)
            {
                if (order[i][k] != '.')
                    letters[order[i][k] - '\u0600'] = ((byte)(i + 1), (byte)k);
            }
        }
        // The h of Uyghur is its e as well.
        if (kind == 5)
            letters['ه' - '\u0600'] = letters['ە' - '\u0600'];
        return arabicLetters[kind] = letters;
    }

    /// <summary>What stands for an Arabic letter where the system compares; what is no letter of <see cref="Arabic"/> stands for itself.</summary>
    static char ArabicLetter(CompareInfo region, char c) => ArabicLetters(region)[c - '\u0600'].Letter is var letter && letter != 0 ? StandIn(letter) : c;

    static int ArabicAccent(CompareInfo region, char c) => ArabicLetters(region)[c - '\u0600'].Accent;

    /// <summary>
    /// The letters that have forms of their own for the places they are written at (U+FE80 to U+FEFC and U+FB50 to U+FBB1),
    /// with how many: they are the same letters to Excel.
    /// </summary>
    const string ArabicForms = "1ء2آ2أ2ؤ2إ4ئ2ا4ب2ة4ت4ث4ج4ح4خ2د2ذ2ر2ز4س4ش4ص4ض4ط4ظ4ع4غ4ف4ق4ك4ل4م4ن4ه2و2ى4ي";
    const string MoreArabicForms = "2ٱ4ٻ4پ4ڀ4ٺ4ٿ4ٹ4ڤ4ڦ4ڄ4ڃ4چ4ڇ2ڍ2ڌ2ڎ2ڈ2ژ2ڑ4ک4گ4ڳ4ڱ2ں4ڻ2ۀ4ہ4ھ2ے2ۓ";

    /// <summary>The Arabic letter of a form, or the two of لا; null for what is none.</summary>
    static string? OfForm(char c)
    {
        if (c is >= '\uFEF5' and <= '\uFEFC')
            return ((c - '\uFEF5') / 2) switch { 0 => "لآ", 1 => "لأ", 2 => "لإ", _ => "لا" };
        var (forms, place) = c switch
        {
            >= '\uFE80' and < '\uFEF5' => (ArabicForms, c - '\uFE80'),
            >= '\uFB50' and <= '\uFBB1' => (MoreArabicForms, c - '\uFB50'),
            _ => ("", 0),
        };
        for (var i = 0; i < forms.Length; i += 2)
        {
            place -= forms[i] - '0';
            if (place < 0)
                return forms[i + 1].ToString();
        }
        return null;
    }

    /// <summary>
    /// The kana a letter of Japanese is another form of: hiragana of the usual size and width. The mark of a long vowel
    /// is the vowel of the kana before it, and the marks of repetition are that kana again (measured: "カード" stands
    /// between "カアド" and "ガード"; the system has the mark before all kana or at the vowel, as the region has it).
    /// </summary>
    static char Kana(CompareInfo region, char c, char before)
    {
        c = c switch
        {
            >= '\uFF66' and <= '\uFF9D' => "をぁぃぅぇぉゃゅょっーあいうえおかきくけこさしすせそたちつてとなにぬねのはひふへほまみむめもやゆよらりるれろわん"[c - '\uFF66'],
            >= '\u31F0' and <= '\u31FF' => "くしすとぬはひふへほむらりるれろ"[c - '\u31F0'],
            >= 'ァ' and <= 'ヶ' => (char)(c - 0x60),
            >= 'ヷ' and <= 'ヺ' => "わゐゑを"[c - 'ヷ'],
            _ => c,
        };
        switch (c)
        {
            case 'ぁ' or 'ぃ' or 'ぅ' or 'ぇ' or 'ぉ' or 'っ' or 'ゃ' or 'ゅ' or 'ょ' or 'ゎ': return (char)(c + 1);
            case 'ゕ': return 'か';
            case 'ゖ': return 'け';
            case 'ゝ' or 'ゞ' or 'ヽ' or 'ヾ' or 'ー' when before is < 'ぁ' or > 'ゔ': return Repeated(region, before);
            case 'ゝ' or 'ゞ' or 'ヽ' or 'ヾ': return before;
            case 'ー':
                foreach (var row in vowels)
                {
                    if (row.Contains(before))
                        return row[0];
                }
                return before;
            default: return c;
        }
    }

    /// <summary>
    /// What a mark is compared as that repeats a character: that character, whatever it is ("a々" is next to "aa"), but
    /// for the characters of Chinese outside Chinese, Japanese and Korean, behind which it is a sign before all letters ("人々"
    /// comes right behind "人" there); by itself it comes after all letters (measured in all regions).
    /// </summary>
    static char Repeated(CompareInfo region, char before) => before switch
    {
        '\0' => Last,
        >= '\u3400' and <= '\u9FFF' when LanguageOf(region) is not ("ja" or "ko" or "zh") => signs[' '],
        _ => before,
    };

    /// <summary>Whether a mark that repeats kana repeats the letter or digit before it, which is none: "aー" is the same as "aa" (measured).</summary>
    static bool IsRepeated(System.Text.StringBuilder before) => before.Length > 0 && before[^1] is var c && char.IsLetterOrDigit(c) && c is < 'ぁ' or > 'ヿ' and < '\u31F0' or > '\u9FFF' and < '\uFF66' or > '\uFF9F';

    /// <summary>The kana by the vowel they end in.</summary>
    static readonly string[] vowels = ["あかがさざただなはばぱまやらわ", "いきぎしじちぢにひびぴみりゐ", "うくぐすずつづぬふぶぷむゆるゔ", "えけげせぜてでねへべぺめれゑ", "おこごそぞとどのほぼぽもよろを"];

    /// <summary>
    /// The order of two texts by the forms of their letters, where these and their accents are the same: first by the size
    /// of kana, the small ones before the others and those before the marks that stand for one, then katakana before
    /// hiragana, then the narrow before the wide. Each counts for the whole text before the next does (measured).
    /// </summary>
    static int ByForms(string a, string b)
    {
        if (!a.AsSpan().ContainsAnyInRange('ぁ', '\uFF9F') || !b.AsSpan().ContainsAnyInRange('ぁ', '\uFF9F'))
            return 0;
        for (var level = 0; level < 3; level++)
        {
            for (int i = 0, j = 0; ; i++, j++)
            {
                while (i < a.Length && IsMark(a[i]))
                    i++;
                while (j < b.Length && IsMark(b[j]))
                    j++;
                if (i >= a.Length || j >= b.Length)
                    break;
                var (x, y) = (Form(a[i], level), Form(b[j], level));
                if (x != y)
                    return x.CompareTo(y);
            }
        }
        return 0;
    }

    /// <summary>
    /// A text with all letters in one case, and those that differ as the cases do (measured): the final letters of Hebrew,
    /// Roman numbers and letters in circles.
    /// </summary>
    static string Folded(string text)
    {
        text = Casing.Folded(text);
        if (!text.AsSpan().ContainsAnyInRange('\u05DA', '\u24CF'))
            return text;
        return string.Create(text.Length, text, static (folded, from) =>
        {
            for (var i = 0; i < folded.Length; i++)
            {
                folded[i] = from[i] switch
                {
                    'ך' or 'ם' or 'ן' or 'ף' or 'ץ' => (char)(from[i] + 1),
                    >= 'Ⅰ' and <= 'Ⅿ' => (char)(from[i] + 0x10),
                    >= 'Ⓐ' and <= 'Ⓩ' => (char)(from[i] + 0x1A),
                    var c => c,
                };
            }
        });
    }

    /// <summary>The order of two texts by the cases of their letters, the small ones first (measured in all regions), and the final letters of Hebrew before the others.</summary>
    static int ByCases(CompareInfo region, string a, string b)
    {
        for (var i = 0; i < a.Length && i < b.Length; i++)
        {
            var (first, second) = (a[i] is 'ך' or 'ם' or 'ן' or 'ף' or 'ץ', b[i] is 'ך' or 'ם' or 'ן' or 'ף' or 'ץ');
            if (first != second)
                return first ? -1 : 1;
        }
        return (LanguageOf(region) is "da" or "kl" or "mt" ? CultureInfo.InvariantCulture.CompareInfo : Alphabet(region)).Compare(a, b, CompareOptions.None);
    }

    static int Form(char c, int level) => level switch
    {
        0 => c switch
        {
            'ー' or 'ｰ' or 'ゝ' or 'ゞ' or 'ヽ' or 'ヾ' => 2,
            >= '\u31F0' and <= '\u31FF' or >= '\uFF67' and <= '\uFF6F' => 0,
            >= 'ぁ' and <= 'ヶ' => (c >= 'ァ' ? (char)(c - 0x60) : c) is 'ぁ' or 'ぃ' or 'ぅ' or 'ぇ' or 'ぉ' or 'っ' or 'ゃ' or 'ゅ' or 'ょ' or 'ゎ' or 'ゕ' or 'ゖ' ? 0 : 1,
            _ => 1,
        },
        1 => c is >= 'ぁ' and <= 'ゖ' or 'ゟ' ? 1 : 0,
        _ => c is >= '\uFF66' and <= '\uFF9F' ? 0 : 1,
    };
}
