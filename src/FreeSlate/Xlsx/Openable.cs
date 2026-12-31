using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// What Excel refuses a whole workbook for, though it is a small thing: a font without a name, a text of 32,768 characters, two sheets of one number. Files of other
/// formats hold such things, and Excel's own older ones, which it opens; they are put right where a workbook is saved in another format than it came in. All limits
/// are measured with small files of one odd thing each.
/// </summary>
static class Openable
{
    /// <summary>The most characters of the name of a sheet or a font.</summary>
    const int LongestName = 31;

    /// <summary>The most characters of a cell's text.</summary>
    const int LongestText = 32767;

    /// <summary>The most characters of a name given in another program's data, a comment to a name, the tip of a link and the like.</summary>
    public const int LongestWord = 255;

    /// <summary>
    /// The most characters of a formula, without the equals sign. In the binary formats longer ones find room, since they hold no words but numbers for functions and
    /// cells, and those there are may grow where rows and columns are put in. Excel then saves no .xlsx at all; ours holds the value alone.
    /// </summary>
    public const int LongestFormula = 8191;

    /// <summary>The most page breaks a sheet has in each direction. Files may say one more.</summary>
    public const int MostBreaks = 1023;

    /// <summary>The most characters of the place a link leads to, and of the text a file says for it.</summary>
    public const int LongestPlace = 2084;

    const uint LastSheet = 65534;
    const int LastStyle = 54, LastThemeColor = 11, LastPaletteColor = 240;
    const double SmallestFont = 1, LargestFont = 409;

    // ----------------------------------------------------------------------------------------------------------------
    // What is read

    /// <summary>The name of a sheet of another workbook: such names are cut, and a file's name in brackets before one (book[1].xls]Sheet1) is none of the sheet's.</summary>
    public static string Sheet(string name)
    {
        if (name.LastIndexOf(']') is >= 0 and var bracket && bracket < name.Length - 1)
            name = name[(bracket + 1)..];
        if (name.Contains('\0'))
            name = name.Replace("\0", "", StringComparison.Ordinal);
        return Cut(name, LongestName);
    }

    /// <summary>A name as Excel takes it: with _ for the signs that may not stand in one. Damaged files have such names, and those another program wrote in letters it did not know.</summary>
    public static string Name(string name)
    {
        var given = name;
        if (name.Length == 0 || name.StartsWith(FormulaParser.CellPrefix, StringComparison.OrdinalIgnoreCase))
            return name;
        for (var i = 0; i < name.Length; i++)
        {
            if (!FormulaParser.IsNameChar(name[i]) && name[i] != ':')
                name = string.Concat(name.AsSpan(0, i), "_", name.AsSpan(i + 1));
        }
        if (!FormulaParser.IsNameStart(name[0]))
            name = "_" + (FormulaParser.IsNameChar(given[0]) ? name : name[1..]);
        return Cut(name, LongestWord);
    }

    /// <summary>
    /// A function of another workbook or of the user's as a file calls it: one named as a function of Excel's, or as a command of its old macros, is marked as somebody
    /// else's ([1]!_xludf.WEEKNUM, _xludf.sumif; measured: without the mark Excel does not open the file, with it it shows the name alone).
    /// </summary>
    public static string Called(string name) =>
        !name.StartsWith(Mark, StringComparison.OrdinalIgnoreCase) && (Calc.Functions.Find(Calc.Functions.Plain(name)) != null || Xlsb.Functions.Number(name, command: false) >= 0) ? Mark + name : name;

    /// <summary>The mark of functions that are not Excel's, though they are called as one of its.</summary>
    public const string Mark = "_xludf.";

    /// <summary>
    /// Whether Excel opens a file that leads to an address. The name of a server may hold no blanks, no percent signs and some other signs neither, for pages and for
    /// files; what stands behind the server's name is not looked at, nor are addresses of other kinds (measured with 320 addresses).
    /// </summary>
    public static bool IsAddress(string address) => Server(address, out _, out _) is false;

    /// <summary>An address Excel opens a file with: the signs that may not stand in the name of a server left out of it.</summary>
    public static string Address(string address)
    {
        if (Server(address, out var at, out var length) is false)
            return address;
        var name = address.Substring(at, length);
        for (var sign = name.IndexOf('%'); sign >= 0; sign = name.IndexOf('%'))
            name = name.Remove(sign, sign + 2 < name.Length && char.IsAsciiHexDigit(name[sign + 1]) && char.IsAsciiHexDigit(name[sign + 2]) ? 3 : 1);
        return address[..at] + new string(Array.FindAll(name.ToCharArray(), c => !IsOdd(c))) + address[(at + length)..];
    }

    /// <summary>Whether the name of an address's server holds a sign it may not; and where the name stands.</summary>
    static bool Server(string address, out int at, out int length)
    {
        (at, length) = (0, 0);
        var scheme = address.IndexOf(':') is > 0 and var colon ? address[..colon].ToLowerInvariant() : "";
        // An address without a scheme that begins with two slashes is a file of the network.
        var file = scheme == "file" || address is ['/' or '\\', '/' or '\\', ..];
        if (!file && scheme is not ("http" or "https" or "ftp"))
            return false;
        if (address[0] is not ('/' or '\\'))
            at = scheme.Length + 1;
        while (at < address.Length && (address[at] is '/' or '\\' || file && address[at] == '?'))
            at++;
        var rest = address.AsSpan(at);
        // A file of this computer, by the letter of its drive.
        if (file && rest.Length > 1 && char.IsAsciiLetter(rest[0]) && rest[1] == ':')
            return false;
        if (rest.IndexOfAny('/', '\\', '#') is >= 0 and var end)
            rest = rest[..end];
        // Who asks stands before the name, and behind it the server's door.
        var name = rest.LastIndexOf('@') + 1;
        at += name;
        rest = rest[name..];
        if (rest is ['[', ..] && rest.IndexOf(']') is > 0 and var closed)
            rest = rest[..closed];
        else if (rest.IndexOfAny(':', '?') is >= 0 and var stop)
            rest = rest[..stop];
        length = rest.Length;
        if (scheme == "ftp")
            return rest.Contains('%');
        foreach (var c in rest)
        {
            if (IsOdd(c))
                return true;
        }
        return false;
    }

    static bool IsOdd(char c) => c is <= ' ' or '%' or '<' or '>' or '"' or '{' or '}' or '`' or '^' or '\u007F';

    /// <summary>A cell's text: what is longer ends after as many characters as a cell holds.</summary>
    public static string Text(string text) => Cut(text, LongestText);

    /// <summary>Gives each sheet of a damaged workbook that has no part an empty one.</summary>
    /// <param name="main">The workbook's part.</param>
    public static void Complete(OpcPackage package, string main)
    {
        XNamespace relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var document = package.ReadXml(main);
        var space = document.Root!.Name.Namespace;
        var changed = false;
        foreach (var sheet in document.Root.Element(space + "sheets")?.Elements() ?? [])
        {
            if ((string?)sheet.Attribute(relations + "id") is { } id && package.Relationship(main, id) is { External: false } related && package.Exists(related.Target))
                continue;
            var part = SheetParts.Free(package, PackageParts.Sibling(main, "worksheets/sheet"), ".xml");
            var empty = PackageParts.Bytes(new XDocument(new XElement(space + "worksheet", new XElement(space + "sheetData"))));
            sheet.SetAttributeValue(relations + "id", SheetParts.Add(package, main, part, empty, relations.NamespaceName + "/worksheet", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"));
            changed = true;
        }
        if (changed)
            package.Replace(main, PackageParts.Bytes(document));
    }

    public static string Cut(string text, int most) => text.Length <= most ? text : text[..(char.IsHighSurrogate(text[most - 1]) ? most - 1 : most)];

    // ----------------------------------------------------------------------------------------------------------------
    // What is saved

    /// <summary>Puts the parts of a workbook right that are to be saved.</summary>
    /// <param name="main">The workbook's part.</param>
    /// <param name="parts">The parts that differ from the package's, those that go as null; what is put right is added.</param>
    public static void Settle(OpcPackage package, string main, Dictionary<string, byte[]?> parts)
    {
        foreach (var relation in package.Relationships(main))
        {
            if (relation.External)
                continue;
            if (relation.Is("styles"))
                Change(relation.Target, Styles);
            else if (relation.Is("sharedStrings") && Bytes(relation.Target) is { } texts && HoldsLong(texts))
                Change(relation.Target, Texts);
            else if (relation.Is("worksheet") && Bytes(relation.Target) is { } cells && (HoldsLongFormula(cells) || HoldsLongWords(cells)))
                Change(relation.Target, sheet => Formulas(sheet) | Words(sheet));
            else if (relation.Is("externalLink") && Bytes(relation.Target) is { } link)
            {
                if (link.AsSpan(0, Math.Min(link.Length, 2048)).IndexOf("ddeLink"u8) >= 0)
                    Change(relation.Target, Items);
            }
        }
        Change(main, Book);
        // Where links lead: those of cells, of objects and to other workbooks.
        foreach (var ways in package.PartNames.Concat(parts.Keys).Where(p => p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToList())
        {
            if (Bytes(ways) is { } links && links.AsSpan().IndexOf("\"External\""u8) >= 0)
                Change(ways, Addresses);
        }

        byte[]? Bytes(string part) => parts.TryGetValue(part, out var changed) ? changed : package.Exists(part) ? package.ReadBytes(part) : null;

        void Change(string part, Func<XElement, bool> change)
        {
            if (Bytes(part) is not { } bytes)
                return;
            try
            {
                using var stream = new MemoryStream(bytes, false);
                var document = BoundedXml.Load(stream);
                if (document.Root is { } root && change(root))
                    parts[part] = PackageParts.Bytes(document);
            }
            catch (XmlException e)
            {
                // A damaged file of another format whose records gave no markup that holds together.
                throw new InvalidDataException($"The part {part} of the workbook is damaged.", e);
            }
        }
    }

    static bool Book(XElement root)
    {
        var main = root.Name.Namespace;
        var changed = false;
        var sheets = root.Element(main + "sheets")?.Elements(main + "sheet").ToList() ?? [];
        // Each sheet has a number of its own.
        var numbers = new HashSet<uint>();
        var odd = new List<XElement>();
        foreach (var sheet in sheets)
        {
            if (!uint.TryParse((string?)sheet.Attribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var number) || number is 0 or > LastSheet || !numbers.Add(number))
                odd.Add(sheet);
        }
        var free = 1u;
        foreach (var sheet in odd)
        {
            while (!numbers.Add(free))
                free++;
            sheet.SetAttributeValue("sheetId", free);
            changed = true;
        }
        // One sheet at least is to be seen.
        if (sheets.Count > 0 && sheets.TrueForAll(s => (string?)s.Attribute("state") is "hidden" or "veryHidden"))
        {
            sheets[0].SetAttributeValue("state", null);
            changed = true;
        }
        foreach (var view in root.Element(main + "bookViews")?.Elements(main + "workbookView") ?? [])
        {
            if (Number(view.Attribute("tabRatio")) > 1000)
            {
                view.SetAttributeValue("tabRatio", 1000);
                changed = true;
            }
        }
        foreach (var name in root.Element(main + "definedNames")?.Elements(main + "definedName") ?? [])
        {
            changed |= Shorten(name.Attribute("comment"));
            if (name.Value.Length > LongestFormula)
            {
                name.Value = "#REF!";
                changed = true;
            }
        }
        return changed;
    }

    static bool Styles(XElement root)
    {
        var main = root.Name.Namespace;
        var changed = false;
        foreach (var font in root.Descendants().Where(e => e.Name.LocalName == "font").ToList())
        {
            if (font.Elements().FirstOrDefault(e => e.Name.LocalName == "name") is { } named)
            {
                var name = XString.Decode((string?)named.Attribute("val") ?? "");
                if (name.Length == 0)
                    named.Remove();
                else if (name.Length > LongestName)
                    named.SetAttributeValue("val", XString.Encode(Cut(name, LongestName)));
                changed |= name.Length is 0 or > LongestName;
            }
            if (font.Elements().FirstOrDefault(e => e.Name.LocalName == "sz")?.Attribute("val") is { } size && Number(size) is var points && points is < SmallestFont or > LargestFont)
            {
                size.Value = (points > LargestFont ? LargestFont : SmallestFont).ToString(CultureInfo.InvariantCulture);
                changed = true;
            }
        }
        foreach (var code in root.Descendants().Where(e => e.Name.LocalName == "numFmt").Select(e => e.Attribute("formatCode")).ToList())
        {
            if (code != null && XString.Decode(code.Value) is var given && NumberFormat.Openable(given) is var good && good != given)
            {
                code.Value = XString.Encode(good);
                changed = true;
            }
        }
        // Colors beyond those of the theme and the palette are the automatic one.
        foreach (var color in root.Descendants().Where(e => Number(e.Attribute("theme")) > LastThemeColor || e.Attribute("indexed") is { } index && ((long)Number(index) & 0xFF) > LastPaletteColor).ToList())
        {
            color.ReplaceAttributes(new XAttribute("auto", 1));
            changed = true;
        }
        foreach (var stop in root.Descendants().Where(e => e.Name.LocalName == "stop").Select(e => e.Attribute("position")).ToList())
        {
            if (stop != null && Number(stop) is var place && place is < 0 or > 1)
            {
                stop.Value = place > 1 ? "1" : "0";
                changed = true;
            }
        }
        // Formats name fonts, fills, borders and styles that there are.
        var (fonts, fills, borders, bases) = (Count("fonts"), Count("fills"), Count("borders"), Count("cellStyleXfs"));
        foreach (var format in root.Elements().Where(e => e.Name.LocalName is "cellXfs" or "cellStyleXfs").Elements())
            changed |= Within(format.Attribute("fontId"), fonts) | Within(format.Attribute("fillId"), fills) | Within(format.Attribute("borderId"), borders);
        foreach (var style in root.Element(main + "cellStyles")?.Elements(main + "cellStyle").ToList() ?? [])
        {
            if (Number(style.Attribute("xfId")) >= bases)
            {
                style.Remove();
                changed = true;
            }
            else if (Number(style.Attribute("builtinId")) > LastStyle)
            {
                foreach (var word in (ReadOnlySpan<string>)["builtinId", "iLevel", "customBuiltin"])
                    style.SetAttributeValue(word, null);
                changed = true;
            }
        }
        return changed;

        int Count(string list) => root.Element(main + list)?.Elements().Count() ?? 0;

        static bool Within(XAttribute? number, int count)
        {
            if (number == null || count == 0 || Number(number) is >= 0 and var place && place < count)
                return false;
            number.Value = "0";
            return true;
        }
    }

    /// <summary>What another program gives data by, each once: names are the same in small and capital letters.</summary>
    static bool Items(XElement root)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var odd = root.Descendants().Where(e => e.Name.LocalName == "ddeItem" && (string?)e.Attribute("name") is var name && (name is not { Length: > 0 and <= LongestWord } || !names.Add(name))).ToList();
        odd.Remove();
        return odd.Count > 0;
    }

    /// <summary>
    /// Addresses whose server Excel takes for none, and files whose names hold brackets, as a browser's folder has them (Book[1].xls): Excel links to such files, but
    /// opens none that says so, not even the one it saved itself (measured). They get the name under which it shows such a file, Book(1).xls. In the names of folders
    /// brackets do no harm.
    /// </summary>
    static bool Addresses(XElement root)
    {
        var changed = false;
        foreach (var relation in root.Elements().Where(e => (string?)e.Attribute("TargetMode") == "External"))
        {
            if (relation.Attribute("Target") is not { } target)
                continue;
            var address = Address(target.Value);
            if (((string?)relation.Attribute("Type"))?.EndsWith("/externalLinkPath", StringComparison.Ordinal) == true)
            {
                var at = address.AsSpan().LastIndexOfAny('/', '\\') + 1;
                address = address[..at] + address[at..].Replace('[', '(').Replace(']', ')').Replace("%5B", "(", StringComparison.OrdinalIgnoreCase).Replace("%5D", ")", StringComparison.OrdinalIgnoreCase);
            }
            if (address == target.Value)
                continue;
            target.Value = address;
            changed = true;
        }
        return changed;
    }

    /// <summary>Whether one of the texts may be longer than a cell's is: whether so many bytes stand between the ends of two.</summary>
    static bool HoldsLong(ReadOnlySpan<byte> part)
    {
        while (part.Length > LongestText)
        {
            var end = part.IndexOf("</si>"u8);
            if (end < 0)
                return false;
            if (end > LongestText)
                return true;
            part = part[(end + 5)..];
        }
        return false;
    }

    static bool Texts(XElement root)
    {
        var changed = false;
        foreach (var text in root.Elements().Where(e => e.Name.LocalName == "si"))
        {
            var room = LongestText;
            // The text itself or its runs, not how it is read aloud.
            foreach (var piece in text.Elements().Where(e => e.Name.LocalName == "t").Concat(text.Elements().Where(e => e.Name.LocalName == "r").Elements().Where(e => e.Name.LocalName == "t")))
            {
                var words = XString.Decode(piece.Value);
                if (words.Length > room)
                {
                    words = room == 0 ? "" : Cut(words, room);
                    piece.Value = XString.Encode(words);
                    changed = true;
                }
                room -= words.Length;
            }
        }
        return changed;
    }

    /// <summary>Whether a sheet may have a formula that is too long: whether so many bytes without the beginning of an element stand before the end of one.</summary>
    static bool HoldsLongFormula(ReadOnlySpan<byte> part)
    {
        for (var from = 0; part[from..].IndexOf("</f>"u8) is >= 0 and var end; from += end + 4)
        {
            if (from + end > LongestFormula && part.Slice(from + end - LongestFormula, LongestFormula).IndexOf((byte)'<') < 0)
                return true;
        }
        return false;
    }

    /// <summary>Takes formulas away that are too long; the cells keep their values.</summary>
    static bool Formulas(XElement root)
    {
        var formulas = root.Element(root.Name.Namespace + "sheetData")?.Elements().Elements().Elements(root.Name.Namespace + "f").ToList() ?? [];
        var odd = formulas.Where(f => f.Value.Length > LongestFormula).ToList();
        // Cells that share one of them name it by its number.
        var shared = odd.Select(f => (string?)f.Attribute("si")).Where(n => n != null).ToHashSet();
        foreach (var formula in odd.Concat(formulas.Where(f => (string?)f.Attribute("si") is { } number && shared.Contains(number))).Distinct().ToList())
        {
            // What says that it is a dynamic array goes with it.
            formula.Parent!.SetAttributeValue("cm", null);
            formula.Remove();
        }
        return odd.Count > 0;
    }

    /// <summary>Whether something behind the cells of a sheet may be too long: a message, a tip, a header (more bytes than it may have signs between two quotes), or the list of page breaks.</summary>
    static bool HoldsLongWords(ReadOnlySpan<byte> part)
    {
        var tail = part[Math.Max(part.LastIndexOf("</sheetData>"u8), 0)..];
        for (var rest = tail; !rest.IsEmpty;)
        {
            var end = rest.IndexOf((byte)'"');
            if ((end < 0 ? rest.Length : end) > LongestWord)
                return true;
            rest = end < 0 ? [] : rest[(end + 1)..];
        }
        return tail.Count("<brk "u8) > MostBreaks;
    }

    /// <summary>Cuts what is too long behind the cells of a sheet, and leaves the page breaks out that are too many.</summary>
    static bool Words(XElement root)
    {
        var changed = false;
        foreach (var element in root.Elements().Where(e => e.Name.LocalName != "sheetData").DescendantsAndSelf())
        {
            switch (element.Name.LocalName)
            {
                case "hyperlink":
                    changed |= Shorten(element.Attribute("tooltip")) | Shorten(element.Attribute("location"), LongestPlace) | Shorten(element.Attribute("display"), LongestPlace);
                    break;
                case "dataValidation":
                    changed |= Shorten(element.Attribute("prompt")) | Shorten(element.Attribute("error"));
                    break;
                case "headerFooter":
                    foreach (var line in element.Elements())
                    {
                        if (XString.Decode(line.Value) is { Length: > LongestWord } text)
                        {
                            line.Value = XString.Encode(Cut(text, LongestWord));
                            changed = true;
                        }
                    }
                    break;
                case "rowBreaks" or "colBreaks":
                    var breaks = element.Elements().ToList();
                    if (breaks.Count > MostBreaks)
                    {
                        breaks.Skip(MostBreaks).Remove();
                        element.SetAttributeValue("count", MostBreaks);
                        element.SetAttributeValue("manualBreakCount", breaks.Take(MostBreaks).Count(b => (string?)b.Attribute("man") is "1" or "true"));
                        changed = true;
                    }
                    break;
            }
        }
        return changed;
    }

    static bool Shorten(XAttribute? word, int most = LongestWord)
    {
        if (word == null || XString.Decode(word.Value) is not { } text || text.Length <= most)
            return false;
        word.Value = XString.Encode(Cut(text, most));
        return true;
    }

    /// <summary>The number of an attribute; not a number where there is none.</summary>
    static double Number(XAttribute? value) => value != null && double.TryParse(value.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : double.NaN;
}
