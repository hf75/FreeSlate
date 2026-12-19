using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A spoken alternate for a UTF-16 range. A consumer can read Alias
/// as plain text in the language of that range.</summary>
public sealed record PdfPronunciationAlias(int Start,int Length,string Alias);

public sealed partial class PdfDocument
{
    SpeechLexicon? speechLexicon;

    // ISO 32000-2, Table 354 and 14.9.6. Read only the embedded variant of a
    // file specification. Neither the file name nor any XML URI is fetched.
    SpeechLexicon PronunciationHints()
    {
        if (speechLexicon != null) return speechLexicon;
        var index = new SpeechLexicon();
        if (file.Version == "2.0" && file.Dictionary(file.Catalog.Get("StructTreeRoot")) is { } root)
        {
            var seen = new HashSet<Dict>();
            long bytes = 8_000_000;
            int files = 0;
            foreach (var raw in file.Array(root.Get("PronunciationLexicon")))
            {
                if (++files > 4096)
                {
                    file.Diagnostics?.Add("14.7.2","structure.lexiconLimit","Pronunciation resource limit.","Limitation");
                    break;
                }
                if (raw is not Reference r || file.Dictionary(raw) is not { Stream:null } spec) continue;
                var ef = file.Dictionary(spec.Get("EF"));
                var stream = file.FileKeys().Select(key => file.Dictionary(ef?.Get(key)))
                    .FirstOrDefault(candidate => candidate != null);
                if (stream?.Stream == null || stream.OpenEmbedded != null || file.Resolve(stream.Get("F")) != null)
                {
                    file.Diagnostics?.Advise("UnavailablePronunciationLexicon",
                        "Only an accessible embedded lexicon can supply pronunciation hints.",r.Id,"14.7.2");
                    continue;
                }
                if (!seen.Add(stream)) continue;
                try
                {
                    file.CheckAssetGrant(stream);
                    var data = file.Decode(stream);
                    if ((bytes -= data.Length) < 0) throw new NotSupportedException("Pronunciation lexicon byte limit.");
                    index.Read(data);
                }
                catch (Exception ex) when (ex is XmlException or FormatException)
                {
                    if (file.Validating)
                        file.ContentViolation("14.7.2","structure.lexiconXml",
                            "The embedded pronunciation lexicon does not match PLS 1.0.",stream.Number ?? r.Id);
                }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
                {
                    file.Diagnostics?.Add("14.7.2","structure.lexiconLimit",
                        "The embedded pronunciation lexicon could not be processed.","Limitation");
                    if (ex is NotSupportedException) break;
                }
            }
        }
        return speechLexicon = index;
    }

    sealed class SpeechLexicon
    {
        // W3C PLS 1.0, sections 4.1-4.9. Parse a complete file before adding
        // any entry, so malformed trailing XML cannot supply partial hints.
        static readonly XNamespace Pls = "http://www.w3.org/2005/01/pronunciation-lexicon";
        readonly record struct Pronunciation(string? Alphabet,string Text,bool Preferred);
        readonly record struct Entry(int Order,string Language,Pronunciation Value);
        readonly Dictionary<(int State,char Letter),int> edges = [];
        readonly Dictionary<int,List<Entry>> entries = [];
        int order;

        static void Require(bool ok)
        {
            if (!ok) throw new FormatException("Invalid PLS lexicon.");
        }

        static string Alphabet(string? value)
        {
            if (value == "ipa") return value;
            Require(value != null && value.StartsWith("x-",StringComparison.Ordinal) &&
                value.Length > 2 && value[2..].Split('-').All(part => part.Length > 0 && part.All(char.IsAsciiLetterOrDigit)));
            return value!;
        }

        static void Attributes(XElement element,params XName[] names)
        {
            foreach (var attribute in element.Attributes())
                if (!attribute.IsNamespaceDeclaration && attribute.Name.NamespaceName != "http://www.w3.org/2001/XMLSchema-instance")
                    Require(names.Contains(attribute.Name));
        }

        static void Container(XElement element) =>
            Require(!element.Nodes().OfType<XText>().Any(t => !string.IsNullOrWhiteSpace(t.Value)));

        public void Read(byte[] data)
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing=DtdProcessing.Prohibit, XmlResolver=null,
                MaxCharactersInDocument=8_000_000, IgnoreComments=true, IgnoreProcessingInstructions=true
            };
            using var input = new MemoryStream(data,false);
            using (var scan = XmlReader.Create(input,settings))
            {
                int work = 250_000;
                while (scan.Read())
                    if ((work -= 1+scan.AttributeCount) < 0 || scan.Depth > 64)
                        throw new NotSupportedException("Pronunciation lexicon XML limit.");
            }
            input.Position = 0;
            using var reader = XmlReader.Create(input,settings);
            var root = XElement.Load(reader,LoadOptions.PreserveWhitespace);
            Require(root.Name == Pls+"lexicon" && (string?)root.Attribute("version") == "1.0");
            Attributes(root,"version","alphabet",XNamespace.Xml+"lang",XNamespace.Xml+"base");
            Container(root);
            string language = (string?)root.Attribute(XNamespace.Xml+"lang") ?? "";
            Require(PdfLanguage.Valid(language));
            string alphabet = Alphabet((string?)root.Attribute("alphabet"));
            var choices = new Dictionary<string,Pronunciation>(StringComparer.Ordinal);
            var ids = new HashSet<string>(StringComparer.Ordinal);
            int position = 0;
            foreach (var entry in root.Elements())
            {
                if (entry.Name == Pls+"meta")
                {
                    Attributes(entry,"name","http-equiv","content");
                    Require(position == 0 && !entry.HasElements && string.IsNullOrWhiteSpace(entry.Value) &&
                        entry.Attribute("content") != null && (entry.Attribute("name") != null) != (entry.Attribute("http-equiv") != null));
                    continue;
                }
                if (entry.Name == Pls+"metadata")
                {
                    Require(position == 0);
                    position = 1;
                    continue;
                }
                Require(entry.Name == Pls+"lexeme");
                position = 2;
                Attributes(entry,"role",XNamespace.Xml+"id");
                Container(entry);
                if (entry.Attribute(XNamespace.Xml+"id") is { } id) Require(ids.Add(XmlConvert.VerifyNCName(id.Value)));
                if (entry.Attribute("role") is { } role)
                {
                    var names = role.Value.Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries);
                    Require(names.Length > 0);
                    foreach (string name in names)
                    {
                        var parts = name.Split(':');
                        Require(parts.Length <= 2);
                        foreach (var part in parts) XmlConvert.VerifyNCName(part);
                        if (parts.Length == 2) Require(entry.GetNamespaceOfPrefix(parts[0]) != null);
                    }
                }
                var forms = new List<string>();
                Pronunciation? first = null;
                foreach (var child in entry.Elements())
                {
                    Require(child.Name.Namespace == Pls && !child.HasElements && child.Value.Length > 0);
                    switch (child.Name.LocalName)
                    {
                        case "grapheme": Attributes(child); forms.Add(child.Value); break;
                        case "example": Attributes(child); break;
                        case "alias": case "phoneme":
                            bool alias = child.Name.LocalName == "alias";
                            if (alias) Attributes(child,"prefer");
                            else Attributes(child,"alphabet","prefer");
                            string? prefer = (string?)child.Attribute("prefer");
                            Require(prefer is null or "true" or "false");
                            string? code = alias ? null : Alphabet((string?)child.Attribute("alphabet") ?? alphabet);
                            if (first == null || prefer == "true" && !first.Value.Preferred)
                                first = new(code,child.Value,prefer == "true");
                            break;
                        default: throw new FormatException("Invalid lexeme child.");
                    }
                }
                Require(forms.Count != 0 && first.HasValue);
                foreach (string form in forms)
                    if (!choices.TryGetValue(form,out var old) || !old.Preferred && first!.Value.Preferred)
                        choices[form] = first!.Value;
            }
            foreach (var (form,value) in choices)
            {
                int state = 0;
                foreach (char c in form)
                {
                    if (!edges.TryGetValue((state,c),out int next))
                    {
                        if (edges.Count >= 1_000_000) throw new NotSupportedException("Pronunciation lexicon index limit.");
                        edges[(state,c)] = next = edges.Count+1;
                    }
                    state = next;
                }
                if (!entries.TryGetValue(state,out var values)) entries[state] = values = [];
                values.Add(new(order++,language,value));
            }
        }

        static bool Language(string a,string b) =>
            a.Length == 0 || a.Equals(b,StringComparison.OrdinalIgnoreCase) ||
            a.Length > b.Length && a[b.Length] == '-' && a.StartsWith(b,StringComparison.OrdinalIgnoreCase) ||
            b.Length > a.Length && b[a.Length] == '-' && b.StartsWith(a,StringComparison.OrdinalIgnoreCase);

        static bool Word(string text,int offset)
        {
            if ((uint)offset >= text.Length) return false;
            if (offset > 0 && char.IsLowSurrogate(text[offset])) offset--;
            return Rune.TryGetRuneAt(text,offset,out var rune) && (Rune.IsLetterOrDigit(rune) ||
                Rune.GetUnicodeCategory(rune) is UnicodeCategory.NonSpacingMark or
                    UnicodeCategory.SpacingCombiningMark or UnicodeCategory.ConnectorPunctuation);
        }

        public void Apply(string text,SpeechHints hints)
        {
            if (entries.Count == 0 || text.Length == 0) return;
            // Keep explicit Phoneme ranges intact. Traverse exact graphemes
            // in the original UTF-16 text, respecting language-run boundaries.
            var reserved = hints.Pronunciations.OrderBy(p => p.Start).ToArray();
            int skip = 0, range = 0, work = 32_000_000, characters = 16_000_000;
            for (int i=0; i<text.Length; i++)
            {
                while (skip < reserved.Length && i >= reserved[skip].Start+reserved[skip].Length) skip++;
                if (skip < reserved.Length && i >= reserved[skip].Start)
                {
                    i = reserved[skip].Start+reserved[skip].Length-1;
                    continue;
                }
                if (Word(text,i-1) && Word(text,i)) continue;
                while (range < hints.Languages.Count && hints.Languages[range].Start+hints.Languages[range].Length <= i) range++;
                if (range == hints.Languages.Count) break;
                var run = hints.Languages[range];
                if (i < run.Start) continue;
                int end = run.Start+run.Length;
                if (skip < reserved.Length) end = Math.Min(end,reserved[skip].Start);
                int state = 0, length = 0;
                Entry? winner = null;
                for (int j=i; j<end && edges.TryGetValue((state,text[j]),out state); j++)
                {
                    if (--work < 0) return;
                    if (Word(text,j) && Word(text,j+1) || !entries.TryGetValue(state,out var matching)) continue;
                    foreach (var item in matching)
                    {
                        if (--work < 0) return;
                        if (winner is { } prior && item.Order >= prior.Order) break;
                        if (!Language(run.Language,item.Language)) continue;
                        winner = item;
                        length = j+1-i;
                        break;
                    }
                }
                if (winner is not { Value:var found }) continue;
                if ((characters -= found.Text.Length) < 0 || hints.Aliases.Count+hints.Pronunciations.Count >= 100_000)
                    return;
                if (found.Alphabet == null) hints.Aliases.Add(new(i,length,found.Text));
                else hints.Pronunciations.Add(new(i,length,found.Alphabet,found.Text));
                i += length-1;
            }
            if (reserved.Length != 0 && hints.Pronunciations.Count != reserved.Length)
                hints.Pronunciations.Sort((a,b) => a.Start.CompareTo(b.Start));
        }
    }
}
