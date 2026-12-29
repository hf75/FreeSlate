using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Citations;

namespace FreeSlate.Odf;

/// <summary>
/// Citations of Word's as the marks of a bibliography. Programs show the short name of a mark between the signs all marks of a text have
/// round them, or a number, and pass over what the file says it shows (measured with LibreOffice). So the short name is what Word shows
/// between its brackets; a citation that shows more than its source is written as LibreOffice keeps those of Word's: the field's code as
/// the short name, and what it shows as the title.
/// </summary>
sealed partial class OdtWriter
{
    /// <summary>How the text cites.</summary>
    /// <param name="Before">What stands before the short name of a source, and behind it.</param>
    /// <param name="Numbered">Whether the citations are numbers in the order of their sources.</param>
    sealed record Citing(SourceList Sources, string Before, string After, bool Numbered)
    {
        readonly Dictionary<string, string> names = new(StringComparer.Ordinal);

        /// <summary>Whether a short name tells a source from all others the text has cited so far.</summary>
        public bool Names(string name, Source source) => names.TryAdd(name, source.Tag) || names[name] == source.Tag;
    }

    Citing? citing;

    /// <summary>The part of the document that holds its sources.</summary>
    string? SourcesText() => context.Package.Relationships(context.MainPart).Where(r => !r.External && r.Is("customXml") && context.Package.Exists(r.Target))
        .Select(r => Encoding.UTF8.GetString(context.Package.ReadBytes(r.Target)).TrimStart('\uFEFF')).FirstOrDefault(t => t.Contains(SourceList.Namespace, StringComparison.Ordinal) && SourceList.Read(t) != null);

    Citing Cites()
    {
        if (citing != null)
            return citing;
        var sources = SourcesText() is { } text && SourceList.Read(text) is { } list ? list : new SourceList([]);
        var found = context.Document?.Root is { } root ? CitationsIn(root).ToList() : [];
        var plain = found.Select(f => (Source: Plain(f.Code, sources), f.Shown, f.Identifier)).ToList();
        // The numbers of the sources in the order they are first cited in.
        var order = new List<string>();
        var numbered = plain.Count > 0;
        foreach (var (source, shown, identifier) in plain)
        {
            if (source != null && !order.Contains(source.Tag))
                order.Add(source.Tag);
            numbered &= source != null && Bracketed(shown) is var (_, inner, _) && inner == (order.IndexOf(source.Tag) + 1).ToString(CultureInfo.InvariantCulture) && identifier != inner;
        }
        // The signs most have; in a file that has marks of its own those they are shown with.
        var signs = plain.Where(p => p.Identifier is { Length: > 0 } own && p.Shown.Contains(own, StringComparison.Ordinal))
            .Select(p => (Before: p.Shown[..p.Shown.IndexOf(p.Identifier!, StringComparison.Ordinal)], After: p.Shown[(p.Shown.IndexOf(p.Identifier!, StringComparison.Ordinal) + p.Identifier!.Length)..])).ToList();
        if (signs.Count == 0)
            signs = marking ? [("[", "]")] : plain.Where(p => p.Source != null).Select(p => Bracketed(p.Shown)).Select(b => (b.Before, b.After)).ToList();
        var (before, after) = signs.Count == 0 ? ("[", "]") : signs.GroupBy(s => s).OrderByDescending(g => g.Count()).First().Key;
        return citing = new Citing(sources, before, after, numbered);
    }

    /// <summary>What a citation shows, without the brackets round it.</summary>
    static (string Before, string Inner, string After) Bracketed(string shown) =>
        shown.Length > 2 && "([{\u27E8".IndexOf(shown[0]) is >= 0 and var at && shown[^1] == ")]}\u27E9"[at] ? (shown[..1], shown[1..^1], shown[^1..]) : ("", shown, "");

    /// <summary>The source a citation names that asks for nothing else.</summary>
    static Source? Plain(string code, SourceList sources) =>
        CitationRequest.Parse(code, sources) is { Sources: [{ Pages: null, Volume: null, Prefix: null, Suffix: null, NoAuthor: false, NoYear: false, NoTitle: false } only] } ? only.Source : null;

    /// <summary>The citations of a part, in order: their codes, what they show, and the short name of the mark they were read from.</summary>
    static IEnumerable<(string Code, string Shown, string? Identifier)> CitationsIn(XElement root)
    {
        var open = new Stack<(StringBuilder Code, StringBuilder Shown, XElement Begin)>();
        var showing = new Stack<bool>();
        foreach (var e in root.Descendants())
        {
            switch (e.Name.LocalName)
            {
                case "fldSimple" when e.Attr("instr") is { } code && FieldInline.TypeOf(code) == "CITATION":
                    yield return (code, string.Concat(e.Descendants(W + "t").Select(t => t.Value)), null);
                    break;
                case "fldChar" when e.Attr("fldCharType") == "begin":
                    open.Push((new(), new(), e));
                    showing.Push(false);
                    break;
                case "fldChar" when open.Count > 0 && e.Attr("fldCharType") == "separate":
                    showing.Pop();
                    showing.Push(true);
                    break;
                case "fldChar" when open.Count > 0 && e.Attr("fldCharType") == "end":
                    var (said, shown, begin) = open.Pop();
                    showing.Pop();
                    if (FieldInline.TypeOf(said.ToString()) == "CITATION")
                        yield return (said.ToString(), shown.ToString(), Original(begin, said.ToString()));
                    break;
                case "instrText" when open.Count > 0 && !showing.Peek():
                    open.Peek().Code.Append(e.Value);
                    break;
                case "t" when open.Count > 0 && showing.Peek():
                    open.Peek().Shown.Append(e.Value);
                    break;
            }
        }
    }

    /// <summary>The mark a citation becomes.</summary>
    XElement CitationOf(XElement? begin, string code, string shown)
    {
        var cites = Cites();
        XElement Mark(string identifier, Source? source, bool titled) => new(OdfNs.Text + "bibliography-mark", new XAttribute(OdfNs.Text + "identifier", identifier),
            source != null ? OdfSources.Write(source, titled) : new XAttribute(OdfNs.Text + "bibliography-type", "misc"), titled ? null : new XAttribute(OdfNs.Text + "title", shown),
            titled && !marking && code.Trim() != OdfWords.Naming(identifier) ? new XAttribute(Wml.Own + "code", code.Trim()) : null, shown);
        if (Plain(code, cites.Sources) is { } plain)
        {
            var original = Original(begin, code);
            if (original != null && (shown == cites.Before + original + cites.After || marking && !shown.Contains(original, StringComparison.Ordinal) && Bracketed(shown).Inner.All(char.IsAsciiDigit)))
                return Mark(original, plain, titled: true);
            if (cites.Numbered)
                return Mark(plain.Tag, plain, titled: true);
            if (shown.Length > cites.Before.Length + cites.After.Length && shown.StartsWith(cites.Before, StringComparison.Ordinal) && shown.EndsWith(cites.After, StringComparison.Ordinal)
                && shown[cites.Before.Length..^cites.After.Length] is var name && cites.Names(name, plain))
                return Mark(name, plain, titled: true);
        }
        return Mark(code, CitationRequest.Parse(code, cites.Sources)?.Sources[0].Source, titled: false);
    }

    /// <summary>Says how the marks are shown, where there are any.</summary>
    void AddCitationSettings()
    {
        if (citing is not { } cites)
            return;
        output.Common.Add(new XElement(OdfNs.Text + "bibliography-configuration", new XAttribute(OdfNs.Text + "prefix", cites.Before), new XAttribute(OdfNs.Text + "suffix", cites.After),
            cites.Numbered ? new XAttribute(OdfNs.Text + "numbered-entries", "true") : null, new XAttribute(OdfNs.Text + "sort-by-position", cites.Numbered ? "true" : "false")));
    }
}
