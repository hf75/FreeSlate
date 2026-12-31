namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Physical glyphs stay in paint order. The three text views share
    // storage until a marked span actually distinguishes them.
    readonly TextFlow text = new();
    TextFlow? semantic, expanded;
    readonly Dictionary<(Dict? Stream,int Id),(MarkedText Normal,MarkedText Expanded)> alternateSpans = [];
    readonly List<(Dict? Stream,int Id)> spanKeys = [];
    int patternDepth;
    /// <summary>The text so far, in the order in which it is drawn.</summary>
    internal string TextSoFar => text.ToString();
    string? spanLanguage;
    bool structuralRun;
    bool? markedDocument;

    readonly record struct MarkedScope(bool Visible,bool Reverse,string Tag,Dict? Properties,
                                      TextFlow.Mark Start,TextFlow.Mark Logical,TextFlow.Mark Expanded,int Keys,StructureScope Structure,string? Language,int Cells,bool Structured);

    MarkedScope BeginSpan(bool visible,bool reverse,string tag,Dict? properties) =>
        new(visible,reverse,tag,properties,text.Position,(semantic ?? text).Position,
            (expanded ?? semantic ?? text).Position,spanKeys.Count,structureScope,spanLanguage,TextAreas?.Count ?? 0,structuralRun);

    void AddText(string value,bool line,bool gap = false)
    {
        // 14.8.2.5 (1.7) and 14.8.2.6.2 (2.0). Inside a tagged item
        // physical line advances do not supply a word boundary. Preserve
        // authored separators, including hard/soft hyphens and explicit
        // line breaks. The physical view and its glyph offsets stay intact.
        bool logicalLine=line;
        gap = gap && !line && text.Joins(value);
        bool logicalGap=gap;
        if ((line || gap) && structuralRun && (markedDocument ??=
            file.Resolve(file.Dictionary(file.Catalog.Get("MarkInfo"))?.Get("Marked")) is true))
        {
            semantic ??= text.Clone();
            logicalLine=logicalGap=false;
        }
        text.Add(value,line,language:spanLanguage,gap:gap);
        semantic?.Add(value,logicalLine,language:spanLanguage,gap:logicalGap);
        expanded?.Add(value,logicalLine,language:spanLanguage,gap:logicalGap);
    }

    // Only the character codes inside each show string are in reverse
    // order. Do not reverse a Unicode sequence mapped from a single code,
    // a line separator, the offsets in TJ or neighbouring show strings.
    void ReverseCodes(List<string> run, int length)
    {
        text.Reverse(run,length);
        TextAreas?.Reverse(text.Length,length);
        semantic?.Reverse(run,length);
        expanded?.Reverse(run,length);
    }

    void EndSpan(MarkedScope span,Dict? owner)
    {
        string? Value(string key,ref List<PdfTextLanguageRange>? ranges)
        {
            if (file.Resolve(span.Properties?.Get(key)) is not byte[] bytes) return null;
            if (bytes.AsSpan().Contains((byte)27)) ranges = [];
            return file.DecodeTextString(bytes,ranges:ranges);
        }
        List<PdfTextLanguageRange>? ranges = null, longRanges = null;
        string? actual = Value("ActualText",ref ranges);
        string? alternative = actual == null ? Value("Alt",ref ranges) : null;
        string? expansion = actual == null ? Value("E",ref longRanges) : null;
        bool artifact = span.Tag == "Artifact";
        if (actual != null)
        {
            text.Replace(span.Start,actual,TextKind.Actual,spanLanguage,ranges);
            TextAreas?.Replace(span.Cells,text.Length,actual.Length);
            semantic?.Replace(span.Logical,actual,TextKind.Actual,spanLanguage,ranges);
            expanded?.Replace(span.Expanded,actual,TextKind.Actual,spanLanguage,ranges);
            lastLetterEnd = -1;
        }
        if (artifact) { alternative = expansion = ""; ranges = longRanges = null; }
        if (alternative != null || expansion != null)
        {
            expanded ??= (semantic ?? text).Clone();
            if (alternative != null)
            {
                semantic ??= text.Clone();
                semantic.Replace(span.Logical,alternative,TextKind.Alternate,spanLanguage,ranges);
            }
            expanded.Replace(span.Expanded,expansion ?? alternative!,
                expansion != null ? TextKind.Expansion : TextKind.Alternate,spanLanguage,expansion != null ? longRanges : ranges);
        }

        double id = file.Resolve(span.Properties?.Get("MCID")) as double? ?? -1;
        bool numbered = id >= 0 && id <= int.MaxValue && id == (int)id;
        // An unnumbered replacement may enclose several numbered pieces,
        // including an invocation of a form with its own local MCIDs.
        // Consume the replacement once, never the substituted glyphs.
        if (spanKeys.Count > span.Keys && (actual != null || alternative != null || expansion != null))
        {
            for (int i = span.Keys; i < spanKeys.Count; i++)
            {
                var key = spanKeys[i];
                var (normal,longForm) = alternateSpans[key];
                bool first = i == span.Keys && !numbered;
                if (alternative != null || actual != null)
                    normal = longForm = new(first ? alternative ?? actual! : "",
                        alternative != null ? TextKind.Alternate : TextKind.Actual) { Languages = first ? ranges : null };
                if (expansion != null) longForm = new(first ? expansion : "",TextKind.Expansion) { Languages = first ? longRanges : null };
                alternateSpans[key] = (normal,longForm);
            }
        }
        if (!numbered) return;
        TextAreas?.Enclose(owner,(int)id,span.Cells);
        var raw = text.Capture(span.Start,ref captured);
        if (owner == null) marked[(int)id] = raw.Value;
        else formText[(owner,(int)id)] = raw.Value;
        var plain = semantic == null ? raw : semantic.Capture(span.Logical,ref captured);
        var full = expanded == null ? plain : expanded.Capture(span.Expanded,ref captured);
        if (spanKeys.Count >= 1_000_000) throw new InvalidDataException("Marked content limit.");
        spanKeys.Add((owner,(int)id));
        alternateSpans[(owner,(int)id)] = (plain,full);
    }
}
