namespace FreeSlate.Pdf;

// F.3. Physical ordering and ownership are independent from the page tree.
// Use verified parser intervals so tokens inside stream payloads never count.
sealed partial class PdfFile
{
    readonly record struct LinearIndex(int Runs, int First, int Count);
    readonly Dictionary<int,LinearIndex> linearIndexes = [];

    void NoteLinearIndex(int at, int runs, int first, int count) =>
        linearIndexes[at] = new(runs, first, count);

    internal static bool DirectLinearValues(Dict dict, bool hint) =>
        dict.Get("Metadata") == null && dict.Get("AF") == null &&
        dict.All(kv => hint && kv is { Key:"Length", Value:Reference } || !StoredReferences(kv.Value).Any());

    void LinearIssue(string clause, string code, string message, int? id = null, int? offset = null)
    {
        var saved = diagnostics!.ObjectNumber;
        diagnostics.ObjectNumber = id;
        diagnostics.Add(clause, code, message, offset:offset);
        diagnostics.ObjectNumber = saved;
    }

    int LinearOffset(int id)
    {
        if (!index.TryGetValue(id, out var address)) return -1;
        if (address.Container != 0 && !index.TryGetValue(address.Container, out address)) return -1;
        return address.Container == 0 ? address.Offset : -1;
    }

    internal void CheckLinearHeader(PdfLinearization? header)
    {
        if (physical == null || diagnostics!.Recovered) return;
        var prefix = new Lexer(data);
        prefix.Skip();
        int at = prefix.Position;
        if (!physical.TryGetValue(at, out var item) || item.Object is not { } entry ||
            cache.GetValueOrDefault(entry.Id) is not Dict parameter || parameter.Get("Linearized") == null)
            return;
        // A length mismatch is explicitly an ordinary PDF, including an
        // earlier linearized save followed by an incremental update (G.7).
        if (IntegerValue(parameter.Get("L")) && (double)parameter.Get("L")! != data.Length) return;
        if (parameter.Get("Linearized") is double version && (version < 1 || version >= 2))
        {
            diagnostics.Add("F.3.3","LinearVersion","Unsupported linearization major version.","Limitation",at);
            return;
        }
        if (!DirectLinearValues(parameter, false))
            LinearIssue("F.3.3","LinearDirect","Use only direct values in the linearization dictionary.",entry.Id);
        if (item.End > 1024 || item.Section || parameter.Stream != null)
            LinearIssue("F.3.3","LinearPrefix","Keep the entire parameter dictionary in the first 1024 bytes.",entry.Id);
        if (diagnostics.Header == "1.0" || Version == "2.0" && diagnostics.Header == "1.1")
            LinearIssue("F.3.2","LinearHeader","The version is too early for a linearized PDF.",entry.Id);
        if (!CurrentLinearization || Revisions is not [{ CrossReferenceOffset: int front }])
        {
            LinearIssue("F.3.1","LinearSections","Expected exactly one first-page index paired with one main index.",entry.Id);
            return;
        }
        if (header == null)
        {
            LinearIssue("F.3.3","LinearParameters","Check direct integer parameters, hint ranges, first page and page count.",entry.Id);
            return;
        }
        if (!sectionDictionaries.TryGetValue(front,out var leading) || leading.Get("Prev") is not double previous ||
            !sectionDictionaries.TryGetValue((int)previous,out var tail)) return;
        int main = (int)previous;
        var upper = linearIndexes[front];
        var lower = linearIndexes[main];
        prefix.Position = item.End;
        prefix.Skip();
        if (front != prefix.Position || upper.Runs != 1 || upper.First != entry.Id || leading.Get("Root") is not Reference ||
            !IntegerValue(leading.Get("Size")) || Num(leading.Get("Size")) != (long)upper.Count + lower.Count)
            LinearIssue("F.3.4","LinearFirstIndex","Expected one contiguous first-page subsection, the combined Size and an indirect Root immediately after the parameters.",offset:front);
        if (lower.Runs != 1 || lower.First != 0 || lower.Count != upper.First || tail.Get("Prev") != null ||
            !index.TryGetValue(0,out var zero) || zero.Offset >= 0)
            LinearIssue("F.3.11","LinearMainIndex","The main subsection must start with free object 0, end before the first-page range and have no Prev.",offset:main);
        if (Version != "2.0" && tail.Keys.Any(k => k != "Size" && k != "XRefStm" &&
            (tail.Stream == null || k is not ("Type" or "Length" or "W" or "Index" or "Filter" or "DecodeParms" or "DL"))))
            LinearIssue("F.3.11","LinearMainTrailer","Only Size and required index representation entries belong in the PDF 1.7 main trailer.",offset:main);

        // T points to the byte before row zero for a table, or to the
        // main xref stream object itself. It is not necessarily equal to Prev.
        int wanted = main;
        if (tail.Stream == null)
        {
            var lex = new Lexer(data,main);
            if (lex.Take("xref"u8))
            {
                lex.Integer();
                lex.Integer();
                lex.Skip();
                wanted = lex.Position - 1;
            }
        }
        if (header.MainIndex != wanted)
            LinearIssue("F.3.3","LinearMainPosition","T does not identify the main table's first row or the main cross-reference stream.",entry.Id);
        if (header.FirstPageEnd > main || LinearOffset(header.FirstPageObject) < front ||
            LinearOffset(header.FirstPageObject) >= header.FirstPageEnd)
            LinearIssue("F.3.3","LinearFirstEnd","E must follow the first page and precede the main index.",entry.Id);

        HashSet<int> protectedIds = [entry.Id];
        foreach (var range in header.HintStreams)
        {
            if (physical.TryGetValue(range.Offset, out var hint) && hint.Object is { } id &&
                cache.GetValueOrDefault(id.Id) is Dict { Stream:not null } d)
            {
                protectedIds.Add(id.Id);
                CheckHintInterval(range, id.Id, d, hint.End);
            }
            else LinearIssue("F.3.6","LinearHintStart","H must point to an indexed hint stream object.",offset:range.Offset);
        }
        int firstHint = index.Count - header.HintStreams.Count;
        if (protectedIds.Any(id => id != entry.Id && id < firstHint))
            LinearIssue("F.3.6","LinearHintNumbers","Hint stream identifiers must occupy the highest first-page object numbers.",entry.Id);
        int[] firstCompressed = [int.MaxValue, int.MaxValue], lastLoose = [-1,-1];
        foreach (var (id,address) in index)
        {
            if (id == 0) continue;
            diagnostics.Cancellation.ThrowIfCancellationRequested();
            int half = id < upper.First ? 0 : 1;
            if (address.Offset < 0)
                LinearIssue(half==0 ? "F.3.11" : "F.3.4","LinearFreeEntry","Only object zero may be free.",id);
            if (address.Generation != 0)
                LinearIssue("F.3.1","LinearGeneration","Linearized objects require generation zero.",id);
            if (address.Container != 0)
            {
                firstCompressed[half] = Math.Min(firstCompressed[half],id);
                if (id == Catalog.Number || cache.GetValueOrDefault(id) is Dict page && page.Get("Type") is "Page")
                    LinearIssue("F.3.1","LinearCompressedObject","Page objects and the catalog must remain outside object streams.",id);
            }
            else if (!protectedIds.Contains(id)) lastLoose[half] = Math.Max(lastLoose[half],id);
            if (cache.TryGetValue(id,out var node)) CheckReferences(id,StoredValue(id,node));
        }
        for (int i=0; i<2; i++)
            if (firstCompressed[i] < lastLoose[i])
                LinearIssue("F.3.1","LinearCompressedRange","Put compressed objects at the high end of each index range.",firstCompressed[i]);
        foreach (var dict in sectionDictionaries.Values) CheckReferences(dict.Number,dict);

        void CheckReferences(int? source, object? node)
        {
            foreach (var reference in StoredReferences(node))
                if (protectedIds.Contains(reference.Id))
                {
                    bool parameters = reference.Id == entry.Id;
                    LinearIssue(parameters ? "F.3.3" : "F.3.6", parameters ? "LinearParameterReference" : "LinearHintReference",
                        "The document may not refer to the linearization dictionary or a hint stream.",source);
                }
        }
    }

    void CheckHintInterval(PdfHintRange range, int id, Dict dictionary, int end)
    {
        if (!DirectLinearValues(dictionary,true))
            LinearIssue("F.3.6","LinearHintDirect","Only Length may be indirect in a hint dictionary.",id);
        int stop = range.Offset + range.Length;
        var lexer = new Lexer(data,end);
        if (dictionary.Get("Length") is Reference length)
        {
            lexer.Skip();
            if (lexer.Position != LinearOffset(length.Id) || !physical!.TryGetValue(lexer.Position,out var next) ||
                next.Object != length || next.End > stop || !IntegerValue(cache.GetValueOrDefault(length.Id)))
            {
                LinearIssue("F.3.3","LinearHintLength","An indirect hint length must immediately follow the stream within H.",id);
                return;
            }
            lexer.Position = next.End;
        }
        if (lexer.Position <= stop)
        {
            lexer.End = stop;
            lexer.Skip();
        }
        if (lexer.Position != stop)
            LinearIssue("F.3.3","LinearHintExtent","The hint interval must contain just the hint and any indirect length object.",id);
    }
}
