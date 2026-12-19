namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Check unused definitions, too. Each indirect object has its own visit.
    // Recurse only into direct descendants, bounded by the parser's nesting
    // limit. A resource name /FunctionType on its own does not identify a
    // function. Never run calculator code with invented input values.
    internal void CheckFunctions(CancellationToken token)
    {
        var functions = new PdfFunctions(this);
        var report = diagnostics!;
        var saved = report.ObjectNumber;
        int work = 0;
        void Inspect(object? item)
        {
            if ((++work & 4095) == 0) token.ThrowIfCancellationRequested();
            if (item is object?[] items)
            {
                foreach (var child in items) Inspect(child);
                return;
            }
            if (item is not Dict dict) return;
            if (dict.Get("FunctionType") is { } raw &&
                (dict.Stream != null || dict.ContainsKey("Domain") || raw is double))
            {
                var type = Num(raw, -1);
                object? valueType = Resolve(raw);
                if (valueType is double && !IntegerValue(valueType))
                    Violation("7.10.1", "function.typeInteger", "FunctionType must be an integer.");
                if (type == 0)
                {
                    if (Array(dict.Get("Size")).Any(item => !IntegerValue(Resolve(item), 1)))
                        Violation("7.10.2", "function.sizeInteger", "Sample counts must be positive integers.");
                    foreach (string key in new[] { "BitsPerSample", "Order" })
                        if (Resolve(dict.Get(key)) is { } parameter && !IntegerValue(parameter, 1))
                            Violation("7.10.2", "function.parameterInteger", $"{key} must be a positive integer.");
                }
                var (clause, code) = type switch
                {
                    0 => ("7.10.2", "function.sampled"),
                    2 => ("7.10.3", "function.exponential"),
                    3 => ("7.10.4", "function.stitching"),
                    4 => ("7.10.5", "function.calculator"),
                    _ => ("7.10.1", "function.definition")
                };
                if (type is 0 or 2 or 3 or 4 && (Version is "1.0" or "1.1" || Version == "1.2" && type != 0))
                    Violation(clause, "function.version", "This function type requires a newer PDF version.");
                try
                {
                    // This is a PDF 2.0 writer constraint. A reader can still
                    // evaluate bounded programs from either edition.
                    int braceDepth = functions.CheckDefinition(dict);
                    if (Version == "2.0" && braceDepth > 255)
                        Violation("7.10.5.3", "function.calculator.nesting",
                            "Type 4 function braces are nested more than 255 levels deep.");
                }
                catch (InvalidDataException ex) when (!ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase) &&
                    !ex.Message.Contains("budget", StringComparison.OrdinalIgnoreCase))
                {
                    Violation(clause, code, ex.Message);
                }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            }
            foreach (var value in dict.Values) Inspect(value);
        }

        try
        {
            foreach (var (id, location) in index)
            {
                token.ThrowIfCancellationRequested();
                if (DecodeBudgetExceeded) break;
                if (location.Offset < 0 || !cache.TryGetValue(id, out var item)) continue;
                report.ObjectNumber = id;
                try { Inspect(item); }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            }
        }
        finally { report.ObjectNumber = saved; }
    }
}
