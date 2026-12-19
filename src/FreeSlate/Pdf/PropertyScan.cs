using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A zero-based byte position in one decoded stream. ProgramOffset counts
    /// the separating line breaks inserted when joining an array of page contents.</summary>
    public sealed record PdfContentPosition(int? StreamObject, int Offset, int ProgramOffset, int OperatorIndex);

    /// <summary>One resource invocation. Parent links point outward to the caller.
    /// GlyphOffset is a byte offset within one string, including a string in a TJ array.</summary>
    public sealed record PdfProgramUse(int Instance, string Kind, int? ObjectNumber, PdfContentPosition? CalledAt,
        int? AnnotationIndex, string? Appearance, int? TextPart, int? GlyphOffset, PdfProgramUse? Parent);

    /// <summary>The opening and closing operator positions and the span of bytes between
    /// them. A DP point has no closing operator. Depth counts surrounding marked sequences.</summary>
    public sealed record PdfMarkedRange(PdfProgramUse Program, int Depth, PdfContentPosition Operands,
        PdfContentPosition Operator, PdfContentPosition BodyStart, PdfContentPosition? End,
        IReadOnlyList<int> MarkedContentIds);

    /// <summary>Use of a property dictionary in a page or nested program. A property
    /// declaration alone never creates a use. A null name denotes an inline dictionary.</summary>
    public sealed record PdfPropertyUse(int Page, string Tag, string? Name, int? PropertyObject,
        int? MetadataObject, int AssociatedFileCount, PdfMarkedRange Range);

    public sealed partial class PdfDocument
    {
        /// <summary>Find actual property list invocations, including hidden layers
        /// and alternate appearance states, in calling order. The page is one-based.</summary>
        public IReadOnlyList<PdfPropertyUse> MarkedProperties(int pageNumber, CancellationToken token = default)
        {
            CheckExtraction();
            var reader = ReadProperties(pageNumber, token);
            return reader.Uses.Select(u => u.Location).ToArray();
        }

        PropertyScan ReadProperties(int pageNumber, CancellationToken token)
        {
            var scan = new PropertyScan(file, pageNumber, token);
            new Interpreter(file, fonts, hidden, Page(pageNumber), _ => null)
                .FindPageLayers(new Interpreter.LayerScan { Properties = scan });
            scan.Uses.Sort((left, right) => left.Ordinal.CompareTo(right.Ordinal));
            return scan;
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed class PropertyScan(PdfFile file, int page, CancellationToken token)
    {
        internal readonly List<(int Ordinal, Dict Properties, PdfPropertyUse Location)> Uses = [];
        int instances, order, work = 2_000_000;
        long names = 16 * 1024 * 1024;
        internal void Charge()
        {
            token.ThrowIfCancellationRequested();
            if (--work < 0) throw new InvalidDataException("PDF marked property budget.");
        }

        internal PdfProgramUse Program(string kind, int? owner, PdfProgramUse? parent = null,
            PdfContentPosition? caller = null, int? annotation = null, string? appearance = null,
            int? part = null, int? glyph = null)
        {
            Charge();
            return new(instances++, kind, owner, caller, annotation, appearance, part, glyph, parent);
        }

        internal sealed class Sequence(PropertyScan scan, PdfProgramUse origin,
            List<(int Start, int? Number)>? spans)
        {
            sealed record Open(int Ordinal, Dict Properties, string Tag, string? Name, int Depth,
                PdfContentPosition Operands, PdfContentPosition Operator, PdfContentPosition Body)
            {
                internal readonly List<int> Ids = [];
            }

            readonly Stack<Open?> stack = [];
            int ordinal = -1;
            public PdfContentPosition? Current { get; private set; }

            PdfContentPosition At(int offset)
            {
                if (spans is not { Count: > 0 }) return new(origin.ObjectNumber, offset, offset, ordinal);
                int lo = 0, hi = spans.Count;
                while (lo + 1 < hi)
                {
                    int mid = (lo + hi) / 2;
                    if (spans[mid].Start <= offset) lo = mid;
                    else hi = mid;
                }
                return new(spans[lo].Number, offset - spans[lo].Start, offset, ordinal);
            }

            public void Visit(string op, int first, int at, int after, List<object?> args, Dict? props)
            {
                scan.Charge();
                ordinal++;
                Current = At(at);
                if (op == "EMC")
                {
                    if (stack.TryPop(out var previous) && previous != null) Emit(previous, Current);
                    return;
                }
                if (op is not ("BDC" or "BMC" or "DP")) return;
                if (stack.Count >= 256) throw new InvalidDataException("PDF marked property depth limit.");
                Open? open = null;
                if (op != "BMC" && props != null && args.Count == 2 && args[0] is string tag)
                {
                    string? name = args[1] as string;
                    if ((scan.names -= tag.Length + (name?.Length ?? 0)) < 0)
                        throw new InvalidDataException("PDF property name budget.");
                    open = new(scan.order++, props, tag, name, stack.Count, At(first), Current, At(after));
                    if (scan.Resolve(props.Get("MCID")) is double n && n is >= 0 and <= int.MaxValue && (int)n == n)
                    {
                        open.Ids.Add((int)n);
                        foreach (var active in stack)
                        {
                            scan.Charge();
                            active?.Ids.Add((int)n);
                        }
                    }
                }
                if (op is "BMC" or "BDC") stack.Push(open);
                else if (open != null) Emit(open, null);
            }

            void Emit(Open item, PdfContentPosition? closing)
            {
                if (scan.Uses.Count >= 100000) throw new InvalidDataException("PDF property count limit.");
                var properties = item.Properties;
                var range = new PdfMarkedRange(origin, item.Depth, item.Operands, item.Operator,
                    item.Body, closing, item.Ids.AsReadOnly());
                int count = item.Tag == "AF" && closing != null && item.Name != null
                    ? scan.Associations(properties) : 0;
                var location = new PdfPropertyUse(scan.Page, item.Tag, item.Name, properties.Number,
                    (scan.Resolve(properties.Get("Metadata")) as Dict)?.Number, count, range);
                scan.Uses.Add((item.Ordinal, properties, location));
            }
        }

        int Page => page;
        object? Resolve(object? item) => file.Resolve(item);
        int Associations(Dict properties)
        {
            var items = file.Array(properties.Get("MCAF"));
            foreach (var raw in items)
            {
                Charge();
                if (file.Dictionary(raw) is not { Stream: null } spec || file.Name(spec.Get("AFRelationship")).Length == 0)
                    return 0;
            }
            return items.Length;
        }
    }
}
