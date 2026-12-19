using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>Isolate paint inside the zero-based MarkedProperties entry.
        /// Keeps the graphics state, clips, masks, glyph placement, selected annotation
        /// state and layer visibility. A non-painting sequence has empty coverage.
        /// Other paint, including later objects that could obscure this one, is absent.</summary>
        public PageScene MarkedScene(int pageNumber, int propertyIndex, CancellationToken token = default)
        {
            CheckExtraction();
            var items = ReadProperties(pageNumber, token).Uses;
            if ((uint)propertyIndex >= (uint)items.Count) throw new ArgumentOutOfRangeException(nameof(propertyIndex));
            var range = items[propertyIndex].Location.Range;
            if (range.End == null) throw new ArgumentException("Expected a complete marked sequence.", nameof(propertyIndex));
            var selection = new PaintSelection(range, token);
            return RenderPage(Page(pageNumber), pageNumber, false, selection: selection).Scene;
        }
    }
}

namespace FreeSlate.Pdf
{
    // Match lexical invocation paths. Counting executed streams instead would
    // shift every following instance when an optional-content group is hidden.
    sealed class PaintSelection
    {
        internal readonly record struct Frame(int Depth, int At, bool All)
        {
            internal static Frame Outside => new(-1, -1, false);
        }

        readonly PdfProgramUse[] path;
        readonly int first, end;
        readonly (int First,int End)[]? intervals;
        readonly CancellationToken token;
        internal Frame Current = Frame.Outside;
        internal int? Annotation;
        internal string? Appearance;
        internal int TextPart, GlyphOffset;

        internal PaintSelection(PdfMarkedRange range, CancellationToken cancellation)
        {
            var stack = new Stack<PdfProgramUse>();
            for (var call = range.Program; call != null; call = call.Parent) stack.Push(call);
            path = stack.ToArray();
            (first, end, token) = (range.BodyStart.ProgramOffset, range.End!.ProgramOffset, cancellation);
        }

        // A structure can own disjoint page-level sequences. Their
        // physical operator order can differ from logical K order.
        internal PaintSelection(IReadOnlyList<PdfMarkedRange> ranges,CancellationToken cancellation)
        {
            token=cancellation;
            path=[ranges[0].Program];
            intervals=ranges.Select(r=>(r.BodyStart.ProgramOffset,r.End!.ProgramOffset)).ToArray();
        }

        bool Within(int at)
        {
            if (intervals==null) return at>=first && at<end;
            int lo=0,hi=intervals.Length;
            while (lo<hi)
            {
                int mid=lo+(hi-lo)/2;
                if (intervals[mid].First<=at) lo=mid+1;
                else hi=mid;
            }
            return lo>0 && at<intervals[lo-1].End;
        }

        internal bool Paint => Current.All || Current.Depth == path.Length - 1 && Within(Current.At);

        internal void Seek(int offset)
        {
            token.ThrowIfCancellationRequested();
            Current = Current with { At = offset };
        }

        internal bool Calls(string kind, int? number, Frame parent)
        {
            int depth = parent.Depth + 1;
            if (parent.Depth < 0 || depth >= path.Length) return false;
            var next = path[depth];
            return next.Kind == kind && next.ObjectNumber == number && next.CalledAt?.ProgramOffset == parent.At &&
                (kind != "Type3" || next.TextPart == TextPart && next.GlyphOffset == GlyphOffset);
        }

        internal void Enter(Dict? owner, string kind, Frame? brush)
        {
            var parent = brush ?? Current;
            if (owner == null || kind is "Appearance" or "Icon")
            {
                var root = path[0];
                Current = root.Kind == kind && root.AnnotationIndex == Annotation &&
                    (owner == null || root.ObjectNumber == owner.Number && root.Appearance == Appearance)
                    ? new(0, -1, false) : Frame.Outside;
            }
            else if (Calls(kind, owner.Number, parent))
                Current = new(parent.Depth + 1, -1, false);
            else
                // Preserve auxiliary masks in full, even if gs occurred
                // before the selected sequence. Selection within a mask
                // restricts it instead to the requested program fragment.
                Current = new(-1, -1, kind == "SoftMask" || Paint);
        }
    }
}
