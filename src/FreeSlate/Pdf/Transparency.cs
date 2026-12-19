using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // A clip changes the destination list, but does not start a transparency group.
    // Keep a prefix, never the live end of a list, to prevent a group replaying itself.
    sealed record Prefix(Prefix? Parent, List<VectorMark> Items, int End);

    static Prefix? Before(State s) => s.Knockout || s.Output.Count == 0 ? s.Backdrop :
        new Prefix(s.Backdrop, s.Output, s.Output.Count);

    List<VectorMark>? Capture(Prefix? prefix)
    {
        if (prefix == null) return null;
        var stack = new Stack<Prefix>();
        for (var p = prefix; p != null; p = p.Parent)
        {
            if ((marks += p.End) > 1_000_000) throw new InvalidDataException("PDF backdrop limit.");
            stack.Push(p);
        }
        var result = new List<VectorMark>();
        foreach (var p in stack)
            for (int i = 0; i < p.End; i++) result.Add(p.Items[i]);
        return result;
    }

    // On a process separation an omitted ink depends on the backdrop even
    // when the explicit BM is Normal (11.7.4.3). Only count paints present
    // on this mark: a split fill and stroke can share one geometry.
    bool RetainsInk(VectorPath path) =>
        processPaints.TryGetValue(path.Shape,out var native) &&
        (path.Fill != null && native.Fill.Keep != 0 || path.Stroke != null && native.Stroke.Keep != 0);

    bool NeedsBackdrop(List<VectorMark> members, int depth = 0)
    {
        if (depth >= 256) throw new InvalidDataException("PDF scene nesting limit.");
        foreach (var item in members)
            if (item is VectorPath path && RetainsInk(path) || item is VectorImage { RetainedPlates: not 0 } ||
                item is VectorGroup group && (group.Blend != "normal" ||
                    (!group.Isolate && group.Backdrop == null && NeedsBackdrop(group.Children, depth + 1)))) return true;
        return false;
    }

    void CompletePageGroup(VectorCanvas surface, bool knockout)
    {
        // 11.4.7. The page itself is isolated from the output medium. In
        // particular a Screen blend on an empty page must not blend with paper.
        var items = knockout ? KnockOut(surface.Marks) : surface.Marks;
        if (NeedsBackdrop(items)) items = [new VectorGroup([.. items], Isolate: true)];
        if (blending?.Native != null || blending?.Leaving != null)
            items = ConvertMembers(items == surface.Marks ? [.. items] : items, blending, null, Html.Matrix.Identity, [], null);
        if (items == surface.Marks) return;
        surface.Marks.Clear();
        surface.Marks.AddRange(items);
    }

    // 8.5.3.1 (EC3 #103) requires the opaque result of f followed by
    // S, even when only the stroke overprints. In transparency groups or
    // with an active transparency parameter, 11.7.4.4 governs instead.
    static bool CombinedOverprint(State state) =>
        state.StrokeOverprint && state.FillAlpha == state.StrokeAlpha &&
        (state.FillOverprint || !state.InTransparencyGroup && state.FillAlpha == 1 &&
            state.Mask == null && state.Blend == "normal");

    // When the two paints knock each other out the stroke sees the original
    // backdrop, even on a plate where overprinting leaves its ink untouched.
    VectorGroup CombinedKnockout(VectorPath path, bool paintStroke, bool alphaIsShape)
    {
        if ((marks += 3) > 1_000_000) throw new InvalidDataException("PDF combined path limit.");
        var pen = path.Stroke!;
        var stencil = path with
        {
            Text = null, Fill = null, DeviceRegion = null,
            Stroke = pen with { Color = alphaIsShape ? pen.Color | 0xffffff : 0xffffffff }
        };
        var cut = new VectorGroup([path with { Stroke = null }], Mask:[stencil]) { InvertMask = true };
        return paintStroke ? new VectorGroup([cut,path with { Fill = null, Text = null }]) : cut;
    }

    // ISO 32000-1, 11.4.6. Earlier objects survive only outside the *shape* of a
    // later object, even if its opacity is zero. Represent this with inverse masks
    // on balanced runs so that both native and SVG playback use the same scene.
    List<VectorMark> KnockOut(List<VectorMark> members)
    {
        for (int i = 0; i < members.Count; i++)
            if (members[i] is VectorGroup { ClipOnly: true } clip)
                members[i] = clip with { Children = KnockOut(clip.Children) };
        if (members.Count < 2) return members;
        var shapes = new VectorMark?[members.Count];
        for (int i = 1; i < members.Count; i++) shapes[i] = Shape(members[i]);
        if (Array.TrueForAll(shapes, item => item == null)) return members;

        List<VectorMark> Run(int start, int count)
        {
            if (count == 1) return [members[start]];
            int half = count / 2;
            var earlier = Run(start, half);
            var later = Run(start + half, count - half);
            List<VectorMark> cutout = [];
            for (int i = start + half; i < start + count; i++)
                if (shapes[i] is { } shape) cutout.Add(shape);
            if (cutout.Count != 0) earlier = Exclude(earlier, cutout);
            earlier.AddRange(later);
            return earlier;
        }
        return Run(0, members.Count);
    }

    List<VectorMark> Exclude(List<VectorMark> earlier, List<VectorMark> cutout)
    {
        VectorGroup Mask(List<VectorMark> items, string blend = "normal")
        {
            if (++marks > 1_000_000) throw new InvalidDataException("PDF knockout limit.");
            return new VectorGroup(items, Blend: blend, Mask: cutout) { InvertMask = true };
        }
        if (!NeedsBackdrop(earlier)) return [Mask(earlier)];
        // A mask creates an isolated layer. Keep each dependent blend outside
        // that layer, where it can still see the initial group backdrop.
        List<VectorMark> result = [];
        foreach (var item in earlier)
            result.Add(item switch
            {
                VectorGroup { Blend: not "normal" } g => Mask([g with { Blend = "normal" }], g.Blend),
                VectorGroup { ClipOnly: true } g => g with { Children = Exclude(g.Children, cutout) },
                _ => Mask([item])
            });
        return result;
    }

    VectorMark? Shape(VectorMark mark, bool required = false, int depth = 0)
    {
        // With AIS the alpha constant / soft mask is shape, leaving unit opacity.
        // Normal source-over already attenuates the earlier object in this case.
        if (mark.AlphaIsShape && !required) return null;
        if (depth >= 256) throw new InvalidDataException("PDF scene nesting limit.");
        const uint solid = 0xffffffff;
        switch (mark)
        {
            case VectorPath path:
                if (!required && (path.Fill == null || path.Fill >> 24 == 255) &&
                    (path.Stroke == null || path.Stroke.Color >> 24 == 255) &&
                    (path.Gradient == null || path.Gradient.Colors.All(c => c >> 24 == 255))) return null;
                if (++marks > 1_000_000) throw new InvalidDataException("PDF knockout limit.");
                return path with
                {
                    Fill = path.Fill != null || path.Gradient != null ? solid : null, Gradient = null,
                    Stroke = path.Stroke is { } pen ? pen with { Color = solid } : null
                };
            case VectorImage image:
                if (groupShapes.TryGetValue(image.Bytes,out var silhouette)) return silhouette;
                // A soft image mask is opacity, even when decoded into the PNG.
                // Its zero-alpha pixels still cover the image's unit square.
                if (image.SoftMaskInPixels) return new VectorPath(new(Rect(0, 0, 1, 1), image.Transform), solid);
                return !required && image.Opacity == 1 ? null : image with { Opacity = 1 };
            case VectorGroup { MaskIsShape: true, Mask: { } stencil } g:
                return new VectorGroup(stencil, g.Clip);
            case VectorGroup group:
                List<VectorMark> children = [];
                bool entire = required || group.Opacity != 1 || group.Blend != "normal" || group.Mask != null;
                foreach (var child in group.Children)
                    if (Shape(child, entire, depth + 1) is { } shape) children.Add(shape);
                return children.Count == 0 ? null : new VectorGroup(children, group.Clip);
            case VectorTile tile:
                return required ? tile : null;
            default:
                return null;
        }
    }
}
