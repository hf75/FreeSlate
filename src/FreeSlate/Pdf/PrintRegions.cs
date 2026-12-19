using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

internal sealed partial class PrintDevice
{
    internal bool ObjectBased { get; init; }
    internal bool SelectingObjects => ObjectBased && !ComponentReplay;
    readonly Dictionary<List<VectorMark>,VectorMark> unmarked = [];

    // Annex N.3. An overprint can supply the settings for an otherwise
    // unmarked channel. An empty group retains the exact position in the
    // hierarchy without painting ink or knocking out any earlier object.
    internal VectorMark Unmarked(VectorMark paint)
    {
        if (unmarked.Count >= 1_000_000) throw new InvalidDataException("Device fallback limit.");
        var marker = new VectorGroup([]);
        unmarked.Add(marker.Children,paint);
        return marker;
    }

    // 11.7.5.2. In the classic policy the whole tiling cell must qualify,
    // including the objects outside the particular pixel being queried.
    static bool OpaqueCell(List<VectorMark> marks, int depth)
    {
        if (depth > 192) throw new InvalidDataException("Device region nesting limit.");
        foreach (var mark in marks)
            switch (mark)
            {
                case VectorPath path when path.Fill is uint c && c >> 24 != 255 ||
                    path.Stroke is { } pen && pen.Color >> 24 != 255:
                case VectorImage image when image.Opacity != 1 || image.SoftMaskInPixels:
                    return false;
                case VectorGroup group when group.Opacity != 1 || group.Blend != "normal" ||
                    group.Mask != null && !group.MaskIsShape && !group.InvertMask ||
                    !OpaqueCell(group.Children,depth+1):
                case VectorTile tile when !OpaqueCell(tile.Cell,depth+1):
                    return false;
            }
        return true;
    }

    internal void Capture(VectorCanvas scene, bool pageKnockout)
    {
        if (selectors.Count == 1) { unmarked.Clear(); return; }
        int budget = 1_000_000;
        static uint Label(int number) => 0xff000000u | (uint)number;
        Dictionary<int,VectorTransfer> imageLabels = [];
        VectorTransfer Constant(int index)
        {
            if (imageLabels.TryGetValue(index, out var transfer)) return transfer;
            if (imageLabels.Count >= 4096) throw new InvalidDataException("Image selector limit.");
            byte[] Table(int v) => Enumerable.Repeat((byte)v, 256).ToArray();
            return imageLabels[index] = new(Table(0), Table(index >> 8), Table(index));
        }

        List<VectorMark> Project(List<VectorMark> marks, int depth, bool opaque,
            bool knockout, bool fallback, int? inherited = null)
        {
            if (depth > 192) throw new InvalidDataException("Device region nesting limit.");
            List<VectorMark> result = [];
            foreach (var item in marks)
            {
                if (--budget < 0) throw new InvalidDataException("Device region limit.");
                if ((budget & 1023) == 0) token.ThrowIfCancellationRequested();
                var mark = item;
                bool onlyFallback = fallback;
                if (item is VectorGroup marker && unmarked.TryGetValue(marker.Children,out var stored))
                {
                    if (!fallback) continue;
                    mark = stored;
                    onlyFallback = false;
                }
                var tag = mark.DeviceRegion;
                int fill = opaque ? inherited ?? tag?.Fill ?? 0 : 0;
                int stroke = opaque ? inherited ?? tag?.Stroke ?? 0 : 0;
                // Zero shape cannot select a screen. Zero opacity in a
                // knockout group can still displace the object below.
                bool skipZero = mark.AlphaIsShape || ObjectBased && !knockout;
                switch (mark)
                {
                    case VectorPath path when !onlyFallback:
                        bool haveFill = path.Fill is uint c && (!skipZero || c >> 24 != 0);
                        bool havePen = path.Stroke != null && (!skipZero || path.Stroke.Color >> 24 != 0);
                        if (!haveFill && !havePen && path.Gradient == null) break;
                        result.Add(path with
                        {
                            Fill = haveFill ? Label(fill) : null,
                            Stroke = havePen ? path.Stroke! with { Color = Label(stroke) } : null,
                            Gradient = path.Gradient is { } gradient ? gradient with
                            { Colors = Enumerable.Repeat(Label(fill), gradient.Colors.Length).ToArray() } : null
                        });
                        break;
                    case VectorImage image when !onlyFallback:
                        if (skipZero && image.Opacity == 0) break;
                        if (!ObjectBased && image.SoftMaskInPixels && !image.AlphaIsShape)
                            result.Add(new VectorPath(new("M0 0h1v1h-1Z",image.Transform), Label(0)));
                        else
                            result.Add(new VectorGroup([image with
                            {
                                Opacity = 1, Interpolate = ObjectBased && image.Interpolate
                            }]) { Transfer = Constant(fill) });
                        break;
                    case VectorGroup group:
                        if (skipZero && group.Opacity == 0) break;
                        bool full = ObjectBased || opaque && group.Opacity == 1 && group.Blend == "normal" &&
                            (group.Mask == null || group.MaskIsShape || group.InvertMask);
                        var layer = Project(group.Children,depth+1,full,knockout || group.DeviceKnockout,
                            onlyFallback,tag == null ? inherited : fill);
                        if (layer.Count == 0) break;
                        // Resolve a soft mask per device pixel, including its TR.
                        // A fractional object ID would be meaningless, so convert
                        // every nonzero mask value to full coverage on this pass.
                        bool shape = ObjectBased || group.MaskIsShape || group.AlphaIsShape || group.InvertMask;
                        result.Add(new VectorGroup(layer,group.Clip,Mask:shape ? group.Mask : null,
                            Luminosity:shape && group.Luminosity)
                        {
                            ClipOnly = group.ClipOnly, MaskIsShape = shape,
                            MaskTransfer = shape ? group.MaskTransfer : null, InvertMask = group.InvertMask
                        });
                        break;
                    case VectorTile tile:
                        var cell = Project(tile.Cell,depth+1,ObjectBased || opaque && OpaqueCell(tile.Cell,depth+1),
                            knockout,onlyFallback,inherited);
                        if (cell.Count != 0) result.Add(tile with { Cell = cell });
                        break;
                }
            }
            return result;
        }

        // Every ordinary label is opaque, including the default label 0.
        // Paint those last to keep an existing channel's settings intact.
        var labels = Project(scene.Marks,0,true,pageKnockout,false);
        if (unmarked.Count != 0)
        {
            budget = 1_000_000;
            var below = Project(scene.Marks,0,true,pageKnockout,true);
            below.AddRange(labels);
            labels = below;
            unmarked.Clear();
        }
        Regions = scene with { Marks = labels };
    }
}
