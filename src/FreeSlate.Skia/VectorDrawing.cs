using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>Replay retained vectors directly on the native canvas (including the PDF export canvas).</summary>
static class VectorDrawing
{
    static readonly byte[] Identity = Enumerable.Range(0, 256).Select(i => (byte)i).ToArray();
    // Coverage of a point in the device selector surface is binary.
    // Blending two 16-bit labels would synthesize an unrelated selector.
    static readonly byte[] Nonzero = Enumerable.Range(0,256).Select(i => (byte)(i == 0 ? 0 : 255)).ToArray();
    static SKMatrix Transform(Html.Matrix m) => new((float)m.A, (float)m.C, (float)m.E, (float)m.B, (float)m.D, (float)m.F, 0, 0, 1);
    static SKColor Alpha(double a) => SKColors.White.WithAlpha((byte)Math.Round(a * 255));
    static SKBlendMode Blend(string name) => name switch
    {
        "multiply" => SKBlendMode.Multiply, "screen" => SKBlendMode.Screen, "overlay" => SKBlendMode.Overlay,
        "darken" => SKBlendMode.Darken, "lighten" => SKBlendMode.Lighten, "color-dodge" => SKBlendMode.ColorDodge,
        "color-burn" => SKBlendMode.ColorBurn, "hard-light" => SKBlendMode.HardLight, "soft-light" => SKBlendMode.SoftLight,
        "difference" => SKBlendMode.Difference, "exclusion" => SKBlendMode.Exclusion, "hue" => SKBlendMode.Hue,
        "saturation" => SKBlendMode.Saturation, "color" => SKBlendMode.Color, "luminosity" => SKBlendMode.Luminosity,
        _ => SKBlendMode.SrcOver
    };

    // A picture shader can be rasterized before the PDF writer sees its
    // contents. A one-image cell with identical BBox and step can use the
    // original sample grid instead, even for a sub-point repeat distance.
    static bool ImagePeriod(VectorTile tile,VectorTileGrid grid,SKCanvas canvas)
    {
        if (grid.Cells.Length != 1 || tile.CellWidth != tile.Width || tile.CellHeight != tile.Height ||
            tile.Cell is not [VectorGroup { ClipOnly:true, Clip.Count:1, Transfer:null, Opacity:1, Blend:"normal",
                Isolate:false, Mask:null, Backdrop:null, Children:[VectorImage { Opacity:1 } image] }]) return false;
        // The first ClipOnly group is the pattern's own BBox. Never drop
        // additional clips, masks, overlays, gaps or overlapping cells.
        var m = image.Transform;
        static bool Near(double a,double b,double step) => Math.Abs(a-b) <= Math.Abs(step)*1e-10;
        if (!Near(m.A,tile.Width,tile.Width) || !Near(m.D,-tile.Height,tile.Height) ||
            !Near(m.B,0,tile.Height) || !Near(m.C,0,tile.Width) ||
            !Near(m.E,tile.X,tile.Width) || !Near(m.F,tile.Y+tile.Height,tile.Height)) return false;
        using var pixels = SKImage.FromEncodedData(image.Bytes);
        if (pixels == null) return false;
        var local = grid.Transform.Then(grid.Cells[0]).Then(m).Then(
            Html.Matrix.Scale(1d/pixels.Width,1d/pixels.Height));
        using var shader = pixels.ToShader(SKShaderTileMode.Repeat,SKShaderTileMode.Repeat,
            new SKSamplingOptions(image.Interpolate ? SKFilterMode.Linear : SKFilterMode.Nearest),Transform(local));
        if (shader == null) return false;
        using var fill = new SKPaint { Shader = shader };
        canvas.DrawPaint(fill);
        return true;
    }

    public static void Draw(SKCanvas canvas, VectorCanvas surface, SkiaStatistics statistics, List<(SKRect Area, string Target)>? links, bool raster, bool deviceIds = false, PdfScanConverter? scanner = null)
    {
        var glyphs = new Dictionary<(string Data, bool EvenOdd), SKPath>();
        int cacheCharacters = 0;
        var flatness = new VectorFlatness();
        var strokes = new VectorStrokeAdjustment();
        int start = canvas.Save();
        try
        {
            canvas.Scale(96f / 72);
            if (scanner == null) canvas.ClipRect(SKRect.Create((float)surface.Width, (float)surface.Height));
            else
            {
                using var media = new SKPath();
                media.AddRect(SKRect.Create((float)surface.Width,(float)surface.Height));
                scanner.Clip(canvas, media);
            }
            var m = canvas.TotalMatrix;
            DrawMarks(surface.Marks, canvas, new(m.ScaleX, m.SkewY, m.SkewX, m.ScaleY, m.TransX, m.TransY));
        }
        finally
        {
            foreach (var glyph in glyphs.Values) glyph.Dispose();
            canvas.RestoreToCount(start);
        }

        // 11.4.3. Compositing the members over the initial backdrop B yields F.
        // The group alpha A is obtained from the same commands on transparent
        // black. The group's premultiplied source is F - (1-A)B, including alpha.
        // Remove the backdrop before applying any group opacity, blend or mask.
        void DrawWithBackdrop(VectorGroup group, SKCanvas target, Html.Matrix viewport, bool collectLinks)
        {
            // In device mode the recording also uses device coordinates. This
            // keeps clip pixels and path coverage aligned across both pictures.
            var placement = target.TotalMatrix;
            int saved = target.Save();
            if (scanner != null) target.ResetMatrix();
            var bounds = target.LocalClipBounds;
            using var recorder = new SKPictureRecorder();
            SKCanvas Begin()
            {
                var recording = recorder.BeginRecording(bounds);
                if (scanner != null) recording.SetMatrix(placement);
                return recording;
            }
            DrawMarks(group.Backdrop!, Begin(), viewport, false);
            using var backdrop = recorder.EndRecording();
            DrawMarks(group.Children, Begin(), viewport, collectLinks);
            using var members = recorder.EndRecording();
            using var initial = SKImageFilter.CreatePicture(backdrop);
            using var alpha = SKImageFilter.CreatePicture(members);
            using var remainder = SKImageFilter.CreateBlendMode(SKBlendMode.DstOut, initial, alpha);
            using var remove = SKImageFilter.CreateArithmetic(0, 1, -1, 0, true, remainder);
            using var layer = new SKPaint { ImageFilter = remove };
            target.SaveLayer(layer);
            target.DrawPicture(backdrop);
            target.DrawPicture(members);
            target.RestoreToCount(saved);
        }

        string Data(VectorGeometry shape, Html.Matrix viewport) =>
            raster ? flatness.Apply(shape, viewport) : shape.PathData(viewport);

        void DrawMarks(List<VectorMark> marks, SKCanvas canvas, Html.Matrix viewport, bool collectLinks = true)
        {
            foreach (var mark in marks)
            {
                int save = canvas.Save();
                switch (mark)
                {
                    case VectorGroup group:
                        if (group.Clip != null)
                        {
                            using var clip = new SKPath();
                            foreach (var geometry in group.Clip)
                            {
                                using var part = SKPath.ParseSvgPathData(Data(geometry, viewport));
                                if (part == null) continue;
                                part.Transform(Transform(geometry.Transform));
                                clip.AddPath(part);
                                if (geometry.EvenOdd) clip.FillType = SKPathFillType.EvenOdd;
                            }
                            if (scanner != null) scanner.Clip(canvas,clip);
                            else canvas.ClipPath(clip, antialias: !deviceIds);
                        }
                        if (group.Opacity != 1 || group.Blend != "normal" || group.Isolate || group.Mask != null || group.Transfer != null)
                        {
                            using var device = group.Transfer is { } t ? SKColorFilter.CreateTable(deviceIds ? Nonzero : Identity, t.Red, t.Green, t.Blue) : null;
                            using var matrix = group.Transfer?.Matrix is { } transform ? SKColorFilter.CreateColorMatrix(transform) : null;
                            using var converted = matrix != null && device != null ? SKColorFilter.CreateCompose(matrix, device) : null;
                            using var layer = new SKPaint { Color = Alpha(group.Opacity), BlendMode = Blend(group.Blend), ColorFilter = converted ?? device };
                            using var legacy = surface.ModernBlendEndpoints == false && !deviceIds &&
                                group.Blend is "color-dodge" or "color-burn" ? PdfBlendEndpoints.Make(group.Blend) : null;
                            if (legacy != null) layer.Blender = legacy;
                            canvas.SaveLayer(layer);
                        }
                        if (group.Backdrop != null) DrawWithBackdrop(group, canvas, viewport, collectLinks);
                        else DrawMarks(group.Children, canvas, viewport, collectLinks);
                        if (group.Mask != null)
                        {
                            using var mask = new SKPaint { BlendMode = group.InvertMask ? SKBlendMode.DstOut : SKBlendMode.DstIn };
                            using var luma = group.Luminosity ? SKColorFilter.CreateColorMatrix(new float[]
                                { 0,0,0,0,0, 0,0,0,0,0, 0,0,0,0,0, .30f,.59f,.11f,0,0 }) : null;
                            byte[]? alphaMap = group.MaskTransfer;
                            if (deviceIds && group.MaskIsShape)
                                alphaMap = alphaMap == null ? Nonzero : alphaMap.Select(b => Nonzero[b]).ToArray();
                            using var transfer = alphaMap is { Length: 256 } table
                                ? SKColorFilter.CreateTable(table, Identity, Identity, Identity) : null;
                            using var composed = transfer != null && luma != null ? SKColorFilter.CreateCompose(transfer, luma) : null;
                            mask.ColorFilter = composed ?? transfer ?? luma;
                            canvas.SaveLayer(mask);
                            DrawMarks(group.Mask, canvas, viewport, false);
                            canvas.Restore();
                        }
                        break;
                    case VectorTile tile:
                    {
                        var grid = VectorTileGrid.Fit(tile, viewport, raster);
                        if ((!raster || scanner != null) && ImagePeriod(tile,grid,canvas)) break;
                        if (scanner != null)
                        {
                            var matrix = canvas.TotalMatrix;
                            foreach (var copy in scanner.Copies(tile,grid,viewport,canvas.DeviceClipBounds))
                            {
                                canvas.SetMatrix(matrix.PreConcat(Transform(copy)));
                                DrawMarks(tile.Cell,canvas,viewport.Then(copy),false);
                            }
                            break;
                        }
                        // A picture shader indexes its tile from (0,0), even for
                        // a nonzero cull rect. Make both origins explicit so a
                        // displaced BBox doesn't shift the whole pattern.
                        var box = SKRect.Create((float)tile.Width, (float)tile.Height);
                        var origin = Html.Matrix.Translate(tile.X, tile.Y);
                        var local = Html.Matrix.Translate(-tile.X, -tile.Y);
                        var cellBox = SKRect.Create((float)tile.X, (float)tile.Y,
                            (float)(tile.CellWidth ?? tile.Width), (float)(tile.CellHeight ?? tile.Height));
                        cellBox.Inflate(1,1);
                        using var recorder = new SKPictureRecorder();
                        DrawMarks(tile.Cell, recorder.BeginRecording(cellBox), viewport.Then(grid.Transform).Then(grid.Cells[0]), false);
                        using var cell = recorder.EndRecording();
                        var period = recorder.BeginRecording(box);
                        foreach (var copy in grid.Cells)
                        {
                            period.SetMatrix(Transform(local.Then(copy)));
                            period.DrawPicture(cell);
                        }
                        using var picture = recorder.EndRecording();
                        using var shader = picture.ToShader(SKShaderTileMode.Repeat, SKShaderTileMode.Repeat,
                            SKFilterMode.Nearest, Transform(grid.Transform.Then(origin)), box);
                        using var fill = new SKPaint { Shader = shader };
                        canvas.DrawPaint(fill);
                        break;
                    }
                    case VectorImage image:
                        canvas.SetMatrix(canvas.TotalMatrix.PreConcat(Transform(image.Transform)));
                        using (var picture = SKImage.FromEncodedData(image.Bytes))
                        using (var paint = new SKPaint { Color = Alpha(image.Opacity), IsAntialias = !deviceIds })
                        {
                            if (picture == null) { statistics.Pictures++; break; }
                            var sampling = new SKSamplingOptions(image.Interpolate ? SKFilterMode.Linear : SKFilterMode.Nearest);
                            if (scanner != null) scanner.Image(canvas,picture,sampling,paint);
                            else canvas.DrawImage(picture, SKRect.Create(1, 1), sampling, paint);
                        }
                        break;
                    case VectorPath p:
                        var conversion = p.Text == null && !p.Shape.GlyphStencil ? scanner : null;
                        if (raster && strokes.Apply(p, viewport, out _) is { } adjusted)
                        {
                            if (p.Fill != null || p.Gradient != null)
                            {
                                int fillSave = canvas.Save();
                                canvas.SetMatrix(canvas.TotalMatrix.PreConcat(Transform(p.Shape.Transform)));
                                using var fill = SKPath.ParseSvgPathData(Data(p.Shape, viewport));
                                if (fill != null)
                                {
                                    if (p.Shape.EvenOdd) fill.FillType = SKPathFillType.EvenOdd;
                                    Paint(canvas, fill, p with { Stroke = null }, deviceIds, conversion);
                                }
                                canvas.RestoreToCount(fillSave);
                            }
                            p = adjusted;
                        }
                        var placement = canvas.TotalMatrix.PreConcat(Transform(p.Shape.Transform));
                        // Align horizontal text to the device baseline for consistent stems across a line.
                        // Leave rotated text, clips, glyph coordinates and vector export in continuous space.
                        if (raster && p.Text != null && placement.SkewX == 0 && placement.SkewY == 0 && p.Stroke == null)
                        {
                            // Small letters need finer horizontal placement. At display sizes,
                            // whole-pixel placement gives a consistent edge to repeated stems.
                            double size = Math.Abs(placement.ScaleX * p.UnitsPerEm);
                            int phases = size >= 48 ? 1 : size >= 24 ? 2 : 4;
                            placement.TransX = MathF.Floor(placement.TransX * phases + 0.5f) / phases;
                            placement.TransY = MathF.Round(placement.TransY);
                        }
                        canvas.SetMatrix(placement);
                        // Resolve a Type 3 stencil's one-pixel points and
                        // flatness against this device before caching. Two
                        // identical paths can have different winding rules.
                        // No paint, clip or placement is shared by the cache.
                        string data = p.Text != null ? p.Shape.Data : Data(p.Shape, viewport);
                        var key = (data, p.Shape.EvenOdd);
                        if ((p.Text != null || p.Shape.GlyphStencil) &&
                            (glyphs.ContainsKey(key) || glyphs.Count < 65536 && cacheCharacters + data.Length <= 8000000))
                        {
                            if (!glyphs.TryGetValue(key, out var glyph))
                            {
                                glyph = SKPath.ParseSvgPathData(data);
                                if (glyph == null) break;
                                if (p.Shape.EvenOdd) glyph.FillType = SKPathFillType.EvenOdd;
                                glyphs.Add(key, glyph);
                                cacheCharacters += data.Length;
                            }
                            Paint(canvas, glyph, p, deviceIds, raster: raster);
                        }
                        else
                        {
                            using var path = SKPath.ParseSvgPathData(data);
                            if (path == null) break;
                            if (p.Shape.EvenOdd) path.FillType = SKPathFillType.EvenOdd;
                            Paint(canvas, path, p, deviceIds, conversion, raster);
                        }
                        break;
                    case VectorLink link when links != null && collectLinks:
                        using (var area = SKPath.ParseSvgPathData(link.Area.Data))
                            if (area != null)
                                links.Add((SKMatrix.CreateScale(96f / 72, 96f / 72).PreConcat(Transform(link.Area.Transform)).MapRect(area.Bounds),
                                    link.View == null ? link.Target : "#pdf-view-" + link.View.ToJson()));
                        break;
                }
                canvas.RestoreToCount(save);
            }
        }
    }

    static void Paint(SKCanvas canvas, SKPath path, VectorPath p, bool deviceIds,
        PdfScanConverter? scanner = null, bool raster = false)
    {
        using var paint = new SKPaint { IsAntialias = !deviceIds && scanner == null };
        if (raster && p is { ForceBold:true, UnitsPerEm:>0, Stroke:null, Fill:not null })
        {
            // 9.8.2, ForceBold. Widen a small filled glyph in one coverage
            // operation, including under alpha. Leave the outline cache,
            // clipping, text advance and vector output unchanged.
            var m = canvas.TotalMatrix;
            double scale = Math.Max(double.Hypot(m.ScaleX,m.SkewY),double.Hypot(m.SkewX,m.ScaleY));
            double pixels = scale*p.UnitsPerEm;
            if (pixels is >0 and <16)
            {
                double extra = Math.Min(.75, pixels*.08)*Math.Min(1,(16-pixels)/4);
                paint.Style = SKPaintStyle.StrokeAndFill;
                paint.StrokeJoin = SKStrokeJoin.Round;
                paint.StrokeWidth = (float)(extra/scale);
            }
        }
        void Fill()
        {
            if (scanner != null) scanner.Paint(canvas,path,paint);
            else canvas.DrawPath(path,paint);
        }
        if (p.Gradient is { } gradient)
        {
            var c = gradient.Coordinates;
            SKPoint Point(int i) => new((float)c[i], (float)c[i + 1]);
            var colors = gradient.Colors.Select(x => new SKColor(x)).ToArray();
            var tile = gradient.ExtendEnd || gradient.ExtendStart ? SKShaderTileMode.Clamp : SKShaderTileMode.Decal;
            var positions = gradient.Offsets?.Select(x => (float)x).ToArray();
            using var shader = c.Length == 4 ? SKShader.CreateLinearGradient(Point(0), Point(2), colors, positions, tile) :
                SKShader.CreateTwoPointConicalGradient(Point(0), (float)c[2], Point(3), (float)c[5], colors, positions, tile);
            paint.Shader = shader;
            Fill();
            paint.Shader = null;
        }
        else if (p.Fill is uint color)
        {
            paint.Color = new SKColor(color);
            Fill();
        }
        if (p.Stroke is not { } pen) return;
        paint.Style = SKPaintStyle.Stroke;
        paint.Color = new SKColor(pen.Color);
        paint.StrokeWidth = (float)pen.Width;
        paint.StrokeCap = (SKStrokeCap)pen.Cap;
        paint.StrokeJoin = (SKStrokeJoin)pen.Join;
        paint.StrokeMiter = (float)pen.Miter;
        using var dash = pen.Dash.Length == 0 ? null : SKPathEffect.CreateDash(pen.Dash.Select(x => (float)x).ToArray(), (float)pen.Offset);
        paint.PathEffect = dash;
        if (scanner != null && paint.StrokeWidth > 0)
        {
            using var outline = paint.GetFillPath(path, canvas.TotalMatrix);
            paint.PathEffect = null;
            paint.Style = SKPaintStyle.Fill;
            scanner.Paint(canvas,outline,paint);
        }
        else canvas.DrawPath(path, paint);
    }

}
