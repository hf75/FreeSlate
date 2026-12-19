namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Intermediate image stages consume their own grid, which may have no
    // relationship to the dimensions of the final image or to its colour space.
    long cascadePixels = 160_000_000;

    void ReserveGrid(int width, int height)
    {
        if (width <= 0 || height <= 0) throw new InvalidDataException("Invalid intermediate image dimensions.");
        long pixels = (long)width * height;
        if (width > 100_000 || height > 100_000 || pixels > 40_000_000 || (cascadePixels -= pixels) < 0)
            throw new NotSupportedException("PDF intermediate image filter pixel budget exceeded.");
        diagnostics?.Cancellation.ThrowIfCancellationRequested();
    }

    byte[] ExpandImageFilter(byte[] bytes, string name, Dict parameters)
    {
        string clause = name switch { "JPXDecode" => "7.4.9", "JBIG2Decode" => "7.4.7", _ => "7.4.8" };
        try
        {
            if (name == "JPXDecode")
                return Jpx.FilterBytes(bytes, ReserveGrid, Version == "2.0", diagnostics);
            if (name == "JBIG2Decode")
            {
                var (width,height) = Jbig2.FilterGrid(bytes, diagnostics?.Cancellation ?? default);
                ReserveGrid(width,height);
                byte[] shared = Dictionary(parameters.Get("JBIG2Globals")) is { Stream:not null } globals ? Decode(globals) : [];
                if (diagnostics != null) Jbig2.Validate(bytes,shared,width,height,diagnostics);
                return Jbig2.Decode(bytes,shared,width,height);
            }
            var (w,h) = InspectDct(bytes);
            ReserveGrid(w,h);
            var transform = (int)Num(parameters.Get("ColorTransform"), -1);
            return Dct.Decode(bytes,w,h,transform,out _,out _);
        }
        catch (InvalidDataException ex) when (!ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase) &&
                                               !ex.Message.Contains("budget", StringComparison.OrdinalIgnoreCase))
        {
            Violation(clause, "ImageFilterData", "Invalid compressed image in the filter chain.");
            throw;
        }
    }

    byte[] DecodeFax(byte[] bytes, Dict parameters)
    {
        var options = FaxParameters.Read(this, parameters);
        try
        {
            var result = Html.Fax.DecodePdf(bytes, options, out var extent, diagnostics?.Cancellation ?? default);
            if (extent.Damaged > 0)
            {
                Warnings.Add($"CCITT fax: replaced {extent.Damaged} damaged scan line(s).");
                diagnostics?.Add("7.4.6", "FaxReplacement", "CCITT scan lines were substituted as requested.", "Warning");
            }
            if (options.EndOfBlock && !extent.EndMarker)
                Violation("7.4.6", "FaxEOD", "Expected a CCITT end-of-facsimile-block or return-to-control sequence.");
            if (!extent.FirstTag || !extent.MixedRtcTags)
                Violation("7.4.6", "FaxTags", "Invalid mixed-mode CCITT first-line or return-to-control tags.");
            if (extent.Bytes < bytes.Length)
                Violation("7.3.8.2", "FilterTrailingData", "Unexpected bytes after the CCITT data.");
            return result;
        }
        catch (InvalidDataException ex) when (!ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase))
        {
            Violation("7.4.6", "FaxData", ex.Message);
            throw;
        }
    }
}

internal static partial class Jbig2
{
    internal static (int Width, int Height) FilterGrid(byte[] encoded, CancellationToken token)
    {
        var input = new Input(encoded);
        int width = 0, height = 0, last = -1;
        for (int count = 0; input.Rest.Length > 0; count++)
        {
            if ((count & 255) == 0) token.ThrowIfCancellationRequested();
            if (count >= 250_000) throw new NotSupportedException("Intermediate JBIG2 segment limit.");
            var segment = ReadSegment(input);
            if (segment.Kind == 48)
            {
                if (width != 0) throw Invalid();
                width = segment.Data.Int();
                height = segment.Data.Int();
                if (width <= 0 || height is 0 or < -1) throw Invalid();
                if (height > 0) return (width,height);
            }
            else if (segment.Kind == 50 && height == -1)
            {
                int row = segment.Data.Int();
                if (row <= last || row == int.MaxValue) throw Invalid();
                last = row;
            }
        }
        if (height != -1 || last < 0) throw Invalid();
        return (width, last + 1);
    }
}

internal static partial class Jpx
{
    internal static byte[] FilterBytes(byte[] encoded, Action<int,int> reserve, bool modern, PdfDiagnostics? report)
    {
        var container = new Container(encoded,report);
        if (container.Bare)
            report?.Add("7.4.9", "image.jpxContainer", "JPXDecode requires a complete JPEG 2000 file structure.");
        var (w,h) = container.FilterGrid();
        reserve(w,h);
        if (report != null) container.Inspect(w,h,false,false);
        return container.Decode(w,h,false,false,false,modern,false,true,report?.Cancellation ?? default).Pixels;
    }

    // A following filter consumes the packed component samples. Sending them
    // through the display buffer first would lose precision, especially for
    // palette values above 16 bits. Byte-align only the end of each row.
    sealed class PackedRows
    {
        readonly int[] offsets;
        readonly int stride;
        readonly CancellationToken cancellation;
        public int Length { get; }

        public PackedRows(int[] depths,int width,int height,CancellationToken token)
        {
            cancellation=token;
            offsets=new int[depths.Length+1];
            for (int i=0;i<depths.Length;i++)
            {
                Require(depths[i] is >=1 and <=38,"sample precision");
                offsets[i+1]=offsets[i]+depths[i];
            }
            stride=checked((width*offsets[^1]+7)/8);
            if ((long)stride*height > PdfFile.Limit)
                throw new InvalidDataException("JPEG 2000 packed output size limit.");
            Length=stride*height;
        }

        public void Put(byte[] data,int x,int y,int c,long value)
        {
            if ((x&4095)==0) cancellation.ThrowIfCancellationRequested();
            int bit=y*(stride*8)+x*offsets[^1]+offsets[c];
            int remaining=offsets[c+1]-offsets[c];
            while (remaining>0)
            {
                int space=8-(bit&7),n=Math.Min(space,remaining);
                remaining-=n;
                data[bit>>3]|=(byte)(((value>>remaining)&((1<<n)-1))<<(space-n));
                bit+=n;
            }
        }
    }

    sealed partial class Container
    {
        internal (int Width, int Height) FilterGrid()
        {
            if (Compose) throw Unsupported("intermediate extended composition without a baseline");
            var input = Stream(0);
            Require(input.Marker() == 0x4f && input.Marker() == 0x51, "SOC/SIZ");
            var grid = input.Segment();
            grid.Word();
            int right = grid.Size(), bottom = grid.Size(), left = grid.Size(), top = grid.Size();
            return (right-left, bottom-top);
        }
    }
}
