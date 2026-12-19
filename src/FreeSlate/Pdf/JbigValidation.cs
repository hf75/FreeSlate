namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // ISO 32000 7.4.7. Validate the embedded organization even for images
    // left unpainted. The final image filter stays encoded.
    void CheckJbigImage(Dict image, ref long budget)
    {
        var options = LastOptions(image);
        var shared = Resolve(options?.Get("JBIG2Globals"));
        if (shared is not (null or Dict { Stream: not null }))
        {
            Violation("7.4.7", "jbig2.globals", "JBIG2Globals must be a stream.");
            return;
        }
        byte[] globals = shared is Dict d ? Decode(d) : [];
        byte[] encoded = DecodeImage(image);
        budget -= (long)globals.Length + encoded.Length;
        if (budget < 0) throw new InvalidDataException("JBIG2 validation budget exceeded.");
        Jbig2.Validate(encoded, globals, Num(image.Get("Width")), Num(image.Get("Height")), diagnostics!);
    }
}

internal static partial class Jbig2
{
    readonly record struct Reference(int Kind, int Page, int Width, int Height, int X, int Y, int Operator);

    static bool Marker(Input input, bool first)
    {
        if (input.Rest is [0xff, 0xab]) return true;
        if (!first || input.Rest is not [0xff, 0xaa, ..]) return false;
        // The high bytes of a legal 32-bit segment number may also be FF AA.
        try { ReadSegment(input.Fork()); return false; }
        catch (InvalidDataException) { return true; }
    }

    // Check bounds, associations and composition without allocating pixel
    // planes. Entropy payloads remain the responsibility of the renderer.
    internal static void Validate(byte[] encoded, byte[] globals, double width, double height, PdfDiagnostics report)
    {
        var seen = new Dictionary<int, Reference>();
        var consumed = new HashSet<int>();
        var constraints = new ProfileCheck(report);
        bool page = false, unknown = false, profile = false, globalProfile = false;
        int association = 0, flags = 0, stripes = 0, stripeEnd = -1;
        long bottom = -1;
        void Error(string code, string message, string severity = "Error") =>
            report.Add("7.4.7", "jbig2." + code, message, severity);

        try
        {
            Check(new Input(globals), true);
            Check(new Input(encoded), false);
            constraints.Finish(height);
            if (!page) Error("page", "Missing JBIG2 page information.");
            if (unknown && stripeEnd != height - 1)
                Error("stripeHeight", "Unknown page height requires a final stripe ending at the last image row.");
        }
        catch (InvalidDataException)
        {
            Error("truncated", "Invalid JBIG2 segment length, reference count or payload.");
        }

        void Check(Input input, bool global)
        {
            if (input.Rest.StartsWith((ReadOnlySpan<byte>)[0x97, 0x4a, 0x42, 0x32, 13, 10, 26, 10]))
            {
                Error("header", "JBIG2 file headers are forbidden in PDF streams.");
                return;
            }
            bool first = true;
            uint previous = 0;
            while (!input.Rest.IsEmpty)
            {
                report.Cancellation.ThrowIfCancellationRequested();
                if (seen.Count >= 262144) throw new NotSupportedException("JBIG2 segment validation limit.");
                if (Marker(input, first))
                {
                    Error("marker", "JBIG2 embedded start and end markers are forbidden in PDF streams.");
                    input.Word();
                    first = false;
                    continue;
                }
                var (id, type, ids, owner, body, rows) = ReadSegment(input);
                first = false;
                if (report.Effective == "2.0" && (uint)id<previous)
                    Error("order", "Increasing JBIG2 segment numbers are recommended within each stream.", "Warning");
                previous=(uint)id;
                if (input.BadRetention) Error("retention", "Invalid JBIG2 count or unused retention bits.");
                if (owner != 0 && !page && type != 48)
                    Error("placement", "Page information must precede all other segments for the page.");
                if (owner == 0 && type is 4 or 6 or 7 or 20 or 22 or 23 or 36 or 38 or 39 or 40 or 42 or 43 or 48 or 49 or 50)
                    Error("association", "Page and region segments cannot be global.");
                int length = body.Rest.Length;
                if (global != (owner == 0))
                    Error("association", "Page-zero segments belong in JBIG2Globals and page segments in the image stream.");
                if (!global && owner != 0)
                {
                    if (report.Effective == "2.0" && owner != 1)
                        Error("pageNumber", "PDF 2.0 requires page association 1 in the image stream.");
                    if (association == 0) association = owner;
                    if (association != owner) Error("multiplePages", "The image contains segments for multiple pages.");
                }
                int tables = 0, dictionaries = 0, patterns = 0;
                foreach (int target in ids)
                {
                    if ((uint)target >= (uint)id || !seen.TryGetValue(target, out var item) ||
                        item.Page != 0 && owner != item.Page)
                    {
                        Error("reference", "Invalid JBIG2 segment reference or page association.");
                        continue;
                    }
                    if (item.Kind == 53) tables++;
                    if (item.Kind == 0) dictionaries++;
                    if (item.Kind == 16) patterns++;
                    if (type != 62 && item.Kind is 4 or 20 or 36 or 40 && !consumed.Add(target))
                        Error("reuse", "An intermediate region can supply only one non-extension segment.");
                }
                bool valid = type switch
                {
                    0 => tables <= 4 && tables + dictionaries == ids.Length,
                    4 or 6 or 7 => tables <= 8 && tables + dictionaries == ids.Length,
                    20 or 22 or 23 => ids.Length == 1 && patterns == 1,
                    40 => ids.Length == 1,
                    42 or 43 => ids.Length <= 1,
                    62 => true,
                    _ => ids.Length == 0
                };
                if (!valid) Error("referenceType", "Invalid number or kind of JBIG2 segment references.");

                Reference entry = new(type, owner, 0, 0, 0, 0, 0);
                switch (type)
                {
                    case 48:
                        if (page || global || length != 19 || ids.Length != 0)
                            Error("page", "Expected one page information segment of length 19 in the image.");
                        page = true;
                        int w = body.Int(), h = body.Int();
                        unknown = h == -1;
                        if (width != w || !unknown && height != h)
                            Error("dimensions", "JBIG2 page dimensions disagree with the image dictionary.");
                        body.Take(8);
                        flags = body.Byte();
                        if ((flags & 128) != 0) Error("color", "PDF requires a bitonal JBIG2 page.");
                        stripes = body.Word();
                        if (unknown && (stripes & 32768) == 0)
                            Error("unstriped", "A page of unknown height must use stripes.");
                        break;
                    case 49 or 51:
                        Error("end", "End-of-page and end-of-file segments are forbidden in PDF.");
                        break;
                    case 50:
                        int row = body.Int();
                        if (length != 4 || !page || (stripes & 32768) == 0 || row < bottom ||
                            row <= stripeEnd || row >= height || (long)row - stripeEnd > (stripes & 32767))
                            Error("stripe", "Invalid JBIG2 stripe boundary, order or size.");
                        constraints.EndStripe(row);
                        stripeEnd = row;
                        break;
                    case 52:
                        int profiles = body.Int();
                        if (profiles < 0 || length != 4L + 4L*profiles ||
                            (global ? seen.Count != 0 : profile || !globalProfile))
                            Error("profiles", "Invalid JBIG2 profile count or profile segment placement.");
                        else constraints.Profiles(body, profiles, global);
                        if (global) globalProfile = true;
                        else profile = true;
                        break;
                    case 62:
                        int extension = body.Int();
                        if (extension < 0 && (extension & 0x20000000) == 0)
                            Error("extensionFlags", "A necessary extension requires the reserved bit.");
                        if (extension < 0)
                            Error("extension", "Unknown required JBIG2 extension.", "Limitation");
                        if (extension is 0x20000000 or 0x20000002 && !Comments(body, extension == 0x20000002))
                            Error("comments", "Malformed JBIG2 comment name/value pairs.");
                        break;
                    case 54:
                        Error("color", "PDF excludes JBIG2 colour palette segments.");
                        break;
                    case 4 or 6 or 7 or 20 or 22 or 23 or 36 or 38 or 39 or 40 or 42 or 43:
                        int rw = body.Int(), rh = body.Int(), x = body.Int(), y = body.Int(), regionFlags = body.Byte();
                        int op = regionFlags & 7;
                        if ((regionFlags & 8) != 0) Error("color", "PDF forbids JBIG2 colour extension flags.");
                        if ((regionFlags & 240) != 0) Error("flags", "Reserved JBIG2 region flags must be zero.");
                        constraints.Observe(type, body, tables);
                        if (rw <= 0 || rh <= 0 || rows > rh || op > 4)
                            Error("region", "Invalid JBIG2 region size, row count or combination operator.");
                        entry = new(type, owner, rw, rh, x, y, op);
                        if (type >= 40)
                        {
                            if ((flags & 2) == 0) Error("refinementFlag", "Page flags exclude refinement regions.");
                            if (ids.Length == 0 ? op != 4 :
                                ids.Length != 1 || !seen.TryGetValue(ids[0], out var reference) ||
                                reference.Kind is not (4 or 20 or 36 or 40) ||
                                reference.Width != rw || reference.Height != rh ||
                                reference.X != x || reference.Y != y || reference.Operator != op)
                                Error("refinement", "Refinement requires REPLACE or a matching intermediate region.");
                        }
                        if ((type & 3) != 0)
                        {
                            if (!page || global) Error("placement", "Immediate region requires page information.");
                            if (y <= stripeEnd && stripeEnd >= 0)
                                Error("stripe", "Region modifies rows inside a completed stripe.");
                            bottom = Math.Max(bottom, (long)y + (rows >= 0 ? rows : rh) - 1);
                            if (type < 40 && (flags & 64) == 0 && op != (flags >> 3 & 3))
                                Error("operator", "Region overrides the default page operator without permission.");
                        }
                        break;
                    case 0 or 16 or 53:
                        constraints.Observe(type, body, tables);
                        break;
                    default:
                        Error("unsupported", "Reserved JBIG2 segment type.");
                        break;
                }
                if (!seen.TryAdd(id, entry)) Error("duplicate", "Duplicate JBIG2 segment number.");
            }
        }
    }

    // T.88 7.4.15. ISO 8859-1 or UCS-2 code units. A final empty name
    // terminates the list. Values can be empty, names cannot.
    static bool Comments(Input payload, bool wide)
    {
        bool name = true, empty = true;
        while (!payload.Rest.IsEmpty)
        {
            int value = wide ? payload.Word() : payload.Byte();
            if (value is >= 0xd800 and <= 0xdfff) return false;
            if (value != 0) empty = false;
            else
            {
                if (name && empty) return payload.Rest.IsEmpty;
                name = !name;
                empty = true;
            }
        }
        return false;
    }
}
