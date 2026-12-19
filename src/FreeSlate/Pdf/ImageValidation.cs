namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // ISO 32000, 8.9.5-6 and 11.6.5. Walk indexed image XObjects even if the
    // current layer configuration or page content never paints them. Do not
    // decode sample buffers again or estimate component counts for named spaces.
    internal void CheckImageObjects(CancellationToken token)
    {
        var report = diagnostics!;
        int remaining = 2_000_000;
        long jbigBudget = 512L << 20;
        foreach (var (id, location) in index)
        {
            token.ThrowIfCancellationRequested();
            if (location.Offset < 0 || cache.GetValueOrDefault(id) is not Dict { Stream: not null } image ||
                image.Get("Subtype") == null) continue;
            report.ObjectNumber = id;
            try
            {
                if (Name(image.Get("Subtype")) == "Image") CheckImage(image);
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = null; }
            if (remaining < 0) break;
        }

        void Error(string code, string message, string clause = "8.9.5") =>
            report.Add(clause, "image." + code, message);

        bool Values(object? value, int expected)
        {
            if (value is not object?[] items || items.Length == 0 || expected != 0 && items.Length != expected)
                return false;
            if ((remaining -= items.Length) < 0) throw new InvalidDataException("PDF image array validation limit.");
            return items.All(x => Resolve(x) is double);
        }

        void CheckImage(Dict d)
        {
            object? Get(string key) => Resolve(d.Get(key));
            var stats = report.Images;
            stats.Images++;
            bool stencil = Get("ImageMask") is true;
            if (stencil) stats.Stencils++;
            if (Get("Mask") is object?[]) stats.ColorKeys++;
            if (Get("Mask") is Dict) stats.ExplicitMasks++;
            if (Get("SMask") is Dict) stats.SoftMasks++;
            if (Get("Alternates") is object?[] alternates) stats.Alternates += alternates.Length;
            object? space = Get("ColorSpace"), filter = FilterNames(d), bits = Get("BitsPerComponent");
            string codec = Name(filter is object?[] list ? list.LastOrDefault() : filter);
            bool jpx = codec == "JPXDecode";
            // Codec damage must not suppress independent mask, colour
            // and alternate checks on the surrounding image dictionary.
            try
            {
                if (jpx && DataAvailable(d))
                {
                    var encoded = DecodeImage(d);
                    if (!encoded.AsSpan().StartsWith((ReadOnlySpan<byte>)[0, 0, 0, 12, 106, 80, 32, 32, 13, 10, 135, 10]))
                        Error("jpxContainer", "JPXDecode requires a complete JPEG 2000 file structure.", "7.4.9");
                    payloadGrids[d] = Jpx.Inspect(encoded, (int)Num(Get("Width")), (int)Num(Get("Height")),
                        space == null, stencil, report);
                }
                if (codec == "JBIG2Decode" && DataAvailable(d) && jbigBudget >= 0)
                    CheckJbigImage(d, ref jbigBudget);
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            if (Get("Type") is not (null or "XObject"))
                Error("type", "An image's Type, if present, must be XObject.");
            if (!IntegerValue(Get("Width"), 1) || !IntegerValue(Get("Height"), 1))
                Error("dimensions", "Width and Height must be positive integers.");
            if (bits != null && !IntegerValue(bits, 1))
                Error("bits", "BitsPerComponent must be an integer.");
            if (Get("ImageMask") is not (null or bool) || Get("Interpolate") is not (null or bool))
                Error("flags", "ImageMask and Interpolate must be booleans.");
            if (Get("Name") is not (null or string) || Version == "1.0" && Get("Name") is null)
                Error("name", "Image Name must be a name and is required in PDF 1.0.");
            if (Get("ID") is not (null or byte[])) Error("id","Image ID must be a byte string.");
            if (Get("StructParent") is { } parentNumber && !IntegerValue(parentNumber))
                Error("structParent","StructParent must be a nonnegative integer.");
            if (Get("Metadata") is { } meta &&
                (meta is not Dict { Stream:not null } metadata || Name(metadata.Get("Type")) != "Metadata" ||
                 Name(metadata.Get("Subtype")) != "XML"))
                Error("metadata","Image Metadata must be an XML metadata stream.","14.3.2");
            if (Get("Intent") is not (null or string))
                Error("intent", "Expected a rendering intent name.");
            if (stencil)
            {
                if (space != null || bits is not (null or 1.0) || Get("Mask") != null)
                    Error("stencil", "An image mask has one-bit samples and no ColorSpace or Mask.");
            }
            else
            {
                if (!jpx && space == null || space is not (null or string or object?[]) ||
                    space is object?[] cs && (cs.Length == 0 || Resolve(cs[0]) is not string) ||
                    space is "Pattern" || space is object?[] pattern && Name(pattern.FirstOrDefault()) == "Pattern")
                    Error("space", "Expected an image colour space other than Pattern.");
                if ((!jpx || bits != null) && bits is not (1.0 or 2.0 or 4.0 or 8.0 or 16.0))
                    Error("bits", "Expected a supported BitsPerComponent value.");
                if (bits is 16.0 && Version is "1.0" or "1.1" or "1.2" or "1.3" or "1.4")
                    Error("bitsVersion", "Sixteen-bit image samples require PDF 1.5.");
            }
            CheckImageDepth(d,codec,bits,stencil);
            int channels = stencil ? 1 : DeclaredChannels(space);
            if (Get("Decode") is { } decode)
            {
                if (!Values(decode, 2 * channels) || ((object?[])decode).Length % 2 != 0)
                    Error("decode", "Decode must contain one pair of numbers per component.");
                else if (stencil && Numbers(decode) is not ([0, 1] or [1, 0]))
                    Error("stencilDecode", "An image mask requires Decode [0 1] or [1 0].", "8.9.6.2");
            }
            if (Get("Mask") is { } mask && !stencil)
            {
                if (mask is object?[] keys)
                {
                    if (!Values(keys, 2 * channels) || keys.Length % 2 != 0)
                        Error("keyCount", "Expected one colour-key pair per component.", "8.9.6.4");
                    else
                    {
                        double max = !jpx && bits is 1.0 or 2.0 or 4.0 or 8.0 or 16.0 ? (1 << (int)(double)bits) - 1 : jpx ? (1L<<38)-1 : int.MaxValue;
                        for (int i = 0; i < keys.Length; i += 2)
                        {
                            double lo = Num(keys[i]), hi = Num(keys[i + 1]);
                            if (IsInteger(Resolve(keys[i])) && IsInteger(Resolve(keys[i + 1])) && lo >= 0 && lo <= hi && hi <= max) continue;
                            Error("keyRange", "Colour keys must be increasing integral sample bounds.", "8.9.6.4");
                            break;
                        }
                    }
                }
                else if (mask is not Dict { Stream: not null } explicitMask ||
                    Name(explicitMask.Get("Subtype")) != "Image" || Resolve(explicitMask.Get("ImageMask")) is not true)
                    Error("mask", "An explicit mask must be an image XObject with ImageMask true.", "8.9.6.3");
            }
            if (jpx && (Get("SMaskInData") is not (null or 0.0 or 1.0 or 2.0) ||
                Get("SMaskInData") is { } mode && !IsInteger(mode) ||
                Num(d.Get("SMaskInData")) != 0 && Get("SMask") != null))
                Error("embeddedMask", "Invalid JPX mask mode or simultaneous embedded and separate soft masks.");
            if (Get("SMask") is { } soft)
            {
                if (soft is not Dict { Stream: not null } m || Name(m.Get("Subtype")) != "Image" || m == d ||
                    Name(m.Get("ColorSpace")) != "DeviceGray" || Resolve(m.Get("BitsPerComponent")) == null ||
                    Resolve(m.Get("ImageMask")) is true || Resolve(m.Get("SMask")) != null || Resolve(m.Get("Mask")) != null)
                    Error("softMask", "Expected a DeviceGray soft-mask image with explicit sample depth and no nested mask.", "11.6.5");
                else if (Resolve(m.Get("Matte")) is { } matte)
                {
                    var parent = MatteSpace(space);
                    int n = DeclaredChannels(parent);
                    if (!Values(matte,n) || Num(m.Get("Width")) != Num(d.Get("Width")) ||
                        Num(m.Get("Height")) != Num(d.Get("Height")) || !MatteInRange(parent,matte,n))
                        Error("matte", "Matte needs one in-range value per parent or palette base component and matching image dimensions.",
                            Version == "2.0" ? "11.6.5.2" : "11.6.5.3");
                }
            }
            if (Get("Alternates") is not { } alternatives) return;
            if (alternatives is not object?[] images)
            {
                Error("alternates", "Expected an array of alternate image dictionaries.");
                return;
            }
            if ((remaining -= images.Length) < 0) throw new InvalidDataException("PDF image alternate validation limit.");
            bool printDefault = false;
            foreach (var value in images)
            {
                token.ThrowIfCancellationRequested();
                if (Dictionary(value) is { } entry)
                {
                    if (Resolve(entry.Get("DefaultForPrinting")) is true)
                    {
                        if (printDefault) Error("alternatePrint", "At most one alternate may be the print default.", "8.9.5.4");
                        printDefault = true;
                    }
                    if (Resolve(entry.Get("OC")) is { } membership && (membership is not Dict oc ||
                        Name(oc.Get("Type")) is not ("OCG" or "OCMD")))
                        Error("alternateOc", "An alternate's OC must refer to an optional content group or membership dictionary.", "8.9.5.4");
                }
                if (Dictionary(value) is not { Stream: null } variant ||
                    Dictionary(variant.Get("Image")) is not { Stream: not null } other || other == d ||
                    Name(other.Get("Subtype")) != "Image" || Resolve(other.Get("Alternates")) != null ||
                    Resolve(variant.Get("DefaultForPrinting")) is not (null or bool))
                    Error("alternate", "Invalid alternate image, nested Alternates or non-boolean DefaultForPrinting.", "8.9.5.4");
            }
        }
    }
}
