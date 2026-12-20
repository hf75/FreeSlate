namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Alternate appearance programs create their own interpreter outside
    // ReadPage. Use the same caller-selected device throughout validation.
    internal PdfColorProfile? ProofProfile { get; init; } = file.Diagnostics?.CmykProofProfile;

    // Convert sources to D50 before quantisation. An unprofiled device
    // value uses the selected physical device when the spaces match.
    // PDF defaults are resolved by the caller before entering here.
    (double X, double Y, double Z) Connection(object? space, double[] source, uint fallback, bool deviceProfile = true)
    {
        string family = SpaceName(space);
        var dictionary = file.Dictionary(file.Array(space).ElementAtOrDefault(1));
        if (family == "ICCBased" && Profile(dictionary) is { } profile)
            return profile.Pcs(source, dictionary?.Get("Range") is { } bounds ? file.Numbers(bounds) : null);
        if (family is "CalGray" or "CalRGB" or "Lab")
        {
            var calibrated = Calibration(family, dictionary);
            var (r,g,b) = calibrated.LinearSample(source.ElementAtOrDefault(0), source.ElementAtOrDefault(1),
                source.ElementAtOrDefault(2), blackPoint != BlackPointMode.Off && intent != "AbsoluteColorimetric");
            return IccProfile.LinearPcs(r,g,b);
        }
        if (deviceProfile && DeviceChannels(family) is > 0 and var count && OutputProfile(count) is { } output)
            return output.Pcs(source);
        if (family is "DeviceRGB" or "RGB" && source is [var red,var green,var blue])
            return IccProfile.SrgbPcs(red,green,blue);
        if (family is "DeviceGray" or "G" && source is [var gray])
            return IccProfile.SrgbPcs(gray,gray,gray);
        if (family is "DeviceCMYK" or "CMYK" && source is [var c, var m, var y, var k])
            return IccProfile.SrgbPcs(1-c-k,1-m-k,1-y-k);
        return IccProfile.SrgbPcs((fallback>>16&255)/255d,(fallback>>8&255)/255d,(fallback&255)/255d);
    }

    // A soft proof is converted back to sRGB with the destination's forward
    // relative transform. The stored page graphics and the PDF stay unchanged.
    uint Proof(object? space, double[] values, uint fallback, bool remap)
    {
        if (ProofProfile is not { } target || Printing || maskDepth > 0 || blending?.Native != null) return ToBlend(fallback);
        int n = DeviceChannels(SpaceName(space));
        bool native = n == target.Components && target.ColorSpace != "Lab" && (!remap || OutputProfile(n) == null);
        var preview = new double[target.Components];
        // 10.3.2 and 10.4.2.3. Preserve a native gray as black ink.
        // An explicitly colour-managed one-channel source follows its profile.
        if (n == 1 && target.Components == 4 && (!remap || OutputProfile(1) == null))
            preview[3] = 1-values[0];
        else if (native || TargetCalibration(space,target))
            values.AsSpan(0,target.Components).CopyTo(preview);
        else target.Get(intent,CompensateIcc,true).FromPcs(Connection(space,values,fallback,remap),preview);
        return ToBlend(target.Get("RelativeColorimetric",false,false).ToRgb(preview));
    }

    uint ProofInk(PdfColorProfile target, object? space, double[] values, uint rgba, int channel)
    {
        int n = DeviceChannels(SpaceName(space));
        if (n == 1 && target.Components == 4 && OutputProfile(1) == null)
            return Light(rgba, channel == 3 ? 1-values[0] : 0);
        if (n == target.Components && (Device!.NativeOutputIntent || OutputProfile(n) == null) ||
            TargetCalibration(space,target))
            return Light(rgba, target.Components == 1 ? 1 - values[0] : values[channel]);
        Span<double> mapped = stackalloc double[4];
        target.Get(intent,CompensateIcc,true).FromPcs(Connection(space,values,rgba),mapped);
        return Light(rgba, target.Components == 1 ? 1 - mapped[0] : mapped[channel]);
    }
}
