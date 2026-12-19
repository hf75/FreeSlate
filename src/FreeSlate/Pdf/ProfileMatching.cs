namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // 8.6.5.7. Identical encoded profiles establish a match, even across
    // different PDF streams and an independently supplied proof profile.
    // Header fields, descriptions and profile IDs alone do not establish it.
    readonly Dictionary<(Dict,Dict),bool> profilePairs = [];
    readonly Dictionary<(Dict,PdfColorProfile),bool> nativeMatches = [];
    long profileCompareBudget = 256L << 20;

    bool CompareCalibration(ReadOnlySpan<byte> left, ReadOnlySpan<byte> right)
    {
        if (left.Length != right.Length || left.Length < 132) return false;
        if ((profileCompareBudget -= left.Length) < 0)
            throw new InvalidDataException("PDF profile comparison limit.");
        return left.SequenceEqual(right);
    }

    bool SameCalibration(Dict? source,Dict? target)
    {
        if (source == null || target == null) return false;
        if (source == target) return true;
        var key = (source,target);
        if (profilePairs.TryGetValue(key,out bool match)) return match;
        if (profilePairs.Count >= 4096) throw new InvalidDataException("PDF blending profile pair limit.");
        return profilePairs[key] = file.Num(source.Get("N")) == file.Num(target.Get("N")) &&
            source.Stream != null && target.Stream != null &&
            CompareCalibration(file.Decode(source),file.Decode(target));
    }

    bool TargetCalibration(object? space, PdfColorProfile? target)
    {
        if (target == null || target.ColorSpace == "Lab" || SpaceName(space) != "ICCBased" ||
            file.Dictionary(file.Array(space).ElementAtOrDefault(1)) is not { Stream:not null } source)
            return false;
        var key = (source,target);
        if (nativeMatches.TryGetValue(key,out bool match)) return match;
        if (nativeMatches.Count >= 4096) throw new InvalidDataException("PDF proof profile comparison limit.");
        return nativeMatches[key] = file.Num(source.Get("N")) == target.Components &&
            CompareCalibration(file.Decode(source),target.Encoding);
    }

    bool GroupCmyk(ProcessSpace group,object? space)
    {
        string family = SpaceName(space);
        if (family is "DeviceCMYK" or "CMYK")
        {
            if (DefaultSpace(4) is not { } replacement) return true;
            space = replacement;
            family = SpaceName(space);
        }
        if (family != "ICCBased") return false;
        if (group.Profile == null) return TargetCalibration(space,Device?.Profile);
        return SameCalibration(file.Dictionary(file.Array(space).ElementAtOrDefault(1)),group.Profile);
    }
}
