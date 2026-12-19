namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Validate the definitions reached by the page without charging per sample.
    // Reused palettes, tint functions and profiles can be referenced by many marks.
    HashSet<object>? checkedColors;

    bool NumericArray(object? entry, int size) =>
        file.Resolve(entry) is object?[] values && values.Length == size &&
        values.All(item => file.Resolve(item) is double);

    internal void CheckResourceColor(string key, object space)
    {
        CheckColorSpace(space);
        int count = key switch { "DefaultGray" => 1, "DefaultRGB" => 3, "DefaultCMYK" => 4, _ => 0 };
        if (count != 0 && !ValidDefault(space, count))
            file.Violation("8.6.5.6", "color.default", $"/{key} has an invalid replacement colour space.");
        if (SpaceName(space) is "G" or "RGB" or "CMYK" or "I")
            file.Violation("8.6.3", "color.abbreviation", "Abbreviated colour space names are limited to inline images.");
    }

    void CheckColorSpace(object? space, int depth = 0)
    {
        if (depth > 32) throw new InvalidDataException("PDF colour space validation depth limit.");
        space = file.Resolve(space);
        if (space is string direct)
        {
            if (DeviceChannels(direct) == 0 && direct != "Pattern")
                file.Violation("8.6.3", "color.family", $"Invalid colour space name /{direct}.");
            return;
        }
        if (space is not object?[] parts || parts.Length == 0 || file.Resolve(parts[0]) is not string family)
        {
            file.Violation("8.6.3", "color.definition", "Expected a colour space array or a built-in colour space name.");
            return;
        }
        if (!(checkedColors ??= []).Add(parts)) return;
        int n = parts.Length;
        if (family == "CalCMYK")
        {
            // Rendering of legacy input is specified separately from
            // whether a file may still declare the historical family.
            if (file.Version == "2.0")
                file.Violation("8.6.5.1", "color.calCmyk.removed", "CalCMYK was removed. Use DeviceCMYK or a four-channel ICCBased space.");
            else
                file.Diagnostics?.Advise("CalCMYK", "Legacy CalCMYK is rendered as DeviceCMYK.", clause:"8.6.5.1");
            return;
        }
        if (!(family switch
        {
            "DeviceRGB" or "DeviceGray" or "DeviceCMYK" or "G" or "RGB" or "CMYK" => n == 1,
            "CalGray" or "CalRGB" or "Lab" or "ICCBased" => n == 2,
            "Pattern" => n is 1 or 2,
            "Indexed" or "I" or "Separation" => n == 4,
            "DeviceN" => n is 4 or 5,
            _ => false
        }))
        {
            file.Violation("8.6.3", "color.definition", $"Unknown colour space family or wrong number of entries for /{family}.");
            return;
        }
        if (n == 1) return;
        var arg = file.Resolve(parts[1]);
        switch (family)
        {
            case "CalGray" or "CalRGB" or "Lab":
                CheckCalibrated(family, arg as Dict);
                break;
            case "ICCBased":
                CheckIcc(arg as Dict, depth);
                break;
            case "Indexed" or "I":
                CheckColorSpace(arg, depth + 1);
                if (SpaceName(arg) is "Pattern" or "Indexed" or "I")
                    file.Violation("8.6.6.3", "color.indexed.base", "Invalid base space for an Indexed colour space.");
                var indexLimit = file.Resolve(parts[2]);
                if (indexLimit is not double high || high is < 0 or > 255 || !file.IsInteger(indexLimit))
                {
                    file.Violation("8.6.6.3", "color.indexed.hival", "An Indexed high value must be an integer from 0 to 255.");
                    return;
                }
                int bytes = file.Resolve(parts[3]) switch
                {
                    Dict { Stream: not null } d => file.Decode(d).Length,
                    byte[] data => data.Length,
                    _ => -1
                };
                if (bytes != ((int)high + 1L) * Components(arg))
                    file.Violation("8.6.6.3", "color.indexed.lookup", "Palette length must equal (hival + 1) times the base component count.");
                break;
            case "Pattern":
                if (SpaceName(arg) == "Pattern") file.Violation("8.6.6.2", "color.pattern", "A pattern cannot use a Pattern base space.");
                CheckColorSpace(arg, depth + 1);
                break;
            case "Separation" or "DeviceN":
                bool multi = family == "DeviceN";
                string clause = multi ? "8.6.6.5" : "8.6.6.4";
                if (multi) CheckColorants(parts, depth);
                else if (arg is not string) file.Violation(clause, "color.separation.name", "A Separation colourant must be a name.");
                CheckColorSpace(parts[2], depth + 1);
                if (SpaceName(parts[2]) is "Indexed" or "I" or "Pattern" or "DeviceN" or "Separation")
                    file.Violation(clause, "color.tint.alternate", "A tint transform requires a device or CIE-based alternate space.");
                if (file.Dictionary(parts[3]) is not { } transform ||
                    !NumericArray(transform.Get("Domain"), multi ? 2 * file.Array(arg).Length : 2))
                    file.Violation(clause, "color.tint.inputs", "The tint transform requires one input per colourant.");
                else if (!file.FunctionMatches(transform, multi ? file.Array(arg).Length : 1, Components(parts[2])))
                    file.Violation(clause, "color.tint.outputs", "The tint transform must produce one value per alternate component.");
                break;
        }
    }

    void CheckCalibrated(string family, Dict? parameters)
    {
        string clause = family switch { "CalGray" => "8.6.5.2", "CalRGB" => "8.6.5.3", _ => "8.6.5.4" };
        if (parameters is not { Stream: null })
        {
            file.Violation(clause, "color.calibrated.dictionary", "Missing colour space parameter dictionary.");
            return;
        }
        var white = parameters.Get("WhitePoint");
        if (!NumericArray(white, 3) || file.Numbers(white) is not [> 0, 1, > 0])
            file.Violation(clause, "color.white", "WhitePoint requires positive X and Z and a Y value of 1.");
        if (file.Resolve(parameters.Get("BlackPoint")) is { } black &&
            (!NumericArray(black, 3) || file.Numbers(black).Any(v => v < 0)))
            file.Violation(clause, "color.black", "BlackPoint requires three non-negative numbers.");
        if (family != "Lab" && file.Resolve(parameters.Get("Gamma")) is { } gamma &&
            (family == "CalGray" ? gamma is not double g || g <= 0 : !NumericArray(gamma, 3) || file.Numbers(gamma).Any(v => v <= 0)))
            file.Violation(clause, "color.gamma", "Gamma must supply a positive exponent for each component.");
        if (family == "CalRGB" && file.Resolve(parameters.Get("Matrix")) is { } m && !NumericArray(m, 9))
            file.Violation(clause, "color.matrix", "CalRGB requires nine numbers when Matrix is provided.");
        if (family == "Lab")
        {
            CheckRange(parameters, clause, 2);
            foreach (var name in new[] { "Gamma", "Matrix", "DecodeABC", "MatrixABC", "DecodeLMN", "MatrixLMN" })
                if (file.Resolve(parameters.Get(name)) != null)
                {
                    file.Violation(clause, "color.lab.implicit", "The Lab decoding functions and matrix coefficients are implicit.");
                    break;
                }
        }
    }

    void CheckRange(Dict dict, string clause, int channels)
    {
        if (file.Resolve(dict.Get("Range")) is not { } range) return;
        if (NumericArray(range, channels * 2))
        {
            var values = file.Numbers(range);
            if (Enumerable.Range(0, channels).All(i => values[2*i] <= values[2*i+1])) return;
        }
        file.Violation(clause, "color.range", "Expected one ordered pair of bounds for each ranged component.");
    }

    HashSet<Dict>? checkedIcc, labProfiles;

    // 13.6.3.1 requires RGB. An ICC Lab profile can also declare three
    // channels and is valid for ordinary graphics, but not for 3D artwork.
    internal void CheckArtworkSpace(object?[] space)
    {
        if (space.Length!=2 || file.Resolve(space[0]) is not ("ICCBased" or "CalRGB")) return;
        CheckResourceColor("ColorSpace",space);
        if (file.Resolve(space[0]) is "ICCBased" && file.Dictionary(space[1]) is { } icc && labProfiles?.Contains(icc)==true)
            file.ContentViolation("13.6.3.1","media.rgbProfile","A 3D stream requires an RGB-based ICC profile.",icc.Number);
    }

    void CheckIcc(Dict? profile, int depth)
    {
        const string clause = "8.6.5.5";
        if (profile is not { Stream: not null } || file.Resolve(profile.Get("N")) is not double count ||
            count is not (1 or 3 or 4) || !file.IsInteger(file.Resolve(profile.Get("N"))))
        {
            file.Violation(clause, "color.icc.channels", "ICCBased requires a profile stream with N equal to 1, 3 or 4.");
            return;
        }
        CheckRange(profile, clause, (int)count);
        if (file.Resolve(profile.Get("Metadata")) is { } metadata && metadata is not Dict { Stream: not null })
            file.ContentViolation(clause, "color.icc.metadata", "ICC metadata must be a stream.", profile.Number);
        if (file.Resolve(profile.Get("Alternate")) is { } alternate)
        {
            CheckColorSpace(alternate, depth + 1);
            if (SpaceName(alternate) == "Pattern" || Components(alternate) != count)
                file.Violation(clause, "color.icc.alternate", "The ICC alternate must match N and cannot be a pattern.");
        }
        if (!(checkedIcc ??= []).Add(profile)) return;
        var bytes = file.Decode(profile);
        var data = bytes.AsSpan();
        if (data.Length < 132 || !data[36..40].SequenceEqual("acsp"u8))
        {
            file.Violation(clause, "color.icc.header", "Missing ICC header, signature or tag count.");
            return;
        }
        IccProfile.CheckDirectory(data,
            (code,message) => file.ContentViolation(clause,"color.icc."+code,message,profile.Number),
            file.Diagnostics?.Cancellation ?? default);
        // Table 67 in Part 1 and Table 66 in Part 2 permit later
        // profiles. A later minor version is not an error by itself.
        if (data[8] == 0 || data[10] != 0 || data[11] != 0)
            file.ContentViolation(clause, "color.icc.version", "Invalid ICC version header.",profile.Number);
        if (!data[20..24].SequenceEqual("Lab "u8) && !data[20..24].SequenceEqual("XYZ "u8))
            file.ContentViolation(clause, "color.icc.pcs", "The ICC connection space must be Lab or XYZ.",profile.Number);
        var kind = data[12..16];
        if (!kind.SequenceEqual("scnr"u8) && !kind.SequenceEqual("mntr"u8) && !kind.SequenceEqual("prtr"u8) && !kind.SequenceEqual("spac"u8))
            file.Violation(clause, "color.icc.class", "Invalid ICCBased profile class.");
        var cs = data[16..20];
        if (cs.SequenceEqual("Lab "u8)) (labProfiles ??= []).Add(profile);
        if (count != (cs.SequenceEqual("GRAY"u8) ? 1 : cs.SequenceEqual("RGB "u8) || cs.SequenceEqual("Lab "u8) ? 3 :
            cs.SequenceEqual("CMYK"u8) ? 4 : 0))
            file.Violation(clause, "color.icc.mismatch", "The profile colour space does not match N.");
        else if (data[8] == 4) IccProfile.ValidateMultiProcess(bytes, (int)count, file, profile.Number);
    }

    int colorantBudget = 1_000_000;

    void CheckColorants(object?[] parts, int depth)
    {
        const string clause = "8.6.6.5";
        var items = file.Array(parts[1]);
        if (items.Length == 0 || items.Any(item => file.Resolve(item) is not string))
        {
            file.Violation(clause, "color.devicen.names", "DeviceN requires an array of colourant names.");
            return;
        }
        if ((colorantBudget -= items.Length) < 0 || items.Length > PdfFile.MaxColorComponents)
            throw new NotSupportedException("PDF colourant component limit.");
        if (items.Length > 32)
            file.Advise("DeviceNChannels", "This DeviceN colour space has more than 32 components.");
        var names = items.Select(item => file.Name(item)).ToArray();
        var attributes = file.Dictionary(parts.ElementAtOrDefault(4));
        if (parts.Length == 5 && attributes is not { Stream: null })
            file.Violation(clause, "color.devicen.attributes", "DeviceN attributes must be a dictionary.");
        var subtype = file.Resolve(attributes?.Get("Subtype"));
        if (subtype is not (null or "DeviceN" or "NChannel"))
            file.Violation(clause, "color.devicen.subtype", "Expected DeviceN or NChannel.");
        bool nChannel = subtype is "NChannel";
        var used = new HashSet<string>();
        foreach (var name in names)
            if (name == "All" || (name == "None" ? nChannel : !used.Add(name)))
                file.Violation(clause, "color.devicen.names", "Forbidden or duplicate DeviceN colourant name.");

        if (attributes == null) return;
        Dict? Dictionary(Dict parent, string key)
        {
            if (file.Resolve(parent.Get(key)) is not { } value) return null;
            if (value is Dict { Stream: null } dict)
            {
                if ((colorantBudget -= dict.Count) < 0) throw new InvalidDataException("PDF colourant dictionary limit.");
                return dict;
            }
            file.Violation(clause, "color.devicen.dictionary", $"{key} requires a dictionary.");
            return null;
        }

        var process = Dictionary(attributes, "Process");
        var components = file.Array(process?.Get("Components"));
        var order = components.Select(item => file.Name(item)).ToArray();
        if (process != null)
        {
            var space = process.Get("ColorSpace");
            CheckColorSpace(space, depth + 1);
            if (SpaceName(space) is "Pattern" or "Indexed" or "Separation" or "DeviceN" ||
                file.Version == "2.0" && SpaceName(space) == "Lab" ||
                Components(space) != components.Length || components.Any(item => file.Resolve(item) is not string))
                file.Violation(clause, "color.devicen.process", "Process requires a device or CIE-based colour space and corresponding component names.");
            else if (order.Distinct(StringComparer.Ordinal).Count() != order.Length ||
                order.Any(name => name is "All" or "None") ||
                ProcessPlates.Any(ink => Array.IndexOf(order,ink) is >= 0 and var pos &&
                    (order.Length != 4 || ProcessPlates[pos] != ink)) ||
                nChannel && order.Length != 4 && used.Overlaps(ProcessPlates))
                file.Violation(clause, "color.devicen.model", "Component names must identify distinct process channels and preserve the reserved CMYK identities.");
            else if (nChannel && components.Length is 1 or 3)
            {
                int start = Array.IndexOf(names, order[0]);
                if (start < 0 || !names.Skip(start).Take(order.Length).SequenceEqual(order))
                    file.Violation(clause, "color.devicen.order", "Non-CMYK process components must occur in sequence and in process order.");
            }
        }
        var colors = Dictionary(attributes, "Colorants");
        // Shared colourant and mixing dictionaries may contain inks that
        // do not occur in this particular instance, but their types still apply.
        if (colors != null)
            foreach (var (key, value) in colors)
            {
                if (file.Resolve(value) == null) continue;
                var spot = file.Array(value);
                if (spot.Length != 4 || file.Name(spot[0]) != "Separation" || file.Name(spot[1]) != key)
                    file.Violation(clause, "color.devicen.spot", "A Colorants entry must be a Separation with the same name.");
                else CheckColorSpace(spot, depth + 1);
            }
        if (nChannel)
        {
            var processNames = new HashSet<string>(order);
            foreach (string name in used)
                if (!processNames.Contains(name) && !ProcessPlates.Contains(name) && file.Resolve(colors?.Get(name)) == null)
                    file.Violation(clause, "color.devicen.spot", "NChannel requires a Separation definition for each spot colourant.");
        }

        if (Dictionary(attributes, "MixingHints") is not { } hints) return;
        var solidities = Dictionary(hints, "Solidities");
        if (solidities != null && solidities.Values.Select(file.Resolve).Any(v => v != null && (v is not double d || d is < 0 or > 1)))
            file.Violation(clause, "color.devicen.solidity", "Ink solidities must be numbers from 0 to 1.");
        var printing = file.Resolve(hints.Get("PrintingOrder"));
        if (printing != null || solidities != null)
        {
            if (printing is object?[] inks && (colorantBudget -= inks.Length) < 0)
                throw new InvalidDataException("PDF colourant printing order limit.");
            if (printing is not object?[] sequence || sequence.Any(v => file.Resolve(v) is not string) ||
                !names.ToHashSet().IsSubsetOf(sequence.Select(v => file.Name(v))))
                file.Violation(clause, "color.devicen.printingOrder", "PrintingOrder must name every DeviceN component when Solidities is present or PrintingOrder is specified.");
        }
        if (Dictionary(hints, "DotGain") is { } gain)
            foreach (var value in gain.Values.Select(file.Resolve))
                if (value != null && (value is not Dict fn || !file.FunctionMatches(fn, 1, 1)))
                    file.Violation(clause, "color.devicen.dotGain", "Dot gain requires a single-input, single-output function.");
    }

    internal void CheckShading(Dict d, int type)
    {
        if (!file.BeginShadingCheck(d)) return;
        const string clause = "8.7.4";
        if (type is < 1 or > 7 || !file.IsInteger(file.Resolve(d.Get("ShadingType"))) || (type >= 4) != (d.Stream != null))
            file.Violation(clause, "shading.type", "Types 1-3 require a dictionary and types 4-7 require a stream.");
        if (file.Resolve(d.Get("AntiAlias")) is not (null or bool))
            file.Violation("8.7.4.3", "shading.antialias", "AntiAlias must be a boolean.");
        object? space = d.Get("ColorSpace");
        CheckColorSpace(space);
        string name = SpaceName(space);
        var function = file.Resolve(d.Get("Function"));
        if (name == "Pattern" || (name is "Indexed" or "I" && (type <= 3 || function != null)))
            file.Violation(clause, "shading.space", "A pattern is not a shading colour space. Function shadings cannot use Indexed.");
        if (type <= 3 && function == null)
            file.Violation(clause, "shading.function", "Types 1-3 require a Function.");
        if (function != null)
        {
            int n = Components(space), inputs = type == 1 ? 2 : 1;
            bool matches = function switch
            {
                Dict fn => file.FunctionMatches(fn, inputs, n),
                object?[] items => items.Length == n && items.All(v => file.Dictionary(v) is { } single &&
                    file.FunctionMatches(single, inputs, 1)),
                _ => false
            };
            if (!matches)
                file.Violation("8.7.4.5", "shading.dimensions", "Function inputs must match the shading and outputs must match the colour space.");
            else if (type is >= 1 and <= 7)
            {
                // Both limits matter, including reversed axial/radial domains
                // and meshes that store a single decoded function parameter.
                double[] limits = file.Numbers(d.Get("Domain"));
                if (type >= 4)
                {
                    double[] decoded = file.Numbers(d.Get("Decode"));
                    limits = decoded.Length == 6 ? decoded[4..] : [];
                }
                else if (file.Resolve(d.Get("Domain")) == null)
                    limits = type == 1 ? [0,1,0,1] : [0,1];
                bool Covers(object? part)
                {
                    var fnDomain = file.Numbers(file.Dictionary(part)?.Get("Domain"));
                    if (fnDomain.Length != limits.Length) return false;
                    for (int i = 0; i < limits.Length; i += 2)
                        if (fnDomain[i] > Math.Min(limits[i], limits[i+1]) ||
                            fnDomain[i+1] < Math.Max(limits[i], limits[i+1])) return false;
                    return true;
                }
                if (limits.Length == 2*inputs && !(function is object?[] list ? list.All(Covers) : Covers(function)))
                    file.Violation($"8.7.4.5.{type+1}", "shading.coverage", "Each function domain must cover the whole shading parameter interval.");
            }
        }
        if (type is >= 4 and <= 7)
        {
            string mesh = $"8.7.4.5.{type + 1}";
            object? Integer(string key) => file.Resolve(d.Get(key)) is { } value && file.IsInteger(value) ? value : null;
            if (Integer("BitsPerCoordinate") is not (1.0 or 2.0 or 4.0 or 8.0 or 12.0 or 16.0 or 24.0 or 32.0) ||
                Integer("BitsPerComponent") is not (1.0 or 2.0 or 4.0 or 8.0 or 12.0 or 16.0) ||
                type != 5 && Integer("BitsPerFlag") is not (2.0 or 4.0 or 8.0))
                file.Violation(mesh, "shading.bits", "Invalid integer bit width for mesh coordinates, components or flags.");
            if (type == 5 && !file.IntegerValue(file.Resolve(d.Get("VerticesPerRow")), 2))
                file.Violation(mesh, "shading.columns", "A lattice requires at least two vertices per row.");
            if (!NumericArray(d.Get("Decode"), 4 + 2 * (function == null ? Components(space) : 1)))
                file.Violation(mesh, "shading.decode", "Supply Decode pairs for both coordinates and each stored sample.");
            else file.CheckMeshRecords(d,type,function == null ? Components(space) : 1);
        }
        if (file.Resolve(d.Get("Background")) is { } color && !NumericArray(color, Components(space)))
            file.Violation(clause, "shading.background", "The number of background components must match the colour space.");
        if (file.Resolve(d.Get("BBox")) is { } box && !NumericArray(box, 4))
            file.Violation(clause, "shading.bbox", "BBox requires four numbers.");
        if (type is >= 1 and <= 3 && file.Resolve(d.Get("Domain")) is { } domain && !NumericArray(domain, type == 1 ? 4 : 2))
            file.Violation(clause, "shading.domain", "Invalid shading domain dimensions.");
        if (type == 1 && file.Resolve(d.Get("Matrix")) is { } matrix && !NumericArray(matrix, 6))
            file.Violation(clause, "shading.matrix", "The shading matrix requires six numbers.");
        if (type is 2 or 3)
        {
            if (!NumericArray(d.Get("Coords"), type * 2))
                file.Violation(clause, "shading.coords", "Axial and radial shadings require four and six coordinates respectively.");
            else if (type == 3 && file.Numbers(d.Get("Coords")) is [_, _, var start, _, _, var end] && (start < 0 || end < 0))
                file.Violation(clause, "shading.radius", "Radial shading radii cannot be negative.");
            if (file.Resolve(d.Get("Extend")) is { } ext &&
                (ext is not object?[] e || e.Length != 2 || e.Any(v => file.Resolve(v) is not bool)))
                file.Violation(clause, "shading.extend", "Extend requires two Boolean values.");
        }
    }
}
