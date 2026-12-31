using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    int maskDepth;
    // 11.6.5. An alpha mask accumulates only shape and opacity. Ignore even
    // isolated subgroups' blend spaces until a nested luminosity mask needs
    // colour again. Keep the state local to the innermost active mask.
    bool alphaOnly;
    readonly HashSet<Dict> checkedBlendingProfiles = [];

    // 11.3.4. A source-only profile may render a single colour, but it
    // cannot convert the other members of the group into its device space.
    // Matrix/TRC RGB and monochrome profiles provide both directions.
    void CheckBlendProfile(Dict profile, byte[] bytes)
    {
        if (!checkedBlendingProfiles.Add(profile) || bytes.Length < 132) return;
        var span = bytes.AsSpan();
        var cs = span[16..20];
        bool gray = cs.SequenceEqual("GRAY"u8), rgb = cs.SequenceEqual("RGB "u8);
        if (!gray && !rgb && !cs.SequenceEqual("CMYK"u8)) return;
        var tags = new HashSet<string>(StringComparer.Ordinal);
        int n = System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(span[128..]);
        if (n < 0 || n > Math.Min(65536,(bytes.Length-132)/12))
        {
            file.ContentViolation("11.3.4","group.icc.tags","Invalid ICC blending profile tag count.",profile.Number);
            return;
        }
        for (int i = 0; i < n; i++)
        {
            var entry = span.Slice(132+12*i,12);
            int start = System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(entry[4..]);
            int length = System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(entry[8..]);
            if (start >= 132+12*n && length >= 8 && start <= span.Length-length)
                tags.Add(System.Text.Encoding.ASCII.GetString(entry[..4]));
        }
        bool matrix = gray && tags.Contains("kTRC") ||
            rgb && new[] { "rTRC","gTRC","bTRC","rXYZ","gXYZ","bXYZ" }.All(tags.Contains);
        if (matrix || tags.Any(t => t is "A2B0" or "A2B1" or "A2B2" or "D2B0" or "D2B1" or "D2B2" or "D2B3") &&
            tags.Any(t => t is "B2A0" or "B2A1" or "B2A2" or "B2D0" or "B2D1" or "B2D2" or "B2D3")) return;
        file.ContentViolation("11.3.4","group.icc.direction","A blending profile requires both device-to-PCS and PCS-to-device transforms.",profile.Number);
    }

    internal void CheckMaskSpace(Dict mask, Dict form)
    {
        var group = file.Dictionary(form.Get("Group"));
        if (group == null) return;
        var raw = file.Resolve(group.Get("CS"));
        bool luminance = file.Name(mask.Get("S")) == "Luminosity";
        var local = file.Dictionary(form.Get("Resources"));
        // A form with inherited resources may be shared by callers with
        // different mappings. Check those names again at each invocation.
        if (local == null && raw is string name && !BuiltInSpace(name)) return;
        local ??= new();
        CheckGroup(form,local,true);
        if (!luminance) return;
        if (raw == null)
            file.ContentViolation("11.6.5","smask.space","A luminosity mask group must specify CS.",mask.Number);
        else if (file.Resolve(mask.Get("BC")) is { } bc && !NumericArray(bc,Components(GroupColor(raw,local))))
            file.ContentViolation("11.6.5","smask.backdrop","BC must match the group component count.",mask.Number);
    }

    internal void CheckGroup(Dict owner, Dict resources, bool independent)
    {
        if (file.Resolve(owner.Get("Group")) is not { } entry) return;
        void Error(string code, string message) =>
            file.ContentViolation("11.6.6", "group." + code, message, owner.Number);
        if (entry is not Dict { Stream: null } group)
        {
            Error("dictionary", "Group must be an attributes dictionary.");
            return;
        }
        if (file.Resolve(group.Get("Type")) is not (null or "Group") ||
            file.Name(group.Get("S")) != "Transparency")
            Error("type", "Expected group subtype Transparency and optional Type Group.");
        if (file.Resolve(group.Get("I")) is not (null or bool) ||
            file.Resolve(group.Get("K")) is not (null or bool))
            Error("flags", "Isolation and knockout flags must be booleans.");
        if (file.Resolve(group.Get("CS")) is not { } raw) return;
        if (!independent && file.Resolve(group.Get("I")) is not true)
            Error("inherit", "A non-isolated child group must inherit its parent's blending colour space.");
        var space = GroupColor(raw, resources);
        CheckColorSpace(space);
        var family = SpaceName(space);
        if (family is not ("DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "CalGray" or "CalRGB" or "ICCBased"))
            Error("space", "Expected an additive or subtractive device or CIE-based blending space.");
        if (family == "ICCBased" && file.Dictionary(file.Array(space).ElementAtOrDefault(1)) is { Stream: not null } profile)
        {
            var bytes = file.Decode(profile);
            CheckBlendProfile(profile,bytes);
            if (bytes.Length >= 20 && bytes.AsSpan(16, 4).SequenceEqual("Lab "u8))
                Error("space", "Lightness-chromaticity ICC profiles are not blending spaces.");
        }
    }

    void SetSoftMask(State s, object entry, Dict resources)
    {
        s.SelectedMask = false;
        s.Mask = null;
        s.MaskTransfer = null;
        s.Luminosity = false;
        if (entry is "None") return;
        void Error(string code, string message)
        {
            if (file.Validating) file.Violation("11.6.5", "smask." + code, message);
        }
        if (file.Validating) file.CheckMaskDefinition(entry, null);
        if (entry is not Dict { Stream: null } mask) return;
        string subtype = file.Name(mask.Get("S"));
        if (file.Dictionary(mask.Get("G")) is not { Stream: not null } form) return;
        var local = file.ProgramResources(form,page.Resources);
        var group = file.Dictionary(form.Get("Group"));
        if (file.Validating) CheckGroup(form, local, true);
        s.SelectedMask = Selection?.Calls("SoftMask", form.Number, Selection.Current) == true;
        s.Luminosity = subtype == "Luminosity";
        var saved = (blending, colorResources, lastLetterEnd, groupDepth, ancestors, currentGroup, alphaOnly);
        maskDepth++;
        try
        {
            alphaOnly = !s.Luminosity;
            // The caller can still need raw mask pixels in ProcessCanvas.
            // Keep its retention depth even though its colours do not apply.
            s.Mask = [];
            // 11.5.2-3, 11.6.5. The mask is independent of the caller's
            // backdrop and colour space. Its own initial backdrop lies outside
            // the BBox clip. Neither /BC nor group colour affects alpha masks.
            blending = null;
            ancestors = default;
            currentGroup = null;
            if (s.Luminosity)
            {
                colorResources = file.Dictionary(local.Get("ColorSpace"));
                object? source = file.Resolve(group?.Get("CS"));
                if (source == null) Error("space", "A luminosity mask group must specify CS.");
                var space = SelectGroupSpace(form,local,source ?? "DeviceGray",true,"SoftMask");
                blending = GroupSpace(space);
                var background = file.Resolve(mask.Get("BC"));
                if (background != null && !NumericArray(background, Components(space)))
                    Error("backdrop", "BC must contain one number per group colour component.");
                bool valid = background != null && NumericArray(background,Components(space));
                double[] values = valid ? file.Numbers(background) : Components(space) == 4 ? [0,0,0,1] : new double[Math.Clamp(Components(space),1,4)];
                uint color = valid ? Color(space,values,remap:false) : 0xff000000;
                var shape = new VectorGeometry(Rect(0,0,page.Width,page.Height), Matrix.Identity);
                if (blending?.Native is { } model)
                {
                    groupDepth++;
                    processPaints[shape] = (new NativePaint(model.Sample(values)),default);
                }
                if (!s.SelectedMask) s.Mask.Add(new VectorPath(shape,color));
            }
            else if (GroupTrace != null)
                SelectGroupSpace(form,local,null,true,"SoftMask");
            Form(new State(s.Ctm, s.Mask) { ClipBox = s.ClipBox }, form, resources, maskSource: true);
            if (Trace != null) return;
            if (blending?.Native is { } luminosity)
                s.Mask = RasterGroup(s.Mask,luminosity,Matrix.Identity,[],null,true);
            else if (blending?.Luminance is { } y)
                s.Mask = [new VectorGroup(s.Mask) { Transfer = y }];
            if (file.Dictionary(mask.Get("TR")) is { } transfer)
            {
                if (file.Validating && (!NumericArray(transfer.Get("Domain"), 2) ||
                    file.Resolve(transfer.Get("Range")) is { } range && !NumericArray(range, 2)))
                    Error("transfer", "A soft-mask transfer function must have one input and one output.");
                s.MaskTransfer = TransferSamples(transfer);
            }
        }
        finally
        {
            (blending, colorResources, lastLetterEnd, groupDepth, ancestors, currentGroup, alphaOnly) = saved;
            maskDepth--;
        }
    }
}
