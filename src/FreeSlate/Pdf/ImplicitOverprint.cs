using System.Numerics;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // 11.7.3, 11.7.4.3. A spot plane participates in alpha accumulation but
    // bypasses the transformations between the process blending spaces.
    static readonly ProcessSpace NativeSpot = new("Separation",1);

    Vector4 SpotSample(object? space, double[]? source)
    {
        if (space == null || source == null || SpaceName(space) is not ("Separation" or "DeviceN"))
            return Vector4.One;
        var map = InkMap(space);
        if (!map.Native || map.Slot < 0 || map.Slot >= source.Length) return Vector4.One;
        double amount = Math.Clamp(source[map.Slot],0,1);
        if (Device!.SimulateDotGain && map.DotGain != null) amount = DeviceFunction(map.DotGain,amount);
        return new Vector4(new Vector3((float)(1-amount)),1);
    }

    // Which blend inputs use the backdrop on the intersection? This is
    // paint state, not an attribute of a cached image. Computed samples
    // use their named channels, never the OPM 1 individual-zero test.
    byte RetainedPlates(ProcessSpace? target, object? space, bool over, double[]? currentInk = null)
    {
        if (target == null || !over || maskDepth != 0) return 0;
        for (int level = 0; level < 9; level++)
        {
            string name = SpaceName(space);
            if (name is "I" or "Indexed" or "Pattern" && file.Array(space) is [_,var underlying,..])
            {
                space = underlying;
                currentInk = null;
                continue;
            }
            bool named = space != null && name is "Separation" or "DeviceN";
            if (target == NativeSpot)
                return named && InkMap(space!) is { Native:true, Slot:>=0 } ? (byte)0 : (byte)7;
            if (!ProcessProfile(target))
            {
                if (named && Device is { Process: true } &&
                    InkMap(space!) is { Native:true, KeepProcess:15, Missing.Count:0, ProcessSlots.Length:0 })
                    return 15;
                return 0;
            }
            byte keep = 0;
            if (currentInk is { Length:4 } && GroupCmyk(target,space))
            {
                for (int i = 0; i < 4; i++) if (currentInk[i] == 0) keep |= (byte)(1<<i);
                return keep;
            }
            if (!named) return 0;
            if (Device is { Process: true })
            {
                var map = InkMap(space!);
                if (!map.Native || map.ProcessSlots.Length > 0 || map.Missing.Count > 0) return 0;
                return map.KeepProcess;
            }
            if (target.Profile == null) return 0;
            var id = file.Array(space).ElementAtOrDefault(1);
            string[] names = name == "Separation" ? [file.Name(id)] : file.Array(id).Select(v=>file.Name(v)).ToArray();
            if (names.All(n=>ProcessPlates.Contains(n) || n is "None" or "All") && !names.Contains("All"))
                for (int i = 0; i < 4; i++)
                    if (!names.Contains(ProcessPlates[i])) keep |= (byte)(1<<i);
            return keep;
        }
        throw new InvalidDataException("PDF overprint colour space recursion.");
    }

    // A non-normal blend can change an initially retained channel even
    // when the elementary object would deposit no ink on it. Run the
    // implicit non-isolated group in component space so it sees cb.
    void SelectOverprintDevice(State state)
    {
        if (!Printing || Device is not { ComponentReplay:false, Preseparated:false, Monochrome:false }) return;
        Device.UsesOverprint |= state.FillOverprint || state.StrokeOverprint;
        Device.UsesBlend |= state.Blend != "normal";
        if (Device.UsesOverprint && Device.UsesBlend)
            Device.NeedsReplay = Device.NativePage = true;
    }
}
