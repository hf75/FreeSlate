namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    readonly HashSet<Dict> checkedDeviceTransfers=[];

    // 10.4 in ISO 32000-1, 10.5 in ISO 32000-2. Check the same additive
    // inputs used by the scene and plate lookup tables (also exact 1/2).
    // An explicit function Range is applied before the device sees the
    // result. A sample can prove a violation, never general conformance.
    bool DeviceTransfer(Dict function,int? owner,CancellationToken token)
    {
        if (!FunctionMatches(function,1,1)) return false;
        if (!checkedDeviceTransfers.Add(function)) return true;
        if (checkedDeviceTransfers.Count>16384) throw new InvalidDataException("Transfer validation limit.");
        string clause=Version=="2.0" ? "10.5" : "10.4";
        diagnostics?.Advise("DeviceTransfer",
            "A transfer function depends on the output device. Avoid it in device-independent graphics.",
            function.Number ?? owner,clause);
        if (Numbers(function.Get("Range")) is [var low,var high] && low>=0 && high<=1) return true;
        var apply=validationFunctions!.Prepare(function);
        for (int i=0;i<=256;i++)
        {
            if ((i&15)==0) token.ThrowIfCancellationRequested();
            double light=i==256 ? .5 : i/255d;
            if (apply([light]) is [var value] && double.IsFinite(value) && value>=-1e-12 && value<=1+1e-12)
                continue;
            ContentViolation(clause,"transfer.output","A device transfer result falls outside the unit interval.",
                function.Number ?? owner);
            break;
        }
        return true;
    }
}
