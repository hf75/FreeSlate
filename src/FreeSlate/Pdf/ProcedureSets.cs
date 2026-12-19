namespace FreeSlate.Pdf;

// 14.2. ProcSet is an optional compatibility declaration. It is never a
// dispatch table for interpreting or printing untrusted input.
[Flags]
enum ProcedureSets : byte { None=0, PDF=1, Text=2, ImageB=4, ImageC=8, ImageI=16 }

sealed partial class PdfFile
{
    readonly Dictionary<object?[],ProcedureSets> procedureSets = [];
    int procedureWork = 2_000_000;

    internal ProcedureSets? DeclaredProcedures(Dict resources)
    {
        if (Resolve(resources.Get("ProcSet")) is not object?[] values) return null;
        if (procedureSets.TryGetValue(values,out var result)) return result;
        if (--procedureWork<0) throw new InvalidDataException("PDF procedure set limit.");
        foreach (var raw in values)
        {
            diagnostics!.Cancellation.ThrowIfCancellationRequested();
            if (--procedureWork<0) throw new InvalidDataException("PDF procedure set limit.");
            result |= Resolve(raw) switch
            {
                "PDF" => ProcedureSets.PDF, "Text" => ProcedureSets.Text,
                "ImageB" => ProcedureSets.ImageB, "ImageC" => ProcedureSets.ImageC, "ImageI" => ProcedureSets.ImageI,
                _ => ProcedureSets.None // Invalid members are diagnosed by the resource checks.
            };
        }
        procedureSets.Add(values,result);
        return result;
    }
}

sealed partial class Interpreter
{
    sealed partial class ContentValidation
    {
        // Report only the first use of each missing category per program.
        ProcedureSets checkedProcedures;

        void RequireProcedure(ProcedureSets category)
        {
            if (defaultAppearance || (checkedProcedures & category) != 0) return;
            checkedProcedures |= category;
            if (file.DeclaredProcedures(resources) is not { } declared || (declared & category) != 0) return;
            string id = category switch
            {
                ProcedureSets.PDF => "pdf", ProcedureSets.Text => "text",
                ProcedureSets.ImageB => "imageB", ProcedureSets.ImageC => "imageC",
                ProcedureSets.ImageI => "imageI", _ => "image"
            };
            Error(!pdf2 && category == ProcedureSets.Text ? "9.4.1" : "14.2", "procSet."+id,
                $"The declared procedure sets omit {category}.");
        }

        void CheckOperatorProcedure()
        {
            // Text operators need only Text. BI and Do are classified once
            // the image dictionary or the invoked form is available.
            switch (op)
            {
                case "BT" or "ET" or "Tc" or "Tw" or "Tz" or "TL" or "Tf" or "Tr" or "Ts" or "Td" or
                    "TD" or "Tm" or "T*" or "Tj" or "TJ" or "'" or "\"":
                    RequireProcedure(ProcedureSets.Text);
                    break;
                case "BI" or "Do" or "MP" or "DP" or "BMC" or "BDC" or "EMC" or "BX" or "EX" or "d0" or "d1":
                    break;
                default:
                    RequireProcedure(ProcedureSets.PDF);
                    break;
            }
        }

        void CheckImageProcedure(bool mask, object? space)
        {
            if (defaultAppearance || resources.Get("ProcSet") == null) return;
            var category = mask ? ProcedureSets.ImageB : file.PaintFamily(space) switch
            {
                "Indexed" or "I" => ProcedureSets.ImageI,
                "DeviceGray" or "CalGray" or "G" => ProcedureSets.ImageB,
                "ICCBased" when CountComponents(file,space) == 1 => ProcedureSets.ImageB,
                "DeviceRGB" or "RGB" or "CalRGB" or "Lab" or "DeviceCMYK" or "CMYK" or "Separation" or
                    "DeviceN" or "ICCBased" => ProcedureSets.ImageC,
                _ => ProcedureSets.None
            };
            if (category != ProcedureSets.None) RequireProcedure(category);
            // JPX may supply its own colour model. Never assume that it is
            // gray merely because ColorSpace is absent.
            else if (space == null && file.DeclaredProcedures(resources) is { } declared &&
                (declared & (ProcedureSets.ImageB | ProcedureSets.ImageC | ProcedureSets.ImageI)) == 0)
                RequireProcedure(ProcedureSets.ImageB | ProcedureSets.ImageC | ProcedureSets.ImageI);
        }
    }
}
