namespace FreeSlate.Xlsx.Xlsb;

static class PivotShapes
{
    public static readonly Shape CalculatedMembers = new("calculatedMembers", Brt.BeginPCDCalcMems, Brt.EndPCDCalcMems, x => x.Count("calculatedMember"));
}
