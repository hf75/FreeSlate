namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The records of a chart: those between its first and its last one ([MS-XLS] 2.1.7.20.1), of a chart in a sheet or a
/// sheet that is one, long ones as a whole.
/// </summary>
sealed class XlsChart
{
    public readonly List<(int Type, byte[] Data)> Records = [];

    /// <summary>The shapes that stand in the chart.</summary>
    public readonly XlsDrawing Drawing = new();
}
