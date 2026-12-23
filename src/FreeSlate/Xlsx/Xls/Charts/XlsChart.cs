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

    /// <summary>How the chart is printed, as a sheet says it; for a sheet that is a chart, that sheet.</summary>
    public XlsSheet Page = new();

    /// <summary>The frame an older sheet gives the chart in the record of its object: its fill, its line, its kind.</summary>
    public byte[]? Frame;

    /// <summary>The list the sheets of its references count in, in a file older than BIFF8, and what its numbers of names count from.</summary>
    public List<XlsExternSheet>? Sheets;
    public int FirstName;
}
