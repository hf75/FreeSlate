using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What Find keeps from one call to the next.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// How Find and Replace look, as they were told last: what a call leaves out stays as it was (documented and measured: what is searched, whole
    /// cells or parts, rows or columns first, whether case counts).
    /// </summary>
    internal sealed class Finding
    {
        public FindIn In { get; set; } = FindIn.Contents;
        public bool WholeCell { get; set; }
        public bool ByColumns { get; set; }
        public bool MatchCase { get; set; }

        /// <summary>What was looked for last and which way, for FindNext and FindPrevious.</summary>
        public string? Text { get; set; }

        public bool ByFormat { get; set; }
    }

    internal Finding Search { get; } = new();

    /// <summary>The formats Find looks for (Application.FindFormat).</summary>
    internal CellPattern FindFormat { get; } = new();

    /// <summary>The formats Replace gives the cells (Application.ReplaceFormat).</summary>
    internal CellPattern ReplaceFormat { get; } = new();
}
