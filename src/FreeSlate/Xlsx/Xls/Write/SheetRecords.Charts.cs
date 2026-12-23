namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Sheets that are a chart.
    sealed partial class SheetRecords
    {
        /// <summary>
        /// What the list of the sheets says the sheet is: 0 a worksheet (or a dialog), 1 a macro sheet, 2 a chart. It has to
        /// be what the sheet's first record says, or Excel refuses the file.
        /// </summary>
        public int Type => sheet.Kind == SheetKind.Macro ? 1 : 0;

        /// <summary>
        /// The place of a sheet that is a chart ([MS-XLS] 2.1.7.20.1): its first record is of the kind 0x20, what follows is
        /// a chart's. Until charts are written, it is an empty worksheet of the name.
        /// </summary>
        void ChartSheet() => Worksheet();
    }
}
