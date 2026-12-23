using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // What is still to be written of a sheet.
    sealed partial class SheetRecords
    {
        /// <summary>Writes a cell with a formula; false where the cell is written as the value it shows.</summary>
        bool FormulaCell(int row, in Cell cell) => false;

        void Pivots() { }
        void Consolidation() { }
        void CustomViews() { }
        void Conditions() { }
        void Validations() { }
        void Tables() { }
    }
}
