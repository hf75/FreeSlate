namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // The objects of a sheet.
    sealed partial class SheetRecords
    {
        partial void Drawings()
        {
            var art = new SheetArt(owner, sheet, index);
            art.Objects();
            art.Write(Output);
        }
    }
}
