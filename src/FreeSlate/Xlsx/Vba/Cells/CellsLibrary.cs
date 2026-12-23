using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// Ranges and what lies on cells.
static partial class ExcelLibrary
{
    static partial void AddCells(VbaLibrary l)
    {
        l.Add(RangeObject.Described);
        l.Add(AreasObject.Described);
        l.Add(FontObject.Described);
        l.Add(InteriorObject.Described);
        l.Add(LinearGradientObject.Described);
        l.Add(RectangularGradientObject.Described);
        l.Add(ColorStopsObject.Described);
        l.Add(ColorStopObject.Described);
        l.Add(BordersObject.Described);
        l.Add(BorderObject.Described);
        l.Add(DisplayFormatObject.Described);
        l.Add(CharactersObject.Described);
        l.Add(StyleObject.Described);
        l.Add(StylesObject.Described);
        l.Add(CellFormatObject.Described);
        l.Add(MeanwhileNames.Described);
    }
}
