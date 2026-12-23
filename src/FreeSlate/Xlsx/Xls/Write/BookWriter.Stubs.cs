using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    void Sharing() { }

    void Macros(XElement? properties) { }

    void Protection()
    {
        output.Record(Rt.WinProtect, 0);
        output.Record(Rt.Protect, 0);
        output.Record(Rt.Password, 0);
        output.Record(Rt.Prot4Rev, 0);
        output.Record(Rt.Prot4RevPass, 0);
    }

    void PivotCaches() { }

    void Metadata() { }
}
