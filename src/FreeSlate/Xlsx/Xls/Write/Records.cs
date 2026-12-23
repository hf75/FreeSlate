namespace FreeSlate.Xlsx.Xls;

/// <summary>The numbers of records only the writer names.</summary>
static partial class Rt
{
    public const ushort DCon = 0x0050, DConRef = 0x0051, DConName = 0x0052, ObProj = 0x00D3, OleObjectSize = 0x00DE, RrTabId = 0x013D,
        DConBin = 0x01B5, ObNoMacros = 0x01BD, EntExU2 = 0x01C2, ContinueFrt = 0x0812, RealTimeData = 0x0813, SxAddl = 0x0864,
        CellWatch = 0x086C, ContinueFrt11 = 0x0875, ContinueFrt12 = 0x087F, MdtInfo = 0x0884, MdxStr = 0x0885, MdxTuple = 0x0886,
        MdxSet = 0x0887, MdxProp = 0x0888, MdxKpi = 0x0889, Mdb = 0x088A, GuidTypeLib = 0x0897, FnGrp12 = 0x0898, NameFnGrp12 = 0x0899,
        CompressPictures = 0x089B,
        // Pivot tables and the data they are made of.
        SxVd = 0x00B1, SxVi = 0x00B2, SxIvd = 0x00B4, SxLi = 0x00B5, SxPi = 0x00B6, SxDi = 0x00C5, SxDb = 0x00C6, SxFdb = 0x00C7,
        SxDbb = 0x00C8, SxNum = 0x00C9, SxBool = 0x00CA, SxErr = 0x00CB, SxInt = 0x00CC, SxString = 0x00CD, SxDtr = 0x00CE, SxNil = 0x00CF,
        SxTbl = 0x00D0, SxTbrgiitm = 0x00D1, SxTbpg = 0x00D2, SxStreamId = 0x00D5, SxRng = 0x00D8, SxIsxoper = 0x00D9, DbQuery = 0x00DC,
        SxVs = 0x00E3, SxRule = 0x00F0, SxEx = 0x00F1, SxFilt = 0x00F2, SxDxf = 0x00F4, SxItm = 0x00F5, SxName = 0x00F6, SxPair = 0x00F8,
        SxFmla = 0x00F9, SxFormat = 0x00FB, SxSelect = 0x00F7, SxVdEx = 0x0100, SxFormula = 0x0103, SxDbEx = 0x0122, SxFdbType = 0x01BB, QsiSxTag = 0x0802,
        SxViewEx = 0x080C, SxViewEx9 = 0x0810,
        // Data of connections: ranges and pivot tables that show it.
        DbQueryExt = 0x0803, ExtString = 0x0804, TxtQry = 0x0805, Qsir = 0x0806, Qsif = 0x0807, OleDbConn = 0x080A;
}
