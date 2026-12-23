namespace FreeSlate.Xlsx.Xls;

/// <summary>The features Excel 2002 and later note in records of their own ([MS-XLS] 2.4.112 Feat): ranges a password opens, warnings not shown.</summary>
sealed partial class XlsReader
{
    sealed partial class SheetReader
    {
        void Feature()
        {
            if (record.Length < 27)
                return;
            record.Skip(12);
            var kind = record.U16();
            record.Skip(5);
            var count = record.U16();
            record.Skip(6);
            if (count * 8 > record.Remaining)
                return;
            var ranges = new List<(int Row1, int Column1, int Row2, int Column2)>(count);
            for (var i = 0; i < count; i++)
            {
                var (row1, row2, column1, column2) = (record.U16(), record.U16(), record.U16(), record.U16());
                ranges.Add((row1, column1, row2, column2));
            }
            if (kind == 3 && record.Remaining >= 4)
                sheet.IgnoredErrors.Add((record.U32(), ranges));
            else if (kind == 2 && record.Remaining >= 11)
            {
                // A range open for changes: whether rights follow, the hash of its password, its name.
                var rights = record.U32() != 0;
                var hash = (int)(record.U32() & 0xFFFF);
                var name = record.XLUnicodeString();
                byte[]? descriptor = null;
                if (rights && record.Remaining >= 4 && record.I32() is > 0 and var size && size <= record.Remaining)
                    descriptor = record.Bytes(size).ToArray();
                sheet.ProtectedRanges.Add((name, hash, descriptor, ranges));
            }
        }
    }
}
