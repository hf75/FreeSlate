using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Xls;

/// <summary>A value a filter's column is compared with ([MS-XLS] 2.5.5 AFDOper), a text's behind it.</summary>
readonly record struct XlsFilterTest(int Kind, int Sign, double Number, int Code, string? Text)
{
    /// <summary>The kinds of values.</summary>
    public const int None = 0, Rk = 2, Real = 4, String = 6, BoolOrError = 8, Blanks = 0x0C, NonBlanks = 0x0E;
}

/// <summary>A date or a part of one a filter lets through: the parts down to a level, 0 the year to 5 the second.</summary>
readonly record struct XlsFilterDate(int Year, int Month, int Day, int Hour, int Minute, int Second, int Level);

/// <summary>What a filter asks of one of its columns.</summary>
sealed class XlsFilterColumn
{
    public int Column;

    /// <summary>Whether one of the two conditions is enough, and whether each is a text without wildcards or blanks.</summary>
    public bool Any, Simple1, Simple2;
    public bool Ranked, Top, Percent, ButtonHidden;
    public int Count;
    public List<XlsFilterTest> Tests = [];
    public List<XlsFilterDate> Dates = [];

    /// <summary>What it filters by: 0 values, 1 the cells' color, 2 the font's, 3 icons; the period or average (cft) it lets through.</summary>
    public int Kind, Period;

    /// <summary>Whether an AutoFilter12 record tells it, and of which table; the format or icon it looks for.</summary>
    public bool Twelve;
    public uint Table = uint.MaxValue;
    public byte[]? Look;
}

/// <summary>How cells were sorted last: which, and by what.</summary>
sealed class XlsSort
{
    public bool ByColumns, CaseSensitive, OtherMethod;

    /// <summary>What was sorted: 0 a range of the sheet, 1 a table, 2 what the sheet's filter shows, 3 a query's table.</summary>
    public int Owner;
    public uint Table;
    public (int Row1, int Column1, int Row2, int Column2) Range;
    public List<(bool Descending, int By, (int Row1, int Column1, int Row2, int Column2) Range, uint Set, uint Icon, string? List)> Conditions = [];
}

/// <summary>The filter of a sheet and how it was sorted ([MS-XLS] 2.4.6, 2.4.7, 2.4.264).</summary>
sealed partial class XlsReader
{
    sealed partial class SheetReader
    {
        /// <summary>The value of a condition; that of a text follows the conditions, its length stands at a place of the value ([MS-XLS] 2.5.8).</summary>
        (XlsFilterTest Test, int Length) FilterTest(int lengthAt)
        {
            var kind = record.U8();
            var sign = record.U8();
            var value = record.Bytes(8);
            return kind switch
            {
                XlsFilterTest.Rk => (new(XlsFilterTest.Real, sign, Rk(BinaryPrimitives.ReadUInt32LittleEndian(value)), 0, null), 0),
                XlsFilterTest.Real => (new(kind, sign, BinaryPrimitives.ReadDoubleLittleEndian(value), 0, null), 0),
                XlsFilterTest.String => (new(kind, sign, 0, 0, ""), value[lengthAt]),
                XlsFilterTest.BoolOrError => (new(kind, sign, 0, value[0] | (value[1] != 0 ? 0x100 : 0), null), 0),
                _ => (new(kind, sign, 0, 0, null), 0),
            };
        }

        void AutoFilter()
        {
            if (record.Length < 24)
                return;
            var column = new XlsFilterColumn { Column = record.U16() };
            var flags = record.U16();
            (column.Any, column.Simple1, column.Simple2) = ((flags & 3) == 1, (flags & 4) != 0, (flags & 8) != 0);
            (column.Ranked, column.Top, column.Percent, column.Count) = ((flags & 0x10) != 0, (flags & 0x20) != 0, (flags & 0x40) != 0, flags >> 7);
            var tests = new[] { FilterTest(4), FilterTest(4) };
            foreach (var (test, length) in tests)
            {
                if (test.Kind != XlsFilterTest.None)
                    column.Tests.Add(test.Kind == XlsFilterTest.String ? test with { Text = record.XLUnicodeStringNoCch(length) } : test);
            }
            sheet.Filter.Add(column);
        }

        /// <summary>The conditions of Excel 2007 for a column: many values, dates, periods, colors, icons; the values in records of their own behind it.</summary>
        void AutoFilter12()
        {
            if (record.Length < 60)
                return;
            record.Skip(12);
            var column = new XlsFilterColumn { Column = record.U16(), Twelve = true };
            column.ButtonHidden = record.U32() != 0;
            column.Kind = record.I32();
            column.Period = record.I32();
            var (criteria, dates) = (record.U32(), record.U32());
            record.Skip(6);
            column.Table = record.U32();
            record.Skip(16);
            if (column.Kind != 0)
            {
                column.Look = record.Bytes(record.Remaining).ToArray();
                (criteria, dates) = (0, 0);
            }
            for (; criteria > 0 && stream.PeekType() == Rt.ContinueFrt12 && stream.Read(record); criteria--)
            {
                if (record.Length < 22)
                    continue;
                record.Skip(12);
                var (test, length) = FilterTest(0);
                column.Tests.Add(test.Kind == XlsFilterTest.String ? test with { Text = record.XLUnicodeStringNoCch(length) } : test);
            }
            for (; dates > 0 && stream.PeekType() == Rt.ContinueFrt12 && stream.Read(record); dates--)
            {
                if (record.Length < 36)
                    continue;
                record.Skip(12);
                var (year, month, day) = (record.U16(), record.U16(), record.I32());
                var (hour, minute, second) = (record.U16(), record.U16(), record.U16());
                record.Skip(6);
                column.Dates.Add(new XlsFilterDate(year, month, day, hour, minute, second, record.I32()));
            }
            // What stands before it for older versions of Excel tells nothing.
            if (column.Table == uint.MaxValue)
                sheet.Filter.RemoveAll(c => c.Column == column.Column);
            sheet.Filter.Add(column);
        }

        void SortData()
        {
            if (record.Length < 38)
                return;
            record.Skip(12);
            var flags = record.U16();
            var sort = new XlsSort { ByColumns = (flags & 1) != 0, CaseSensitive = (flags & 2) != 0, OtherMethod = (flags & 4) != 0, Owner = flags >> 3 & 7, Range = LongRange() };
            var count = record.U32();
            sort.Table = record.U32();
            for (; count > 0 && stream.PeekType() == Rt.ContinueFrt12 && stream.Read(record); count--)
            {
                if (record.Length < 42)
                    continue;
                record.Skip(12);
                flags = record.U16();
                var range = LongRange();
                var (set, icon, length) = (record.U32(), record.U32(), record.I32());
                var list = (flags >> 1 & 0xF) == 0 && length > 0 && length <= record.Remaining ? record.XLUnicodeStringNoCch(length) : null;
                sort.Conditions.Add(((flags & 1) != 0, flags >> 1 & 0xF, range, set, icon, list));
            }
            sheet.Sorts.Add(sort);
        }

        /// <summary>A range in 32-bit numbers ([MS-XLS] 2.5.227 RFX).</summary>
        (int Row1, int Column1, int Row2, int Column2) LongRange()
        {
            var (row1, row2, column1, column2) = (record.U32(), record.U32(), record.U32(), record.U32());
            return ((int)Math.Min(row1, 65535), (int)Math.Min(column1, 255), (int)Math.Min(row2, 65535), (int)Math.Min(column2, 255));
        }
    }
}
