using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

// The operands of the tokens in files older than BIFF8. Rows have 14 bits, with the two bits above them that say whether
// row and column are relative, and columns a byte; BIFF2 writes sizes and functions' numbers in one byte, BIFF3 the
// functions' numbers still. Another sheet is named by its place in the list of the EXTERNSHEET records: in BIFF5 inside
// the reference's token, before it by a token ahead of a reference and one behind it.
sealed partial class FormulaDecoder
{
    sealed partial class State
    {
        /// <summary>The sheet the references are of between the two tokens that say so (BIFF4 and older); in a name of such a file the file's own.</summary>
        SheetPrefix? outer;

        /// <summary>The entry of the list of sheets those tokens named.</summary>
        XlsExternSheet? outerEntry;

        string Characters(byte[] bytes, int start, int count) => (owner.book.Characters ?? Encoding.Latin1).GetString(bytes, start, count);

        /// <summary>A size or an attribute's operand: two bytes, in BIFF2 one.</summary>
        int SizeOperand() => version < 0x0300 ? U8() : U16();

        /// <summary>The row and the column of a reference, the column with BIFF8's bits that say which of the two is relative.</summary>
        (int Row, int Column) CellOperand()
        {
            if (!Older)
                return (U16(), U16());
            var row = U16();
            return (row & 0x3FFF, U8() | row & 0xC000);
        }

        (int Row1, int Row2, int Column1, int Column2) AreaOperand()
        {
            if (!Older)
                return (U16(), U16(), U16(), U16());
            var (row1, row2) = (U16(), U16());
            return (row1 & 0x3FFF, row2 & 0x3FFF, U8() | row1 & 0xC000, U8() | row2 & 0xC000);
        }

        /// <summary>The entry of the formula's list of sheets by its number from one.</summary>
        XlsExternSheet Entry(int number) =>
            formula.Sheets is { } sheets && number >= 1 && number <= sheets.Count ? sheets[number - 1] : throw Damaged($"it names sheet list entry {number}, which is none");

        /// <summary>The sheet of the formula itself as a prefix.</summary>
        SheetPrefix OwnSheet() => Prefix(null, (uint)sheet < (uint)owner.book.Sheets.Count ? owner.book.Sheets[sheet].Name : "Sheet1", null);

        /// <summary>In a file that is a single sheet the references of a name are the sheet's, which a package has to say.</summary>
        void BeginSheet() => outer = version < 0x0500 && place == FormulaPlace.Name ? OwnSheet() : null;

        /// <summary>
        /// The tokens around a reference to another sheet in BIFF4 and older. Ahead of it the place in the list of sheets
        /// stands behind four bytes that say nothing in BIFF2, with one more after it, behind six in BIFF3 and 4, with two,
        /// to which today's Excel, which still hands out sheets in these versions, adds eight of its own (measured);
        /// behind it BIFF2 has three bytes, the others four.
        /// </summary>
        void OuterSheet(int ptg)
        {
            if (ptg == 0x1B)
            {
                Skip(version < 0x0300 ? 3 : 4);
                outerEntry = null;
                BeginSheet();
                return;
            }
            Skip(version < 0x0300 ? 4 : 6);
            int number = U16();
            Skip(version < 0x0300 ? 1 : 2);
            if (version >= 0x0300 && !Closed(at) && Closed(at + 8))
                Skip(8);
            outerEntry = Entry(number);
            outer = outerEntry.Kind switch
            {
                1 => Prefix(null, outerEntry.Sheet, null),
                2 => OwnSheet(),
                3 => Other(outerEntry, outerEntry),
                _ => null,
            };
        }

        /// <summary>Whether a single operand stands at a place of a formula of BIFF3 or 4 with the token behind it that ends what is of another sheet.</summary>
        bool Closed(int place)
        {
            if (place >= tokens.Length || (tokens[place] & 0x60) == 0)
                return false;
            var size = (tokens[place] & 0x1F) switch { 0x03 => 10, 0x04 or 0x0A => 3, 0x05 or 0x0B => 6, _ => -1 };
            return size >= 0 && place + 1 + size < tokens.Length && tokens[place + 1 + size] == 0x1B;
        }

        /// <summary>The sheets of another workbook from one entry of the list to another; the workbook alone where the entry names no sheet.</summary>
        SheetPrefix Other(XlsExternSheet first, XlsExternSheet last)
        {
            var number = owner.externalNumber(first.SupBook).ToString(CultureInfo.InvariantCulture);
            return first.Sheet.Length == 0 ? new SheetPrefix("[" + number + "]", number, null, null)
                : Prefix(number, first.Sheet, ReferenceEquals(first, last) || last.Kind != 3 ? null : last.Sheet);
        }

        /// <summary>A defined name in a file older than BIFF8: its number in two bytes and as many more as the version keeps free for itself.</summary>
        Node OlderName()
        {
            var index = U16();
            Skip(version < 0x0300 ? 5 : version < 0x0500 ? 8 : 12);
            return outerEntry is { Kind: 3 or 4 } entry ? OtherName(entry, index) : LocalName(index);
        }

        /// <summary>A name another workbook or an add-in has, by its number among the names that follow the entry.</summary>
        Node OtherName(XlsExternSheet entry, int index)
        {
            if (index < 1 || index > entry.Names.Count)
                throw Damaged($"it names external name {index}, which is none");
            var name = entry.Names[index - 1].Name;
            return entry.Kind == 4 ? new NameNode(null, name) : new NameNode(Other(entry, entry), name);
        }

        /// <summary>
        /// A reference to other sheets or a name of theirs in BIFF5 (tokens 0x39 to 0x3D): a number of the list of sheets,
        /// eight bytes that say nothing, the numbers of the first and last sheet. A negative number is one of this
        /// workbook's sheets, which the two numbers after it name by their places; a positive one is another workbook's,
        /// and the last sheet a number of the list again (measured).
        /// </summary>
        void OtherSheet(int ptg)
        {
            var number = (short)U16();
            Skip(8);
            if (ptg == 0x39)
            {
                var index = U16();
                Skip(12);
                Push(number < 0 || Entry(number) is not { Kind: 3 or 4 } named ? LocalName(index) : OtherName(named, index), 1);
                return;
            }
            var (first, last) = (U16(), U16());
            SheetPrefix? prefix = null;
            var lost = false;
            if (number > 0 && Entry(number) is { Kind: 3 } entry)
                prefix = Other(entry, last >= 1 && last <= formula.Sheets!.Count ? formula.Sheets[last - 1] : entry);
            else
            {
                var sheets = owner.book.Sheets;
                if (first < sheets.Count && last < sheets.Count)
                    prefix = Prefix(null, sheets[first].Name, first == last ? null : sheets[last].Name);
                else
                    lost = true;
            }
            var offsets = place == FormulaPlace.Name;
            switch (ptg)
            {
                case 0x3A:
                    {
                        var (r, c) = CellOperand();
                        Push(lost ? Lost(0) : Reference(r, c, offsets, prefix), 1);
                        return;
                    }
                case 0x3B:
                    {
                        var (r1, r2, c1, c2) = AreaOperand();
                        Push(lost ? Lost(0) : Area(r1, r2, c1, c2, offsets, prefix), 1);
                        return;
                    }
                case 0x3C:
                    CellOperand();
                    Push(Lost(0, prefix), 1);
                    return;
                default:
                    AreaOperand();
                    Push(Lost(0, prefix), 1);
                    return;
            }
        }
    }
}
