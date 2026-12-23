using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Protection, and the shared features: what a protected sheet allows, ranges with passwords of their own, errors not to be pointed out.
    sealed partial class SheetRecords
    {
        /// <summary>The kinds of shared features.</summary>
        const int ProtectionFeature = 2, ErrorFeature = 3;

        /// <summary>The number a file before Excel 2013 keeps of a password, as the markup writes it: four hexadecimal digits.</summary>
        public static int Verifier(XElement? element, string name = "password") =>
            int.TryParse(Text(element, name), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var verifier) ? verifier & 0xFFFF : 0;

        void Protection()
        {
            var protection = Section("sheetProtection");
            if (protection == null)
                return;
            if (Flag(protection, "sheet"))
                Output.Record(Rt.Protect, 1);
            if (Flag(protection, "scenarios"))
                Output.Record(Rt.ScenarioProtect, 1);
            if (Flag(protection, "objects"))
                Output.Record(Rt.ObjProtect, 1);
            if (Verifier(protection) is not 0 and var verifier)
                Output.Record(Rt.Password, verifier);
        }

        /// <summary>What a protected sheet allows, one bit for each; the markup says of most what it forbids.</summary>
        static readonly (string Name, bool Forbidden)[] Allowed =
        [
            ("objects", false), ("scenarios", false), ("formatCells", true), ("formatColumns", true), ("formatRows", true), ("insertColumns", true), ("insertRows", true),
            ("insertHyperlinks", true), ("deleteColumns", true), ("deleteRows", true), ("selectLockedCells", false), ("sort", true), ("autoFilter", true),
            ("pivotTables", true), ("selectUnlockedCells", false),
        ];

        void Features()
        {
            var protection = Section("sheetProtection");
            var allowed = 0;
            for (var i = 0; i < Allowed.Length; i++)
            {
                if (!Flag(protection, Allowed[i].Name, Allowed[i].Forbidden))
                    allowed |= 1 << i;
            }
            Output.BeginFuture(Rt.FeatHdr).U16(ProtectionFeature).U8(1).U32(0xFFFFFFFF).I32(allowed).End();
            foreach (var range in Children(Section("protectedRanges"), "protectedRange"))
            {
                var cells = Ranges(Text(range, "sqref"));
                if (cells.Count == 0)
                    continue;
                Feature(ProtectionFeature, 0, cells);
                var descriptor = Descriptor(Text(range, "securityDescriptor"));
                Output.I32(descriptor == null ? 0 : 1).I32(Verifier(range)).Text(Cut(XString.Decode(Text(range, "name") ?? ""), 255));
                if (descriptor != null)
                    Output.I32(descriptor.Length).Bytes(descriptor);
                Output.End();
            }
            var errors = Children(Section("ignoredErrors"), "ignoredError").Select(e => (Cells: Ranges(Text(e, "sqref")), Errors: Errors(e))).Where(e => e.Cells.Count > 0 && e.Errors != 0).ToList();
            if (errors.Count == 0)
                return;
            Output.BeginFuture(Rt.FeatHdr).U16(ErrorFeature).U8(1).U32(0).End();
            foreach (var (cells, kinds) in errors)
            {
                foreach (var some in cells.Chunk(MostRanges))
                {
                    Feature(ErrorFeature, 4, some);
                    Output.I32(kinds).End();
                }
            }
        }

        /// <summary>So many ranges fit into a record beside what it says of them.</summary>
        const int MostRanges = 900;

        /// <summary>Begins the record of a shared feature of cells.</summary>
        void Feature(int kind, int size, IReadOnlyList<RangeRef> cells)
        {
            Output.BeginFuture(Rt.Feat, Rt.ContinueFrt).U16(kind).U8(0).U32(0).U16(Math.Min(MostRanges, cells.Count)).I32(size).U16(0);
            foreach (var range in cells.Take(MostRanges))
                Ref8(range);
        }

        /// <summary>The kinds of errors Excel does not point out in cells, one bit for each.</summary>
        static int Errors(XElement element)
        {
            // The last came with Excel 365: a number that does not look as the one it is.
            string[] names = ["evalError", "emptyCellReference", "numberStoredAsText", "formulaRange", "formula", "twoDigitTextYear", "unlockedFormula", "listDataValidation", "calculatedColumn", "misleadingFormat"];
            var errors = 0;
            for (var i = 0; i < names.Length; i++)
            {
                if (element.Attributes().FirstOrDefault(a => a.Name.LocalName == names[i])?.Value is "1" or "true")
                    errors |= 1 << i;
            }
            return errors;
        }

        /// <summary>Who may change a protected range without its password, as Windows keeps it: the markup writes it as text, the format its bytes; null for one that cannot be brought over.</summary>
        static byte[]? Descriptor(string? text) => text == null ? null : SecurityText.Read(text);
    }
}
