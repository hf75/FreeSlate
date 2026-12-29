using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // What may be typed into cells.
    sealed partial class SheetRecords
    {
        /// <summary>The number of the extension with the rules that refer to other sheets.</summary>
        const string LaterValidations = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";

        static readonly string[] ValidationKinds = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
        static readonly string[] ValidationStyles = ["stop", "warning", "information"];
        static readonly string[] ValidationOperators = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

        /// <summary>How the keyboard's input for Asian writing is switched for a cell, by its number in the format.</summary>
        static readonly string[] InputModes =
            ["noControl", "on", "off", "disabled", "hiragana", "fullKatakana", "halfKatakana", "fullAlpha", "halfAlpha", "fullHangul", "halfHangul"];

        /// <summary>
        /// The rules for what may be typed ([MS-XLS] 2.4.89 DVal, 2.4.90 Dv). A list that stands in the rule has characters
        /// of nothing between its entries. Rules that refer to other sheets, which came with Excel 2010, the format does not
        /// have, and Excel leaves them out (measured).
        /// </summary>
        void Validations()
        {
            var section = Section("dataValidations");
            var records = new BiffWriter();
            var count = 0;
            foreach (var rule in Children(section, "dataValidation"))
            {
                // Entries with commas of their own stand beside the text for older versions, where they are taken apart.
                var both = Child(rule, "AlternateContent");
                count += Validation(records, rule, Text(rule, "sqref"), (Child(rule, "formula1") ?? Child(Child(both, "Fallback"), "formula1"))?.Value, Child(rule, "formula2")?.Value, Child(Child(both, "Choice"), "list")?.Value);
            }
            foreach (var rule in Children(Child(SheetExtension(LaterValidations), "dataValidations"), "dataValidation"))
                count += Validation(records, rule, Child(rule, "sqref")?.Value, Child(Child(rule, "formula1"), "f")?.Value, Child(Child(rule, "formula2"), "f")?.Value);
            if (section == null && count == 0)
                return;
            Output.Begin(Rt.DVal).U16(Flag(section, "disablePrompts") ? 1 : 0).I32(Whole(section, "xWindow") ?? 0).I32(Whole(section, "yWindow") ?? 0).I32(-1).I32(count).End();
            Output.Append(records.Written);
        }

        /// <summary>Writes a rule and gives how many records it took: 0 for one the format cannot hold, more than one for very many ranges.</summary>
        int Validation(BiffWriter records, XElement rule, string? cells, string? first, string? second, string? listed = null)
        {
            // So many ranges stand in one record beside the longest texts and formulas.
            const int Most = 500;
            var ranges = Ranges(cells);
            if (ranges.Count == 0)
                return 0;
            var kind = Math.Max(0, Array.IndexOf(ValidationKinds, Text(rule, "type") ?? "none"));
            var sign = Math.Max(0, Array.IndexOf(ValidationOperators, Text(rule, "operator") ?? "between"));
            var given = false;
            FormulaTokens? Formula(string? text)
            {
                if (string.IsNullOrEmpty(text))
                    return new FormulaTokens([], []);
                text = XString.Decode(text);
                if (FormulaParser.TryParse(text, ranges[0].Row, ranges[0].Column) is not { } formula || LooksAt(formula.Root) == null)
                    return null;
                if (kind == 3 && formula.Root is TextNode list)
                {
                    given = true;
                    var entries = Kept(listed == null ? list.Value.Replace(',', '\0') : string.Join('\0', new DataValidation { Kind = ValidationKind.List, First = text, Listed = listed }.Entries), 255, ranges[0]);
                    return new FormulaTokens(new BiffWriter().U8(0x17).ShortText(entries).ToArray(), []);
                }
                return owner.Encode(formula, kind == 3 ? TokenPlace.List : TokenPlace.Validation, Index, ranges[0].Row, ranges[0].Column) is { Extra.Length: 0 } written ? written : null;
            }
            if (Formula(first) is not { } one || Formula(kind is 0 or 3 or 7 ? null : second) is not { } two)
            {
                Lost(CompatibilityProblem.Validations, CompatibilityLoss.Content, ranges[0]);
                return 0;
            }
            var flags = kind | Math.Max(0, Array.IndexOf(ValidationStyles, Text(rule, "errorStyle") ?? "stop")) << 4 | (given ? 0x80 : 0) | (Flag(rule, "allowBlank") ? 0x100 : 0)
                | (Flag(rule, "showDropDown") ? 0x200 : 0) | Math.Max(0, Array.IndexOf(InputModes, Text(rule, "imeMode") ?? "noControl")) << 10
                | (Flag(rule, "showInputMessage") ? 0x40000 : 0) | (Flag(rule, "showErrorMessage") ? 0x80000 : 0) | sign << 20;
            var count = 0;
            for (var at = 0; at < ranges.Count; at += Most)
            {
                records.Begin(Rt.Dv).I32(flags);
                Message("promptTitle", 32);
                Message("errorTitle", 32);
                Message("prompt", 255);
                Message("error", 225);
                records.U16(one.Parsed.Length).U16(0).Bytes(one.Parsed).U16(two.Parsed.Length).U16(0).Bytes(two.Parsed);
                records.U16(Math.Min(Most, ranges.Count - at));
                foreach (var range in ranges.Skip(at).Take(Most))
                    Ref8(records, range);
                records.End();
                count++;
            }
            return count;

            // None is a text of one character of nothing.
            void Message(string name, int most) => records.Text(Kept(XString.Decode(Text(rule, name) ?? ""), most, ranges[0]) is { Length: > 0 } text ? text : "\0");
        }
    }
}
