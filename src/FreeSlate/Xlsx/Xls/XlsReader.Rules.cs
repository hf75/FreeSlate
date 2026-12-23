namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsReader
{
    sealed partial class SheetReader
    {
        /// <summary>The formulas of a rule hold no more than this many bytes ([MS-XLS] 2.4.43: 16,409).</summary>
        const int LongestRuleFormula = 16409;

        /// <summary>A rule of the conditional format before it, as a CF record gives it ([MS-XLS] 2.4.42).</summary>
        void Rule(XlsConditionalFormat format)
        {
            try
            {
                // Excel 97 stops at the first rule that holds; a CFEx record says otherwise (measured: Excel reads
                // a rule of a CF record without one as stopping).
                var rule = new XlsRule { Type = record.U8(), Operator = record.U8(), StopIfTrue = true };
                var size1 = record.U16();
                var size2 = record.U16();
                var length = Dxfn.Length(record.Span[record.Position..]);
                rule.Dxf = record.Bytes(Math.Min(length, record.Remaining)).ToArray();
                rule.Formula1 = RuleFormula(size1);
                rule.Formula2 = RuleFormula(size2);
                format.Rules.Add(rule);
            }
            catch (InvalidDataException)
            {
                // A rule cut short is left out, as the rest of the sheet is not.
            }
        }

        /// <summary>
        /// A rule of Excel 2007 ([MS-XLS] 2.4.43 CF12): its kind and comparison, formatting, formulas, priority,
        /// template, and the parameters of a color scale, data bar, top N or icon set.
        /// </summary>
        void Rule12(XlsConditionalFormat format)
        {
            try
            {
                record.Skip(12);
                var rule = new XlsRule { Type = record.U8(), Operator = record.U8(), Twelve = true };
                var size1 = record.U16();
                var size2 = record.U16();
                RuleFormatting(rule);
                rule.Formula1 = RuleFormula(size1);
                rule.Formula2 = RuleFormula(size2);
                // The formula that says when the rule is active; Excel's files have none.
                var active = record.U16();
                record.Skip(Math.Min(active, record.Remaining));
                var flags = record.U8();
                rule.StopIfTrue = (flags & 2) != 0;
                rule.Priority = record.U16();
                rule.Template = record.U16();
                var size = record.U8();
                rule.TemplateParams = record.Bytes(Math.Min(size, record.Remaining)).ToArray();
                switch (rule.Type)
                {
                    case 3:
                        ColorScale(rule);
                        break;
                    case 4:
                        DataBar(rule);
                        break;
                    case 5:
                        {
                            // CFFilter: its size, then flags (1 top, 2 percent) and how many.
                            record.Skip(3);
                            var filter = record.U8();
                            rule.Top = (filter & 1) != 0;
                            rule.Percent = (filter & 2) != 0;
                            rule.Rank = record.U16();
                            break;
                        }
                    case 6:
                        IconSet(rule);
                        break;
                }
                format.Rules.Add(rule);
            }
            catch (InvalidDataException)
            {
            }
        }

        /// <summary>
        /// A CFEx record ([MS-XLS] 2.4.44): what Excel 2007 adds to a rule of a CF record (its template, priority,
        /// formatting in full), or the mark that the CF12 record after it belongs to a conditional format of CF records.
        /// </summary>
        void RuleExtension()
        {
            try
            {
                record.Skip(12);
                var twelve = record.U32() != 0;
                var id = record.U16();
                var target = sheet.ConditionalFormats.LastOrDefault(f => f.Id == id && !f.Twelve);
                if (twelve)
                {
                    format = target;
                    return;
                }
                if (target == null)
                    return;
                var index = record.U16();
                record.Skip(1);
                var template = record.U8();
                var priority = record.U16();
                var flags = record.U8();
                var hasFormatting = record.U8() != 0;
                if (index >= target.Rules.Count)
                    return;
                var rule = target.Rules[index];
                rule.Template = template;
                rule.Priority = priority;
                rule.StopIfTrue = (flags & 2) != 0;
                if (hasFormatting)
                    RuleFormatting(rule);
                if (record.Remaining >= 1)
                {
                    var size = record.U8();
                    rule.TemplateParams = record.Bytes(Math.Min(size, record.Remaining)).ToArray();
                }
            }
            catch (InvalidDataException)
            {
            }
        }

        XlsFormula? RuleFormula(int size)
        {
            if (size == 0)
                return null;
            if (size > LongestRuleFormula)
                throw owner.Damaged("a formula of a conditional format is longer than any");
            return new XlsFormula(record.Bytes(size).ToArray(), []);
        }

        /// <summary>The formatting of a rule ([MS-XLS] 2.5.96 DXFN12): a DXFN and the extensions to it (XFExtNoFRT).</summary>
        void RuleFormatting(XlsRule rule)
        {
            var size = record.I32();
            if (size <= 0)
            {
                // No formatting: two reserved bytes in its place.
                record.Skip(Math.Min(2, record.Remaining));
                return;
            }
            if (size > record.Remaining)
                throw owner.Damaged("the formatting of a conditional format runs past its record");
            var end = record.Position + size;
            var length = Math.Min(Dxfn.Length(record.Span[record.Position..end]), size);
            rule.Dxf = record.Bytes(length).ToArray();
            if (end - record.Position >= 8)
            {
                record.Skip(6);
                var count = record.U16();
                for (var i = 0; i < count && end - record.Position >= 4; i++)
                {
                    var start = record.Position;
                    var type = record.U16();
                    var extent = record.U16();
                    if (extent < 4 || start + extent > end)
                        break;
                    switch (type)
                    {
                        case 4 or 5 or >= 7 and <= 13 when extent >= 20:
                            (rule.DxfColors ??= [])[type] = owner.FullColor();
                            break;
                        case 6:
                            rule.DxfGradient = owner.Gradient();
                            break;
                        case 14 when extent >= 5:
                            rule.DxfScheme = record.U8();
                            break;
                    }
                    record.Position = start + extent;
                }
            }
            record.Position = end;
        }

        /// <summary>A color scale ([MS-XLS] 2.5.32 CFGradient): its two or three points, each a value object and a color.</summary>
        void ColorScale(XlsRule rule)
        {
            record.Skip(3);
            var points = record.U8();
            var colors = record.U8();
            record.Skip(1);
            if (points is < 2 or > 3 || colors != points)
                throw owner.Damaged("a color scale has another number of points than two or three");
            for (var i = 0; i < points; i++)
            {
                rule.Values.Add(Cfvo());
                record.Skip(8);
            }
            for (var i = 0; i < colors; i++)
            {
                record.Skip(8);
                rule.Colors.Add(FullColorOf(record));
            }
        }

        /// <summary>A data bar ([MS-XLS] 2.5.22 CFDatabar): its flags, lengths, color and two value objects.</summary>
        void DataBar(XlsRule rule)
        {
            record.Skip(3);
            rule.Flags = record.U8();
            rule.Shortest = Math.Min((int)record.U8(), 100);
            rule.Longest = Math.Min((int)record.U8(), 100);
            rule.Colors.Add(FullColorOf(record));
            rule.Values.Add(Cfvo());
            rule.Values.Add(Cfvo());
        }

        /// <summary>An icon set ([MS-XLS] 2.5.36 CFMultistate): which one, its flags and a threshold for each icon.</summary>
        void IconSet(XlsRule rule)
        {
            record.Skip(3);
            var count = record.U8();
            rule.IconSet = record.U8();
            rule.Flags = record.U8();
            if (count is < 3 or > 5)
                throw owner.Damaged("an icon set has another number of icons than three to five");
            for (var i = 0; i < count; i++)
            {
                var value = Cfvo();
                value.Equal = record.U8() != 0;
                record.Skip(4);
                rule.Values.Add(value);
            }
        }

        /// <summary>A value object ([MS-XLS] 2.5.39 CFVO): its kind, then a formula or a number.</summary>
        XlsCfvo Cfvo()
        {
            var value = new XlsCfvo { Type = record.U8() };
            var size = record.U16();
            if (size > 0)
                value.Formula = RuleFormula(size);
            else if (value.Type is not (2 or 3))
                value.Value = record.F64();
            return value;
        }
    }
}
