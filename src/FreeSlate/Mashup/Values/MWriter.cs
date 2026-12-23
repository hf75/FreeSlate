using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>Writes values and types the way formulas write them, for messages and for people who look at them.</summary>
static class MWriter
{
    const int Longest = 200;
    const int Deepest = 6;

    /// <summary>A value in short: long ones end in an ellipsis, and what was not evaluated yet stays so.</summary>
    public static string Short(MValue value)
    {
        var text = new StringBuilder();
        Write(text, value, 0);
        return text.ToString();
    }

    static void Write(StringBuilder to, MValue value, int depth)
    {
        if (depth > Deepest)
        {
            to.Append('…');
            return;
        }
        switch (value)
        {
            case MNull:
                to.Append("null");
                break;
            case MLogical logical:
                to.Append(logical.IsTrue ? "true" : "false");
                break;
            case MNumber number:
                to.Append(NumberText(number));
                break;
            case MText text:
                to.Append(TextText(text.Text.Length > Longest ? string.Concat(text.Text.AsSpan(0, Longest), "…") : text.Text));
                break;
            case MDate date:
                to.Append(CultureInfo.InvariantCulture, $"#date({date.Date.Year}, {date.Date.Month}, {date.Date.Day})");
                break;
            case MTime time:
                to.Append("#time(").Append(TimeText(time.SinceMidnight)).Append(')');
                break;
            case MDateTime moment:
                to.Append(CultureInfo.InvariantCulture, $"#datetime({moment.Moment.Year}, {moment.Moment.Month}, {moment.Moment.Day}, {TimeText(moment.Moment.TimeOfDay)})");
                break;
            case MDateTimeZone moment:
                to.Append(CultureInfo.InvariantCulture,
                    $"#datetimezone({moment.Moment.Year}, {moment.Moment.Month}, {moment.Moment.Day}, {TimeText(moment.Moment.TimeOfDay)}, {moment.Moment.Offset.Hours}, {moment.Moment.Offset.Minutes})");
                break;
            case MDuration duration:
                to.Append(CultureInfo.InvariantCulture, $"#duration({duration.Length.Days}, {TimeText(duration.Length - TimeSpan.FromDays(duration.Length.Days))})");
                break;
            case MBinary:
                to.Append("#binary(…)");
                break;
            case MType type:
                to.Append("type ").Append(TypeText(type));
                break;
            case MFunction function:
                to.Append(TypeText(function.Signature));
                break;
            case MList list:
                to.Append('{');
                WriteItems(to, list, depth);
                to.Append('}');
                break;
            case MRecord record:
                WriteRecord(to, record, depth);
                break;
            case MTable table:
                to.Append("#table({");
                to.AppendJoin(", ", table.Columns.Take(10).Select(TextText)).Append(table.Columns.Count > 10 ? ", …" : "").Append("}, …)");
                break;
        }
    }

    static void WriteItems(StringBuilder to, MList list, int depth)
    {
        // Items of a stream would have to be worked out.
        if (!list.TryCount(out var count))
        {
            to.Append('…');
            return;
        }
        for (var i = 0; i < count; i++)
        {
            if (i > 0)
                to.Append(", ");
            if (i >= 10 || to.Length > Longest)
            {
                to.Append('…');
                return;
            }
            Write(to, list.At(i)!, depth);
        }
    }

    static void WriteRecord(StringBuilder to, MRecord record, int depth)
    {
        to.Append('[');
        for (var i = 0; i < record.Count; i++)
        {
            if (i > 0)
                to.Append(", ");
            if (i >= 10 || to.Length > Longest)
            {
                to.Append('…');
                break;
            }
            to.Append(FieldText(record.Names[i])).Append(" = ");
            Write(to, record[i], depth);
        }
        to.Append(']');
    }

    static void Write(StringBuilder to, MReference reference, int depth)
    {
        if (reference is MValue value)
            Write(to, value, depth + 1);
        else if (reference is MDelayed { IsDone: true })
            Write(to, reference.Value, depth + 1);
        else
            to.Append('…');
    }

    /// <summary>The expression that gives a value (<c>Expression.Constant</c>).</summary>
    public static string Constant(MValue value)
    {
        if (value.Kind is MKind.List or MKind.Record or MKind.Table or MKind.Function or MKind.Type or MKind.Binary)
            throw MException.Expression("No constant stands for a value of this kind.", value);
        var text = new StringBuilder();
        Write(text, value, 0);
        return text.ToString();
    }

    static string TimeText(TimeSpan time)
    {
        var seconds = time.Ticks % TimeSpan.TicksPerMinute / (decimal)TimeSpan.TicksPerSecond;
        return string.Create(CultureInfo.InvariantCulture, $"{(time.Ticks == TimeSpan.TicksPerDay ? 24 : time.Hours)}, {time.Minutes}, {seconds:0.#######}");
    }

    /// <summary>A number as a formula writes it: fifteen digits, or seventeen where these do not lead back to it (measured: "0.33333333333333331").</summary>
    public static string NumberText(MNumber number)
    {
        if (!number.IsReal && number.TryDecimal(out var exact))
            return exact.ToString(CultureInfo.InvariantCulture);
        var real = number.Double;
        return double.IsNaN(real) ? "#nan" : double.IsPositiveInfinity(real) ? "#infinity" : double.IsNegativeInfinity(real) ? "-#infinity" : double.Parse(real.ToString("G15", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture) == real
            ? real.ToString("G15", CultureInfo.InvariantCulture) : real.ToString("G17", CultureInfo.InvariantCulture);
    }

    /// <summary>A text as a formula writes it: in quotes, with escapes for what cannot stand in a line.</summary>
    public static string TextText(string text)
    {
        var quoted = new StringBuilder(text.Length + 2).Append('"');
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            switch (c)
            {
                case '"':
                    quoted.Append("\"\"");
                    break;
                case '\r':
                    quoted.Append("#(cr)");
                    break;
                case '\n':
                    quoted.Append("#(lf)");
                    break;
                case '\t':
                    quoted.Append("#(tab)");
                    break;
                case '#' when i + 1 < text.Length && text[i + 1] == '(':
                    quoted.Append("#(#)");
                    break;
                default:
                    quoted.Append(c);
                    break;
            }
        }
        return quoted.Append('"').ToString();
    }

    /// <summary>The name of a field as it stands between brackets: in quotes where it has to be.</summary>
    static string FieldText(string name) => Syntax.MashupNames.IsFieldName(name) ? name : "#" + TextText(name);

    /// <summary>A type as a formula writes it, without the word type before it.</summary>
    public static string TypeText(MType type)
    {
        var text = new StringBuilder();
        Write(text, type, 0);
        return text.ToString();
    }

    static void Write(StringBuilder to, MType type, int depth)
    {
        if (depth > Deepest)
        {
            to.Append('…');
            return;
        }
        if (type.IsNullable)
        {
            if (type.Base is MTypeBase.AnyNonNull or MTypeBase.None)
            {
                to.Append(type.Base == MTypeBase.None ? "null" : "any");
                return;
            }
            to.Append("nullable ");
        }
        switch (type)
        {
            case MListType list:
                to.Append('{');
                Write(to, list.Item, depth + 1);
                to.Append('}');
                break;
            case MRecordType record:
                Write(to, record, depth);
                break;
            case MTableType table:
                to.Append("table ");
                Write(to, table.Row, depth);
                break;
            case MFunctionType function:
                to.Append("function (");
                for (var i = 0; i < function.Names.Count; i++)
                {
                    to.Append(i > 0 ? ", " : "").Append(i >= function.Required ? "optional " : "").Append(Syntax.MashupNames.Text(function.Names[i])).Append(" as ");
                    Write(to, function.Types[i], depth + 1);
                }
                to.Append(") as ");
                Write(to, function.Result, depth + 1);
                break;
            default:
                to.Append(type.Name ?? type.Base.ToString().ToLowerInvariant());
                break;
        }
    }

    static void Write(StringBuilder to, MRecordType record, int depth)
    {
        to.Append('[');
        for (var i = 0; i < record.Fields.Count; i++)
        {
            to.Append(i > 0 ? ", " : "");
            if (to.Length > Longest)
            {
                to.Append('…');
                break;
            }
            to.Append(record.Fields[i].IsOptional ? "optional " : "").Append(FieldText(record.Names[i])).Append(" = ");
            Write(to, record.Fields[i].Type, depth + 1);
        }
        if (record.IsOpen)
            to.Append(record.Fields.Count > 0 ? ", ..." : "...");
        to.Append(']');
    }
}
