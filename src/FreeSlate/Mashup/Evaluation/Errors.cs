using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Mashup;

/// <summary>Errors a formula raises itself, and those of the text of formulas.</summary>
static class Errors
{
    /// <summary>What "error x" raises: a text is the message, a record says all of it.</summary>
    public static MException Raised(MValue value)
    {
        switch (value)
        {
            case MText text:
                return new MException(MException.ExpressionError, text.Text);
            case MNull:
                return new MException(MException.ExpressionError, "");
            case MRecord record:
                return FromRecord(record);
            default:
                return MException.NotOfType(value, MType.Record);
        }
    }

    static MException FromRecord(MRecord record)
    {
        var reason = record.Find("Reason") ?? MNull.Value;
        var format = record.Find("Message.Format") ?? MNull.Value;
        var parameters = record.Find("Message.Parameters") ?? MNull.Value;
        var message = record.Find("Message") ?? MNull.Value;
        var detail = record.Find("Detail") ?? MNull.Value;
        var code = record.Find("ErrorCode") ?? MNull.Value;
        return new MException((reason as MText)?.Text ?? MException.ExpressionError, (message as MText)?.Text, detail,
            MException.RecordOf(reason, message, detail, format, parameters, code));
    }

    /// <summary>The value of a text that stands in place of a formula (#!"…"): the error it is one.</summary>
    public static MException Verbatim(string text)
    {
        try
        {
            MashupParser.ReadExpression(text);
        }
        catch (MashupSyntaxException wrong)
        {
            return MException.Expression(wrong.Errors[0].Message, MText.Of(text));
        }
        return MException.Expression("This text was entered as one that is no formula.", MText.Of(text));
    }

    static readonly MKeys Entry = MKeys.Of("Location", "Text"), Location = MKeys.Of("Kind", "Text", "Range"), Range = MKeys.Of("Start", "End"), Position = MKeys.Of("Line", "Column");

    /// <summary>The errors of a formula's text as an error of the function that was given it: its detail tells their places.</summary>
    public static MException Of(MashupSyntaxException wrong)
    {
        var entries = wrong.Errors.Select(e => new MRecord(Entry,
            new MRecord(Location, MText.Of("Language.TextSourceLocation"), MText.Empty, new MRecord(Range, At(wrong.Text, e.Start), At(wrong.Text, e.End))),
            MText.Of(e.Message)));
        return MException.Expression(wrong.Message, MList.Of([.. entries]));

        static MRecord At(string text, int place)
        {
            var (line, column) = MashupSyntaxException.Place(text, place);
            return new MRecord(Position, MNumber.Of(line), MNumber.Of(column));
        }
    }
}
