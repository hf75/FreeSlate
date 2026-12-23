using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Mashup;

/// <summary>Errors a formula raises itself, and those of the text of formulas.</summary>
static class Errors
{
    /// <summary>What "error x" raises: a text is the message, a record says all of it.</summary>
    public static MException Raised(MValue value) => value switch
    {
        MText text => new MException(MException.ExpressionError, text.Text),
        MRecord record => FromRecord(record),
        _ => MException.NotOfType(value, MType.Record),
    };

    /// <summary>
    /// The error a record describes. Without a reason it is "Expression.Error"; a format with places for values
    /// (Message.Format) goes before a message.
    /// </summary>
    static MException FromRecord(MRecord record)
    {
        var reason = record.Find("Reason") ?? MText.Of(MException.ExpressionError);
        if (reason is not MText)
            return MException.NotOfType(reason, MType.Text);
        var format = record.Find("Message.Format") ?? MNull.Value;
        var parameters = record.Find("Message.Parameters") ?? MNull.Value;
        var message = record.Find("Message") ?? MNull.Value;
        if (message is not (MText or MNull))
            return MException.NotOfType(message, MType.Text);
        if (!format.IsNull)
            message = Message(format, parameters);
        else
            format = message;
        var detail = record.Find("Detail") ?? MNull.Value;
        var code = record.Find("ErrorCode") ?? MNull.Value;
        return new MException(((MText)reason).Text, (message as MText)?.Text, detail, MException.RecordOf(reason, message, detail, format, parameters, code)) { IsOfView = record.IsOfView };
    }

    /// <summary>
    /// A message made of a format and the values for its places (#{0}). Numbers and dates in it are written as no region
    /// in particular does.
    /// </summary>
    public static MValue Message(MValue format, MValue parameters)
    {
        if (format is not MText text)
            return format.IsNull ? format : throw MException.NotOfType(format, MType.Text);
        if (parameters is not (MNull or MList))
            throw MException.NotOfType(parameters, MType.List);
        return parameters.IsNull ? text : MText.Of(TextLibrary.Format(text.Text, parameters, MCulture.Invariant));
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
