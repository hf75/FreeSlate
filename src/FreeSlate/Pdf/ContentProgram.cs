namespace FreeSlate.Pdf;

/// <summary>7.8.2. One operator of a content stream with its operands, and where they stand in it. An inline image is
/// one operation from BI to EI.</summary>
readonly record struct ContentOperation(string Name,int Start,int End,object?[] Operands,Dict? Image = null);

sealed partial class Interpreter
{
    /// <summary>The operators of a program one after the other, without carrying them out. A damaged program ends where
    /// it cannot be read on.</summary>
    internal List<ContentOperation> Operations(byte[] data,Dict resources,out bool complete,CancellationToken token = default)
    {
        var result = new List<ContentOperation>();
        var operands = new List<object?>();
        var lex = new Lexer(data);
        int start = -1;
        complete = false;
        try
        {
            while (true)
            {
                lex.Skip();
                if (lex.Peek < 0) break;
                if ((result.Count & 1023) == 0) token.ThrowIfCancellationRequested();
                if (result.Count >= 10_000_000) throw new InvalidDataException("PDF content operator limit.");
                int at = lex.Position;
                var value = lex.Read(false);
                if (start < 0) start = at;
                if (value is not Keyword word)
                {
                    if (operands.Count >= 65536) throw new InvalidDataException("PDF content operand limit.");
                    operands.Add(value);
                    continue;
                }
                var image = word.Value == "BI" ? Inline(lex,resources) : null;
                result.Add(new(word.Value,start,lex.Position,operands.ToArray(),image));
                operands.Clear();
                start = -1;
            }
            complete = true;
        }
        catch (InvalidDataException) { }
        return result;
    }

    /// <summary>8.4.2. How many times the graphics state has to be saved before a program and restored behind it, so
    /// that what follows begins as a page does. Null if the program leaves everything as it was.</summary>
    internal (int Save,int Restore)? Isolation(byte[] data,Dict resources,CancellationToken token = default)
    {
        int depth = 0, least = 0;
        bool changes = false;
        foreach (var op in Operations(data,resources,out _,token))
            switch (op.Name)
            {
                case "q": depth++; break;
                case "Q": least = Math.Min(least,--depth); break;
                case "Do" or "sh" or "BMC" or "BDC" or "EMC" or "MP" or "DP": break;
                default: changes |= depth <= 0; break;
            }
        return changes || depth != 0 || least != 0 ? (1-least,1+depth-least) : null;
    }
}
