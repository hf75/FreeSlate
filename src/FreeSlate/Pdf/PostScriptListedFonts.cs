namespace FreeSlate.Pdf;

// ISO 32000-1, 8.8.2. Recognize a closed subset separately from the
// permissive lexer. There is no dictionary lookup, execution or fallback
// to previously selected fonts. An unmodelled token ends the proof.
sealed class PostScriptListedFonts
{
    enum Kind { Name, Text, Number, Font }
    readonly record struct Value(Kind Kind,string? Text=null);
    readonly Value[] stack=new Value[128];
    int count;
    bool selected;

    bool Push(Value value)
    {
        if (count==stack.Length) return false;
        stack[count++]=value;
        return true;
    }

    bool Pop(Kind expected) => count>0 && stack[--count].Kind==expected;

    bool Numbers(int n)
    {
        while (n-->0)
            if (!Pop(Kind.Number)) return false;
        return true;
    }

    internal bool Accept(PostScriptToken token,Func<string,bool> allowed)
    {
        if (token.Literal is { } literal)
            return Push(new(token.StringOperand ? Kind.Text : Kind.Name,literal));
        if (token.Numeric) return Push(new(Kind.Number));
        switch (token.Operator)
        {
            case "dup": return count>0 && Push(stack[count-1]);
            case "exch" when count>=2:
                (stack[count-2],stack[count-1])=(stack[count-1],stack[count-2]);
                return true;
            case "pop" when count>0: count--; return true;
            case "clear": count=0; return true;
            case "cvn":
                if (!Pop(Kind.Text)) return false;
                return Push(new(Kind.Name,stack[count].Text));
            case "findfont":
                if (count==0) return false;
                var key=stack[--count];
                return (key.Kind is Kind.Name or Kind.Text) && allowed(key.Text!) && Push(new(Kind.Font));
            case "scalefont":
                return Pop(Kind.Number) && Pop(Kind.Font) && Push(new(Kind.Font));
            case "setfont":
                selected=Pop(Kind.Font);
                return selected;
            case "show": return selected && Pop(Kind.Text);
            case "stringwidth": return selected && Pop(Kind.Text) && Push(new(Kind.Number)) && Push(new(Kind.Number));
            case "setgray" or "setlinewidth" or "rotate": return Numbers(1);
            case "moveto" or "rmoveto" or "lineto" or "rlineto" or "translate" or "scale": return Numbers(2);
            case "setrgbcolor": return Numbers(3);
            case "setcmykcolor": return Numbers(4);
            case "curveto" or "rcurveto": return Numbers(6);
            case "newpath" or "closepath" or "clip" or "eoclip" or "stroke" or "fill" or "eofill": return true;
            default: return false;
        }
    }
}
