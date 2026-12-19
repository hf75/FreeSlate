using System.Globalization;
using System.Text;

namespace FreeSlate;

readonly record struct PostScriptToken(int Offset,string? Operator=null,string? Literal=null,bool Numeric=false,bool StringOperand=false);

// PostScript Language Reference 3.2. Skip comments and delimited data before
// looking at operators. Slash names are PostScript names, with no PDF #xx
// unescaping. Never search through an unknown binary continuation.
ref struct PostScriptTokens(ReadOnlySpan<byte> data,CancellationToken cancel)
{
    readonly ReadOnlySpan<byte> source=data;
    readonly CancellationToken cancellation=cancel;
    int pos;
    internal string? Stopped { get; private set; }
    const int MaxToken=4096;

    bool Stop(string reason)
    {
        Stopped=reason;
        return false;
    }

    static bool Space(byte b) => b is 0 or 9 or 10 or 12 or 13 or 32;
    static bool Boundary(byte b) => Space(b) || b is 37 or 40 or 41 or 47 or 60 or 62 or 91 or 93 or 123 or 125;

    internal bool Next(out PostScriptToken token)
    {
        token=default;
        cancellation.ThrowIfCancellationRequested();
        while (pos<source.Length)
        {
            if (Space(source[pos])) { pos++; continue; }
            if (source[pos]!='%') break;
            if (source[pos..].StartsWith("%%BeginBinary"u8) || source[pos..].StartsWith("%%BeginData"u8))
                return Stop("OpaqueInput");
            int end=source[pos..].IndexOfAny((byte)10,(byte)13);
            pos=end<0 ? source.Length : pos+end;
        }
        if (pos>=source.Length) return false;
        int start=pos;
        byte b=source[pos++];
        if (b is >=128 and <160) return Stop("OpaqueInput");
        token=new(start);
        if (b=='(') return Quoted(start,out token);
        if (b=='<')
        {
            if (pos<source.Length && source[pos]=='<') { pos++; return true; }
            if (pos<source.Length && source[pos]=='~')
            {
                // A delimited ASCII85 string is an operand, independent of
                // any executable-looking bytes in its encoded body.
                pos++;
                int end=source[pos..].IndexOf("~>"u8);
                if (end<0) return Stop("UnterminatedLiteral");
                pos+=end+2;
                return true;
            }
            return Hex(start,out token);
        }
        if (b=='>')
        {
            if (pos>=source.Length || source[pos]!='>') return Stop("UnexpectedDelimiter");
            pos++;
            return true;
        }
        if (b==')') return Stop("UnexpectedDelimiter");
        if (b is 91 or 93 or 123 or 125)
        {
            token=new(start,((char)b).ToString());
            return true;
        }
        bool immediate=b=='/' && pos<source.Length && source[pos]=='/';
        if (immediate) pos++;
        int first=b=='/' ? pos : start;
        while (pos<source.Length && !Boundary(source[pos]))
        {
            if (source[pos] is >=128 and <160) return Stop("OpaqueInput");
            if (++pos-first>MaxToken) return Stop("InspectionLimit");
        }
        if (!immediate)
        {
            string word=Encoding.Latin1.GetString(source[first..pos]);
            bool number=b!='/' && double.TryParse(word,NumberStyles.Float,CultureInfo.InvariantCulture,out double n) &&
                double.IsFinite(n);
            token=b=='/' ? new(start,Literal:word) : new(start,word,Numeric:number);
        }
        return true;
    }

    bool Quoted(int offset,out PostScriptToken token)
    {
        token=default;
        int level=1,length=0;
        Span<byte> bytes=stackalloc byte[MaxToken];
        while (pos<source.Length)
        {
            int value=source[pos++];
            if (value=='(') level++;
            else if (value==')' && --level==0)
            {
                token=new(offset,Literal:Encoding.Latin1.GetString(bytes[..length]),StringOperand:true);
                return true;
            }
            else if (value=='\\')
            {
                if (pos>=source.Length) break;
                value=source[pos++];
                if (value is 10 or 13)
                {
                    if (value==13 && pos<source.Length && source[pos]==10) pos++;
                    continue;
                }
                if (value is >=48 and <=55)
                {
                    value-=48;
                    for (int i=0;i<2 && pos<source.Length && source[pos] is >=48 and <=55;i++)
                        value=8*value+source[pos++]-48;
                    value&=255;
                }
                else value=value switch { 'n'=>10,'r'=>13,'t'=>9,'b'=>8,'f'=>12,_=>value };
            }
            else if (value==13)
            {
                if (pos<source.Length && source[pos]==10) pos++;
                value=10;
            }
            if (length==MaxToken) return Stop("InspectionLimit");
            bytes[length++]=(byte)value;
        }
        return Stop("UnterminatedLiteral");
    }

    bool Hex(int offset,out PostScriptToken token)
    {
        token=default;
        int length=0,high=-1;
        Span<byte> bytes=stackalloc byte[MaxToken];
        while (pos<source.Length)
        {
            byte b=source[pos++];
            if (Space(b)) continue;
            if (b=='>')
            {
                if (high>=0) bytes[length++]=(byte)(high<<4);
                token=new(offset,Literal:Encoding.Latin1.GetString(bytes[..length]),StringOperand:true);
                return true;
            }
            if (length==MaxToken) return Stop("InspectionLimit");
            int value=b switch { >=48 and <=57=>b-48, >=65 and <=70=>b-55, >=97 and <=102=>b-87,_=>-1 };
            if (value<0) return Stop("InvalidHexString");
            if (high<0) high=value;
            else { bytes[length++]=(byte)(high<<4|value); high=-1; }
        }
        return Stop("UnterminatedLiteral");
    }
}
