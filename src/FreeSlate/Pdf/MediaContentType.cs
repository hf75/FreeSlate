namespace FreeSlate.Pdf;

// The CT value of a media clip is a MIME field body (RFC 2045, 5.1).
// HTTP also permits valueless parameters. MIME requires attribute=value
// and permits RFC 822 comments between tokens, including nested comments.
static class MediaContentType
{
    internal static bool TryParse(string value, out string result)
    {
        result="";
        if (value.AsSpan().ContainsAnyInRange('\u0080',char.MaxValue)) return false;
        int i=0;
        bool Take(char c)
        {
            if (i>=value.Length || value[i]!=c) return false;
            i++;
            return true;
        }

        bool Fold() => Take('\r') && Take('\n') && i<value.Length && value[i] is ' ' or '\t';

        // Walk nested comments with a counter. A quoted pair does not
        // close the enclosing comment or quoted string.
        bool Delimited(bool comment)
        {
            int depth=1;
            while (i<value.Length)
            {
                if (Take('\\'))
                {
                    if (i>=value.Length || value[i] is '\r' or '\n') return false;
                    i++;
                }
                else if (comment && Take('(')) depth++;
                else if (Take(comment ? ')' : '"'))
                {
                    if (--depth==0) return true;
                }
                else if (value[i] is '\r' or '\n')
                {
                    if (!Fold()) return false;
                }
                else i++;
            }
            return false;
        }

        bool Gap()
        {
            while (i<value.Length)
            {
                if (Take(' ') || Take('\t')) continue;
                if (Take('('))
                {
                    if (!Delimited(true)) return false;
                }
                else if (value[i]=='\r')
                {
                    if (!Fold()) return false;
                }
                else break;
            }
            return true;
        }

        bool Token(bool media=false)
        {
            int start=i;
            while (i<value.Length && value[i] is >' ' and <'\x7f' &&
                !"()<>@,;:\\\"/[]?=".Contains(value[i]))
            {
                if (media && value[i]=='*') return false;
                i++;
            }
            return i>start;
        }

        if (!Gap()) return false;
        int a=i;
        if (!Token(true)) return false;
        int b=i;
        if (!Gap() || !Take('/') || !Gap()) return false;
        int c=i;
        if (!Token(true)) return false;
        int d=i;
        if (!Gap()) return false;
        int tail=i;
        while (i<value.Length)
        {
            if (!Take(';') || !Gap() || !Token() || !Gap() || !Take('=') || !Gap()) return false;
            if (!(Take('"') ? Delimited(false) : Token()) || !Gap()) return false;
        }

        // Match a player on the bare pair while preserving parameter text
        // for the local playback plan. No external handlers are consulted.
        result=a==0 && b+1==c && d==tail ? value :
            string.Concat(value.AsSpan(a,b-a),"/",value.AsSpan(c,d-c),value.AsSpan(tail));
        return true;
    }
}
