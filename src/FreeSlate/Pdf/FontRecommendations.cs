namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class FontChecks
    {
        void TrueTypeAdvice(Dict font,Dict descriptor,Dict? stream,PdfSfnt? data)
        {
            bool modern = file.Version == "2.0";
            string clause = modern ? "9.6.5.4" : "9.6.6.4";
            void Advice(string code,string message) => file.Diagnostics?.Advise(code,message,font.Number,clause);
            if (stream == null)
                Advice("TrueTypeEmbedding","Embed the TrueType font program for predictable glyph selection.");
            object? encoding=Get(font,"Encoding");
            int flags=(int)file.Num(descriptor.Get("Flags"));
            if ((flags&4)!=0)
            {
                if (encoding != null)
                    Advice("TrueTypeSymbolic","Avoid an Encoding override for a symbolic TrueType font.");
                if (data is { HasCmap:true, HasMacRoman:false })
                    Advice("TrueTypeMacMap","Include a Macintosh (1,0) subtable for the symbolic TrueType font.");
            }
            else if ((flags&32)!=0)
            {
                var map=encoding as Dict;
                object? baseName=map==null ? encoding : Get(map,"BaseEncoding");
                if (baseName is not ("MacRomanEncoding" or "WinAnsiEncoding") ||
                    map!=null && Get(map,"Differences") is object?[] items && items.Length!=0 &&
                    !(modern && SpaceOrHyphen(items,baseName)))
                    Advice("TrueTypeEncoding","Prefer MacRomanEncoding or WinAnsiEncoding without custom differences for a nonsymbolic TrueType font.");
            }
        }

        // PDF 2.0, D.2 notes 5 and 6. Decimal code 160 (202 on Mac)
        // and 173 are exceptions to the normal Differences guidance.
        bool SpaceOrHyphen(object?[] changes,object? encoding)
        {
            if (changes.Length is not (2 or 4)) return false;
            for (int i=0;i<changes.Length;i+=2)
            {
                object? code=file.Resolve(changes[i]), name=file.Resolve(changes[i+1]);
                if (name is "nonbreakingspace" &&
                    (encoding is "WinAnsiEncoding" && code is 160d || encoding is "MacRomanEncoding" && code is 202d))
                    continue;
                if (name is "softhyphen" && encoding is "WinAnsiEncoding" && code is 173d) continue;
                return false;
            }
            return true;
        }
    }
}
