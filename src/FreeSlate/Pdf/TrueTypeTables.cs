using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfSfnt
    {
        internal bool UncertainHints { get; private set; }
        internal string? MissingHints { get; private set; }

        // Scan instruction boundaries, never execute embedded bytecode.
        // Count definite dependencies up to the first transfer of control.
        // Later opcodes may be in dead code or unused function bodies.
        sealed class HintReferences(CancellationToken token)
        {
            bool directControl,directCall,control,call,definitions;

            internal void Inspect(ReadOnlySpan<byte> program,bool fontWide=false)
            {
                bool direct=true;
                for (int p=0;p<program.Length;)
                {
                    if ((p&0x3fff)==0) token.ThrowIfCancellationRequested();
                    byte op=program[p++];
                    if (op is 0x40 or 0x41 || op is >=0xb0 and <=0xbf)
                    {
                        int bytes;
                        if (op<0xb0)
                        {
                            Check(p<program.Length,"Truncated variable TrueType push count.");
                            bytes=program[p++]*(op==0x40?1:2);
                        }
                        else bytes=((op&7)+1)*(op<0xb8?1:2);
                        Check(bytes<=program.Length-p,"Truncated TrueType push data.");
                        p+=bytes;
                        continue;
                    }
                    // MIAP, WCVTP, RCVT, WCVTF, DELTAC1-3 and MIRP.
                    if (op is 0x3e or 0x3f or 0x44 or 0x45 or 0x70 or >=0x73 and <=0x75 or >=0xe0)
                    {
                        directControl|=direct;
                        control=true;
                    }
                    if (op is 0x2a or 0x2b) // LOOPCALL and CALL
                    {
                        directCall|=direct;
                        call=true;
                    }
                    if (op==0x2c && fontWide) definitions=true;
                    if (op is 0x1b or 0x1c or 0x2c or 0x2d or 0x58 or 0x78 or 0x79 or 0x89)
                        direct=false;
                }
            }

            internal int Glyph(ReadOnlySpan<byte> shape,int p)
            {
                int size=U16(shape,p);
                p+=2;
                Check(size<=shape.Length-p,"Truncated TrueType glyph instructions.");
                if (size>0) Inspect(shape.Slice(p,size));
                return p+size;
            }

            internal void Finish(PdfSfnt font,bool hasControlValues)
            {
                // Missing hints leave the outlines and advances available
                // for independent checks of the encoding and PDF widths.
                if (directControl && !hasControlValues)
                    font.MissingHints="TrueType instructions require a nonempty cvt table.";
                else if (directCall && !definitions)
                    font.MissingHints="TrueType function call without a font-wide function definition.";
                font.UncertainHints=control && !directControl && !hasControlValues || call && !directCall && !definitions;
            }
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>
        /// Compare the TrueType tables prescribed in 9.9 with an original
        /// face supplied by the caller. The caller identifies the original.
        /// This checks presence only, allowing rewritten subset contents.
        /// The object number identifies the FontFile2 stream, not the font.
        /// </summary>
        public IReadOnlyList<string> MissingOriginalTrueTypeTables(int objectNumber,ReadOnlySpan<byte> original)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            if (file.ActiveObject(objectNumber) is not Dict { Stream:not null } program)
                throw new ArgumentException("Expected a font file stream.",nameof(objectNumber));
            if (original.Length>64*1024*1024)
                throw new ArgumentException("Original font size limit.",nameof(original));
            ReadOnlySpan<byte> data=file.Decode(program);
            if (data.Length>64*1024*1024) throw new InvalidDataException("Embedded font size limit.");
            var before=PdfSfnt.DirectoryOf(original);
            var after=PdfSfnt.DirectoryOf(data);
            if (original.StartsWith("OTTO"u8) || data.StartsWith("OTTO"u8) || !before.ContainsKey("glyf"))
                throw new InvalidDataException("Expected TrueType outline format.");
            string[] required=["head","hhea","loca","maxp","cvt ","prep","glyf","hmtx","fpgm"];
            return required.Where(tag=>before.ContainsKey(tag) && !after.ContainsKey(tag)).ToArray();
        }
    }
}
