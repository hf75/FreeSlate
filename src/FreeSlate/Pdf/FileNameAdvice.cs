using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 7.11.2.3. Give authors a bounded check of the old portable subset.
    // These are recommendations. Never rewrite, open or echo the names.
    int portableFileBytes=4*1024*1024, portableFiles=65536;
    readonly Dictionary<(string Parent,string Name),string> foldedFiles=[];
    readonly Dictionary<(string Parent,string Prefix),string> shortFiles=[];

    void CheckPortableName(byte[] raw,int? owner,int? page)
    {
        if (Version!="1.7" || diagnostics==null || raw.Length is 0 or >65535 ||
            portableFiles<=0 || portableFileBytes<raw.Length) return;
        portableFiles--;
        portableFileBytes-=raw.Length;
        var path=PdfFilePath.Parse(raw);
        var name=path[path.Count-1];
        if (name.IsEmpty || name.SequenceEqual(".."u8) || name.SequenceEqual("."u8)) return;
        var saved=(diagnostics.ObjectNumber,diagnostics.Page);
        diagnostics.ObjectNumber=owner;
        diagnostics.Page=page;
        try
        {
            void Advice(string code,string text) => diagnostics.Advise(code,text,clause:"7.11.2.3");
            int dot=name.IndexOf((byte)'.');
            if (dot==0 || dot==name.Length-1 || dot!=name.LastIndexOf((byte)'.'))
                Advice("PortableFileExtension","Prefer one period separating a base name from an extension.");
            foreach (byte value in name)
                if (value is not (>=65 and <=90 or >=48 and <=57 or 95 or 46))
                {
                    Advice("PortableFileCharacters","For legacy interchange prefer uppercase ASCII letters, digits, period and underscore.");
                    break;
                }
            // Compare names only in the same byte directory. Keep literal
            // separators distinct from the delimiter between components.
            var directory=new StringBuilder(path.Absolute ? "/" : "");
            for (int i=0;i+1<path.Count;i++) directory.Append(Convert.ToHexString(path[i])).Append('/');
            string parent=directory.ToString();
            string exact=Encoding.Latin1.GetString(name);
            string folded=exact.ToUpperInvariant();
            if (!foldedFiles.TryAdd((parent,folded),exact) && foldedFiles[(parent,folded)]!=exact)
                Advice("PortableFileCase","Choose names that remain distinct without case information.");
            int length=Math.Min(6,dot<0 ? folded.Length : dot);
            string prefix=folded[..length];
            if (!shortFiles.TryAdd((parent,prefix),folded) && shortFiles[(parent,prefix)]!=folded)
                Advice("PortableFilePrefix","Use distinct leading characters on systems that shorten file names.");
        }
        finally { (diagnostics.ObjectNumber,diagnostics.Page)=saved; }
    }

    sealed partial class AttachmentChecks
    {
        void FileAdvice(Dict d)
        {
            if (!modern && file.Version=="1.7" && (d.Number==null || Get(d,"Type")==null))
                report.Advise("IndexedFileSpecification",
                    "For maintenance prefer an indirect file specification dictionary with Type Filespec.",clause:"7.11.7");
            if (Get(d,"Type")==null && Get(d,"EF")==null && Get(d,"RF")==null && Get(d,"EP")==null &&
                string.CompareOrdinal(file.Version,"1.3")>=0)
                report.Advise("FileSpecificationType","Prefer Type Filespec in a file specification dictionary.",clause:Spec);
            if (Get(d,"F") is byte[] name)
            {
                if (Get(d,"UF")==null && (modern || file.Version=="1.7"))
                    report.Advise("UnicodeFileName","Include a Unicode name together with the byte spelling.",clause:Spec);
                if (Get(d,"FS")==null) file.CheckPortableName(name,report.ObjectNumber,report.Page);
            }
            else if (Get(d,"DOS") is byte[] || Get(d,"Mac") is byte[] || Get(d,"Unix") is byte[])
                report.Advise("GenericFileName","Include a generic F entry instead of relying on a platform-specific file name.",clause:Spec);
        }
    }
}
