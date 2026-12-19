using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>One Annex I notice. Its fields contain fixed categories
    /// and a page number, never a private filter or operator name.</summary>
    public sealed record PdfCompatibilityNotice(string Reason,int? Page=null,string? Feature=null);

    /// <summary>Result of a compatibility read. A missing result means that
    /// the program could not be decoded. A partial scene can be displayed
    /// with a warning but should never serve as a complete export.</summary>
    public sealed record PdfCompatibilityPage(int Number,PdfPageResult? Result,
        string? UnsupportedFeature,PdfCompatibilityNotice? Notice)
    {
        public bool Complete => Result!=null && UnsupportedFeature==null;
    }

    /// <summary>Annex I.2 and I.3. Read one page at a time under an
    /// unfamiliar version or unmet requirements. Show OpeningNotice once,
    /// then the first page notice. Other errors still propagate normally.
    /// This reader borrows the document and shares its serial access rules.</summary>
    public sealed class PdfCompatibilityReader
    {
        readonly PdfDocument document;
        readonly PdfFile file;
        readonly HashSet<int> incomplete = [];

        internal PdfCompatibilityReader(PdfDocument document,PdfFile file)
        {
            this.document=document;
            this.file=file;
            bool version=!document.VersionCompatibility.Supported;
            bool requirements=document.RequirementAssessment.Results.Any(i=>i.Support!="Supported");
            if (version || requirements)
                OpeningNotice=new(version ? requirements ? "VersionAndRequirements" : "Version" : "Requirements");
        }

        public PdfCompatibilityNotice? OpeningNotice { get; }
        public PdfCompatibilityNotice? FirstError { get; private set; }

        /// <summary>Distinct affected pages seen so far. Re-reading a page
        /// never retracts a previous warning.</summary>
        public int IncompletePageCount => incomplete.Count;

        /// <summary>Read a page subject to the normal presentation and
        /// extraction permissions. No feature names or exception messages
        /// are copied into notices.</summary>
        public PdfCompatibilityPage ReadPage(int number) => Read(number,false);

        internal PdfCompatibilityPage DisplayPage(int number) => Read(number,true);

        PdfCompatibilityPage Read(int number,bool display)
        {
            PdfPageResult Render() => display ? document.DisplayPage(number) : document.ReadPage(number);
            if (OpeningNotice==null) return new(number,Render(),null,null);
            // The observer is only installed for this read. No decisions
            // depend on warning strings or on the size of a diagnostic log.
            if (file.UnknownFeature!=null)
                throw new InvalidOperationException("Nested PDF compatibility read.");
            string? feature=null;
            PdfPageResult? result=null;
            file.UnknownFeature=kind=>feature??=kind;
            try { result=Render(); }
            catch (PdfUnknownFilterException) { feature??="Filter"; }
            finally { file.UnknownFeature=null; }

            PdfCompatibilityNotice? notice=null;
            if (feature!=null)
            {
                incomplete.Add(number);
                if (FirstError==null)
                    FirstError=notice=new("UnsupportedFeature",number,feature);
            }
            return new(number,result,feature,notice);
        }
    }

    public sealed partial class PdfDocument
    {
        /// <summary>Create an independent Annex I reader for the current
        /// document. Ordinary reading, validation and writing are unchanged.</summary>
        public PdfCompatibilityReader BeginCompatibilityReading()
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            return new PdfCompatibilityReader(this,file);
        }
    }
}

namespace FreeSlate.Pdf
{
    // Do not catch a general NotSupportedException. That would also catch
    // policy restrictions, processing limits and presentation refusals.
    sealed class PdfUnknownFilterException(string details) : NotSupportedException(details);

    sealed partial class PdfFile
    {
        internal Action<string>? UnknownFeature { get; set; }
    }
}
