using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A self-contained video and the selected presentation sample.
    /// Track and Sample are zero-based. Time is on the movie clock in seconds.
    /// The caller must isolate its decoder and disable external resolution.</summary>
    public sealed record PdfMoviePosterRequest(PdfMediaPayload Movie,string Codec,int Track,int Sample,
        double Time,int Width,int Height);

    /// <summary>Top-to-bottom straight RGBA pixels in display order.</summary>
    public sealed record PdfMoviePosterFrame(int Width,int Height,ReadOnlyMemory<byte> Pixels);

    public sealed partial class PdfDocument
    {
        /// <summary>Render the selected movie's page with a local fallback decoder
        /// for a true Poster flag. A normal appearance, an explicit image or a
        /// natively decodable poster takes priority. Playback is never started.</summary>
        public PdfPageResult ReadMoviePosterPage(int mediaIndex,Func<PdfMoviePosterRequest,PdfMoviePosterFrame?> decode)
        {
            CheckExtraction();
            ArgumentNullException.ThrowIfNull(decode);
            if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
            var item=Media[mediaIndex];
            if (item.Type!="Movie") throw new ArgumentException("Expected a movie.",nameof(mediaIndex));
            if (file.PosterDecoder!=null) throw new InvalidOperationException("Nested movie poster decoding.");
            file.PosterDecoder=new(item.Page,item.AnnotationIndex,decode);
            try { return DisplayPage(item.Page); }
            finally { file.PosterDecoder=null; }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal sealed record MovieDecoder(int Page,int Annotation,Func<PdfMoviePosterRequest,PdfMoviePosterFrame?> Read)
        {
            internal bool Invoked;
        }

        internal MovieDecoder? PosterDecoder;
    }
}
