namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // The same appearance stream can be shared by several annotations.
        // Pointer state belongs to an annotation instance, never to its stream.
        internal readonly Dictionary<(int Page, int Index), PdfAppearanceMode> AppearanceModes = [];
        internal readonly Dictionary<(int Page, int Index), bool> HiddenAnnotations = [];

        internal readonly Dictionary<(int Page, int Index), bool> NoteStates = [];

        internal readonly HashSet<(int Page, int Index)> Active3DComments = [];
        internal readonly HashSet<int> ActiveProjections = [];

        internal int DisplayFlags(Dict annotation, int page, int index)
        {
            int flags = (int)Num(annotation.Get("F"));
            if (IgnoredLegacyAnnotation(annotation) != null) return flags | 2;
            // Signature widgets with either flag are invisible even in print
            // and cannot be revealed by a rollover or temporary hide action.
            if ((flags & (2|32)) != 0 && Name(annotation.Get("Subtype")) == "Widget" &&
                FieldAttribute(annotation,"FT") is "Sig") return flags | 2;
            // 12.5.6.24. Projection annotations exist in the context
            // of their active runtime, not as stand-alone page artwork.
            if (Name(annotation.Get("Subtype"))=="Projection" &&
                (annotation.Number is not int id || !ActiveProjections.Contains(id))) return flags | 2;
            if (annotation.Get("ExData") is { } raw && Name(Dictionary(raw)?.Get("Subtype"))=="Markup3D" &&
                !Active3DComments.Contains((page,index))) return flags | 2;
            if (!HiddenAnnotations.TryGetValue((page, index), out bool hidden)) return flags;
            return hidden ? flags | 2 : flags & ~2;
        }
    }
}

namespace FreeSlate
{
    public enum PdfAppearanceMode { Normal, Rollover, Down }

    public sealed partial class PdfDocument
    {
        /// <summary>
        /// Preview the normal, rollover or down appearance during View rendering.
        /// The page is one-based, the index is zero-based in the original Annots array.
        /// This does not trigger actions, highlight a selection or change a field value.
        /// Print and Export usage always select the normal appearance.
        /// </summary>
        public void SetAnnotationAppearance(int page, int annotationIndex, PdfAppearanceMode mode)
        {
            var items = file.Array(Page(page).Page.Get("Annots"));
            if (annotationIndex < 0 || annotationIndex >= items.Length || file.Dictionary(items[annotationIndex]) == null)
                throw new ArgumentOutOfRangeException(nameof(annotationIndex));
            if (!Enum.IsDefined(mode)) throw new ArgumentOutOfRangeException(nameof(mode));
            if (mode == PdfAppearanceMode.Normal) file.AppearanceModes.Remove((page, annotationIndex));
            else file.AppearanceModes[(page, annotationIndex)] = mode;
        }

        /// <summary>Open or close a parent annotation's note in View usage.
        /// Pass null to restore the initial state from the document.</summary>
        public void SetAnnotationNote(int page, int annotationIndex, bool? open)
        {
            var items = file.Array(Page(page).Page.Get("Annots"));
            if ((uint)annotationIndex >= items.Length || file.Dictionary(items[annotationIndex]) is not { } parent ||
                file.Name(parent.Get("Subtype")) is "Popup" or "Widget" or "Watermark" or "Sound")
                throw new ArgumentOutOfRangeException(nameof(annotationIndex));
            if (parent.Get("IRT")!=null) annotationIndex=file.Threads(Page(page).Page).Root(annotationIndex);
            if (open == null) file.NoteStates.Remove((page,annotationIndex));
            else file.NoteStates[(page,annotationIndex)] = open.Value;
        }

        /// <summary>Clear all transient rollover and down appearances.</summary>
        public void ResetAnnotationAppearances()
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            file.AppearanceModes.Clear();
        }
    }
}
