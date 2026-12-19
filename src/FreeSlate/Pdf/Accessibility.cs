using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A pronunciation hint over a UTF-16 range of the assistive text.</summary>
public sealed record PdfPronunciation(int Start,int Length,string Alphabet,string Phoneme);

/// <summary>Assistive content in reading order. Ranges index Text in UTF-16
/// units, including any word separators synthesized by the reader.</summary>
public sealed record PdfAccessibleText(string Text,IReadOnlyList<PdfTextLanguageRange> Languages,
    IReadOnlyList<PdfPronunciation> Pronunciations)
{
    public IReadOnlyList<PdfAccessiblePrintField> PrintFields { get; init; } = [];
    public IReadOnlyList<PdfPronunciationAlias> Aliases { get; init; } = [];
}

public sealed partial class PdfDocument
{
    /// <summary>Read text with language and pronunciation hints. Only
    /// accessibility permission is required and no font data is returned.</summary>
    public PdfAccessibleText AccessibilityContent(int number,bool expandAbbreviations = true)
    {
        if (!AccessRights.CanExtractForAccessibility)
            throw new UnauthorizedAccessException("PDF permissions prohibit assistive extraction.");
        var hints = new SpeechHints();
        string text = ReadingOrder(number,expandAbbreviations,hints,assistive:true);
        PronunciationHints().Apply(text,hints);
        return new(text,hints.Languages.AsReadOnly(),hints.Pronunciations.AsReadOnly())
        {
            PrintFields = hints.PrintFields.AsReadOnly(), Aliases = hints.Aliases.AsReadOnly()
        };
    }

    sealed class SpeechHints
    {
        public readonly List<PdfTextLanguageRange> Languages = [];
        public readonly List<PdfPronunciation> Pronunciations = [];
        public readonly List<PdfPronunciationAlias> Aliases = [];
        public readonly List<PdfAccessiblePrintField> PrintFields = [];
        public int? FieldStart;
        public int RemainingFieldText = 16_000_000;

        void Language(int start,int length,string language)
        {
            if (length <= 0) return;
            if (Languages.Count > 0 && Languages[^1] is var prior && string.Equals(prior.Language,language,StringComparison.OrdinalIgnoreCase) &&
                prior.Start+prior.Length == start)
                Languages[^1] = prior with { Length=prior.Length+length };
            else if (Languages.Count < 1_000_000) Languages.Add(new(start,length,language));
            else throw new InvalidDataException("Assistive text language limit.");
        }

        public void Add(int start,int length,string language,IReadOnlyList<PdfTextLanguageRange>? overrides)
        {
            int cursor = 0;
            if (overrides != null)
                foreach (var run in overrides)
                {
                    Language(start+cursor,run.Start-cursor,language);
                    Language(start+run.Start,run.Length,run.Language);
                    cursor = run.Start+run.Length;
                }
            Language(start+cursor,length-cursor,language);
        }
    }
}
