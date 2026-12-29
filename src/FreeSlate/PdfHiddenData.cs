namespace FreeSlate;

/// <summary>What a PDF file can hold besides that which its pages show.</summary>
[Flags]
public enum PdfHiddenData
{
    None = 0,

    /// <summary>Title, author, programs and dates of the document, the same about its parts, and what cameras and programs have
    /// written into pictures, such as the place where one was taken.</summary>
    Metadata = 1,

    /// <summary>Files that are kept in the document, also those that belong to a page, a picture or a comment.</summary>
    Attachments = 2,

    /// <summary>Notes, marked text, drawings, stamps and everything else that has been written on the pages, with all answers,
    /// and whatever lies hidden among it.</summary>
    Comments = 4,

    /// <summary>JavaScript, and everything that leads out of the document by itself, for example as soon as it is opened. Fields
    /// do not calculate or check anything afterwards.</summary>
    Scripts = 8,

    /// <summary>Text that nobody sees: without a color, in the color of what is behind it, or under something else.</summary>
    HiddenText = 16,

    /// <summary>The text that has been recognized on a scanned page and lies invisibly over its picture, and what office programs
    /// write over a text that they store as a picture. Without it such text can neither be searched nor read aloud.</summary>
    RecognizedText = 32,

    /// <summary>Pictures, parts of pictures, lines and surfaces that lie completely under something else.</summary>
    CoveredContent = 64,

    /// <summary>What stands on layers that are neither shown nor printed unless somebody switches them on.</summary>
    HiddenLayers = 128,

    /// <summary>What lies beyond the edge of a page, or was cut off from a picture without being taken away.</summary>
    CroppedContent = 256,

    /// <summary>Fields of a form that are neither shown nor printed, with their values.</summary>
    HiddenFields = 512,

    /// <summary>What programs have kept for themselves: their own form of a drawing, a search index, small pictures of the pages, or
    /// pages that belong to no place in the document.</summary>
    PrivateData = 1024,

    /// <summary>What earlier versions of the file have left behind, and what nothing in the document uses.</summary>
    Leftovers = 2048,

    All = 4095
}

/// <summary>Something that a PDF file holds and its pages do not show.</summary>
/// <param name="Kind">What it is, always a single one of the kinds.</param>
/// <param name="Page">The number of the page it belongs to, beginning with one. Null if it belongs to the document.</param>
/// <param name="Text">What it says or what it is called: the hidden text itself, the name of a file, a field or a layer, the beginning
/// of a script, an entry of the properties. Empty for a picture or a drawing.</param>
public sealed record PdfHiddenItem(PdfHiddenData Kind,int? Page,string Text)
{
    /// <summary>Where it is on the page, in points from the upper left corner of the page as it is displayed.</summary>
    public PdfQuad? Area { get; init; }
}
