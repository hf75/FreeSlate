using FreeSlate.Xlsx;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>The parts of the workbook that are published as pages of the web, in the order in which Excel lists them.</summary>
    public IReadOnlyList<PublishedPart> PublishedParts => PublishedPart.Of(this);

    /// <summary>
    /// All visible sheets of the workbook as one page of the web: each a table with the look its cells show, its charts, shapes and pictures over it. The pages it prints are given by
    /// <see cref="XlsxConverter.ToHtml(Workbook, string?, bool, DateTime?)"/>.
    /// </summary>
    public string ToWebPage() => Publisher.Whole(this);
}
