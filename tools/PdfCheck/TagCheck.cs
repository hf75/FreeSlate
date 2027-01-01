using FreeSlate;

/// <summary>Tags for documents that have none.</summary>
static class TagCheck
{
    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        if (step.Do != "tags") return false;
        var words = new Queue<string>(step.Values ?? []);
        var asked = new List<PdfTaggedPicture>();
        var report = session.AddTags(new()
        {
            Language = step.Text,
            Describe = step.Values == null ? null : picture =>
            {
                asked.Add(picture);
                return words.TryDequeue(out var said) ? said : null;
            }
        });
        ReadingCheck.Read = new { report.Headings,report.Paragraphs,report.Lists,report.Tables,report.Language,Undescribed = report.Undescribed.Select(Shown),Asked = asked.Select(Shown) };
        return true;
    }

    static object Shown(PdfTaggedPicture picture) => new { picture.Page,Area = new[] { picture.Area.Left,picture.Area.Top,picture.Area.Left+picture.Area.Width,picture.Area.Top+picture.Area.Height }.Select(v => Math.Round(v,2)) };
}
