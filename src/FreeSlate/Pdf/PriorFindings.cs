namespace FreeSlate.Pdf;

/// <summary>What the check of a file found, to hold the check of a file made from it against. A change answers for the
/// faults it brings, not for those that were there: most files that other programs write have some.</summary>
sealed class PriorFindings
{
    readonly PdfValidationReport source;
    readonly Dictionary<(string Code,string Severity,int? Page,int? Object,string? Message),int> places;
    readonly Dictionary<(string Code,string Severity),int> totals;

    internal PriorFindings(PdfValidationReport source)
    {
        this.source = source;
        places = Counted(source.Issues,Place);
        totals = Totals(source);
        // A new save turns the source into an earlier one, about which the
        // check of the newer file says in a line what it says here at length.
        if (source.Issues.Any(ConcernsPriorFile)) Expect("PriorFileSyntax","Error");
        if (source.Issues.Any(i => i.Severity == "Limitation") || source.OmittedIssues != 0) Expect("HistoricalCatalog","Limitation");
    }

    void Expect(string code,string severity)
    {
        places[(code,severity,null,null,null)] = places.GetValueOrDefault((code,severity,null,null,null))+1;
        totals[(code,severity)] = totals.GetValueOrDefault((code,severity))+1;
    }

    /// <summary>The first error or limitation the source did not have, or null.</summary>
    internal PdfValidationIssue? New(PdfValidationReport report)
    {
        var sum = Totals(report);
        // Of more findings than a report holds, those it lists differ from
        // file to file. Only their number can be compared.
        bool all = source.OmittedIssues == 0 && report.OmittedIssues == 0;
        var left = all ? new Dictionary<(string,string,int?,int?,string?),int>(places) : null;
        foreach (var issue in report.Issues.Where(Counts))
        {
            if (left != null)
            {
                var place = Place(issue);
                if (left.GetValueOrDefault(place) is not (> 0 and var count)) return issue;
                left[place] = count-1;
            }
            else if (sum[(issue.Code,issue.Severity)] > totals.GetValueOrDefault((issue.Code,issue.Severity))) return issue;
        }
        if (report.OmittedIssueGroups.FirstOrDefault(g => g.Severity is "Error" or "Limitation" &&
                sum[(g.Code,g.Severity)] > totals.GetValueOrDefault((g.Code,g.Severity))) is { } group)
            return new(group.Clause,group.Code,"More of these than before.",group.Severity,group.FirstPage,group.FirstObjectNumber,null);
        return report.PageCount == 0 || report.PageCount-report.PagesExamined > source.PageCount-source.PagesExamined
            ? new("7.7.3","PageTreeUnavailable","Not every page could be checked.","Limitation",null,null,null)
            : report.Recovered && !source.Recovered ? new("7.5.4","Recovered","The file needs a repair.","Error",null,null,null) : null;
    }

    /// <summary>Whether an error is one of the file's syntax, which a later check of an earlier save repeats.</summary>
    internal static bool ConcernsPriorFile(PdfValidationIssue issue) => issue.Severity == "Error" && (issue.Clause == "7" ||
        issue.Clause.StartsWith("7.2",StringComparison.Ordinal) || issue.Clause.StartsWith("7.3",StringComparison.Ordinal) ||
        issue.Clause.StartsWith("7.5",StringComparison.Ordinal) || issue.Code is "FileIdMismatch" or "DeveloperTrailerKey");

    static bool Counts(PdfValidationIssue issue) => issue.Severity is "Error" or "Limitation";

    // Another edition has the same rule in another clause. The findings that
    // can be about anything say what in their message.
    static (string,string,int?,int?,string?) Place(PdfValidationIssue issue) => (issue.Code,issue.Severity,
        issue.Code is "PriorFileSyntax" or "HistoricalCatalog" ? null : issue.Page,
        issue.Code is "PriorFileSyntax" or "HistoricalCatalog" ? null : issue.ObjectNumber,
        issue.Code is "InvalidData" or "ProcessingLimit" or "ProcessingFailed" ? issue.Message : null);

    static Dictionary<T,int> Counted<T>(IEnumerable<PdfValidationIssue> issues,Func<PdfValidationIssue,T> key) where T : notnull
    {
        var result = new Dictionary<T,int>();
        foreach (var issue in issues.Where(Counts)) result[key(issue)] = result.GetValueOrDefault(key(issue))+1;
        return result;
    }

    static Dictionary<(string Code,string Severity),int> Totals(PdfValidationReport report)
    {
        var result = Counted(report.Issues,i => (i.Code,i.Severity));
        foreach (var group in report.OmittedIssueGroups)
            result[(group.Code,group.Severity)] = result.GetValueOrDefault((group.Code,group.Severity))+group.Count;
        return result;
    }
}
