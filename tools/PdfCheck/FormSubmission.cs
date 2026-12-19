using System.Globalization;
using System.Text.Json;
using FreeSlate;

// Test sink: only the command line selects an output path. Never opens
// the form's address or uses the supplied PDF's file references.
sealed class FormSubmission(PdfDocument doc,PdfSubmissionOptions options) : IPdfActionHost
{
    PdfSubmission? response;

    public bool Allow(PdfActionNotice action) => action.Type == "SubmitForm" && response == null;
    public bool Handle(PdfActionRequest request)
    {
        response = doc.PrepareSubmission(request,options);
        return true;
    }

    public static int Run(PdfDocument doc,string[] args)
    {
        try
        {
            string? Option(string name) => Array.IndexOf(args,name) is int index && index >= 0 ? args[index+1] : null;
            var options = new PdfSubmissionOptions
            {
                UserName = Option("--user"),FileName = Option("--file-name"),CharSet = Option("--charset"),
                Fields = Option("--fields")?.Split(',',StringSplitOptions.RemoveEmptyEntries),
                Dates = Option("--date-field") is string date ?
                    new Dictionary<string,DateTimeOffset> { [date] = DateTimeOffset.Parse(Option("--date-value")!,CultureInfo.InvariantCulture) } : null,
                Uploads = Option("--upload-field") is string key && Option("--upload-from") is string file ?
                    new Dictionary<string,PdfFormUpload> { [key] = new(Path.GetFileName(file),File.ReadAllBytes(file)) } : null
            };
            PdfSubmission result;
            if (args[3] == "click")
            {
                var host = new FormSubmission(doc,options);
                var point = new PdfPointerPosition(double.Parse(args[4],CultureInfo.InvariantCulture),double.Parse(args[5],CultureInfo.InvariantCulture));
                var area = doc.AnnotationAt(1,point.X,point.Y) ?? throw new InvalidDataException("No submit widget.");
                doc.DispatchAnnotationInput(PdfAnnotationInput.Press,new(1,area.Index),point,host);
                doc.DispatchAnnotationInput(PdfAnnotationInput.Release,new(1,area.Index),point,host);
                result = host.response ?? throw new InvalidDataException("No submission.");
            }
            else result = doc.PrepareSubmission(options with { Flags = (PdfSubmissionFlags)int.Parse(args[3]) });
            using var output = File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
            output.Write(result.Data.Span);
            Console.WriteLine(JsonSerializer.Serialize(new { result.Method,result.MediaType,result.Data.Length }));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
    }
}
