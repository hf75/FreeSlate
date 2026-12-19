using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        // An annotation can be invisible in the default view, be restricted
        // to printing, or expose a different appearance on user interaction.
        // Visit all states with the actual page's inherited resources. A
        // malformed alternative cannot hide diagnostics on the next one.
        void CheckOtherAppearances(int number, CancellationToken token)
        {
            var page = Page(number);
            var report = file.Diagnostics!;
            Interpreter? reader = null;
            var saved = report.ObjectNumber;
            var attempted = new HashSet<(Dict Stream,string Kind)>();
            int remaining = 1_000_000;
            void Charge()
            {
                token.ThrowIfCancellationRequested();
                if (--remaining < 0 || file.DecodeBudgetExceeded)
                    throw new InvalidDataException("PDF appearance inspection limit.");
            }
            void Check(object? source,string kind)
            {
                Charge();
                try
                {
                    if (file.Dictionary(source) is not { Stream:not null } d ||
                        report.Programs.SeenAppearance(d,kind,number) || !attempted.Add((d,kind)) ||
                        file.PostScriptObject(d) || file.Name(d.Get("Subtype"))=="Image") return;
                    report.ObjectNumber = d.Number ?? saved;
                    if (!file.DataAvailable(d))
                    {
                        report.Add("7.3.8","ExternalContent","An external appearance was not accessed.","Limitation");
                        return;
                    }
                    reader ??= new Interpreter(file,fonts,hidden,page,_=>null);
                    reader.CheckAlternateProgram(d,kind);
                }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
                finally { report.ObjectNumber=saved; }
            }

            foreach (var raw in file.Array(page.Page.Get("Annots")))
            {
                Charge();
                try
                {
                    if (file.Dictionary(raw) is not { } annotation) continue;
                    if (file.Dictionary(annotation.Get("AP")) is { Stream:null } appearances)
                        foreach (string key in new[] { "N","R","D" })
                        {
                            if (file.Dictionary(appearances.Get(key)) is not { } states) continue;
                            if (states.Stream != null) Check(states,"Appearance");
                            else foreach (var item in states.Values) Check(item,"Appearance");
                        }
                    if (file.Name(annotation.Get("Subtype"))=="Redact" && annotation.Get("RO") is { } overlay)
                        Check(overlay,"Appearance");
                    if (file.Dictionary(annotation.Get("MK")) is { Stream:null } icons)
                        foreach (string key in new[] { "I","RI","IX" }) Check(icons.Get(key),"Icon");
                }
                catch (Exception ex) when (remaining>=0 && !file.DecodeBudgetExceeded && PdfDiagnostics.CanReport(ex))
                { report.Failure(ex); }
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        bool checkingAlternatives;
        internal void CheckAlternateProgram(Dict stream,string kind)
        {
            var resources = file.ProgramResources(stream,page.Resources);
            var initial = new State(page.Transform,[]);
            checkingAlternatives = true;
            validatingHidden++;
            try
            {
                CheckGroup(stream,resources,false);
                if (!active.Add(stream)) throw new InvalidDataException("Recursive PDF appearance.");
                try { Execute(file.Decode(stream),initial,resources,stream,kind:kind); }
                finally { active.Remove(stream); }
            }
            finally
            {
                validatingHidden--;
                checkingAlternatives=false;
            }
        }
    }
}
