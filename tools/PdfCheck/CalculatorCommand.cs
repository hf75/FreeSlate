using System.Text;
using System.Text.Json;
using FreeSlate.Pdf;

// Evaluate only the closed ISO 32000 type 4 language. Use the same
// parser, stack, typed operations and work limit as the PDF interpreter.
// The caller supplies raw inputs and receives pre-range-clip outputs.
static class CalculatorCommand
{
    sealed record Example(string Code,double[]? Inputs=null,int Outputs=1);
    public static int Run()
    {
        while (Console.ReadLine() is { } line)
        {
            try
            {
                if (line.Length>300000) throw new InvalidDataException("Calculator test line limit.");
                var req=JsonSerializer.Deserialize<Example>(line) ?? throw new JsonException();
                if (req.Code==null || req.Code.Any(c=>c>127) ||
                    req.Inputs is {Length:>256} || req.Outputs is <1 or >256)
                    throw new InvalidDataException("Expected an ASCII type 4 function with up to 256 inputs and outputs.");
                var calc=new PdfCalculator(Encoding.ASCII.GetBytes(req.Code),req.Outputs);
                long budget=8192;
                var values=calc.Evaluate(req.Inputs ?? [],ref budget);
                Console.WriteLine(JsonSerializer.Serialize(new{Values=values,calc.BraceDepth}));
            }
            catch (Exception ex) when (ex is InvalidDataException or ArgumentException or JsonException or OverflowException)
            {
                Console.WriteLine(JsonSerializer.Serialize(new{Error=ex.Message}));
            }
        }
        return 0;
    }
}
