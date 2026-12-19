namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // A DA is the inside of a text object, not a page or a form stream.
    // Reuse the operator tables without painting, decoding glyphs, executing
    // external objects or charging these strings to the content stream census.
    internal static void CheckDefaultAppearance(PdfFile file, Dict resources, byte[] program, Action step,
        string? annotationClause = null) =>
        new ContentValidation(file, resources, file.Diagnostics!.ObjectNumber, null, false)
            .DefaultAppearance(program, step, annotationClause);

    sealed partial class ContentValidation
    {
        bool defaultAppearance, appearanceFont;
        string? annotationClause;

        void AppearanceError(string reason)
        {
            // Diagnostics must not disclose field contents, operator spellings
            // from malformed strings or arbitrary names supplied by a form.
            (string code, string message) = reason switch
            {
                "resource" when op == "Tf" => ("fontResource", "A font used in DA is absent from DR Font."),
                "resource" => ("appearanceResource", "A DA resource is absent or invalid in DR."),
                "appearance.font" => ("appearanceFont", "DA must select a font by name with a numeric size."),
                "appearance.matrix" => ("appearanceMatrix", "DA permits at most one Tm with six numbers."),
                "appearance.syntax" or "operand.trailing" => ("appearanceSyntax", "Invalid syntax or unused operands in DA."),
                "appearance.operator" or "text.specialState" or "operator.unknown" or "indirect" or "inline.context" =>
                    ("appearanceOperator", "DA contains a forbidden or unknown operator."),
                "operand.count" or "operand.type" when op == "Tf" =>
                    ("appearanceFont", "Tf requires a font name and numeric size in DA."),
                "operand.count" or "operand.type" when op == "Tm" =>
                    ("appearanceMatrix", "Tm requires six numbers in DA."),
                "graphics.open" or "graphics.end" or "marked.open" or "marked.end" or "nesting" or
                "compatibility.open" or "compatibility.end" => ("appearanceNesting", "Unbalanced graphics state or marked content in DA."),
                _ => ("appearanceOperand", "Invalid operand or state change inside a DA text object.")
            };
            file.ContentViolation(annotationClause ?? (pdf2 ? "12.7.4.3" : "12.7.3.3"),
                (annotationClause == null ? "form." : "annotation.") + code, message, owner);
        }

        internal void DefaultAppearance(byte[] program, Action step, string? clause)
        {
            annotationClause = clause;
            defaultAppearance = inText = true;
            var state = new State(default, []);
            var lexer = file.Lex(program);
            var args = new List<object?>();
            var stack = new Stack<(object? Fill, object? Stroke, bool Font)>();
            int matrices = 0;
            try
            {
                for (;;)
                {
                    step();
                    lexer.Skip();
                    if (lexer.Peek < 0) break;
                    int start = lexer.Position;
                    var operand = lexer.Read(false);
                    if (operand is not Keyword keyword)
                    {
                        if (args.Count == 4096) throw new InvalidDataException("PDF DA operand limit.");
                        args.Add(operand);
                        continue;
                    }
                    string name = keyword.Value;
                    if (name is "BT" or "ET" or "m" or "l" or "c" or "v" or "y" or "h" or "re" or "W" or
                        "W*" or "S" or "s" or "f" or "F" or "f*" or "B" or "B*" or "b" or "b*" or "n" or
                        "Do" or "sh" or "BI" or "cm" or "d0" or "d1")
                    {
                        AppearanceError("appearance.operator");
                        args.Clear();
                        continue;
                    }
                    Operator(name, args, state, start, sections);
                    switch (name)
                    {
                        case "Tf" when args is [string, double]: appearanceFont = true; break;
                        case "Tm" when ++matrices > 1: AppearanceError("appearance.matrix"); break;
                        case "q":
                            if (stack.Count == 4096) throw new InvalidDataException("PDF DA save limit.");
                            stack.Push((state.FillSpace, state.StrokeSpace, appearanceFont));
                            break;
                        case "Q" when stack.TryPop(out var previous):
                            (state.FillSpace, state.StrokeSpace, appearanceFont) = previous;
                            break;
                        case "g": state.FillSpace = "DeviceGray"; break;
                        case "G": state.StrokeSpace = "DeviceGray"; break;
                        case "rg": state.FillSpace = "DeviceRGB"; break;
                        case "RG": state.StrokeSpace = "DeviceRGB"; break;
                        case "k": state.FillSpace = "DeviceCMYK"; break;
                        case "K": state.StrokeSpace = "DeviceCMYK"; break;
                        case "cs" or "CS" when args is [string key]:
                            object? space = BuiltInSpace(key) ? key :
                                file.Resolve(file.Dictionary(resources.Get("ColorSpace"))?.Get(key));
                            if (name == "cs") state.FillSpace = space;
                            else state.StrokeSpace = space;
                            break;
                    }
                    args.Clear();
                }
                if (!appearanceFont) AppearanceError("appearance.font");
                inText = false;
                Finish(args, program.Length);
            }
            catch (InvalidDataException ex) when (!ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase))
            {
                AppearanceError("appearance.syntax");
            }
        }
    }
}
