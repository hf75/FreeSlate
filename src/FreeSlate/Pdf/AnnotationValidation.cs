namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 12.5.5 applies equally to referenced and directory-only appearances.
    internal bool ValidAppearanceForm(Dict stream)
    {
        bool Tuple(string key, int count) => Resolve(stream.Get(key)) is object?[] values &&
            values.Length == count && values.All(v => Resolve(v) is double);
        return stream.Stream != null && Resolve(stream.Get("Subtype")) is "Form" &&
            Resolve(stream.Get("Type")) is null or "XObject" &&
            (Resolve(stream.Get("FormType")) is not { } kind || kind is 1.0 && IsInteger(kind)) &&
            Tuple("BBox", 4) && (Resolve(stream.Get("Matrix")) == null || Tuple("Matrix", 6)) &&
            Resolve(stream.Get("Resources")) is null or Dict { Stream: null };
    }

    // Both Sound annotations and Sound actions reference the same 13.3 stream type.
    bool ValidSoundParameters(Dict sound)
    {
        object? Get(string key) => Resolve(sound.Get(key));
        var encoding = Get("E") ?? "Raw";
        var bits = Get("B") ?? 8d;
        var channels = Get("C") ?? 1d;
        var rate = Get("R");
        if (Get("Type") is not (null or "Sound") || !IntegerValue(channels,1) || !IntegerValue(bits,1) ||
            encoding is not ("Raw" or "Signed" or "muLaw" or "ALaw") ||
            encoding is "muLaw" or "ALaw" && bits is not 8.0 || Get("CO") is not (null or string))
            return false;
        // A self-describing file carries its own clock and sample format.
        if (Get("F") != null) return rate is null or > 0d;
        if (rate is not > 0d) return false;
        // Both editions end 13.3 with explicit constraints on sampled
        // waveforms. Private CO containers have their own format rules.
        if (Get("CO") != null) return true;
        return encoding switch
        {
            "Raw" or "Signed" => rate is 11025d or 22050d,
            "muLaw" => rate is 8000d && channels is 1d,
            _ => true
        };
    }

    // Supplement CheckPageTree's local dictionary checks. Index annotations before
    // following page-local relationships. The order of the Annots array is immaterial.
    internal void CheckAnnotations(CancellationToken token)
    {
        var saved = (diagnostics!.Page, diagnostics.ObjectNumber);
        try { new AnnotationChecks(this, token).Check(); }
        finally { (diagnostics.Page, diagnostics.ObjectNumber) = saved; }
    }

    sealed partial class AnnotationChecks(PdfFile file, CancellationToken token)
    {
        readonly PdfDiagnostics report = file.diagnostics!;
        readonly Dictionary<Dict, int> owners = [];
        readonly HashSet<Dict> appearances = [];
        readonly HashSet<(Dict ReplyTo,string Author,string Model)> stateChanges = [];
        int page, work = 2_000_000;
        long textBudget = 32_000_000;

        void Step()
        {
            token.ThrowIfCancellationRequested();
            if (--work < 0) throw new InvalidDataException("PDF annotation validation work limit.");
        }

        string Text(byte[] s)
        {
            if ((textBudget -= s.Length) < 0) throw new InvalidDataException("PDF annotation text limit.");
            return file.CheckedText(s);
        }

        object? Get(Dict d, string key) => file.Resolve(d.Get(key));
        void Error(string code, string message, string clause = "12.5.2") =>
            report.Add(clause, "annotation." + code, message);

        readonly MediaChecks multimedia = new(file, token);

        internal void Check()
        {
            try
            {
                multimedia.SlideShows();
                foreach (var (leaf, _) in file.validatedPages) Visit(leaf);
                multimedia.Finish();
            }
            finally { report.Annotations = Summary(); }
        }

        void Visit(Dict p)
        {
            Step();
            page++;
            if (Get(p, "Annots") is not object?[] { Length: > 0 } list) return;
            report.Page = page;
            var local = new List<Dict>();
            var names = new HashSet<string>(StringComparer.Ordinal);
            // A subordinate's Popup is ignored in the group UI. Keep its
            // stored back-link available for structural verification.
            var parents = new Dictionary<Dict, Dict>();
            stateChanges.Clear();
            for (int i = 0; i < list.Length; i++)
            {
                Step();
                entries++;
                if (file.Dictionary(list[i]) is not { Stream: null } d) continue;
                report.ObjectNumber = d.Number ?? p.Number;
                if (Get(d, "Subtype") is "TrapNet" && i != list.Length - 1)
                    Error("trapOrder", "Only the last entry in Annots can be a trap network.", "12.5.6.21");
                if (!owners.TryAdd(d, page))
                {
                    repeats++;
                    if (owners[d] != page)
                        Error("shared", "An annotation dictionary cannot belong to two pages.");
                    continue;
                }
                local.Add(d);
                Count(file.Name(d.Get("Subtype")));
                if (Get(d, "NM") is byte[] name && !names.Add(Text(name)))
                    Error("name", "Annotation names must be unique within a page.");
                if (IsMarkup(Get(d, "Subtype")) && Get(d, "Popup") is Dict popup &&
                    !parents.TryAdd(popup, d))
                    Error("popupOwner", "A pop-up cannot be shared by multiple parent annotations.", "12.5.6.14");
            }
            var replies = new Dictionary<Dict, Dict>();
            foreach (var d in local)
            {
                Step();
                report.ObjectNumber = d.Number ?? p.Number;
                try
                {
                    Common(d);
                    var kind = file.Name(d.Get("Subtype"));
                    if (IsMarkup(kind)) CheckMarkup(d, replies);
                    if (kind == "Popup") CheckPopup(d, parents);
                    if (kind == "Screen") Screen(d);
                    if (kind is "TrapNet" or "PrinterMark") Prepress(d, kind, list);
                    Specific(d, kind);
                    Geometry(d,kind);
                    Characteristics(d,kind);
                    if (IsMarkup(kind)) MarkupContent(d,kind);
                }
                catch (Exception ex) when (work>=0 && textBudget>=0 && PdfDiagnostics.CanReport(ex))
                { report.Failure(ex); }
            }
            multimedia.Page(local, p);
            // Remove traversed edges so even very long reply chains cost linear work.
            var origin = new Dictionary<Dict, Dict>();
            foreach (var item in local)
            {
                var current = item;
                while (replies.Remove(current, out var next))
                {
                    Step();
                    origin[current] = item;
                    if (origin.GetValueOrDefault(next) == item)
                    {
                        report.ObjectNumber = current.Number ?? p.Number;
                        Error("replyCycle", "Circular IRT relationship.", "12.5.6.2");
                        break;
                    }
                    current = next;
                }
            }
            report.Page = report.ObjectNumber = null;
        }

        bool Numbers(object? value, int multiple, int minimum, int maximum = int.MaxValue)
        {
            if (value is not object?[] a || a.Length < minimum || a.Length > maximum || a.Length % multiple != 0)
                return false;
            foreach (var item in a)
            {
                Step();
                if (file.Resolve(item) is not double) return false;
            }
            return true;
        }

        bool Color(object? value) => value is object?[] a && a.Length is 0 or 1 or 3 or 4 &&
            a.All(x => file.Resolve(x) is double and >= 0 and <= 1);

        bool Dash(object? value)
        {
            if (value is not object?[] a) return false;
            bool nonzero = false;
            foreach (var item in a)
            {
                Step();
                if (file.Resolve(item) is not double n || n < 0) return false;
                nonzero |= n > 0;
            }
            return a.Length == 0 || nonzero;
        }

        void Common(Dict d)
        {
            // M can also be arbitrary text. Only markup CreationDate is date-only.
            foreach (string entry in new[] { "NM", "M" })
                if (Get(d, entry) is byte[] bytes) file.CheckedText(bytes);
            if (Get(d,"Contents") is byte[] contents)
            {
                string text=file.CheckedText(contents);
                // Paragraph boundaries refer to the decoded text string.
                // The raw bytes can include 0A within a UTF-16 code unit.
                if (text.Contains('\n') && (IsMarkup(Get(d,"Subtype")) && Get(d,"RT") is not "Group" ||
                    Get(d,"Subtype") is "Popup" && Get(d,"Parent")==null))
                    Error("paragraph","Markup paragraphs require carriage return separators.","12.5.6.2");
            }
            if (Get(d, "Contents") is not (null or byte[]) || Get(d, "NM") is not (null or byte[]) ||
                Get(d, "M") is not (null or byte[]) || Get(d, "Lang") is not (null or byte[]))
                Error("text", "Contents, NM, M and Lang must be strings when present.");
            if (Get(d, "F") is { } flags && (!file.IntegerValue(flags) ||
                (double)flags > 1023 && !file.Catalog.ContainsKey("Extensions")))
                Error("flags", "F must contain nonnegative integer flags with reserved bits clear.", "12.5.3");
            if (Get(d, "StructParent") is { } key && !file.IntegerValue(key))
                Error("structParent", "StructParent must be a nonnegative integer.");
            if (Get(d, "OC") is { } oc && (oc is not Dict { Stream: null } layer ||
                Get(layer, "Type") is not ("OCG" or "OCMD")))
                Error("layer", "OC must specify an optional content group or membership dictionary.");
            if (Get(d, "C") is { } color && !Color(color))
                Error("color", "Expected zero, one, three or four components between 0 and 1.");
            if (Get(d, "BS") is { } style)
            {
                if (style is not Dict { Stream: null } bs || Get(bs, "Type") is not (null or "Border") ||
                    Get(bs, "S") is not (null or "S" or "D" or "B" or "I" or "U") ||
                    Get(bs, "W") is not (null or double and >= 0) ||
                    Get(bs, "D") is { } pattern && !Dash(pattern))
                    Error("borderStyle", "Invalid border style, width or dash pattern.", "12.5.4");
            }
            else if (Get(d, "Border") is { } border && (border is not object?[] b || b.Length is not (3 or 4) ||
                b.Take(3).Any(n => file.Resolve(n) is not (double and >= 0)) ||
                b.Length == 4 && !Dash(file.Resolve(b[3]))))
                Error("border", "Expected three nonnegative border values and an optional dash array.");
            Appearances(d);
        }

        void Appearance(Dict stream)
        {
            if (!appearances.Add(stream)) return;
            if (!file.ValidAppearanceForm(stream))
                Error("appearanceForm", "An appearance requires a form stream with a numeric BBox and valid optional Matrix and Resources.", "12.5.5");
        }

        bool Local(Dict d) => owners.TryGetValue(d, out int number) && number == page;

        void CheckMarkup(Dict d, Dictionary<Dict, Dict> replies)
        {
            if (Get(d, "CreationDate") is byte[] date && !file.ValidDate(date))
                Error("date", "Invalid markup CreationDate.", "7.9.4");
            foreach (string key in new[] { "T", "Subj" })
                if (Get(d, key) is byte[] bytes) file.CheckedText(bytes);
            const string clause = "12.5.6.2";
            if (Get(d, "T") is not (null or byte[]) || Get(d, "Subj") is not (null or byte[]) ||
                Get(d, "CreationDate") is not (null or byte[]) || Get(d, "IT") is not (null or string) ||
                Get(d, "RC") is not (null or byte[] or Dict { Stream: not null }))
                Error("markup", "Invalid markup label, subject, date, intent or rich text type.", clause);
            if (Get(d,"Subtype") is "Sound" && Get(d,"Popup")!=null)
                Error("soundPopup","A sound annotation cannot have a popup window.",clause);
            if (Get(d,"RT") is not "Group" && d.Get("Popup") is { } raw && file.Resolve(raw)!=null && (raw is not Reference || file.Dictionary(raw) is not { } popup ||
                !Local(popup) || Get(popup, "Subtype") is not "Popup"))
                Error("popup", "Popup must reference a pop-up annotation on the same page.", clause);
            var rt = Get(d, "RT");
            if (rt is not (null or "R" or "Group"))
                Error("replyType", "RT must be R or Group.", clause);
            if (rt == null && Get(d,"IRT") == null) return;
            if (Get(d, "IRT") is not Dict target || !Local(target))
                Error("replyTarget", "A reply or group requires an IRT target on the same page.", clause);
            else
            {
                replies[d] = target;
                if (rt is "Group") members++;
                else repliesCount++;
                if (rt is "Group" && Get(target, "IRT") != null)
                    Error("group", "The primary annotation of a group must not itself have an IRT entry.", clause);
            }
        }

        void CheckPopup(Dict d, Dictionary<Dict, Dict> parents)
        {
            const string clause = "12.5.6.14";
            if (!parents.TryGetValue(d, out var owner) || Get(d,"Parent") != null &&
                (d.Get("Parent") is not Reference || Get(d, "Parent") != owner))
                Error("popupParent", "The pop-up must be identified by its markup annotation. Parent must match when present.", clause);
            if (Get(d, "AP") != null || Get(d, "A") != null || Get(d, "AA") != null)
                Error("popupContent", "A pop-up cannot have its own appearance or actions.", clause);
            if (Get(d, "Open") is not (null or bool))
                Error("popupOpen", "Open must be a boolean.", clause);
        }

        void TextState(Dict d)
        {
            const string clause = "12.5.6.4";
            if (Get(d, "Open") is not (null or bool))
                Error("open", "Open must be a boolean.", clause);
            var model = Get(d, "StateModel");
            if (model is not (null or byte[]))
                Error("stateModel", "StateModel must be a text string.", clause);
            if (Get(d, "State") is not { } state)
            {
                if (model is byte[] supplied) Text(supplied);
                return;
            }
            reviewStates++;
            if (state is not byte[] s || model is not byte[] m || Get(d, "IRT") is not Dict previous ||
                Get(d, "T") is not byte[] author || Get(d,"RT") is "Group")
            {
                Error("review", "A state change requires a state string, state model, author and reply target.", "12.5.6.3");
                return;
            }
            // Histories are independent by author and state model.
            // A Marked flag and a Review can coexist on the same target.
            string modelName=Text(m);
            if (!stateChanges.Add((previous,Text(author),modelName)))
                Error("reviewHistory","The next change of this state by this author must reply to the previous one.","12.5.6.3");
            string stateName=Text(s);
            if (modelName switch
            {
                "Marked" => stateName is not ("Marked" or "Unmarked"),
                "Review" => stateName is not ("Accepted" or "Rejected" or "Cancelled" or "Completed" or "None"),
                _ => false // An extension may define its own model.
            })
                Error("review", "The state does not belong to its declared state model.", "12.5.6.3");
        }

        static bool Ending(object? value) => value is "Square" or "Circle" or "Diamond" or "OpenArrow" or
            "ClosedArrow" or "None" or "Butt" or "ROpenArrow" or "RClosedArrow" or "Slash";

        void Prepress(Dict d, string kind, object?[] items)
        {
            string clause = kind == "TrapNet" ? "14.11.6.2" : "14.11.3";
            if (Get(d, "F") is not 68.0)
                Error("printFlags", "Only the Print and ReadOnly flags must be set on printer marks and trap networks.", clause);
            if (Get(d, "AP") is not Dict { Stream: null } ap || Get(ap, "N") is not Dict n ||
                n.Stream == null && (Get(d, "AS") is not string state || Get(n, state) is not Dict { Stream: not null }))
                Error("printAppearance", "Expected an AP dictionary with a usable normal appearance.", clause);
            if (kind == "PrinterMark")
            {
                if (Get(d, "MN") is not (null or string))
                    Error("markName", "MN must be a name.", clause);
                return;
            }
            if (Get(d, "AS") is not string)
                Error("trapState", "TrapNet requires an AS name.", clause);
            var version = Get(d, "Version");
            var states = Get(d, "AnnotStates");
            if (Get(d, "LastModified") is { } date)
            {
                if (date is not byte[] || version != null || states != null || file.Version == "1.3")
                    Error("trapVersion", "LastModified is an alternative to Version and AnnotStates from PDF 1.4.", clause);
            }
            else if (version is not object?[] || states is not object?[] a)
                Error("trapVersion", "Expected both Version and AnnotStates when LastModified is absent.", clause);
            else if (a.Length != items.Length - 1)
                Error("trapStates", "AnnotStates must account for the other annotations on this page.", clause);
            else
                foreach (var item in a)
                {
                    Step();
                    if (file.Resolve(item) is not (null or string))
                        Error("trapStates", "Stored appearance states must be names or null.", clause);
                }
        }

        void Specific(Dict d, string kind)
        {
            if (kind is "Text" or "Stamp" or "FileAttachment" or "Sound" && Get(d, "Name") is not (null or string))
                Error("icon", "Icon name must be a name.", "12.5.6");
            if (kind is "Line" or "Square" or "Circle" or "Polygon" or "PolyLine" or "Redact" &&
                Get(d, "IC") is { } ic && !Color(ic))
                Error("interiorColor", "Invalid interior colour components.", "12.5.6");
            if (kind is "FreeText" or "Circle" or "Square" or "Caret" && Get(d, "RD") is { } rd)
            {
                if (!Numbers(rd, 4, 4, 4) || file.Numbers(rd).Any(x => x < 0) ||
                    file.Array(d.Get("Rect")).Length == 4 && !Fits(file.Numbers(rd), file.Numbers(d.Get("Rect"))))
                    Error("insets", "RD requires four nonnegative insets leaving a positive interior.", "12.5.6");
            }
            if (kind is "FreeText" or "Square" or "Circle" or "Polygon" && Get(d, "BE") is { } effect &&
                (effect is not Dict { Stream: null } be || Get(be, "S") is not (null or "S" or "C") ||
                 Get(be, "I") is not (null or double) ||
                 Get(be, "S") is "C" && Get(be, "I") is double intensity && intensity is < 0 or > 2))
                Error("borderEffect", "BE requires a border effect dictionary with a valid style and numeric intensity.", "12.5.4");
            if (kind is "Line" or "PolyLine" && Get(d, "LE") is { } ends &&
                (ends is not object?[] { Length: 2 } pair || pair.Any(x => !Ending(file.Resolve(x)))))
                Error("endings", "LE must be an array of two line ending names.", kind == "Line" ? "12.5.6.7" : "12.5.6.9");
            if (kind is "Link" or "Redact" && Get(d, "QuadPoints") is { } points && !Numbers(points, 8, 8))
                Error("quad", "QuadPoints must contain sets of eight numbers.", "12.5.6");
            if (kind is "FreeText" or "Redact" && Get(d, "Q") is not (null or 0.0 or 1.0 or 2.0))
                Error("alignment", "Q must be 0, 1 or 2.", "12.5.6");
            switch (kind)
            {
                case "Text": TextState(d); break;
                case "Watermark":
                    if (Get(d, "FixedPrint") is { } fixedPrint &&
                        (fixedPrint is not Dict { Stream: null } fp || Get(fp, "Type") is not "FixedPrint" ||
                        Get(fp, "Matrix") is { } m && !Numbers(m, 6, 6, 6) ||
                        Get(fp, "H") is not (null or double) || Get(fp, "V") is not (null or double)))
                        Error("fixedPrint", "Invalid watermark FixedPrint dictionary, matrix or translation.", "12.5.6.22");
                    if (Get(d, "Popup") != null || Get(d, "A") != null || Get(d, "AA") != null)
                        Error("watermark", "Watermarks cannot have pop-ups or interactive actions.", "12.5.6.22");
                    break;
                case "Link":
                    if (Get(d, "H") is not (null or "N" or "I" or "O" or "P"))
                        Error("highlight", "Unsupported link highlighting mode.", "12.5.6.5");
                    break;
                case "FreeText":
                    if (Get(d, "DA") is not byte[] || Get(d, "DS") is not (null or byte[]))
                        Error("freeText", "FreeText requires DA as a byte string. DS must be a text string.", "12.5.6.6");
                    if (Get(d, "CL") is { } callout && !Numbers(callout, 2, 4, 6) ||
                        Get(d, "LE") is { } end && !Ending(end))
                        Error("callout", "Invalid callout coordinates or line ending style.", "12.5.6.6");
                    break;
                case "Caret":
                    if (Get(d, "Sy") is not (null or "P" or "None"))
                        Error("symbol", "Caret symbol must be P or None.", "12.5.6.11");
                    break;
                case "Highlight" or "Underline" or "Squiggly" or "StrikeOut":
                    if (!Numbers(Get(d, "QuadPoints"), 8, 8))
                        Error("quad", "Text markup requires sets of eight numeric QuadPoints.", "12.5.6.10");
                    break;
                case "Polygon" or "PolyLine":
                    if ((!modern || Get(d, "Path") == null) && Get(d, "Vertices") is object?[] vertices &&
                        !Numbers(vertices, 2, kind == "Polygon" ? 6 : 4))
                        Error("vertices", "Vertices must be coordinate pairs defining the shape.", "12.5.6.9");
                    break;
                case "Ink":
                    if ((!modern || Get(d, "Path") == null) && Get(d, "InkList") is object?[] lines)
                    {
                        if (lines.Length == 0 || lines.Any(line => { Step(); return !Numbers(file.Resolve(line), 2, 2); }))
                            Error("ink", "InkList must contain stroked paths of coordinate pairs.", "12.5.6.13");
                    }
                    break;
                case "Redact":
                    if (Get(d, "OverlayText") is not (null or byte[]) || Get(d, "Repeat") is not (null or bool) ||
                        Get(d, "RO") is not (null or Dict { Stream: not null }) ||
                        Get(d, "RO") == null && Get(d, "OverlayText") != null && Get(d, "DA") is not byte[])
                        Error("overlay", "Invalid redaction overlay. OverlayText requires a DA string.", "12.5.6.23");
                    break;
                case "FileAttachment" when Get(d, "FS") is not (byte[] or Dict { Stream: null }):
                    Error("file", "FileAttachment requires a file specification.", "12.5.6.15"); break;
                case "Sound":
                    if (Get(d, "Sound") is not Dict { Stream: not null } sound)
                    {
                        Error("sound", "Sound requires a sound stream.", "12.5.6.16");
                        break;
                    }
                    if (!file.ValidSoundParameters(sound))
                        Error("soundParameters", "Invalid sound type, sampling rate, channels, bit depth or encoding.", "13.3");
                    break;
                case "Movie" when Get(d, "Movie") is not Dict { Stream: null }:
                    Error("movie", "Movie requires a movie dictionary.", "12.5.6.17"); break;
                case "3D" when Get(d, "3DD") is not Dict:
                    Error("artwork", "3D requires a 3DD dictionary or stream.", "13.6.2"); break;
                case "RichMedia" when Get(d, "RichMediaContent") is not Dict { Stream: null }:
                    Error("media", "RichMedia requires a RichMediaContent dictionary.", "13.7"); break;
            }
        }

        static bool Fits(double[] inset, double[] rect) =>
            inset[0] + inset[2] < Math.Abs(rect[2] - rect[0]) &&
            inset[1] + inset[3] < Math.Abs(rect[3] - rect[1]);
    }
}
