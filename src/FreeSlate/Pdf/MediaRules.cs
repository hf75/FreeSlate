using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    internal static string? SoftwareName(ReadOnlySpan<byte> spelling, bool modern)
    {
        const string scheme = "vnd.adobe.swname:";
        if (spelling.Length <= scheme.Length || spelling.Length > 8192 ||
            !Encoding.ASCII.GetString(spelling[..scheme.Length]).Equals(scheme, StringComparison.OrdinalIgnoreCase))
            return null;
        var bytes = new byte[spelling.Length - scheme.Length];
        int count = 0;
        static int Digit(byte b) => b is >= 48 and <= 57 ? b-48 :
            (b | 32) is >= 97 and <= 102 ? (b | 32)-87 : -1;
        for (int i = scheme.Length; i < spelling.Length; i++)
        {
            var c = (char)spelling[i];
            if (c == '%')
            {
                if (i + 2 >= spelling.Length) return null;
                int first = Digit(spelling[++i]), second = Digit(spelling[++i]);
                if (first < 0 || second < 0) return null;
                bytes[count++] = (byte)(first * 16 + second);
            }
            // RFC 2396 permits literal colon and at-sign in reg_name.
            // RFC 3986 requires both to be escaped in a reg-name.
            else if (char.IsAsciiLetterOrDigit(c) || "-._~!$&'()*+,;=".Contains(c) ||
                !modern && c is ':' or '@') bytes[count++] = (byte)c;
            else return null;
        }
        try { return new UTF8Encoding(false,true).GetString(bytes, 0, count); }
        catch (DecoderFallbackException) { return null; }
    }

    // 13.2.2. A rejected candidate does not prevent trying a later sibling.
    sealed class Nonviable(string reason) : Exception(reason);

    sealed partial class MediaChooser
    {
        readonly PdfDocument document;
        readonly PdfFile file;
        readonly PdfMediaEnvironment env;
        readonly int index;
        readonly Dict owner;
        readonly PdfMedia media;
        readonly CancellationToken token;
        int work = 1_000_000;
        long chars = 16 * 1024 * 1024;

        internal MediaChooser(PdfDocument document, int index, PdfMediaEnvironment settings, CancellationToken token)
        {
            settings.Validate();
            (this.document, this.index, file, env, this.token) = (document, index, document.file, settings, token);
            owner = document.MediaOwner(index);
            media = document.Media[index];
        }

        void Charge(int count = 1)
        {
            token.ThrowIfCancellationRequested();
            if ((work -= count) < 0) throw new InvalidDataException("Media evaluation limit.");
        }
        object? Value(Dict? d, string key) => file.Resolve(d?.Get(key));
        string Name(Dict? d, string key) => file.Name(d?.Get(key));
        string Text(object? raw)
        {
            Charge();
            var value = file.Text(raw);
            if ((chars -= value.Length) < 0) throw new InvalidDataException("Media text limit.");
            return value;
        }
        Dict? Dictionary(Dict? d, string key) => Value(d, key) switch
        {
            Dict { Stream:null } child => child, null => null,
            _ => throw new Nonviable("Invalid media dictionary " + key)
        };
        object?[] Items(object? value)
        {
            if (value is not object?[] list) throw new Nonviable("Invalid media array.");
            Charge(list.Length);
            return list;
        }
        bool Integer(object? value, int lo = 0, int hi = int.MaxValue) =>
            file.IntegerValue(value,lo) && (double)value! <= hi;

        // A key may be required in either dictionary. A mandatory entry
        // overrides the corresponding optional entry, even when unsupported.
        sealed class Options(MediaChooser chooser, Dict? mandatory, Dict? preferred)
        {
            internal static Options Read(MediaChooser chooser, Dict? obj, params string[] allowed)
            {
                var o = new Options(chooser, chooser.Dictionary(obj, "MH"), chooser.Dictionary(obj, "BE"));
                o.Check(allowed);
                return o;
            }
            void Check(string[] allowed)
            {
                if (mandatory == null) return;
                foreach (var key in mandatory.Keys)
                {
                    chooser.Charge();
                    if (!allowed.Contains(key) && chooser.Value(mandatory,key) != null)
                        throw new Nonviable("Unknown mandatory media option.");
                }
            }
            internal object? Get(string key) => chooser.Value(mandatory,key) ?? chooser.Value(preferred,key);
            internal bool Must(string key) => chooser.Value(mandatory,key) != null;
            internal T Choice<T>(string key, T fallback, Func<object,T> read)
            {
                var raw = Get(key);
                if (raw == null) return fallback;
                try { return read(raw); }
                catch (Nonviable) when (!Must(key)) { return fallback; }
            }
            internal int Number(string key, int fallback, int hi = int.MaxValue) => Choice(key,fallback,
                v => chooser.Integer(v,0,hi) ? (int)(double)v : throw new Nonviable("Invalid media integer " + key));
            internal bool Flag(string key, bool fallback = false) => Choice(key,fallback,
                v => v is bool b ? b : throw new Nonviable("Invalid media flag " + key));
            internal Options Nested(string key, params string[] allowed)
            {
                var options = new Options(chooser, chooser.Dictionary(mandatory, key),
                    chooser.Value(preferred,key) as Dict);
                options.Check(allowed);
                return options;
            }
            internal IEnumerable<string> Keys()
            {
                if (mandatory != null)
                    foreach (var key in mandatory.Keys)
                        if (Must(key)) yield return key;
                if (preferred != null)
                    foreach (var key in preferred.Keys)
                        if (!Must(key) && Get(key) != null) yield return key;
            }
        }

        string? LocalText(object? raw)
        {
            if (file.Resolve(raw) is not object?[] values) return null;
            Charge(values.Length);
            string? prefix = null, fallback = null;
            for (int i = 0; i + 1 < values.Length; i += 2)
            {
                if (file.Resolve(values[i]) is not byte[] name || file.Resolve(values[i+1]) is not byte[] value) continue;
                string tag = Text(name);
                if (tag.Length == 0) fallback ??= Text(value);
                else if (!PdfLanguage.Valid(tag)) continue;
                else if (tag.Equals(env.Language, StringComparison.OrdinalIgnoreCase)) return Text(value);
                else if (env.Language.Length > 0 && tag.StartsWith(env.Language + "-", StringComparison.OrdinalIgnoreCase))
                    prefix ??= Text(value);
            }
            return prefix ?? fallback;
        }

        bool Criteria(Dict rendition)
        {
            var criteria = Options.Read(this, rendition, "C").Nested("C","Type","A","C","O","S","R","D","Z","V","P","L");
            foreach (var key in criteria.Keys())
            {
                Charge();
                var value = criteria.Get(key);
                bool mandatory = criteria.Must(key);
                bool accept = key switch
                {
                    "Type" => value is "MediaCriteria",
                    "A" => value is bool audio && audio == env.AudioDescriptions,
                    "C" => value is bool captions && captions == env.Captions,
                    "O" => value is bool overdubs && overdubs == env.Overdubs,
                    "S" => value is bool subtitles && subtitles == env.Subtitles,
                    "R" => file.IsInteger(value) && (double)value! <= env.Bandwidth,
                    "D" or "Z" => ScreenCriterion(value, key == "D"),
                    "P" => PdfLanguageVersion(Items(value)),
                    "L" => Any(Items(value), Language),
                    "V" => Any(Items(value), v => Match(v as Dict,env.Viewer,out bool known) && known),
                    _ => !mandatory
                };
                if (!accept) return false;
            }
            return true;
        }

        bool Any(object?[] values, Func<object?,bool> match) =>
            values.Length == 0 || values.Any(value => match(file.Resolve(value)));

        bool Language(object? raw)
        {
            string tag = Text(raw);
            if (!PdfLanguage.Valid(tag)) return false;
            return tag.Equals(env.Language, StringComparison.OrdinalIgnoreCase) ||
                !env.Language.Contains('-') && tag.StartsWith(env.Language + "-", StringComparison.OrdinalIgnoreCase);
        }

        bool ScreenCriterion(object? raw, bool depth)
        {
            if (raw is not Dict { Stream:null } criterion ||
                Value(criterion,"Type") is { } t && t as string != (depth ? "MinBitDepth" : "MinScreenSize"))
                return false;
            var monitor = Value(criterion, "M") ?? 0d;
            if (!Integer(monitor,0,6) || env.SelectMonitor((int)(double)monitor) is not int id) return false;
            var device = env.Monitors[id];
            object? value = Value(criterion, "V");
            if (depth) return Integer(value,file.Version == "2.0" ? 1 : 0) && device.Depth >= (double)value!;
            return value is object?[] pair && pair is [var w, var h] && Integer(file.Resolve(w)) && Integer(file.Resolve(h)) &&
                device.Bounds.Width >= file.Num(w) && device.Bounds.Height >= file.Num(h);
        }

        bool PdfLanguageVersion(object?[] versions)
        {
            static int Parse(string name) =>
                name is [>= '1' and <= '9', '.', >= '0' and <= '9'] ? (name[0]-'0')*10 + name[2]-'0' : -1;
            if (versions.Length == 0) return true;
            int lo = Parse(file.Name(versions[0])), current = Parse(env.Version);
            return versions.Length <= 2 && lo >= 0 && current >= lo &&
                (versions.Length == 1 || current <= Parse(file.Name(versions[1])));
        }

        bool Match(Dict? identifier, PdfMediaSoftware installed, out bool complete)
        {
            Charge();
            complete = false;
            if (Value(identifier,"U") is not byte[] name) return false;
            if ((chars -= name.Length) < 0) throw new InvalidDataException("Media software identifier size limit.");
            string? decoded = SoftwareName(name,file.Version=="2.0");
            if (decoded == null) return false;
            // Classify the dictionary independently of the installed name.
            // A partially unrecognised MU entry moves to NU for *all*
            // candidates, even when it names another program.
            bool matches = decoded == installed.Name;
            bool known = Value(identifier,"Type") is null or "SoftwareIdentifier";
            object li = Value(identifier,"LI") ?? true, hi = Value(identifier,"HI") ?? true;
            if (file.MediaVersion(Value(identifier,"L"),true,Charge,out var first) &&
                file.MediaVersion(Value(identifier,"H"),false,Charge,out var last) &&
                li is bool includeFirst && hi is bool includeLast &&
                PdfFile.CompareMediaVersions(first,last) <= 0)
            {
                if (matches)
                {
                    Charge(installed.Version.Count);
                    var current = installed.Version.Select(x=>new System.Numerics.BigInteger(x)).ToArray();
                    int lower = PdfFile.CompareMediaVersions(current,first);
                    int upper = PdfFile.CompareMediaVersions(current,last);
                    matches = (lower > 0 || lower == 0 && includeFirst) && (upper < 0 || upper == 0 && includeLast);
                }
            }
            else known = false;
            if (Value(identifier,"OS") is { } systems)
            {
                if (systems is not object?[] os) known = false;
                else if (os.Length != 0)
                {
                    Charge(os.Length);
                    var names = new HashSet<string>(StringComparer.Ordinal);
                    bool valid = true;
                    foreach (var raw in os)
                    {
                        if (file.Resolve(raw) is not byte[] bytes) { valid = false; continue; }
                        if ((chars -= bytes.Length) < 0)
                            throw new InvalidDataException("Media software identifier size limit.");
                        if (!names.Add(Encoding.Latin1.GetString(bytes))) valid = false;
                    }
                    if (valid) matches &= names.Contains(installed.OperatingSystem);
                    else known = false;
                }
            }
            foreach (var key in identifier!.Keys)
            {
                Charge();
                if (key is not ("Type" or "U" or "L" or "LI" or "H" or "HI" or "OS") &&
                    Value(identifier,key) != null) known = false;
            }
            complete = known;
            return matches;
        }

        readonly record struct Filter(bool Veto, bool Required, bool Match, bool Allowed);
        Filter Players(Dict? list, PdfMediaSoftware installed)
        {
            bool veto = false, required = false, match = false, allowed = false;
            foreach (string key in new[] {"NU","MU","A"})
            {
                if (Value(list,key) is not { } raw) continue;
                foreach (var item in Items(raw))
                {
                    var entry = file.Dictionary(item);
                    var pid = Dictionary(entry, "PID");
                    if (pid == null) throw new Nonviable("Missing player identifier.");
                    bool identifies = Match(pid, installed, out bool complete);
                    bool usable = complete && Value(entry,"Type") is null or "MediaPlayerInfo";
                    if (Value(entry,"MH") is { } mandatory)
                    {
                        if (mandatory is not Dict { Stream:null } options) usable = false;
                        else foreach (string field in options.Keys)
                        {
                            Charge();
                            if (Value(options,field) != null) usable = false;
                        }
                    }
                    if (identifies && (!usable || key == "NU")) veto = true;
                    // Player restrictions use the intersection of MU sets
                    // and the union of exclusions across both dictionaries.
                    if (key == "MU" && usable)
                    {
                        required = true;
                        if (identifies) match = true;
                    }
                    else if (key == "A" && usable && identifies) allowed = true;
                }
            }
            return new(veto,required,match,allowed);
        }

        PdfMediaPlayer Player(Dict? clip, Dict? parameters, string type, bool temporary, bool baseRequired,
            bool noInput, double minimum, bool form)
        {
            var a = Dictionary(clip, "PL");
            var b = Dictionary(parameters, "PL");
            // The PDF processor is the implicit player for a form. Both
            // sets of player restrictions still apply to that player.
            IReadOnlyList<PdfMediaPlayer> players = form ? [new(env.Viewer,["application/pdf"])] : env.Players;
            foreach (var candidate in players)
            {
                Charge();
                if (noInput && !candidate.CanPlayWithoutInput || candidate.RequiresTemporaryFile && !temporary ||
                    baseRequired && !candidate.SupportsBaseUrl || candidate.MaxVolume < minimum || !candidate.Accepts(type))
                    continue;
                var first = Players(a, candidate.Software);
                var second = Players(b, candidate.Software);
                if (first.Veto || second.Veto || first.Required && !first.Match || second.Required && !second.Match) continue;
                if (!first.Required && !second.Required && type.Length == 0 && !first.Allowed && !second.Allowed) continue;
                return candidate;
            }
            throw new Nonviable("No permitted local media player.");
        }
    }
}
