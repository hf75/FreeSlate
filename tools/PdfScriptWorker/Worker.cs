using System.Text.Json;
using Acornima;
using Acornima.Ast;
using FreeSlate.Pdf.Scripting;
using Jint;

namespace PdfScriptWorker;

static class Worker
{
    // Do not touch stdin or initialize the evaluator until the OS checks pass.
    // The parent also checks the suspended process before resuming the thread.
    static int Main()
    {
        if (!OperatingSystem.IsWindows()) return 77;
        try { ScriptBoundary.VerifyWorker(); }
        catch (System.ComponentModel.Win32Exception error)
        {
            return error.Message switch
            {
                "Verify extensions" => 78,
                "Verify image policy" => 79,
                "Verify child policy" => 80,
                "QueryInformationJobObject(Limits)" => 81,
                "QueryInformationJobObject(UI)" => 82,
                _ => 83
            };
        }
        catch (UnauthorizedAccessException error) when (error.Message.StartsWith("Missing process")) { return 84; }
        catch (UnauthorizedAccessException error) when (error.Message.StartsWith("The PDF worker job")) { return 85; }
        catch { return 77; }
        try
        {
            using var input = Console.OpenStandardInput();
            using var output = Console.OpenStandardOutput();
            using var engine = new Engine(options =>
            {
                options.Strict().DisableStringCompilation().LimitRecursion(32)
                    .MaxStatements(100_000).LimitMemory(16 * 1024 * 1024)
                    .TimeoutInterval(TimeSpan.FromMilliseconds(750));
                options.Interop.Enabled = false;
                options.Interop.AllowGetType = false;
                options.Interop.AllowSystemReflection = false;
                options.Interop.AllowWrite = false;
                options.Interop.AllowOperatorOverloading = false;
                options.Modules.RegisterRequire = false;
                options.Constraints.MaxExecutionStackCount = 128;
                options.Constraints.MaxArraySize = 65536;
                options.Constraints.RegexTimeout = TimeSpan.FromMilliseconds(100);
                options.Constraints.PromiseTimeout = TimeSpan.FromMilliseconds(100);
                options.Json.MaxParseDepth = 32;
            });
            engine.Execute(Bridge);
            ScriptWire.Send(output, ScriptWire.Serialize(new { ready = ScriptWire.Version }, ScriptWire.OutputLimit));
            var context = new Context(engine);
            for (int i = 0; i < ScriptWire.Calls; i++)
            {
                using var request = ScriptWire.Receive(input, ScriptWire.InputLimit);
                var value = context.Handle(request.RootElement);
                ScriptWire.Send(output, ScriptWire.Serialize(new { ok = true, value }, ScriptWire.OutputLimit));
            }
            return 0;
        }
        catch { return 65; } // Never echo script source, exception text or stack traces to the host.
    }

    sealed class Context(Engine engine)
    {
        string? kind;
        int remaining = ScriptWire.ProgramLimit;

        internal JsonElement Handle(JsonElement message)
        {
            string operation = message.GetProperty("operation").GetString() ?? throw new InvalidDataException();
            // The input is a JS string primitive. All objects are constructed by
            // the isolated JS realm. No CLR object, delegate or module crosses.
            engine.SetValue("__input", message.GetProperty("data").GetRawText());
            string expression;
            if (kind == null || kind == operation && kind is "fdf" or "document" or "xfa")
            {
                kind = operation;
                var programs = message.GetProperty("programs");
                if (programs.GetArrayLength() is < 1 or > 32 ||
                    operation != "rich" && programs.GetArrayLength() != 1)
                    throw new InvalidDataException();
                switch (operation)
                {
                    case "action":
                    case "fdf":
                    case "document":
                    case "slides":
                        engine.Execute("__pdf.event()");
                        expression = "__pdf.action()";
                        break;
                    case "xfa":
                        engine.Execute("__pdf.xfa()");
                        expression = "__pdf.xfaResult()";
                        break;
                    case "artwork":
                        engine.Execute("__pdf.artwork()");
                        expression = "__pdf.initial()";
                        break;
                    case "rich":
                        engine.Execute("__pdf.rich()");
                        expression = "__pdf.complete()";
                        break;
                    default: throw new InvalidDataException();
                }
                foreach (var script in programs.EnumerateArray())
                {
                    var text = script.GetString() ?? throw new InvalidDataException();
                    if ((remaining -= ScriptWire.Utf8.GetByteCount(text)) < 0) throw new InvalidDataException();
                    Validate(text);
                    if (operation == "xfa")
                    {
                        var value = engine.Evaluate(text);
                        if (!(value.IsUndefined() || value.IsNull() || value.IsBoolean() || value.IsString() ||
                              value.IsNumber() && double.IsFinite(value.AsNumber())))
                            throw new InvalidDataException();
                        engine.SetValue("__completion", value);
                    }
                    else engine.Execute(text);
                }
            }
            else expression = (kind, operation) switch
            {
                ("artwork", "frame") => "__pdf.frame()",
                ("rich", "load") => "__pdf.load()",
                ("rich", "save") => "__pdf.save()",
                ("rich", "command") => "__pdf.command()",
                _ => throw new InvalidDataException()
            };
            var json = engine.Evaluate(expression).AsString();
            if (json.Length > ScriptWire.OutputLimit) throw new InvalidDataException();
            using var result = JsonDocument.Parse(json,
                new JsonDocumentOptions { MaxDepth = 8, AllowDuplicateProperties = false });
            return result.RootElement.Clone();
        }

        static void Validate(string text)
        {
            // Script grammar excludes module declarations. Reject a dynamic
            // import at parse time as well, including inside a dormant function.
            var script = new Parser().ParseScript(text);
            var stack = new Stack<Node>();
            stack.Push(script);
            while (stack.TryPop(out var node))
            {
                if (node is ImportExpression) throw new InvalidDataException();
                foreach (var child in node.ChildNodes) stack.Push(child);
            }
        }
    }

    // Only the small JSON surface below is available. The host validates every
    // reply independently, including replies from a compromised interpreter.
    const string Bridge = """
        const __pdf = (() => {
          const encode = JSON.stringify, decode = JSON.parse, global = globalThis;
          const state = Object.create(null), reserved = Object.create(null);
          for (const key of Object.getOwnPropertyNames(global)) reserved[key] = true;
          const descriptor = Object.getOwnPropertyDescriptor, apply = Reflect.apply;
          return Object.freeze({
            event() {
              const input = decode(__input);
              global.event = input.event;
              global.presentations = input.presentations;
            },
            action() { return encode({accepted: global.event.rc, value: global.event.value}); },
            xfa() {
              const input = decode(__input);
              global.rawValue = input.rawValue;
              global.presence = input.presence;
              global.instanceIndex = input.instance;
            },
            xfaResult() {
              const input = decode(__input);
              if (input.activity === "validate" || input.activity === "breakBefore" || input.activity === "breakAfter")
                return encode({decision: __completion});
              const current = input.activity === "calculate" && __completion !== undefined ?
                __completion : global.rawValue;
              return encode({value:current, presence:global.presence});
            },
            artwork() {
              global.artwork = decode(__input);
              global.nodes = [];
            },
            initial() { return encode({animated: typeof onFrame === "function", nodes: global.nodes}); },
            frame() {
              global.nodes = [];
              const updates = onFrame(decode(__input));
              return encode(updates === undefined ? global.nodes : updates);
            },
            rich() { global.richMedia = decode(__input); },
            complete() { return "true"; },
            command() {
              const {name, args} = decode(__input);
              if (reserved[name]) return "false";
              const fn = descriptor(global, name)?.value;
              if (typeof fn !== "function") return "false";
              return apply(fn, global, args) === false ? "false" : "true";
            },
            load() {
              const item = decode(__input);
              state[item.index] = item;
              if (typeof onLoadState === "function") onLoadState(item);
              return "true";
            },
            save() {
              const index = decode(__input);
              const item = state[index] ?? null;
              const update = typeof onSaveState === "function" ? onSaveState(index, item) : item;
              return encode(update ?? null);
            }
          });
        })();
        """;
}
