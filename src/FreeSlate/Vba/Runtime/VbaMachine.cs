using FreeSlate.Fonts;
using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Library;
using FreeSlate.Vba.Syntax;
using FreeSlate.Xlsx;

namespace FreeSlate.Vba;

/// <summary>
/// Runs the programs of a project:
/// <code>
/// var project = new VbaProject();
/// project.Add(VbaModuleKind.Standard, "Module1", "Function Twice(x)\r\n Twice = x * 2\r\nEnd Function");
/// var machine = new VbaMachine(project);
/// double four = machine.Run("Twice", 2);
/// </code>
/// <para>
/// A program sees what its project holds, the language's own library and the libraries <see cref="Add"/> gives it. It does nothing outside of
/// them: files, messages and other programs it reaches only through the <see cref="IVbaHost"/>, which refuses unless it says otherwise.
/// </para>
/// <para>
/// Where the host answers later (a message box in a browser), <see cref="RunAsync"/> waits for it without holding a thread;
/// <see cref="Run"/> is for hosts that answer at once. A machine works for one caller at a time, but <see cref="Stop"/> may come from any thread.
/// Variables of modules keep their values from run to run, until the program says End or <see cref="Reset"/> is called; then the text of
/// the modules is read again.
/// </para>
/// </summary>
public sealed partial class VbaMachine
{
    readonly List<(VbaLibrary Library, VbaObject? Globals)> libraries = [];
    readonly Dictionary<string, Attached> attached = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<object, ProgramModule> documents = [];
    readonly List<Execution> active = [];
    Program? program;

    sealed record Attached(VbaType Type, VbaObject? Document, Func<VbaMachine, VbaObject>? Create)
    {
        /// <summary>For a dialog the controls its type knows.</summary>
        public string Controls { get; init; } = "";
    }

    /// <summary>A machine for a project.</summary>
    /// <param name="project">The project; its text is read when the first program runs.</param>
    /// <param name="host">What programs may do outside of the project; nothing where none is given.</param>
    /// <param name="culture">The language and country by which numbers and dates become texts and are read; English (United States) where none is given.</param>
    public VbaMachine(VbaProject project, IVbaHost? host = null, Culture? culture = null)
    {
        ArgumentNullException.ThrowIfNull(project);
        (Project, Host, Culture) = (project, host ?? VbaNoHost.Instance, culture ?? Culture.EnUS);
        Region = VbaRegion.Of(Culture, () => Host.Now);
        Error = new ErrObject(this);
        Files = new OpenFiles(this);
        libraries.Add((VbaStandard.Library, null));
    }

    public VbaProject Project { get; }

    public IVbaHost Host { get; }

    public Culture Culture { get; }

    /// <summary>Where the fonts of its dialogs are: the computer's (<see cref="FontLocator.Default"/>), a workbook's (<see cref="Workbook.Fonts"/>) or a program's own.</summary>
    public FontLocator Fonts
    {
        get => Faces.Locator;
        set => Faces = BookFonts.Of(value ?? throw new ArgumentNullException(nameof(value)));
    }

    internal BookFonts Faces { get; private set; } = BookFonts.Default;

    internal VbaRegion Region { get; }

    /// <summary>What Err shows.</summary>
    internal ErrObject Error { get; }

    /// <summary>The files programs have opened by their numbers.</summary>
    internal OpenFiles Files { get; }

    /// <summary>The numbers Rnd gives.</summary>
    internal RandomNumbers Random { get; } = new();

    // ---- What programs see

    /// <summary>
    /// Gives programs a library: its types, functions, constants, and the members of a global object, which are called without naming it
    /// (<see cref="VbaLibrary.Globals"/>). A name two libraries have means that of the one added first; the language's own goes before all.
    /// </summary>
    public void Add(VbaLibrary library, VbaObject? globals = null)
    {
        ArgumentNullException.ThrowIfNull(library);
        // Its types belong to it from now on: an object that is asked for a member before would know only those somebody described.
        library.Describe();
        libraries.Add((library, globals));
        program = null;
    }

    /// <summary>The libraries, in the order names are looked up in.</summary>
    public IReadOnlyList<VbaLibrary> Libraries => program?.Libraries ?? Gather();

    /// <summary>The libraries given, those the project refers to, that of the pictures and fonts, which every project has, and that of the dialogs where it has some.</summary>
    List<VbaLibrary> Gather()
    {
        var all = libraries.ConvertAll(l => l.Library);
        foreach (var reference in Project.References)
        {
            if (VbaStandard.FindReferenced(reference.Name) is { } known && !all.Exists(l => l.Name.Equals(known.Name, StringComparison.OrdinalIgnoreCase)))
                all.Add(known);
        }
        if (!all.Exists(l => l.Name.Equals("stdole", StringComparison.OrdinalIgnoreCase)))
            all.Add(StandardOle.Library);
        AddForms(all);
        return all;
    }

    /// <summary>
    /// Says which object a document's module belongs to: "Me" is the object, its members are called without naming it, and its events call
    /// the module's procedures (Worksheet_Change).
    /// </summary>
    public void Attach(string module, VbaObject document)
    {
        ArgumentNullException.ThrowIfNull(document);
        attached[module] = new Attached(document.Type, document, null);
        program = null;
    }

    /// <summary>The same with a type that has more members than the object's own: the controls that stand on a sheet.</summary>
    internal void Attach(string module, VbaObject document, VbaType type)
    {
        attached[module] = new Attached(type, document, null);
        program = null;
    }

    /// <summary>
    /// Says what stands behind a form's module: the type with the form's members and its controls, and how such an object is made for each
    /// form a program opens.
    /// </summary>
    public void Attach(string module, VbaType type, Func<VbaMachine, VbaObject> create)
    {
        ArgumentNullException.ThrowIfNull(type);
        ArgumentNullException.ThrowIfNull(create);
        attached[module] = new Attached(type, null, create);
        program = null;
    }

    internal Program Program
    {
        get
        {
            if (program != null)
                return program;
            var made = Make();
            documents.Clear();
            foreach (var module in made.Modules)
            {
                if (module.Host != null)
                    documents[module.Host.Identity] = module;
            }
            handled = null;
            return program = made;
        }
    }

    /// <summary>Makes a program of the project as its text is now: the one that will run, or one an editor looks at.</summary>
    internal Program Make(Func<VbaModule, ModuleSyntax>? read = null)
    {
        var made = new Program(Project, Gather(), read);
        foreach (var (name, what) in attached)
        {
            if (made.Find(name) is { } module)
                (module.BaseType, module.Host, module.CreateBase) = (what.Type, what.Document, what.Create);
        }
        made.Bind();
        return made;
    }

    internal bool Counts => program!.Counts;

    /// <summary>
    /// What is wrong with the project: everything Office would refuse when it compiles it, in all modules. Procedures without errors run all the same,
    /// as they do in Office, which compiles a procedure when it is first called.
    /// </summary>
    public IReadOnlyList<VbaCompileError> Compile()
    {
        foreach (var module in Program.Modules)
        {
            ProcedureCompiler.Compile(module);
            Arm(module);
        }
        return [.. Program.Modules.SelectMany(m => m.AllErrors)];
    }

    /// <summary>A procedure is called: errors in it, or in the declarations of its module, end the run whatever handlers there are.</summary>
    internal void Compile(Procedure procedure)
    {
        Check(procedure.Module);
        if (!procedure.IsCompiled)
        {
            ProcedureCompiler.Compile(procedure);
            Arm(procedure);
        }
        if (procedure.Errors.Count == 0)
        {
            foreach (var other in procedure.Uses.Keys)
                Check(other);
            return;
        }
        // What is wrong with the classes and modules it names is found where it names them first.
        var syntax = procedure.Module.Syntax;
        var errors = VbaCompileError.InOrder(procedure.Errors, syntax);
        var first = errors[0].Order(syntax);
        foreach (var (other, at) in procedure.Uses.OrderBy(u => u.Value))
        {
            if ((syntax.LineEndOf(at), true, at).CompareTo(first) < 0)
                Check(other);
        }
        throw new VbaCompileException(errors);
    }

    /// <summary>What procedures of a class keep between their calls (Static) belongs to each object from its beginning: the procedures that do are compiled, so that its types are known.</summary>
    internal void PrepareStatics(ProgramModule type)
    {
        if (type.KnowsStatics)
            return;
        type.KnowsStatics = true;
        foreach (var procedure in type.Procedures)
        {
            if (procedure.IsCompiled || !type.Variables.Exists(v => v.StaticIn == procedure))
                continue;
            ProcedureCompiler.Compile(procedure);
            Arm(procedure);
        }
    }

    /// <summary>The declarations of a module and of those it names are in order.</summary>
    internal static void Check(ProgramModule module) => Check(module, []);

    static void Check(ProgramModule module, HashSet<ProgramModule> seen)
    {
        if (!seen.Add(module))
            return;
        ProcedureCompiler.Check(module);
        if (module.Errors.Count > 0)
            throw new VbaCompileException(VbaCompileError.InOrder(module.Errors, module.Syntax));
        foreach (var other in module.Uses.Keys)
            Check(other, seen);
    }

    /// <summary>
    /// Begins anew: variables are empty, files closed, objects forgotten without Class_Terminate, and the text of the modules is read again.
    /// </summary>
    /// <exception cref="InvalidOperationException">A program runs.</exception>
    public void Reset()
    {
        if (active.Count > 0)
            throw new InvalidOperationException("A program is running: stop it first.");
        Forget();
        program = null;
    }

    void Forget()
    {
        if (program != null)
        {
            foreach (var module in program.Modules)
                module.Reset();
        }
        Loose.Clear();
        listeners.Clear();
        forms.Clear();
        dialogs?.Forget();
        Files.CloseAll();
        Error.Clear();
    }

    /// <summary>The object whose members a library calls without a name.</summary>
    internal VbaObject GlobalOf(VbaLibrary library)
    {
        foreach (var (known, globals) in libraries)
        {
            if (known == library && globals != null)
                return globals;
        }
        throw VbaErrors.Raise(VbaErrors.ObjectNotSet);
    }

    /// <summary>What reads a name in brackets that stands alone ([A1]): the first global object that can.</summary>
    internal VbaObject? Evaluator => libraries.Find(l => l.Globals?.Type.Evaluate != null).Globals;

    /// <summary>
    /// The project got a document's module while its program is there, as when a macro copies a sheet that has one: the module joins the program, whose variables
    /// keep what they hold. A machine that has not begun yet reads it with the others.
    /// </summary>
    /// <param name="module">The name of the module.</param>
    /// <param name="document">The object it belongs to.</param>
    internal void Join(string module, VbaObject document)
    {
        attached[module] = new Attached(document.Type, document, null);
        if (program == null || Project[module] is not { } source)
            return;
        var joined = program.Find(module) ?? program.Join(source, document);
        documents[document.Identity] = joined;
        handled = null;
    }

    internal ProgramModule? DocumentOf(VbaObject target) => documents.Count == 0 ? null : documents.GetValueOrDefault(target.Identity);

    /// <summary>CreateObject: the host's object of a class, one of the libraries that come with the machine, or one of a library it was given.</summary>
    internal VbaObject CreateObject(string className, string server = "")
    {
        if (Host.CreateObject(className, server) is { } made)
            return made;
        if (VbaStandard.Create(className, this) is { } known)
            return known;
        var dot = className.IndexOf('.');
        // The classes of VBA itself are made by New alone (measured: CreateObject("VBA.Collection") is error 429).
        if (dot > 0 && Program.FindLibrary(className[..dot]) is { } library && library != VbaStandard.Library && library.FindType(className[(dot + 1)..]) is VbaType type)
        {
            type.Describe();
            if (type.create != null)
                return type.create(this);
        }
        throw VbaErrors.Raise(VbaErrors.CannotCreate);
    }

    // ---- Running

    /// <summary>The run whose instructions are carried out now.</summary>
    internal Execution? Running { get; set; }

    /// <summary>How many runs stand in each other on the stack of .NET.</summary>
    internal int Nested { get; set; }

    /// <summary>Whether a program runs, or waits for the host.</summary>
    public bool IsRunning => active.Count > 0;

    /// <summary>
    /// Runs a procedure and gives what it gives (Empty for a Sub).
    /// </summary>
    /// <param name="procedure">Its name, alone or behind its module's: "Module1.Update".</param>
    /// <param name="arguments">
    /// The arguments in order, converted as in a call without declared types. What the procedure does to those it takes ByRef stands in the array
    /// afterwards.
    /// </param>
    /// <exception cref="VbaException">An error of the program nobody handled; error 35: there is no such procedure.</exception>
    /// <exception cref="VbaCompileException">Its module has mistakes.</exception>
    /// <exception cref="OperationCanceledException"><see cref="Stop"/> was called, or the program took more steps than <see cref="StepLimit"/>.</exception>
    /// <exception cref="InvalidOperationException">The host answers later: call <see cref="RunAsync"/>.</exception>
    public VbaValue Run(string procedure, params VbaValue[] arguments)
    {
        ArgumentNullException.ThrowIfNull(arguments);
        return Finish(BeginWith(FindProcedure(procedure), null, arguments));
    }

    /// <summary>
    /// Runs a procedure and gives what it gives, waiting where the host answers later. Every now and then it gives way, so that a program with one
    /// thread, as in a browser, goes on working.
    /// </summary>
    /// <inheritdoc cref="Run"/>
    public async ValueTask<VbaValue> RunAsync(string procedure, VbaValue[]? arguments = null, CancellationToken cancellation = default)
    {
        using var registration = cancellation.CanBeCanceled ? cancellation.Register(Stop) : default;
        return await FinishAsync(BeginWith(FindProcedure(procedure), null, arguments ?? []));
    }

    /// <summary>
    /// Calls a member of an object by name, whether it is the host's or of a class of the program: what CallByName does.
    /// </summary>
    /// <param name="target">The object.</param>
    /// <param name="member">The member's name.</param>
    /// <param name="kinds">What is wanted: to call it, to read it, or to set it, with the value as the last argument.</param>
    /// <param name="arguments">The arguments in order.</param>
    public ValueTask<VbaValue> CallAsync(VbaObject target, string member, VbaMemberKinds kinds, params VbaValue[] arguments)
    {
        ArgumentNullException.ThrowIfNull(target);
        if (target is VbaInstance made)
        {
            if (made.Class.Names.TryGetValue(member, out var symbol) && symbol.Access == Access.Public && symbol is VariableSymbol or ProcedureGroup)
                return CallOwn(made, made.Class, symbol, kinds, arguments);
            target = made.Base ?? throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        }
        else if (DocumentOf(target) is { } document && document.Names.TryGetValue(member, out var own) && own.Access == Access.Public && own is VariableSymbol or ProcedureGroup)
            return CallOwn(null, document, own, kinds, arguments);
        var found = target.Type.Need(member, kinds);
        var hasValue = (kinds & (VbaMemberKinds.Let | VbaMemberKinds.Set)) != 0;
        var call = (kinds == VbaMemberKinds.Get && found.IsOnlyMethod ? null : found.Find(kinds)) ?? throw VbaErrors.Raise(hasValue ? VbaErrors.CannotSetProperty : VbaErrors.NoSuchMember);
        var arranged = found.Arrange(hasValue && arguments.Length > 0 ? arguments.AsSpan(0, arguments.Length - 1) : arguments, hasValue ? 1 : 0);
        if (hasValue && arguments.Length > 0)
        {
            // Null is no number and no text for a member called by its name: error 13, not 94 (measured).
            var type = found.Result;
            var value = arguments[^1];
            arranged[^1] = type.IsVariant || type.IsObject || type.IsArray || type.IsRecord || value.IsObject ? value
                : value.IsNull ? throw VbaErrors.Mismatch() : Region.Convert(value, type.Kind);
        }
        var given = new VbaArguments(this, arranged, 0, arranged.Length);
        if (Guard is { } guard && !guard.Allows(found, kinds, given))
            return default;
        try
        {
            target.Reach(found);
            return call.Invoke(target, given, out var result, out var waiting) ? new(result) : waiting;
        }
        catch (VbaException e) when (LateErrors.IsOther(e, target))
        {
            throw LateErrors.Of(e);
        }
    }

    async ValueTask<VbaValue> CallOwn(VbaInstance? made, ProgramModule module, Symbol symbol, VbaMemberKinds kinds, VbaValue[] arguments)
    {
        Check(module);
        var hasValue = (kinds & (VbaMemberKinds.Let | VbaMemberKinds.Set)) != 0;
        if (symbol is VariableSymbol variable)
        {
            var values = made?.Fields ?? module.Values;
            if (!hasValue)
                return values[variable.Index];
            if (arguments.Length != 1)
                throw VbaErrors.Raise(VbaErrors.WrongArgumentCount);
            var value = variable.Type.IsVariant || variable.Type.IsObject && arguments[0].IsObject ? arguments[0] : Region.Convert(arguments[0], variable.Type.Kind);
            if (Counts)
                Replace(ref values[variable.Index], value);
            else
                values[variable.Index] = value;
            return default;
        }
        var group = (ProcedureGroup)symbol;
        var procedure = (kinds & VbaMemberKinds.Set) != 0 ? group.Set : (kinds & VbaMemberKinds.Let) != 0 ? group.Let : ((kinds & VbaMemberKinds.Method) != 0 ? group.Call : null) ?? ((kinds & VbaMemberKinds.Get) != 0 ? group.Get : null);
        return await FinishAsync(Begin(procedure ?? throw VbaErrors.Raise(VbaErrors.WrongArgumentCount), made, arguments, hasValue ? 1 : 0));
    }

    /// <summary>Makes an object of a class of the program, or of a form, as New does.</summary>
    /// <param name="module">The name of the class module.</param>
    public async ValueTask<VbaObject> CreateAsync(string module)
    {
        if (Program.Find(module) is not { IsClass: true } type)
            throw VbaErrors.Raise(VbaErrors.CannotCreate);
        Check(type);
        var made = Make(type);
        // The caller holds it: it lives until the machine does not.
        made.references++;
        if (type.Initialize != null)
            await FinishAsync(Begin(type.Initialize, made, []));
        return made;
    }

    internal VbaInstance Make(ProgramModule type)
    {
        var made = new VbaInstance(type, this);
        if (type.CreateBase != null)
        {
            made.Base = type.CreateBase(this);
            forms[made.Base.Identity] = made;
        }
        return made;
    }

    /// <summary>The procedure a name means, a public one of a standard module first.</summary>
    Procedure FindProcedure(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        var dot = name.LastIndexOf('.');
        var last = name[(dot + 1)..];
        if (dot >= 0)
        {
            var owner = name[..dot];
            var before = owner.LastIndexOf('.');
            var module = Program.Find(owner[(before + 1)..]);
            return module is { IsClass: false } && (before < 0 || owner[..before].Equals(Project.Name, StringComparison.OrdinalIgnoreCase)) && In(module) is { } found ? found : throw VbaErrors.Raise(VbaErrors.NotDefined);
        }
        Procedure? hidden = null;
        foreach (var module in Program.Modules)
        {
            if (!module.IsStandard || In(module) is not { } found)
                continue;
            if (found.Access == Access.Public)
                return found;
            hidden ??= found;
        }
        return hidden ?? throw VbaErrors.Raise(VbaErrors.NotDefined);

        Procedure? In(ProgramModule module) => module.Names.GetValueOrDefault(last) is ProcedureGroup group ? group.Call ?? group.Get : null;
    }

    /// <summary>Whether the project has a procedure of the name, one <see cref="Run"/> would run.</summary>
    public bool HasProcedure(string procedure)
    {
        try
        {
            FindProcedure(procedure);
            return true;
        }
        catch (VbaException)
        {
            return false;
        }
    }

    Execution Begin(Procedure procedure, VbaInstance? me, ReadOnlySpan<VbaValue> arguments, int values = 0)
    {
        if (active.Count == 0)
        {
            steps = 0;
            stopping = false;
            Error.Clear();
            Error.Line = 0;
        }
        Compile(procedure);
        var run = new Execution(this) { Below = active.Count > 0 ? active[^1] : null, IsNested = Running != null };
        var arranged = run.ArrangedOwn(procedure, null, arguments, values);
        run.Begin(procedure, me, arranged);
        active.Add(run);
        return run;
    }

    internal IReadOnlyList<Execution> Active => active;

    void Ended(Execution run)
    {
        run.Abort();
        active.Remove(run);
        if (active.Count == 0)
            stepping = VbaStep.Continue;
    }

    /// <summary>Carries a run to its end, where the host answers at once.</summary>
    VbaValue Finish(Execution run)
    {
        try
        {
            while (true)
            {
                switch (run.Execute())
                {
                    case Halt.Done:
                        Ended(run);
                        if (dialogs?.IdleAsync() is { IsCompleted: false })
                            throw new InvalidOperationException("The host answers later: the program has to be run by RunAsync.");
                        return run.Result;
                    case Halt.Waiting:
                        var task = run.Waiting;
                        if (!task.IsCompleted)
                            throw new InvalidOperationException("The host answers later: the program has to be run by RunAsync.");
                        Settle(run, task);
                        break;
                    case Halt.Paused:
                        var step = Host.Paused(new VbaPause(this, run));
                        if (!step.IsCompleted)
                            throw new InvalidOperationException("The host answers later: the program has to be run by RunAsync.");
                        GoOn(run, step.GetAwaiter().GetResult());
                        break;
                }
            }
        }
        catch (ProgramEnded) when (!run.IsNested)
        {
            Ended(run);
            EndAll();
            return default;
        }
        finally
        {
            Ended(run);
        }
    }

    static void Settle(Execution run, ValueTask<VbaValue> task)
    {
        VbaValue answer;
        try
        {
            answer = task.GetAwaiter().GetResult();
        }
        catch (Exception e)
        {
            run.Fail(e);
            return;
        }
        run.Answer(answer);
    }

    /// <summary>How long a run works before others have a turn, in seconds.</summary>
    const double Slice = 0.03;

    async ValueTask<VbaValue> FinishAsync(Execution run)
    {
        try
        {
            while (true)
            {
                switch (run.Execute((long)(Slice * System.Diagnostics.Stopwatch.Frequency)))
                {
                    case Halt.Done:
                        Ended(run);
                        if (dialogs != null)
                            await dialogs.IdleAsync();
                        return run.Result;
                    case Halt.Sliced:
                        await Task.Yield();
                        break;
                    case Halt.Waiting:
                        VbaValue answer;
                        try
                        {
                            answer = await run.Waiting;
                        }
                        catch (Exception e)
                        {
                            run.Fail(e);
                            break;
                        }
                        run.Answer(answer);
                        break;
                    case Halt.Paused:
                        GoOn(run, await Host.Paused(new VbaPause(this, run)));
                        break;
                }
            }
        }
        catch (ProgramEnded) when (!run.IsNested)
        {
            Ended(run);
            EndAll();
            return default;
        }
        finally
        {
            Ended(run);
        }
    }

    /// <summary>Lets others have a turn in the middle of a member that works for long, where the run does that and its slice of time is over.</summary>
    internal async ValueTask Breathe()
    {
        if (active.Count > 0 && active[^1].IsSliceOver)
            await Task.Yield();
    }

    /// <summary>End: whatever else runs and waits is over too, and variables are as at the beginning.</summary>
    void EndAll()
    {
        foreach (var run in active)
            run.IsEnded = true;
        Forget();
    }

    // ---- Stopping

    long steps;
    volatile bool stopping, interrupting;

    /// <summary>
    /// How many steps a run may take, 0 for no limit: a round of a loop and a call are one step each. A program from anywhere can so be kept from
    /// running forever.
    /// </summary>
    public long StepLimit { get; set; }

    /// <summary>Stops all that runs, soon, whatever it does; handlers of the program are not asked. May be called from any thread.</summary>
    public void Stop()
    {
        stopping = true;
        dialogs?.Stopped();
    }

    /// <summary>
    /// Raises error 18, "User interrupt occurred", in the program that runs, which may handle it: what Ctrl+Break does where a program asked for that
    /// (Application.EnableCancelKey). May be called from any thread.
    /// </summary>
    public void Interrupt() => interrupting = true;

    internal long LeftSteps => StepLimit > 0 ? Math.Max(1, StepLimit - steps + 1) : long.MaxValue;

    internal void Count(int taken)
    {
        steps += taken;
        if (stopping)
            throw new OperationCanceledException("The program was stopped.");
        if (StepLimit > 0 && steps > StepLimit)
            throw new OperationCanceledException($"The program took more than {StepLimit} steps.");
        if (!interrupting)
            return;
        interrupting = false;
        throw VbaErrors.Raise(VbaErrors.Interrupted);
    }

    // ---- Events

    readonly Dictionary<object, List<(VariableSymbol Variable, VbaInstance? Owner)>> listeners = [];
    readonly Dictionary<object, VbaInstance> forms = [];

    /// <summary>
    /// Raises an event of an object: calls the procedure of the module it is attached to ("Worksheet_Change") and those of the
    /// variables declared WithEvents that hold it. What a procedure does to an argument given ByRef (Cancel) stands in
    /// <paramref name="arguments"/> afterwards. Tells whether any procedure was there.
    /// </summary>
    public async ValueTask<bool> RaiseAsync(VbaObject source, string name, params VbaValue[] arguments)
    {
        var handled = false;
        foreach (var (procedure, me) in HandlersOf(source, name))
        {
            handled = true;
            await FinishAsync(BeginWith(procedure, me, arguments));
        }
        return handled;
    }

    /// <summary>Raises an event as <see cref="RaiseAsync"/> does, for hosts that answer at once.</summary>
    /// <exception cref="InvalidOperationException">The host answers later.</exception>
    public bool Raise(VbaObject source, string name, params VbaValue[] arguments)
    {
        var handled = false;
        foreach (var (procedure, me) in HandlersOf(source, name))
        {
            handled = true;
            Finish(BeginWith(procedure, me, arguments));
        }
        return handled;
    }

    /// <summary>
    /// Raises an event of a part of a form or a document, a control as a rule: the module's procedure is called by the part's name
    /// ("CommandButton1_Click"), beside those of variables that hold the part.
    /// </summary>
    /// <param name="owner">The form's object, or the document's.</param>
    /// <param name="partName">The name of the part.</param>
    /// <param name="part">The part.</param>
    /// <param name="name">The event's name.</param>
    /// <param name="arguments">The arguments; those given ByRef are as the procedures left them afterwards.</param>
    public async ValueTask<bool> RaiseAsync(VbaObject owner, string partName, VbaObject part, string name, params VbaValue[] arguments)
    {
        var handled = false;
        if (FindHandler(owner, partName + "_" + name) is { } own)
        {
            handled = true;
            await FinishAsync(BeginWith(own.Procedure, own.Me, arguments));
        }
        foreach (var (procedure, me) in ListenersOf(part, name))
        {
            handled = true;
            await FinishAsync(BeginWith(procedure, me, arguments));
        }
        return handled;
    }

    /// <summary>Whether a program handles an event of an object: a host may spare itself the work of preparing it.</summary>
    public bool Handles(VbaObject source, string name) => HandlersOf(source, name).Count > 0;

    /// <summary>
    /// Whether anything of the program could handle an event of the name, whatever its object: a procedure of a document's module, or one of a variable that holds
    /// an object now. Quick to ask, for a host that raises events with every cell it changes.
    /// </summary>
    internal bool Handles(string name)
    {
        var modules = Program.Modules;
        if (handled == null)
        {
            handled = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var module in modules)
            {
                if (!module.IsDocument)
                    continue;
                foreach (var procedure in module.Procedures)
                {
                    if (procedure.Name.IndexOf('_') is > 0 and var mark)
                        handled.Add(procedure.Name[(mark + 1)..]);
                }
            }
        }
        if (handled.Contains(name))
            return true;
        foreach (var known in listeners.Values)
        {
            foreach (var (variable, _) in known)
            {
                if (variable.Handlers!.ContainsKey(name))
                    return true;
            }
        }
        return false;
    }

    /// <summary>The names behind the first underscore of the procedures documents' modules have: "Change" of Worksheet_Change.</summary>
    HashSet<string>? handled;

    (Procedure Procedure, VbaInstance? Me)? FindHandler(VbaObject owner, string name)
    {
        // The program has to be there for its documents to be known.
        var _ = Program;
        var instance = owner as VbaInstance ?? forms.GetValueOrDefault(owner.Identity);
        var module = instance?.Class ?? DocumentOf(owner);
        return module?.Names.GetValueOrDefault(name) is ProcedureGroup { Call: { } procedure } ? (procedure, instance) : null;
    }

    /// <summary>The procedures an event calls, in Excel's order (measured): that of the variable that was given the object last goes first, the document's own is the last.</summary>
    List<(Procedure Procedure, VbaInstance? Me)> HandlersOf(VbaObject source, string name)
    {
        var found = ListenersOf(source, name);
        if (FindHandler(source, source.Type.EventName + "_" + name) is { } own)
            found.Add(own);
        return found;
    }

    List<(Procedure Procedure, VbaInstance? Me)> ListenersOf(VbaObject source, string name)
    {
        var found = new List<(Procedure, VbaInstance?)>();
        if (listeners.TryGetValue(source.Identity, out var known))
        {
            for (var i = known.Count - 1; i >= 0; i--)
            {
                if (known[i].Variable.Handlers?.GetValueOrDefault(name) is { } procedure)
                    found.Add((procedure, known[i].Owner));
            }
        }
        return found;
    }

    /// <summary>Begins a procedure with arguments of the host's: a parameter taken ByRef is a place in the array.</summary>
    Execution BeginWith(Procedure procedure, VbaInstance? me, VbaValue[] arguments)
    {
        var given = new VbaValue[arguments.Length];
        for (var i = 0; i < given.Length; i++)
        {
            var byRef = i < procedure.Parameters.Length && procedure.Parameters[i] is { IsByRef: true, Type: { IsArray: false, IsRecord: false } };
            given[i] = byRef ? ByReference.To(arguments, i, arguments[i].kind) : arguments[i];
        }
        return Begin(procedure, me, given);
    }

    internal IReadOnlyList<(VariableSymbol Variable, VbaInstance? Owner)>? ListenersOf(VbaObject source) => listeners.GetValueOrDefault(source.Identity);

    internal void Listen(VbaObject? source, VariableSymbol variable, VbaInstance? owner)
    {
        if (source == null || variable.Handlers is not { Count: > 0 })
            return;
        // The list that is gone through while events are raised stays as it is.
        listeners[source.Identity] = [.. listeners.GetValueOrDefault(source.Identity) ?? [], (variable, owner)];
    }

    internal void StopListening(VbaObject? source, VariableSymbol variable, VbaInstance? owner)
    {
        if (source == null || !listeners.TryGetValue(source.Identity, out var known))
            return;
        var at = known.FindIndex(l => l.Variable == variable && l.Owner == owner);
        if (at < 0)
            return;
        if (known.Count == 1)
            listeners.Remove(source.Identity);
        else
            listeners[source.Identity] = [.. known.Where((_, i) => i != at)];
    }
}

/// <summary>A module that was to run has mistakes; nothing of it ran.</summary>
public sealed class VbaCompileException(IReadOnlyList<VbaCompileError> errors) : Exception(errors[0].ToString())
{
    /// <summary>All that is wrong with the module, in the order of its text.</summary>
    public IReadOnlyList<VbaCompileError> Errors { get; } = errors;
}
