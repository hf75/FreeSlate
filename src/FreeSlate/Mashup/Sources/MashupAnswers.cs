namespace FreeSlate.Mashup;

/// <summary>
/// What a host answered, kept so that the same is asked for once in a run, however many formulas want it. It says too what
/// becomes of an answer that takes its time: the thread waits for it, or the evaluation is given up at that place, the
/// answer awaited, and the formula evaluated anew with it at hand, until none is missing (<see cref="Run"/>).
/// </summary>
/// <remarks>
/// A formula that is evaluated again asks for the same in the same order, as long as whatever it sees is the same. So what is
/// new each time somebody looks (the clock, numbers by chance) is written down in the first evaluation and read in the next ones, and an address
/// a formula wants to have read anew each time (IsRetry), or one that gave an error, gets its second answer where it
/// asks the second time.
/// </remarks>
/// <param name="waits">Whether the thread waits for answers.</param>
sealed class MashupAnswers(bool waits)
{
    /// <summary>What is kept at most when one query is done and the next begins; the oldest answers go first.</summary>
    const long Most = 256L << 20;

    /// <summary>How often in a row an evaluation may ask for something without looking at what it asked for before.</summary>
    const int MostIdle = 100;

    /// <summary>An answer, or what will be one.</summary>
    /// <param name="Asker">The evaluation that asked.</param>
    /// <param name="IsGood">Whether an answer that came is one to go on with.</param>
    /// <param name="Length">How many bytes it holds.</param>
    sealed record Answer(string Key, int Asker, Task Task, Func<bool> IsGood, Func<long> Length)
    {
        /// <summary>Whether others who ask for the same may have it. An error is asked for again.</summary>
        public bool Serves => !Task.IsCompleted || Task.IsCompletedSuccessfully && IsGood();

        public long Size => Task.IsCompletedSuccessfully ? Length() : 0;
    }

    readonly Dictionary<string, List<Answer>> kept = new(StringComparer.Ordinal);

    /// <summary>All of them in the order they were asked for.</summary>
    readonly List<Answer> order = [];

    /// <summary>Evaluations of several formulas take turns: one goes on while the others wait for their answers.</summary>
    readonly SemaphoreSlim turn = new(1, 1);

    int askers, running;

    /// <summary>Whether the thread waits for answers.</summary>
    public bool Waits => waits;

    /// <summary>An evaluation: a formula that is worked out as often as answers are missing.</summary>
    public sealed class Evaluation(MashupAnswers answers)
    {
        readonly int asker = ++answers.askers;

        /// <summary>Which of the answers to a question was used last since the evaluation began anew.</summary>
        readonly Dictionary<string, int> used = new(StringComparer.Ordinal);

        readonly List<object> noted = [];
        int read;
        int? seed;
        Random? random;

        /// <summary>Whether the thread waits for answers.</summary>
        bool Waits => answers.Waits;

        /// <summary>Begins anew.</summary>
        internal void Again()
        {
            used.Clear();
            (read, random) = (0, null);
        }

        /// <summary>Whether the evaluation looked at an answer since it began anew.</summary>
        internal bool Saw(Task answer) => used.Any(u => ReferenceEquals(answers.kept[u.Key][u.Value].Task, answer));

        /// <summary>The question whose answer a value is; null for one that is none, or not as it was given.</summary>
        public string? KeyOf(MValue value) => used.Keys.FirstOrDefault(k => answers.kept[k][used[k]].Task is Task<MValue> { IsCompletedSuccessfully: true } given && ReferenceEquals(given.Result, value));

        /// <summary>What is new each time somebody looks: the same in each evaluation of the formula.</summary>
        public T Noted<T>(Func<T> look) where T : struct
        {
            if (Waits)
                return look();
            if (read == noted.Count)
                noted.Add(look());
            return noted[read++] is T same ? same : look();
        }

        /// <summary>Numbers by chance.</summary>
        public Random Random => Waits ? Random.Shared : random ??= new Random(seed ??= Random.Shared.Next());

        /// <summary>The answer to a question: one that is there, else what the host says.</summary>
        /// <param name="key">What makes two questions the same.</param>
        /// <param name="anew">Whether an answer from before is not to be used.</param>
        /// <param name="ask">Asks the host.</param>
        /// <param name="isGood">Whether an answer is one to go on with; all are where null.</param>
        /// <param name="length">How many bytes it holds.</param>
        /// <exception cref="MashupMissing">The answer is on its way, and the thread is not to wait for it.</exception>
        public T Of<T>(string key, bool anew, Func<ValueTask<T>> ask, CancellationToken cancel, Func<T, bool>? isGood = null, Func<T, long>? length = null)
        {
            if (!answers.kept.TryGetValue(key, out var all))
                answers.kept.Add(key, all = []);
            var place = used.TryGetValue(key, out var last) ? anew || !all[last].Serves ? last + 1 : last
                : all.FindIndex(a => a.Asker == asker || !anew && a.Serves) is >= 0 and var found ? found : all.Count;
            if (place >= all.Count)
            {
                // Where the stack ran out the evaluation goes on in another thread; the host is asked in the one it knows.
                if (!Waits && DeepStack.IsElsewhere)
                    throw new MashupMissing(Ask);
                Ask();
            }
            used[key] = place;
            var answer = (Task<T>)all[place].Task;
            return answer.IsCompleted ? answer.GetAwaiter().GetResult() : throw new MashupMissing(() => answer);

            Task Ask()
            {
                var asked = Asked(ask, cancel);
                var made = new Answer(key, asker, asked, () => isGood == null || isGood(asked.Result), () => length?.Invoke(asked.Result) ?? 0);
                place = all.Count;
                all.Add(made);
                answers.order.Add(made);
                return asked;
            }
        }

        /// <summary>
        /// Asks the host, and waits for the answer where that is asked for. What follows an answer is not left to the thread that
        /// waits, which would wait for itself then.
        /// </summary>
        Task<T> Asked<T>(Func<ValueTask<T>> ask, CancellationToken cancel)
        {
            if (!Waits)
            {
                try
                {
                    return ask().AsTask();
                }
                catch (Exception error) when (error is not OperationCanceledException)
                {
                    return Task.FromException<T>(error);
                }
            }
            var context = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(null);
            try
            {
                var answer = ask();
                if (answer.IsCompleted)
                    return answer.AsTask();
                if (OperatingSystem.IsBrowser())
                    throw new InvalidOperationException("Nothing can wait for an answer in a browser: only what is asynchronous works there.");
                var coming = answer.AsTask();
                try
                {
                    coming.WaitAsync(cancel).GetAwaiter().GetResult();
                }
                catch (Exception)
                {
                    // Whether it failed shows when the formula has it.
                    cancel.ThrowIfCancellationRequested();
                }
                return coming;
            }
            finally
            {
                SynchronizationContext.SetSynchronizationContext(context);
            }
        }
    }

    /// <summary>Works something out with an engine that is made for it, again each time an answer has come that was missing.</summary>
    /// <param name="host">Whom formulas ask; null for nobody.</param>
    /// <param name="work">The work; it reads all it wants of the values, whose rows and fields may ask for more.</param>
    /// <param name="cancel">Ends the run.</param>
    public async Task<T> Run<T>(IMashupHost? host, Func<MashupEngine, T> work, CancellationToken cancel)
    {
        var (evaluation, idle) = (new Evaluation(this), 0);
        Task? awaited = null;
        await turn.WaitAsync(cancel).ConfigureAwait(true);
        try
        {
            if (running++ == 0)
                Shorten();
            while (true)
            {
                cancel.ThrowIfCancellationRequested();
                evaluation.Again();
                Task missing;
                try
                {
                    return work(new MashupEngine(host, evaluation, cancel));
                }
                catch (MashupMissing given)
                {
                    missing = given.Answer();
                }
                idle = awaited != null && !evaluation.Saw(awaited) ? idle + 1 : 0;
                if (idle > MostIdle)
                    throw MException.Expression("The formula asks for something else each time it is evaluated.");
                awaited = missing;
                turn.Release();
                try
                {
                    // Whether it failed shows when the formula has it.
                    await missing.WaitAsync(cancel).ConfigureAwait(ConfigureAwaitOptions.ContinueOnCapturedContext | ConfigureAwaitOptions.SuppressThrowing);
                }
                finally
                {
                    await turn.WaitAsync(CancellationToken.None).ConfigureAwait(true);
                }
            }
        }
        finally
        {
            running--;
            turn.Release();
        }
    }

    /// <summary>Lets go of the oldest answers where there are too many bytes in them; not while an evaluation goes on, which may need them again.</summary>
    void Shorten()
    {
        var held = order.Sum(a => a.Size);
        while (held > Most)
        {
            held -= order[0].Size;
            kept[order[0].Key].Remove(order[0]);
            order.RemoveAt(0);
        }
    }
}

/// <summary>An evaluation was given up, because an answer it needs is on its way.</summary>
/// <param name="answer">Gives the answer to wait for.</param>
sealed class MashupMissing(Func<Task> answer) : Exception("An answer is on its way.")
{
    public Func<Task> Answer { get; } = answer;
}
