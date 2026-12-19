using System.Diagnostics;
using System.Runtime.Versioning;
using System.Text.Json;

namespace FreeSlate.Pdf.Scripting;

[SupportedOSPlatform("windows")]
internal sealed class ScriptRealm : IDisposable
{
    readonly WorkerProcess process;
    readonly object gate = new();
    int calls;
    TimeSpan budget = TimeSpan.FromSeconds(5);
    bool closed;

    internal ScriptRealm(string directory)
    {
        process = new WorkerProcess(directory);
        try
        {
            var hello = Exchange(process, null, ref budget);
            if (hello.GetProperty("ready").GetInt32() != ScriptWire.Version)
                throw new InvalidDataException("Unexpected PDF worker protocol.");
        }
        catch (Exception error)
        {
            uint? exit = process.ExitCode;
            Dispose();
            throw new InvalidDataException($"The isolated PDF worker did not initialize (status {exit}).", error);
        }
    }

    internal JsonElement Call<T>(string operation, T data, params string[] programs)
    {
        lock (gate)
        {
            ObjectDisposedException.ThrowIf(closed, this);
            try
            {
                if (++calls > ScriptWire.Calls) throw new InvalidDataException("PDF script operation limit.");
                var request = ScriptWire.Serialize(new { operation, data, programs }, ScriptWire.InputLimit);
                var result = Exchange(process, request, ref budget);
                if (result.GetProperty("ok").ValueKind != JsonValueKind.True)
                    throw new InvalidDataException("PDF script operation failed.");
                return result.GetProperty("value");
            }
            catch (Exception error) when (error is IOException or JsonException or KeyNotFoundException)
            {
                Dispose();
                throw new InvalidDataException("The PDF worker rejected a program or message.", error);
            }
            catch
            {
                Dispose();
                throw;
            }
        }
    }

    internal static JsonElement Exchange(WorkerProcess process, byte[]? request, ref TimeSpan budget)
    {
        // A managed interpreter limit cannot bound a native operation or the
        // parser. Bound the complete pipe round trip independently in the host.
        if (budget <= TimeSpan.Zero || budget > TimeSpan.FromSeconds(5))
        {
            process.Stop();
            throw new TimeoutException("PDF script wall time limit.");
        }
        var start = Stopwatch.GetTimestamp();
        var exchange = Task.Run(() =>
        {
            if (request != null) ScriptWire.Send(process.Input, request);
            using var reply = ScriptWire.Receive(process.Output, ScriptWire.OutputLimit);
            return reply.RootElement.Clone();
        });
        try
        {
            var response = exchange.WaitAsync(budget).GetAwaiter().GetResult();
            budget -= Stopwatch.GetElapsedTime(start);
            if (budget < TimeSpan.Zero) throw new TimeoutException("PDF script wall time limit.");
            return response;
        }
        catch
        {
            process.Stop();
            _ = exchange.ContinueWith(task => _ = task.Exception, TaskContinuationOptions.OnlyOnFaulted);
            throw;
        }
    }

    public void Dispose()
    {
        lock (gate)
        {
            if (closed) return;
            closed = true;
            process.Dispose();
        }
    }
}
