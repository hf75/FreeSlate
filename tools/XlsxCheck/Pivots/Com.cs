using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Excel;

namespace XlsxCheck.Pivots;

/// <summary>Members of Excel's objects called by their names, in English, again while Excel says it is busy.</summary>
[SupportedOSPlatform("windows")]
static class Com
{
    static readonly CultureInfo English = CultureInfo.GetCultureInfo("en-US");

    /// <summary>A property, or a method Excel's object model reads like one (PivotCaches(), DataFields()).</summary>
    public static object? Get(object? target, string name, params object[] args) => Invoke(target, name, BindingFlags.GetProperty | BindingFlags.InvokeMethod, args);

    public static object? Call(object? target, string name, params object[] args) => Invoke(target, name, BindingFlags.InvokeMethod | BindingFlags.GetProperty, args);

    public static void Set(object? target, string name, object value) => Invoke(target, name, BindingFlags.SetProperty, [value]);

    static object? Invoke(object? target, string name, BindingFlags flags, object[] args)
    {
        try
        {
            return Busy(() => target!.GetType().InvokeMember(name, flags, null, target, args, null, English, null));
        }
        catch (TargetInvocationException e) when (e.InnerException is ArgumentException inner)
        {
            // The runtime tells "the parameter is incorrect" as an exception of its own; it is a refusal as any other.
            throw new COMException(inner.Message, inner.HResult);
        }
    }

    public static T Busy<T>(Func<T> call)
    {
        for (var attempt = 0; ; attempt++)
        {
            try
            {
                return call();
            }
            catch (Exception e) when (attempt < 300 && (ExcelSession.IsBusy(e) || e is TargetInvocationException { InnerException: { } inner } && ExcelSession.IsBusy(inner)))
            {
                Thread.Sleep(200);
            }
        }
    }

    /// <summary>Whether a failure is Excel's refusal of a call.</summary>
    public static bool Refused(Exception e) => e is COMException || e is TargetInvocationException { InnerException: COMException };

    /// <summary>An exception's message without the folders of this machine, for answers that are committed.</summary>
    public static string Message(Exception e)
    {
        var text = (e is TargetInvocationException { InnerException: { } inner } ? inner : e).Message.Trim();
        foreach (var folder in new[] { Repo.Artifacts, Repo.Data, Repo.Root, Path.GetTempPath() })
            text = text.Replace(Path.GetFullPath(folder).TrimEnd('\\', '/'), "…", StringComparison.OrdinalIgnoreCase);
        return text;
    }
}
