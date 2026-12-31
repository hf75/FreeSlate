using System.Text.RegularExpressions;

namespace FreeSlate;

/// <summary>Patterns for what often has to be found in documents, for example to be blacked out. They find what looks like
/// it, so it is good to mark the places first and to look at the marks.</summary>
public static partial class PdfTextPatterns
{
    // The groups of an account number look like other numbers.
    const string NoAccount = @"(?<!(?<![\p{L}\p{N}])[A-Z]{2}[0-9]{2}(?: ?[A-Z0-9]{4}){0,7} ?)";

    [GeneratedRegex(@"(?<![\p{L}\p{N}._%+-])[\p{L}\p{N}][\p{L}\p{N}._%+-]*@[\p{L}\p{N}](?:[\p{L}\p{N}-]*\.)+\p{L}{2,}(?![\p{L}\p{N}])",RegexOptions.CultureInvariant)]
    public static partial Regex EmailAddress { get; }

    /// <summary>A number with a country code or with an area code that is told apart, such as +49 30 123456, 030/123456 or 555-010-1234.</summary>
    [GeneratedRegex(NoAccount+@"(?<![\p{L}\p{N}.,+])(?:(?:\+|00)[1-9][0-9]{0,2}(?:[ ./-]?\(0?[0-9]{1,5}\))?(?:[ ./-]?[0-9]{2,}){2,6}|\(0?[0-9]{2,5}\)(?:[ ./-]?[0-9]{2,}){1,4}|0[1-9][0-9]{1,4}(?: ?[/-] ?| )[0-9]{2,}(?:[ -][0-9]{2,}){0,3}|[0-9]{3}[-. ][0-9]{3}[-. ][0-9]{4})(?![\p{L}\p{N}])",RegexOptions.CultureInvariant)]
    public static partial Regex PhoneNumber { get; }

    /// <summary>The number of a credit card, in groups or without.</summary>
    [GeneratedRegex(NoAccount+@"(?<![0-9])(?:[2-6][0-9]{3}(?:[ -]?[0-9]{4}){3}|3[47][0-9]{2}[ -]?[0-9]{6}[ -]?[0-9]{5}|3[068][0-9]{2}[ -]?[0-9]{6}[ -]?[0-9]{4})(?![0-9])",RegexOptions.CultureInvariant)]
    public static partial Regex CreditCard { get; }

    /// <summary>The international number of a bank account.</summary>
    [GeneratedRegex(@"(?<![\p{L}\p{N}])[A-Z]{2}[0-9]{2}(?: ?[A-Z0-9]{4}){2,7}(?: ?[A-Z0-9]{1,3})?(?![\p{L}\p{N}])",RegexOptions.CultureInvariant)]
    public static partial Regex Iban { get; }

    /// <summary>A social security number of the United States.</summary>
    [GeneratedRegex(@"(?<![0-9-])[0-9]{3}-[0-9]{2}-[0-9]{4}(?![0-9-])",RegexOptions.CultureInvariant)]
    public static partial Regex SocialSecurityNumber { get; }

    /// <summary>A date in numbers, such as 24.12.2026, 12/24/26 or 2026-12-24.</summary>
    [GeneratedRegex(@"(?<![0-9./-])(?:[0-3]?[0-9]([./-])[0-3]?[0-9]\1(?:[0-9]{4}|[0-9]{2})|[0-9]{4}-[01][0-9]-[0-3][0-9])(?![0-9/-])",RegexOptions.CultureInvariant)]
    public static partial Regex Date { get; }
}
