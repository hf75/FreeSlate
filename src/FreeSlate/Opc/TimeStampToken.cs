using System.Formats.Asn1;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Opc;

/// <summary>What an authority for time stamps said of a signature (RFC 3161): when it saw it, and who it is.</summary>
/// <param name="Service">The certificate of the authority.</param>
/// <param name="Others">The certificates that came along.</param>
sealed record TimeStampToken(DateTimeOffset Time, SignerCertificate Service, IReadOnlyList<SignerCertificate> Others)
{
    /// <summary>The purpose a certificate has to be given for to vouch for times.</summary>
    const string Purpose = "1.3.6.1.5.5.7.3.8";

    /// <summary>More bytes than a stamp with a chain of certificates has.</summary>
    const int Largest = 1 << 20;

    /// <summary>Whether the authority's certificate was given for time stamps.</summary>
    public bool IsMeant => Service.Purposes?.Contains(Purpose) == true;

    /// <summary>The token out of the answer of an authority, which says in front of it whether it was granted; the token itself where only that is given. Null for something else.</summary>
    public static byte[]? Of(byte[]? answer)
    {
        try
        {
            var all = new AsnReader(answer, AsnEncodingRules.BER);
            var one = all.PeekEncodedValue().ToArray();
            var inner = all.ReadSequence();
            if (inner.PeekTag().HasSameClassAndValue(Asn1Tag.ObjectIdentifier))
                return one;
            inner.ReadSequence();
            return inner.HasData ? inner.ReadEncodedValue().ToArray() : null;
        }
        catch (AsnContentException)
        {
            return null;
        }
    }

    /// <summary>Reads a token that is to be about some bytes; null where it is about others, or does not hold.</summary>
    public static TimeStampToken? Read(byte[] token, byte[] bytes)
    {
        if (token.Length > Largest)
            return null;
        try
        {
            return SignedMessage.Stamped(token, bytes) is var (time, service, all) ? new TimeStampToken(time, new SignerCertificate(service.Bytes.Span), Readable(all)) : null;
        }
        catch (Exception e) when (e is AsnContentException or InvalidDataException or ArgumentException or OverflowException)
        {
            return null;
        }
    }

    /// <summary>The certificates of a message, without those that say what nobody understands.</summary>
    internal static List<SignerCertificate> Readable(IReadOnlyList<SignedMessage.Certificate> all)
    {
        var read = new List<SignerCertificate>();
        foreach (var one in all)
        {
            try { read.Add(new SignerCertificate(one.Bytes.Span)); }
            catch (InvalidDataException) { }
        }
        return read;
    }
}
