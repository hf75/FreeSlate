using System.Text;

namespace FreeSlate.Opc;

/// <summary>
/// A key of OpenPGP (RFC 9580 and the older RFC 4880), as GnuPG and other programs export it. The public part encrypts files of
/// OpenDocument for its holder and tells whether the holder signed one; with the secret part such files are opened and signed. Nothing is
/// looked for in key rings of the computer or asked of a key server: the caller brings the key.
/// </summary>
public sealed class OpenPgpKey
{
    /// <summary>More keys beside the main one nobody has; and of how many signatures it is found out for each whether they hold.</summary>
    const int MostParts = 200, MostSignatures = 50;

    /// <summary>How many of the secret parts a passphrase is tried on: each may take seconds, and mostly there is one for all.</summary>
    const int Tries = 10;

    readonly List<OpenPgpPart> parts = [];
    readonly List<(string? Name, byte[] Body, List<byte[]> Signatures)> names = [];
    readonly Lazy<Word> main;
    readonly Dictionary<OpenPgpPart, Word> beside = [];
    string? passphrase;

    /// <summary>How often a key that came with a file may still be tried for what it says of itself; null for one of the caller's.</summary>
    SignatureTries? tries;

    OpenPgpKey(OpenPgpPart first)
    {
        parts.Add(first);
        main = new Lazy<Word>(Judge);
    }

    /// <summary>What the signatures of the main key say of one of the parts.</summary>
    /// <param name="Bound">Whether they say that it belongs to the key.</param>
    /// <param name="Uses">What it may be used for: 1 to vouch for others, 2 to sign, 4 and 8 to encrypt; null where they do not say.</param>
    readonly record struct Word(bool Bound, int? Uses, DateTimeOffset? Expires, DateTimeOffset? TakenBack);

    /// <summary>Opens a file with a key, as GnuPG writes one with <c>--export</c> or <c>--export-secret-keys</c>, as text or not.</summary>
    /// <param name="path">The file; of several keys in it the first is taken.</param>
    /// <param name="passphrase">What protects its secret part, where it has one; without it such a key only does what the public part can.</param>
    /// <exception cref="PasswordException">The passphrase is a wrong one.</exception>
    /// <exception cref="InvalidDataException">The file holds no key, or a damaged one.</exception>
    /// <exception cref="NotSupportedException">The key is of a kind that is not known.</exception>
    public static OpenPgpKey Open(string path, string? passphrase = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        return Open(File.ReadAllBytes(path), passphrase);
    }

    /// <summary>Opens the bytes of a file with a key; see <see cref="Open(string, string?)"/>.</summary>
    /// <exception cref="PasswordException">The passphrase is a wrong one.</exception>
    /// <exception cref="InvalidDataException">The bytes hold no key, or a damaged one.</exception>
    /// <exception cref="NotSupportedException">The key is of a kind that is not known.</exception>
    public static OpenPgpKey Open(byte[] bytes, string? passphrase = null) => Opened(bytes, passphrase, alone: true)[0];

    /// <summary>Opens all keys of a file: a key ring, or several exported together. Those of a kind that is not known are left out where there are others.</summary>
    /// <param name="bytes">The bytes of the file.</param>
    /// <param name="passphrase">What protects the secret parts, one of them at least; null for none, or to use the public parts alone.</param>
    /// <exception cref="PasswordException">The passphrase is a wrong one.</exception>
    /// <exception cref="InvalidDataException">The bytes hold no key, or a damaged one.</exception>
    /// <exception cref="NotSupportedException">The keys are of a kind that is not known.</exception>
    public static IReadOnlyList<OpenPgpKey> OpenAll(byte[] bytes, string? passphrase = null) => Opened(bytes, passphrase, alone: false);

    static List<OpenPgpKey> Opened(byte[] bytes, string? passphrase, bool alone)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        var all = new List<OpenPgpKey>();
        NotSupportedException? unknown = null;
        foreach (var block in OpenPgpArmor.Read(bytes))
            Read(OpenPgpPacket.Read(block), all, ref unknown);
        if (all.Count == 0)
            throw unknown ?? (Exception)new InvalidDataException("The bytes hold no OpenPGP key.");
        if (alone)
            all.RemoveRange(1, all.Count - 1);
        if (passphrase != null)
        {
            // One part that opens is enough, the first of each key before others; the rest are opened when they are needed: each takes its time.
            var secrets = all.SelectMany(k => k.parts.Select(p => p.Secret).Where(s => s is { IsElsewhere: false, IsProtected: true }).Select((s, i) => (Secret: s!, At: i))).OrderBy(s => s.At).ToList();
            if (secrets.Count > 0 && !secrets.Take(Tries).Any(s => s.Secret.Open(passphrase)))
                throw new PasswordException("The passphrase does not open the OpenPGP key.", wrongPassword: true);
            all.ForEach(k => k.passphrase = passphrase);
        }
        return all;
    }

    /// <summary>The key that came with a signature: the first of the bytes, which have no other where programs wrote them.</summary>
    /// <param name="tries">How often keys may still be tried for the signatures of the file.</param>
    /// <exception cref="InvalidDataException">The bytes hold no key, or a damaged one.</exception>
    /// <exception cref="NotSupportedException">The key is of a kind that is not known.</exception>
    internal static OpenPgpKey? Carried(byte[] bytes, SignatureTries tries)
    {
        var (all, packets) = (new List<OpenPgpKey>(), OpenPgpPacket.Read(OpenPgpArmor.Read(bytes)[0]));
        NotSupportedException? unknown = null;
        var second = packets.FindIndex(Math.Min(1, packets.Count), p => p.Kind is OpenPgpPacket.PublicKey or OpenPgpPacket.SecretKey);
        Read(second < 0 ? packets : packets[..second], all, ref unknown);
        if (all.FirstOrDefault() is not { } key)
            return unknown != null ? throw unknown : null;
        key.tries = tries;
        return key;
    }

    /// <summary>Puts packets together to keys (10.1): what stands behind a key, a name or a key beside it is of that.</summary>
    static void Read(List<OpenPgpPacket> packets, List<OpenPgpKey> all, ref NotSupportedException? unknown)
    {
        OpenPgpKey? key = null;
        List<byte[]>? signatures = null;
        foreach (var packet in packets)
        {
            switch (packet.Kind)
            {
                case OpenPgpPacket.PublicKey or OpenPgpPacket.SecretKey:
                    (key, signatures) = (null, null);
                    try
                    {
                        all.Add(key = new OpenPgpKey(new OpenPgpPart(packet)));
                        signatures = key.parts[0].Signatures;
                    }
                    catch (NotSupportedException e)
                    {
                        unknown = e;
                    }
                    break;
                case OpenPgpPacket.PublicSubkey or OpenPgpPacket.SecretSubkey when key != null:
                    signatures = null;
                    if (key.parts.Count > MostParts)
                        throw new InvalidDataException("The OpenPGP key has more parts than keys have.");
                    try
                    {
                        var part = new OpenPgpPart(packet);
                        key.parts.Add(part);
                        signatures = part.Signatures;
                    }
                    catch (NotSupportedException)
                    {
                        // The others can be of use without it.
                    }
                    break;
                case OpenPgpPacket.UserId or OpenPgpPacket.Picture when key != null:
                    signatures = [];
                    key.names.Add((packet.Kind == OpenPgpPacket.UserId ? Encoding.UTF8.GetString(packet.Body) : null, packet.Body, signatures));
                    break;
                case OpenPgpPacket.Signature:
                    signatures?.Add(packet.Body);
                    break;
            }
        }
    }

    OpenPgpPart Main => parts[0];

    /// <summary>What the key is known by: the digest of its main part, in hexadecimal digits.</summary>
    public string Fingerprint => Convert.ToHexString(Main.Fingerprint);

    /// <summary>The shorter number older messages and signatures name it by, in 16 hexadecimal digits: other keys may be made to have the same.</summary>
    public string KeyId => Convert.ToHexString(Main.Id);

    /// <summary>The names the key has, mostly "Ann Example &lt;ann@example.org&gt;". That they are its holder's nobody but the holder says.</summary>
    public IReadOnlyList<string> UserIds => [.. names.Where(n => n.Name != null).Select(n => n.Name!)];

    /// <summary>The first of its names, or its fingerprint where it has none.</summary>
    public string Name => names.Find(n => n.Name != null).Name ?? Fingerprint;

    /// <summary>When the key was made.</summary>
    public DateTimeOffset Created => Main.Created;

    /// <summary>Until when its holder says that it is good; null for ever.</summary>
    public DateTimeOffset? Expires => main.Value.Expires;

    /// <summary>Whether its holder has taken the key back.</summary>
    public bool IsRevoked => main.Value.TakenBack != null;

    /// <summary>Whether secret parts of the key are here, protected or not; those on a card are not.</summary>
    public bool HasSecret => parts.Exists(p => p.Secret is { IsElsewhere: false });

    /// <summary>Whether a passphrase protects the secret parts that was not given: they cannot be used.</summary>
    public bool IsLocked => passphrase == null && HasSecret && parts.TrueForAll(p => p.Secret is not { IsElsewhere: false } secret || secret.IsProtected && !secret.IsOpen);

    /// <summary>Whether files can be encrypted for its holder now: one of its parts is made for it, and good.</summary>
    public bool CanEncrypt => ForWriting(DateTimeOffset.UtcNow) != null;

    /// <summary>Whether it can sign now: one of its secret parts is made for it, and good. A key that is locked could with its passphrase.</summary>
    public bool CanSign => ForSigning(DateTimeOffset.UtcNow) != null;

    /// <summary>The public part of the key, to be given to others: the bytes of a file .gpg.</summary>
    public byte[] ToPublicArray()
    {
        var output = new OpenPgpOutput();
        Put(Main.Public, Main.Signatures);
        foreach (var (name, body, signatures) in names)
            Put(new OpenPgpPacket(name != null ? OpenPgpPacket.UserId : OpenPgpPacket.Picture, body), signatures);
        foreach (var part in parts.Skip(1))
            Put(part.Public, part.Signatures);
        return output.ToArray();

        void Put(OpenPgpPacket packet, List<byte[]> signatures)
        {
            output.Bytes(packet.ToArray());
            foreach (var signature in signatures)
                output.Bytes(new OpenPgpPacket(OpenPgpPacket.Signature, signature).ToArray());
        }
    }

    /// <summary>The public part of the key as text: a file .asc.</summary>
    public string ToPublicText() => OpenPgpArmor.Write("PUBLIC KEY BLOCK", ToPublicArray());

    /// <summary>The name and the fingerprint.</summary>
    public override string ToString() => $"{Name} ({Fingerprint})";

    /// <summary>What the main key says of itself: with the newest signature on one of its names, or on itself where it has none.</summary>
    Word Judge()
    {
        var key = Main;
        var own = Own(key.Signatures);
        var alone = Newest(own, OpenPgpSignature.OfKey, key.Framed);
        // Of the names each has its own; the newest of all counts.
        var named = names.SelectMany(n => Own(n.Signatures).Where(s => s.Kind is >= OpenPgpSignature.OfName and <= OpenPgpSignature.OfNameSurely).Select(s => (Signature: s, n.Name, n.Body)))
            .OrderByDescending(s => s.Signature.Made).Take(MostSignatures)
            .FirstOrDefault(s => Tried(s.Signature, key, key.Framed, s.Signature.Version == 3 ? s.Body : new OpenPgpOutput().Byte(s.Name != null ? 0xB4 : 0xD1).Number(s.Body.Length, 4).Bytes(s.Body).ToArray())).Signature;
        // Keys of version 6 say it of themselves, the others of their names (5.2.3.10).
        var said = key.Version == 6 ? alone ?? named : named ?? alone;
        return new Word(true, said?.Uses, said?.KeyLife is { } life ? key.Created.AddSeconds(life) : null, Back(Newest(own, OpenPgpSignature.KeyBack, key.Framed), key));
    }

    /// <summary>What the main key says of one beside it. One that signs has to say itself that it belongs to that: else others' keys could be taken for one's own.</summary>
    Word Judge(OpenPgpPart part)
    {
        if (part == Main)
            return main.Value;
        lock (beside)
        {
            if (beside.TryGetValue(part, out var known))
                return known;
            var own = Own(part.Signatures);
            byte[][] both = [Main.Framed, part.Framed];
            var newest = Newest(own, OpenPgpSignature.OfSubkey, both);
            var uses = newest?.Uses;
            if (part.Material is { Signs: true } && (uses is null || (uses & 3) != 0) && !(newest?.Within is { Kind: OpenPgpSignature.OfMain } mine && Tried(mine, part, both)))
                uses = (uses ?? 12) & ~3;
            return beside[part] = new Word(newest != null, uses, newest?.KeyLife is { } life ? part.Created.AddSeconds(life) : null, Back(Newest(own, OpenPgpSignature.SubkeyBack, both), part));
        }
    }

    static DateTimeOffset? Back(OpenPgpSignature? signature, OpenPgpPart part) => signature == null ? null : signature.Made ?? part.Created;

    /// <summary>The signatures that say they are the main key's own: those of others, of which a key may have thousands, say nothing here.</summary>
    List<OpenPgpSignature> Own(List<byte[]> bodies)
    {
        var own = new List<OpenPgpSignature>();
        foreach (var body in bodies)
        {
            try
            {
                var signature = new OpenPgpSignature(body);
                if ((signature.Id == null || Main.Is(signature.Id)) && (signature.Fingerprint == null || Main.Is(signature.Fingerprint)))
                    own.Add(signature);
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException)
            {
                // One that cannot be read says nothing.
            }
        }
        return own;
    }

    /// <summary>Whether a signature of a part holds, where it may still be tried.</summary>
    bool Tried(OpenPgpSignature signature, OpenPgpPart part, params ReadOnlySpan<byte[]> data) => tries?.Take() != false && signature.Holds(part, data);

    /// <summary>The newest signature of a kind that holds; null for none.</summary>
    /// <param name="data">What such a signature is of.</param>
    OpenPgpSignature? Newest(List<OpenPgpSignature> all, int kind, params byte[][] data) =>
        all.Where(s => s.Kind == kind).OrderByDescending(s => s.Made).Take(MostSignatures).FirstOrDefault(s => Tried(s, Main, data));

    /// <summary>Why nothing is encrypted for the key now, in a sentence.</summary>
    internal string WhyNotWritten()
    {
        var now = DateTimeOffset.UtcNow;
        return ToEncrypt.Select(p => Against(p) ?? (Ends(p) < now ? "It is past its time." : null)).FirstOrDefault(w => w != null) ?? "None of its parts is made for that.";
    }

    /// <summary>What speaks against a part, the main one where none is given; null for nothing.</summary>
    internal string? Against(OpenPgpPart? part)
    {
        var word = Judge(part ?? Main);
        if (!word.Bound)
            return "The key that was used does not belong to the OpenPGP key it stands with.";
        if ((word.TakenBack ?? main.Value.TakenBack) is { } back)
            return string.Create(System.Globalization.CultureInfo.InvariantCulture, $"The OpenPGP key was taken back by its holder on {back:yyyy-MM-dd}.");
        return null;
    }

    /// <summary>When a part and the main one are no longer good, whichever is first.</summary>
    internal DateTimeOffset? Ends(OpenPgpPart part) => (Judge(part).Expires, main.Value.Expires) switch { ({ } own, { } all) => own < all ? own : all, var (own, all) => own ?? all };

    /// <summary>Whether a part is one to sign with.</summary>
    internal bool IsToSign(OpenPgpPart part) => part.Material is { Signs: true } && ((Judge(part).Uses ?? 2) & 2) != 0;

    /// <summary>The part whose number or fingerprint a message or a signature names.</summary>
    internal OpenPgpPart? Find(byte[]? known) => known == null ? null : parts.Find(p => p.Is(known));

    /// <summary>All parts that encrypt, those beside the main one first, the newest before others.</summary>
    internal IEnumerable<OpenPgpPart> ToEncrypt => parts.Where(p => p.Material is { Encrypts: true }).OrderByDescending(p => p.Beside).ThenByDescending(p => p.Created);

    /// <summary>The part to encrypt files with for the key's holder; null where none is good at the time.</summary>
    internal OpenPgpPart? ForWriting(DateTimeOffset time) => ToEncrypt.FirstOrDefault(p => ((Judge(p).Uses ?? 12) & 12) != 0 && Is(p, time));

    /// <summary>The secret part to sign with; null where none is good at the time. GnuPG signs with the newest key beside the main one, too.</summary>
    internal OpenPgpPart? ForSigning(DateTimeOffset time) => parts.Where(p => p.Secret is { IsElsewhere: false } && p.Version != 5 && IsToSign(p) && Is(p, time))
        .OrderByDescending(p => p.Beside).ThenByDescending(p => p.Created).FirstOrDefault();

    bool Is(OpenPgpPart part, DateTimeOffset time) => Against(part) == null && !(Ends(part) < time) && part.Created <= time.AddDays(1);

    /// <summary>Opens the secret numbers of a part.</summary>
    /// <exception cref="PasswordException">The secret part is not here, or protected, and the passphrase is missing or another one.</exception>
    internal OpenPgpMaterial Unlocked(OpenPgpPart part)
    {
        if (part.Secret is not { IsElsewhere: false } secret)
            throw new PasswordException(part.Secret == null ? "Only the public part of the OpenPGP key is here; its secret part is needed." : "The secret part of the OpenPGP key is not in the file, but on a card or elsewhere.");
        lock (secret)
        {
            if (!secret.Open(passphrase))
                throw passphrase == null ? new PasswordException("The OpenPGP key is protected by a passphrase.") : new PasswordException("The passphrase does not open the OpenPGP key.", wrongPassword: true);
        }
        return part.Material!;
    }
}
