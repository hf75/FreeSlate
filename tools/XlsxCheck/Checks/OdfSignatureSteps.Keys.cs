using System.Diagnostics;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using FreeSlate;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using XlsxCheck.Signed;

namespace XlsxCheck.Checks;

// The OpenPGP keys: LibreOffice was not to be asked about these, since it leaves them to GnuPG, which this computer does not have. The
// kit makes them, and what is made with them, from the standard with the ciphers of .NET; the forms in the files are LibreOffice's own.
public sealed partial class OdfSignatureSteps
{
    const string Phrase = "a päss phrase";

    static readonly Lazy<OpenPgpMade> annKey = new(() => OpenPgpKit.Make(new OpenPgpMaking { Passphrase = Phrase })),
        benKey = new(() => OpenPgpKit.Make(new OpenPgpMaking { Name = "Ben Example <ben@example.org>", Main = "rsa", Beside = "rsa" })),
        catKey = new(() => OpenPgpKit.Make(new OpenPgpMaking { Name = "Cat Example <cat@example.org>", Main = "new25519", Beside = "new25519", Version = 6 }));

    static OpenPgpKey Secret(OpenPgpMade made) => OpenPgpKey.Open(made.Secret, made.How.Passphrase);
    static OpenPgpKey Open(OpenPgpMade made) => OpenPgpKey.Open(made.Open);

    /// <summary>What can be done with a key, in short.</summary>
    static string Can(OpenPgpKey key) => string.Join(' ', new[] { (key.HasSecret, "secret"), (key.IsLocked, "locked"), (key.CanEncrypt, "encrypts"), (key.CanSign, "signs"), (key.IsRevoked, "taken back") }.Where(c => c.Item1).Select(c => c.Item2));

    static byte[]? Opened(byte[] message, OpenPgpKey key)
    {
        var tries = 100;
        return OpenPgpMessage.Open(message, key, ref tries);
    }

    /// <summary>Keys of every kind: what is read of them, and messages and signatures of others.</summary>
    void Keys()
    {
        var data = "What is to be known."u8.ToArray();
        foreach (var (kind, version) in new[] { ("rsa", 4), ("p256", 4), ("p384", 4), ("p521", 4), ("old25519", 4), ("new25519", 4), ("rsa", 6), ("new25519", 6) })
        {
            var what = $"{kind} of version {version}";
            var made = OpenPgpKit.Make(new OpenPgpMaking { Main = kind, Beside = kind, Version = version, Passphrase = Phrase, Life = 1_000_000_000 });
            var key = OpenPgpKey.Open(made.Secret, Phrase);
            Is(what, $"{made.Name} {Convert.ToHexString(OpenPgpMade.Id(made.Fingerprint))} Ann Example <ann@example.org> 2024-05-06 07:08:09Z 2056-01-13 08:54:49Z secret encrypts signs",
                $"{key.Fingerprint} {key.KeyId} {string.Join(',', key.UserIds)} {key.Created:u} {key.Expires:u} {Can(key)}");
            var open = OpenPgpKey.Open(key.ToPublicArray());
            Is(what + ": its public part", $"{key.Fingerprint} encrypts", $"{open.Fingerprint} {Can(open)}");
            Is(what + ": which is what its holder gave away", true, key.ToPublicArray().AsSpan().SequenceEqual(open.ToPublicArray()) && Open(made).ToPublicArray().AsSpan().SequenceEqual(open.ToPublicArray()));
            Is(what + ": as text", key.Fingerprint, OpenPgpKey.Open(Encoding.ASCII.GetBytes(key.ToPublicText())).Fingerprint);
            Is(what + ": a message", true, data.AsSpan().SequenceEqual(Opened(OpenPgpKit.Message(data, made), key)));
            Is(what + ": the engine's own", true, data.AsSpan().SequenceEqual(Opened(OpenPgpMessage.Close(data, open), key)));
            var signature = new OpenPgpSignature(OpenPgpPacket.Read(OpenPgpKit.Sign(made, data))[0].Body);
            Is(what + ": a signature", "True False", $"{signature.Holds(open.Find(signature.Fingerprint)!, data)} {signature.Holds(open.Find(signature.Fingerprint)!, [.. data, 1])}");
            var part = key.ForSigning(Noon)!;
            key.Unlocked(part);
            signature = new OpenPgpSignature(OpenPgpPacket.Read(OpenPgpSignature.Make(part, 0, Noon, [], data))[0].Body);
            Is(what + ": the engine's own signature", "True False 2026-03-04 12:00:00Z", $"{signature.Holds(open.Find(signature.Fingerprint)!, data)} {signature.Holds(open.Find(signature.Fingerprint)!, [])} {signature.Made:u}");
        }

        // How a passphrase protects the secret numbers, and what is said where it is missing or another one.
        foreach (var (version, protection) in new[] { (4, "digest"), (4, "sum"), (4, "old"), (4, "tag"), (6, "digest"), (6, "tag") })
        {
            var what = $"{protection} in version {version}";
            var (main, beside) = version == 6 ? ("new25519", "new25519") : ("rsa", "old25519");
            var made = OpenPgpKit.Make(new OpenPgpMaking { Main = main, Beside = beside, Version = version, Passphrase = Phrase, Protection = protection });
            Is(what, true, data.AsSpan().SequenceEqual(Opened(OpenPgpKit.Message(data, made), OpenPgpKey.Open(made.Secret, Phrase))));
            Is(what + ": a wrong passphrase", "True", Refusal(() => OpenPgpKey.Open(made.Secret, "another")));
            var locked = OpenPgpKey.Open(made.Secret);
            Is(what + ": without one", "secret locked encrypts signs", Can(locked));
            Is(what + ": a message is not opened then", "False", Refusal(() => Opened(OpenPgpKit.Message(data, made), locked)));
        }
        foreach (var version in new[] { 4, 6 })
        {
            var made = OpenPgpKit.Make(new OpenPgpMaking { Main = "new25519", Beside = "new25519", Version = version });
            Is($"a secret key of version {version} without a passphrase", true, data.AsSpan().SequenceEqual(Opened(OpenPgpKit.Message(data, made), OpenPgpKey.Open(made.Secret))));
            Is("which is opened with any", "secret encrypts signs", Can(OpenPgpKey.Open(made.Secret, "any")));
        }
        Is("the public part opens no message", "False", Refusal(() => Opened(OpenPgpKit.Message(data, annKey.Value), Open(annKey.Value))));
        Is("a message for another key", null, Opened(OpenPgpKit.Message(data, benKey.Value), Secret(annKey.Value)));
        Is("a message for two", "True True", string.Join(' ', new[] { annKey, benKey }.Select(k => data.AsSpan().SequenceEqual(Opened(OpenPgpKit.Message(data, annKey.Value, benKey.Value), Secret(k.Value))))));
        var session = RandomNumberGenerator.GetBytes(32);
        byte[] hidden = [.. OpenPgpKit.Sent(benKey.Value, session, hidden: true), .. OpenPgpKit.Sent(annKey.Value, session, hidden: true), .. OpenPgpKit.Closed(session, OpenPgpKit.Content(data, packed: 2))];
        Is("a message that does not say for whom it is, packed twice", "True True", string.Join(' ', new[] { annKey, benKey }.Select(k => data.AsSpan().SequenceEqual(Opened(hidden, Secret(k.Value))))));
        Is("which is for nobody else", null, Opened(hidden, OpenPgpKey.Open(OpenPgpKit.Make(new OpenPgpMaking()).Secret)));

        // Files as programs write them.
        Is("a file of text", annKey.Value.Name, OpenPgpKey.Open(OpenPgpKit.Text("PRIVATE KEY BLOCK", annKey.Value.Secret), Phrase).Fingerprint);
        Is("with a mark of its encoding before it", annKey.Value.Name, OpenPgpKey.Open([0xEF, 0xBB, 0xBF, .. OpenPgpKit.Text("PUBLIC KEY BLOCK", annKey.Value.Open)]).Fingerprint);
        Is("a key ring", "Ann Ben Cat", string.Join(' ', OpenPgpKey.OpenAll([.. annKey.Value.Open, .. benKey.Value.Open, .. catKey.Value.Open]).Select(k => k.Name.Split(' ')[0])));
        Is("two texts, one behind the other", "Ann Ben", string.Join(' ', OpenPgpKey.OpenAll([.. OpenPgpKit.Text("PUBLIC KEY BLOCK", annKey.Value.Open), .. OpenPgpKit.Text("PUBLIC KEY BLOCK", benKey.Value.Open)]).Select(k => k.Name.Split(' ')[0])));
        byte[] strange = OpenPgpKit.Packet(6, [4, 1, 2, 3, 4, 99, 1, 2, 3]);
        Is("beside one of a kind that is not known", "Ann", string.Join(' ', OpenPgpKey.OpenAll([.. OpenPgpKit.Packet(6, [3, 1, 2, 3, 4, 0, 0, 1, 0, 8, 255]), .. annKey.Value.Open]).Select(k => k.Name.Split(' ')[0])));
        Is("a key whose numbers are not known does nothing", "", Can(OpenPgpKey.Open(strange)));

        // Of a secret part whose kind is not known nobody can say where the secret begins, unless it says so itself: it must not go out with the public ones.
        var secret = RandomNumberGenerator.GetBytes(40);
        foreach (var made in new[] { annKey.Value, catKey.Value })
        {
            byte[] part = made.How.Version == 6 ? [6, 1, 2, 3, 4, 99, 0, 0, 0, 3, 7, 8, 9, 0, .. secret] : [4, 1, 2, 3, 4, 99, 7, 8, 9, 0, .. secret, 1, 2];
            var key = OpenPgpKey.Open([.. made.Secret, .. OpenPgpKit.Packet(7, part)], made.How.Passphrase);
            Is($"a secret part of a kind that is not known, version {made.How.Version}", "secret encrypts signs False", $"{Can(key)} {key.ToPublicArray().AsSpan().IndexOf(secret) >= 0}");
        }
        Refused<NotSupportedException>("a secret key of such a kind", () => OpenPgpKey.Open(OpenPgpKit.Packet(5, [4, 1, 2, 3, 4, 99, 7, 8, 9, 0, .. secret, 1, 2])));

        // Several with a passphrase each: the one that is given is for one of them.
        var ring = new[] { "one", "two", "three", "four" }.Select(p => OpenPgpKit.Make(new OpenPgpMaking { Name = p, Passphrase = p })).ToArray();
        byte[] all = [.. ring.SelectMany(k => k.Secret)];
        Is("the passphrase of the last of four", true, data.AsSpan().SequenceEqual(Opened(OpenPgpKit.Message(data, ring[3]), OpenPgpKey.OpenAll(all, "four")[3])));
        Is("which opens none of the others", "True", Refusal(() => Opened(OpenPgpKit.Message(data, ring[0]), OpenPgpKey.OpenAll(all, "four")[0])));
        Is("nor does one that is asked for alone take it", "True", Refusal(() => OpenPgpKey.Open(all, "four")));
        Is("the passphrase of none", "True", Refusal(() => OpenPgpKey.OpenAll(all, "five")));
        Is("a key without a name is known by its fingerprint", true, OpenPgpKey.Open(OpenPgpKit.Make(new OpenPgpMaking { Name = null }).Open) is { UserIds.Count: 0 } nameless && nameless.Name == nameless.Fingerprint);
    }

    /// <summary>Whether a wrong password or key is said to have been given; what else happened.</summary>
    static string Refusal(Action step)
    {
        try
        {
            step();
            return "none";
        }
        catch (PasswordException e)
        {
            return e.WrongPassword.ToString();
        }
    }

    /// <summary>What a key says of itself: what it is for, until when it is good, that it was taken back.</summary>
    void Uses()
    {
        static OpenPgpKey Key(OpenPgpMaking how) => OpenPgpKey.Open(OpenPgpKit.Make(how).Secret);
        const uint day = 86400;
        foreach (var version in new[] { 4, 6 })
        {
            var how = new OpenPgpMaking { Version = version, Main = "new25519", Beside = "new25519" };
            Is("as it is made", "secret encrypts signs", Can(Key(how)));
            Is("past its time", "secret", Can(Key(how with { Life = day })));
            Is("past its time, the one that encrypts", "secret signs", Can(Key(how with { BesideLife = day })));
            Is("not past it", "secret encrypts signs", Can(Key(how with { Life = day * 10000, BesideLife = day * 10001 })));
            Is("taken back", "secret taken back", Can(Key(how with { Back = true })));
            Is("the one that encrypts taken back", "secret signs", Can(Key(how with { BesideBack = true })));
            Is("not meant for signing", "secret encrypts", Can(Key(how with { Uses = 1 })));
            Is("not meant for anything but vouching for others", "secret signs", Can(Key(how with { BesideUses = 1 })));
            Is("without one that encrypts", "secret signs", Can(Key(how with { Beside = null })));
            Is("a second one that signs", "secret signs", Can(Key(how with { Uses = 1, BesideUses = 2 })));
            Is("a second one that signs, but does not say whose it is", "secret", Can(Key(how with { Uses = 1, BesideUses = 2, Agrees = false })));
            Is("made in the future", "secret", Can(Key(how with { Made = DateTimeOffset.UtcNow.AddDays(9) })));
        }
        var made = OpenPgpKit.Make(new OpenPgpMaking { Protection = "elsewhere", BesideUses = 2, Passphrase = Phrase });
        Is("the main secret part is elsewhere", "secret signs", Can(OpenPgpKey.Open(made.Secret, Phrase)));
        made = OpenPgpKit.Make(new OpenPgpMaking { Protection = "elsewhere", Beside = null });
        Is("and there is no other", "encrypts False signs False secret False locked False", OpenPgpKey.Open(made.Secret) is var key ? $"encrypts {key.CanEncrypt} signs {key.CanSign} secret {key.HasSecret} locked {key.IsLocked}" : "");
        made = OpenPgpKit.Make(new OpenPgpMaking());

        // Whoever puts another's signatures or other parts to a key does not change what it says.
        var other = OpenPgpKit.Make(new OpenPgpMaking { Name = "Eve", Back = true, BesideBack = true });
        var packets = OpenPgpPacket.Read(made.Open);
        var others = OpenPgpPacket.Read(other.Open);
        byte[] Together(params IEnumerable<OpenPgpPacket>[] all) => [.. all.SelectMany(a => a).SelectMany(p => p.ToArray())];
        Is("that another was taken back", "encrypts", Can(OpenPgpKey.Open(Together(packets[..1], others[1..2], packets[1..]))));
        Is("another's part that encrypts", "", Can(OpenPgpKey.Open(Together(packets[..3], others[4..]))));
        Is("without the signature of the name", "encrypts", Can(OpenPgpKey.Open(Together(packets[..2], packets[3..]))));
        Is("without the signature of the part that encrypts", "", Can(OpenPgpKey.Open(Together(packets[..4]))));
    }

    /// <summary>Opens a file of a kind and saves it again.</summary>
    static byte[] Again(string kind, byte[] file, OpenPgpKey? key, OpenDocumentSecurity security = default)
    {
        switch (kind)
        {
            case "spreadsheet":
                using (var book = key == null ? Workbook.Open(file) : Workbook.OpenWithKey(file, key))
                    return book.ToArray(WorkbookFormat.OpenDocument, security);
            case "presentation":
                using (var deck = key == null ? PresentationDocument.Open(file) : PresentationDocument.OpenWithKey(file, key))
                    return deck.ToArray(PresentationFormat.OpenDocument, security);
            default:
                using (var document = key == null ? WordDocument.Open(file) : WordDocument.OpenWithKey(file, key))
                    return document.ToArray(WordFormat.OpenDocument, security);
        }
    }

    static IReadOnlyList<PackageSignature> Read(byte[] file, OpenPgpKey key, SignatureTrust? trust = null)
    {
        using var document = WordDocument.OpenWithKey(file, key);
        return document.VerifySignatures(trust);
    }

    static string Manifest(byte[] file) => Encoding.UTF8.GetString(Entry(file, "META-INF/manifest.xml"));

    /// <summary>Files that are encrypted for the holders of keys: LibreOffice's and the engine's own.</summary>
    void Recipients(string folder)
    {
        var (ann, ben, cat) = (Secret(annKey.Value), Secret(benKey.Value), Secret(catKey.Value));
        var plain = Plain();
        foreach (var standard in new[] { true, false })
        {
            var what = standard ? "in the words of the standard" : "in LibreOffice's own words";
            var file = OpenPgpKit.Sealed(plain, standard, [annKey.Value, benKey.Value]);
            Is(what, "True True", string.Join(' ', new[] { ann, ben }.Select(k => Entry(Again("text", file, k), "content.xml").AsSpan().SequenceEqual(Entry(plain, "content.xml")))));
            Is(what + ": saved without a word it is not encrypted any more", "False Words", $"{Manifest(Again("text", file, ann)).Contains("encryption", StringComparison.Ordinal)} {(Encoding.UTF8.GetString(Entry(Again("text", file, ann), "content.xml")).Contains("Words to sign.", StringComparison.Ordinal) ? "Words" : "")}");
            Told(what + ": for another", true, () => WordDocument.OpenWithKey(file, cat).Dispose());
            Told(what + ": without a key", false, () => WordDocument.Open(file).Dispose());
            Told(what + ": with a password", false, () => WordDocument.Open(file, "secret").Dispose());
            Is(what + ": with the public part alone", "False", Refusal(() => WordDocument.OpenWithKey(file, Open(annKey.Value)).Dispose()));
            Is(what + ": with a key whose passphrase is missing", "False", Refusal(() => WordDocument.OpenWithKey(file, OpenPgpKey.Open(annKey.Value.Secret)).Dispose()));

            void Told(string which, bool wrong, Action step)
            {
                try
                {
                    step();
                    Is(which, "refused", "opened");
                }
                catch (PasswordException e)
                {
                    Is(which, $"{wrong} {annKey.Value.Name} {benKey.Value.Name}", $"{e.WrongPassword} {string.Join(' ', e.Keys)}");
                }
            }
        }
        Is("a file that is not encrypted opens with a key, too", true, Again("text", plain, ann).AsSpan().SequenceEqual(plain));
        byte[] locked, office;
        using (var document = WordDocument.Open(plain))
            (locked, office) = (document.ToArray(WordFormat.OpenDocument, "secret"), document.ToArray(WordFormat.OpenXml));
        Is("a file with a password does not", "False", Refusal(() => Again("text", locked, ann)));
        using (var document = WordDocument.OpenWithKey(office, ann))
            Is("a file of Office opens with a key as without", false, document.IsSigned);

        // The engine's own, of every kind of document, for each kind of key, and in both words by the version the file names.
        foreach (var kind in new[] { "text", "spreadsheet", "presentation" })
        {
            foreach (var version in new[] { "1.2", "1.3" })
            {
                var from = version == "1.3" ? Plain(kind) : Changed(Plain(kind), Text("META-INF/manifest.xml", "manifest:version=\"1.3\"", "manifest:version=\"1.2\""));
                var file = Again(kind, from, null, new OpenDocumentSecurity { Recipients = [Open(annKey.Value), Open(benKey.Value), Open(catKey.Value), Open(benKey.Value)] });
                Is($"a {kind} of version {version}", "True True True", string.Join(' ', new[] { ann, ben, cat }.Select(k => Entry(Again(kind, file, k), "content.xml").AsSpan().SequenceEqual(Entry(from, "content.xml")))));
                Is($"a {kind} of version {version}: its words", (3, version == "1.3"), (Manifest(file).Split(":CipherValue>").Length / 2, Manifest(file).Contains("<manifest:encrypted-key", StringComparison.Ordinal)));
                Is($"a {kind} of version {version}: nothing is left to be read", false, Entry(file, "content.xml").AsSpan().IndexOf("office:"u8) >= 0 || Entry(file, "Pictures/one.bin").AsSpan().SequenceEqual((byte[])[1, 2, 3, 4, 5]));
                var after = Again(kind, file, ann, new OpenDocumentSecurity { Recipients = [ben] });
                Is($"a {kind} of version {version}: saved for one", "True none", $"{Refusal(() => Again(kind, after, ann))} {Refusal(() => Again(kind, after, ben))}");
                Is($"a {kind} of version {version}: the older keys are gone", 1, Manifest(after).Split(":CipherValue>").Length / 2);
            }
        }

        // By the names of files, too.
        using (var document = WordDocument.Open(plain))
        using (var book = Workbook.Open(Plain("spreadsheet")))
        using (var deck = PresentationDocument.Open(Plain("presentation")))
        {
            var security = new OpenDocumentSecurity { Recipients = [ann] };
            foreach (var (name, save, open) in new (string, Action<string>, Action<string>)[]
            {
                ("a.odt", f => document.Save(f, security), f => WordDocument.OpenWithKey(f, ann).Dispose()), ("b.ott", f => document.Save(f, security), f => WordDocument.OpenWithKey(f, ann).Dispose()),
                ("c.ods", f => book.Save(f, security), f => Workbook.OpenWithKey(f, ann).Dispose()), ("d.ots", f => book.Save(f, security), f => Workbook.OpenWithKey(f, ann).Dispose()),
                ("e.odp", f => deck.Save(f, security), f => PresentationDocument.OpenWithKey(f, ann).Dispose()), ("f.odg", f => deck.Save(f, security), f => PresentationDocument.OpenWithKey(f, ann).Dispose()),
            })
            {
                var path = Path.Combine(folder, "key-" + name);
                save(path);
                Is(name, "none", Refusal(() => open(path)));
            }

            // What is not encrypted for the holders of keys.
            Refused<NotSupportedException>("with a password as well", () => document.ToArray(WordFormat.OpenDocument, security with { Password = "secret" }));
            Refused<NotSupportedException>("a file of Office", () => document.ToArray(WordFormat.OpenXml, security));
            Refused<NotSupportedException>("a workbook of Office", () => book.ToArray(WorkbookFormat.OpenXml, security));
            Refused<NotSupportedException>("slides of Office", () => deck.ToArray(PresentationFormat.OpenXml, security));
            foreach (var (name, save) in new (string, Action<string>)[] { ("x.fodt", f => document.Save(f, security)), ("x.fods", f => book.Save(f, security)), ("x.fodp", f => deck.Save(f, security)) })
            {
                Refused<NotSupportedException>(name, () => save(Path.Combine(folder, name)));
                Is(name + " was not written", false, File.Exists(Path.Combine(folder, name)));
            }
            using (var data = Workbook.Open(Database()))
                Refused<NotSupportedException>("a database", () => data.ToArray(WorkbookFormat.Database, security));
            foreach (var (what, how) in new[] { ("a key that is past its time", new OpenPgpMaking { Life = 60 }), ("one that was taken back", new OpenPgpMaking { Back = true }), ("one that only signs", new OpenPgpMaking { Beside = null }) })
                Refused<InvalidOperationException>(what, () => document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Recipients = [ann, Open(OpenPgpKit.Make(how))] }));
            Is("a list without any keys encrypts nothing", "", Said(document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Recipients = [] })));
        }
    }

    /// <summary>Signatures made with OpenPGP keys, by LibreOffice and by the engine.</summary>
    void SignedWithKeys()
    {
        var (ann, ben, cat) = (Secret(annKey.Value), Secret(benKey.Value), Secret(catKey.Value));
        var plain = Plain();
        static SignatureTrust Knowing(params OpenPgpKey[] keys) => new() { Keys = keys };
        static string All(PackageSignature one) => $"{one.State}: {string.Join(' ', one.Findings)}";
        const string alone = "Untrusted: Nobody who is trusted knows the OpenPGP key: it came with the file.";
        byte[] By(OpenPgpMade key, OdfSigning? how = null) => OdfSigningKit.Sign(plain, (how ?? new OdfSigning()) with { Key = key, Hash = "sha512" });

        // In the form LibreOffice 6.4 gave them, and in that of 6.1, which wrote text.
        foreach (var (what, file) in new[]
        {
            ("as LibreOffice signs", By(annKey.Value, new OdfSigning { Comment = "seen" })),
            ("as it did at first", By(annKey.Value, new OdfSigning { Comment = "seen", Packet = k => OpenPgpKit.Text("PUBLIC KEY BLOCK", k.Open), Value = (k, data) => OpenPgpKit.Text("SIGNATURE", OpenPgpKit.Sign(k, data)), Known = k => k.Name })),
        })
        {
            using var document = WordDocument.Open(file);
            var one = document.VerifySignatures().Single();
            Is(what, $"True {alone}", $"{document.IsSigned} {All(one)}");
            Is(what + ": whose it is", $"Ann Example <ann@example.org> {annKey.Value.Name} True 2024-05-07 07:08:09Z seen", $"{one.Signer} {one.Key?.Fingerprint} {one.Certificate == null} {one.Time:u} {one.Comment}");
            Is(what + ": to one who knows the key", "Valid: ", All(document.VerifySignatures(Knowing(ben, ann)).Single()));
            Is(what + ": to one who knows another", alone, All(document.VerifySignatures(Knowing(ben)).Single()));
            Is(what + ": a word changed", "Changed: content.xml was changed.", All(Read(Changed(file, Text("content.xml", "Words", "Wards")), trust: Knowing(ann)).Single()));
        }
        void Judged(string what, string wanted, byte[] file, SignatureTrust? trust = null) => Is(what, wanted, All(Read(file, trust: trust).Single()));
        Judged("without the key in the file", $"Unreadable: The OpenPGP key the signature was made with is not known: {annKey.Value.Name}.", By(annKey.Value, new OdfSigning { Packet = _ => [] }));
        Judged("which the host knows", "Valid: ", By(annKey.Value, new OdfSigning { Packet = _ => [] }), Knowing(ann));
        Judged("with another key in the file", $"Unreadable: The OpenPGP key the signature was made with is not known: {annKey.Value.Name}.", By(annKey.Value, new OdfSigning { Packet = _ => benKey.Value.Open }));
        Judged("a signature of something else", "Changed: The signature was not made with the OpenPGP key it names, or it was changed.", By(annKey.Value, new OdfSigning { Value = (k, _) => OpenPgpKit.Sign(k, [1, 2, 3]) }), Knowing(ann));
        Judged("another's name beside it", "Changed: The signature says that it was made with another key.", By(annKey.Value, new OdfSigning { Known = _ => benKey.Value.Name }), Knowing(ann));
        Judged("no signature, but bytes", "Changed: The signature was not made with the OpenPGP key it names, or it was changed.", By(annKey.Value, new OdfSigning { Value = (_, _) => [1, 2, 3] }));
        Judged("a signature of text", "Unreadable: The signature is made in a way that is not known.", By(annKey.Value, new OdfSigning { Value = (k, data) => OpenPgpKit.Sign(k, data, kind: 1) }));
        Judged("something important that is not known", "Unreadable: The signature is made in a way that is not known.", By(annKey.Value, new OdfSigning { Value = (k, data) => OpenPgpKit.Sign(k, data, said: [2, 0x80 | 100, 1]) }));
        Judged("something that is not", alone, By(annKey.Value, new OdfSigning { Value = (k, data) => OpenPgpKit.Sign(k, data, said: [2, 100, 1]) }));
        Judged("a signature older than its key", "Expired: The OpenPGP key is not good before 2024-05-06.", By(annKey.Value, new OdfSigning { Value = (k, data) => OpenPgpKit.Sign(k, data, k.How.Made.AddDays(-1)) }), Knowing(ann));
        Judged("a signature that was good for a day", "Expired: The OpenPGP key or the signature was good until 2024-05-08.", By(annKey.Value, new OdfSigning { Value = (k, data) => OpenPgpKit.Sign(k, data, said: [5, 3, 0, 1, 0x51, 0x80]) }), Knowing(ann));
        Judged("in SHA-1, by a key of RSA", alone, By(benKey.Value, new OdfSigning { Value = (k, data) => OpenPgpKit.Sign(k with { Main = Weaker(k.Main) }, data, hash: 2) }));

        // What the key says of itself.
        const uint week = 7 * 86400;
        var ends = OpenPgpKit.Make(new OpenPgpMaking { Life = week });
        Judged("a key past its time", "Expired: The OpenPGP key or the signature was good until 2024-05-13.", By(ends), Knowing(Open(ends)));
        Judged("which was good then", "Valid: ", By(ends), Knowing(Open(ends)) with { Time = new DateTimeOffset(2024, 5, 9, 0, 0, 0, TimeSpan.Zero) });
        Judged("a signature behind that time", "Expired: The OpenPGP key or the signature was good until 2024-05-13.", By(ends, new OdfSigning { Value = (k, data) => OpenPgpKit.Sign(k, data, Noon) }), Knowing(Open(ends)) with { Time = new DateTimeOffset(2024, 5, 9, 0, 0, 0, TimeSpan.Zero) });
        var gone = OpenPgpKit.Make(new OpenPgpMaking { Back = true });
        Judged("a key that was taken back", "Untrusted: The OpenPGP key was taken back by its holder on 2024-05-06.", By(gone), Knowing(Open(gone)));
        Judged("which only the host has heard of", "Untrusted: The OpenPGP key was taken back by its holder on 2024-05-06.", By(gone, new OdfSigning { Packet = Quiet }), Knowing(Open(gone)));
        Judged("and nobody else", alone, By(gone, new OdfSigning { Packet = Quiet }));
        var vouching = OpenPgpKit.Make(new OpenPgpMaking { Uses = 1 });
        Judged("a key that is not meant for signing", "Untrusted: The OpenPGP key is not meant for signing.", By(vouching), Knowing(Open(vouching)));
        foreach (var agrees in new[] { true, false })
        {
            var second = OpenPgpKit.Make(new OpenPgpMaking { Uses = 1, BesideUses = 2, Agrees = agrees });
            var file = By(second, new OdfSigning { Value = (k, data) => OpenPgpKit.Sign(k, data, beside: true) });
            Judged(agrees ? "by the second of its parts" : "which does not say that it is one", agrees ? "Valid: " : "Untrusted: The OpenPGP key is not meant for signing.", file, Knowing(Open(second)));
        }

        // Together with certificates, and of the macros.
        var both = OdfSigningKit.Sign(By(annKey.Value), new OdfSigning { Signer = Ben });
        Is("a key and a certificate", "Ann: Untrusted, Ben: Untrusted", Said(both));
        Is("trusted both", "Ann: Valid, Ben: Valid", Said(Read(both, trust: Trusting(Ben) with { Keys = [ann] })));

        // The engine's own.
        foreach (var kind in new[] { "text", "spreadsheet", "presentation" })
        {
            foreach (var (made, key) in new[] { (annKey, ann), (benKey, ben), (catKey, cat) })
            {
                var file = Again(kind, Plain(kind), null, new OpenDocumentSecurity { Signers = [new DocumentSigner(key) { Time = Noon, Comment = "seen & <found>" }] });
                using var opened = OdfPackage.Open(file);
                var one = OdfSigned.Of(opened)!.Read(Knowing(Open(made.Value))).Single();
                Is($"a {kind} signed by {key.Name}", $"Valid:  {key.Name} {made.Value.Name} 2026-03-04 12:00:00Z seen & <found>", $"{All(one)} {one.Signer} {one.Key?.Fingerprint} {one.Time:u} {one.Comment}");
                Is("in the words of LibreOffice", true, Encoding.UTF8.GetString(Entry(file, Document)) is var text && text.Contains("xmldsig-more#rsa-sha512\"", StringComparison.Ordinal) && text.Contains($"<PGPKeyID>{Convert.ToBase64String(Encoding.ASCII.GetBytes(key.Fingerprint + "\0"))}</PGPKeyID>", StringComparison.Ordinal));
                Is("no secret goes with it", false, made.Value.Main.Secret.Length > 0 && Convert.FromBase64String(Between(file, "<PGPKeyPacket>", "</PGPKeyPacket>")) is var packet && (packet.AsSpan().IndexOf(made.Value.Main.Secret) >= 0 || OpenPgpKey.Open(packet).HasSecret));
            }
        }
        using (var document = WordDocument.Open(Plain(macros: true)))
        {
            var file = document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [new DocumentSigner(ann), new DocumentSigner(Ben), new DocumentSigner(ben) { Scope = SignatureScope.Macros }] });
            Is("a key, a certificate, which goes first, and a key for the macros", "Ben: Valid, Ann: Valid, Ben of the macros: Valid", Said(Read(file, trust: Trusting(Ben) with { Keys = [ann, ben] })));
            Refused<ArgumentException>("the public part signs nothing", () => _ = new DocumentSigner(Open(annKey.Value)));
            Refused<PasswordException>("nor one whose passphrase is missing", () => _ = new DocumentSigner(OpenPgpKey.Open(annKey.Value.Secret)));
            Refused<ArgumentException>("nor one that was taken back", () => _ = new DocumentSigner(Secret(gone)));
            Refused<ArgumentException>("nor one past its time", () => _ = new DocumentSigner(Secret(ends)));
        }
        Is("signed by the second of its parts", "Ann: Valid", OpenPgpKit.Make(new OpenPgpMaking { Uses = 1, BesideUses = 2 }) is var two
            ? Said(Read(Again("text", plain, null, new OpenDocumentSecurity { Signers = [new DocumentSigner(Secret(two))] }), trust: Knowing(Open(two)))) : "");

        // Encrypted for the holders of keys and signed: the signature is of the file as it is enciphered, which one stays as it is while nothing changes.
        foreach (var version in new[] { "1.2", "1.3" })
        {
            var from = version == "1.3" ? plain : Changed(plain, Text("META-INF/manifest.xml", "manifest:version=\"1.3\"", "manifest:version=\"1.2\""));
            var security = new OpenDocumentSecurity { Recipients = [ann, ben], Signers = [new DocumentSigner(ann), new DocumentSigner(Ben)] };
            var file = Again("text", from, null, security);
            Is($"{version}: encrypted and signed", "Ben: Untrusted, Ann: Valid", Said(Read(file, ben, Knowing(ann))));
            using var document = WordDocument.OpenWithKey(file, ann);
            Is($"{version}: says that it is signed", true, document.IsSigned);
            Is($"{version}: saved unchanged for the same", true, document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Recipients = [ben, ann] }).AsSpan().SequenceEqual(file));
            Is($"{version}: and signed once more", "Ben: Untrusted, Ann: Untrusted, Ben: Untrusted", Said(Read(document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Recipients = [ben, ann], Signers = [new DocumentSigner(ben)] }), ann)));
            Is($"{version}: for one less", "", Said(Read(document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Recipients = [ann] }), ann)));
            Is($"{version}: for one more", "", Said(Read(document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Recipients = [ann, ben, cat] }), cat)));
            Is($"{version}: for nobody", "", Said(document.ToArray(WordFormat.OpenDocument)));
            Is($"{version}: an entry more", "Changed", string.Join(' ', Read(Changed(file, ("extra.txt", _ => [1])), ann).Select(s => s.State).Distinct()));
            Is($"{version}: a key taken out of the manifest", "Changed", string.Join(' ', Read(Changed(file, ("META-INF/manifest.xml", b => Encoding.UTF8.GetBytes(Without(Encoding.UTF8.GetString(b!))))), ann).Select(s => s.State).Distinct()));
            document.Insert(document.Beginning!.Value, 0, "New. ");
            var changed = document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Recipients = [ann, ben] });
            Is($"{version}: changed", " New.", $"{Said(Read(changed, ann))} {(Encoding.UTF8.GetString(Entry(Again("text", changed, ann), "content.xml")).Contains("New. Words", StringComparison.Ordinal) ? "New." : "")}");
        }
        foreach (var kind in new[] { "spreadsheet", "presentation" })
        {
            var file = Again(kind, Plain(kind), null, new OpenDocumentSecurity { Recipients = [cat], Signers = [new DocumentSigner(ann)] });
            Is($"a {kind}, encrypted and signed, saved unchanged", true, Again(kind, file, cat, new OpenDocumentSecurity { Recipients = [cat] }).AsSpan().SequenceEqual(file));
            Is($"a {kind}, encrypted and signed", "True Ann: Untrusted", kind == "spreadsheet" ? OfBook(file) : OfSlides(file));
        }
        string OfBook(byte[] file)
        {
            using var book = Workbook.OpenWithKey(file, cat);
            return $"{book.IsSigned} {Said(book.VerifySignatures())}";
        }
        string OfSlides(byte[] file)
        {
            using var deck = PresentationDocument.OpenWithKey(file, cat);
            return $"{deck.IsSigned} {Said(deck.VerifySignatures())}";
        }

        // Macros that are signed: the file is enciphered as a whole then, as LibreOffice does it.
        var macros = OdfSigningKit.Sign(Plain(macros: true), new OdfSigning { Signer = Ben, Macros = true });
        var whole = Again("text", macros, null, new OpenDocumentSecurity { Recipients = [ann, cat] });
        Is("signed macros, encrypted", "True Ben of the macros: Untrusted", $"{Has(whole, OdfPackage.WholeName)} {Said(Read(whole, cat))}");
        Told(() => Read(whole));
        whole = Again("text", macros, null, new OpenDocumentSecurity { Recipients = [ann, cat], Signers = [new DocumentSigner(ben)] });
        Is("and the document signed", "Ben: Untrusted, Ben of the macros: Untrusted", Said(Read(whole, ann)));
        Is("saved unchanged", true, Again("text", whole, cat, new OpenDocumentSecurity { Recipients = [cat, ann] }).AsSpan().SequenceEqual(whole));

        void Told(Action step)
        {
            try
            {
                step();
                Is("the whole without a key", "refused", "opened");
            }
            catch (PasswordException e)
            {
                Is("the whole without a key", $"{annKey.Value.Name} {catKey.Value.Name}", string.Join(' ', e.Keys));
            }
        }

        // A key without the word that it was taken back: the packet behind the first one.
        static byte[] Quiet(OpenPgpMade key) => [.. OpenPgpPacket.Read(key.Open).Where((_, i) => i != 1).SelectMany(p => p.ToArray())];

        static string Between(byte[] file, string from, string to)
        {
            var text = Encoding.UTF8.GetString(Entry(file, Document));
            var at = text.IndexOf(from, StringComparison.Ordinal) + from.Length;
            return text[at..text.IndexOf(to, at, StringComparison.Ordinal)];
        }

        static string Without(string manifest)
        {
            var own = manifest.Contains("<loext:encrypted-key>", StringComparison.Ordinal) ? "loext" : "manifest";
            var (from, end) = (manifest.LastIndexOf($"<{own}:encrypted-key>", StringComparison.Ordinal), $"</{own}:encrypted-key>");
            return manifest.Remove(from, manifest.LastIndexOf(end, StringComparison.Ordinal) + end.Length - from);
        }
    }

    /// <summary>The same pair, which signs digests of SHA-1.</summary>
    static OpenPgpPair Weaker(OpenPgpPair pair)
    {
        // The numbers of the kit's keys: the exponent, and the two primes.
        var fields = new OpenPgpFields([.. pair.Open, .. pair.Secret]);
        var (n, e, d, q, p, inverse) = (fields.Integer(), fields.Integer(), fields.Integer(), fields.Integer(), fields.Integer(), fields.Integer());
        static System.Numerics.BigInteger Number(byte[] bytes) => new(bytes, true, true);
        byte[] Rest(byte[] prime) => Sized((Number(d) % (Number(prime) - 1)).ToByteArray(true, true), 128);
        static byte[] Sized(byte[] bytes, int size) => [.. new byte[size - bytes.Length], .. bytes];
        var rsa = RSA.Create(new RSAParameters { Modulus = Sized(n, 256), Exponent = e, D = Sized(d, 256), P = Sized(p, 128), Q = Sized(q, 128), DP = Rest(p), DQ = Rest(q), InverseQ = Sized(inverse, 128) });
        return pair with { Sign = digest => OpenPgpKit.Integer(rsa.SignHash(digest, HashAlgorithmName.SHA1, RSASignaturePadding.Pkcs1)) };
    }

    /// <summary>Keys, messages and manifests made to mislead or to keep a reader busy, and damaged ones: they end in the exceptions of the engine, and soon.</summary>
    void HostileKeys()
    {
        var (ann, ben) = (Secret(annKey.Value), Secret(benKey.Value));
        // Far more time than any of it takes: a busy machine is no reason to complain.
        void Ends<T>(string what, Action step) where T : Exception
        {
            var watch = Stopwatch.StartNew();
            Refused<T>(what, step);
            Is(what + ", soon", true, watch.Elapsed < TimeSpan.FromMinutes(1));
        }
        void Bad(string what, byte[] key) => Ends<InvalidDataException>("a key: " + what, () => OpenPgpKey.OpenAll(key, Phrase));
        byte[] Main(int algorithm, params byte[][] numbers) => OpenPgpKit.Packet(6, [4, 1, 2, 3, 4, (byte)algorithm, .. numbers.SelectMany(n => n)]);
        byte[] Large(int bytes, byte last = 1) => OpenPgpKit.Integer([0x80, .. RandomNumberGenerator.GetBytes(bytes - 2), last]);
        Bad("nothing", []);
        Bad("text", Encoding.ASCII.GetBytes("No key"));
        Bad("text that only begins as one", Encoding.ASCII.GetBytes("-----BEGIN PGP PUBLIC KEY BLOCK-----\n\n!!!!"));
        Bad("an archive", Plain());
        Bad("cut short", annKey.Value.Secret[..^300]);
        Bad("a packet longer than there is", [0xC6, 255, 255, 255, 255, 255, 1, 2, 3]);
        Bad("a packet in pieces without an end", [0xC6, .. Enumerable.Repeat((byte)0xE0, 100_000)]);
        Bad("packets without number", [.. annKey.Value.Open, .. Enumerable.Repeat((byte[])[0xC2, 0], 300_000).SelectMany(p => p)]);
        Bad("parts without number", [.. annKey.Value.Open, .. Enumerable.Repeat(OpenPgpKit.Packet(14, OpenPgpPacket.Read(annKey.Value.Open)[^2].Body), 5000).SelectMany(p => p)]);
        Bad("a modulus of 100000 bits", Main(1, [255, 255, .. RandomNumberGenerator.GetBytes(8192)], [0, 2, 3]));
        Bad("a modulus of nothing", Main(1, [0, 0], [0, 2, 3]));
        Bad("an even modulus", Main(1, Large(256, 2), [0, 2, 3]));
        Bad("an exponent as large as the modulus", Main(1, Large(256), Large(256)));
        Bad("a number longer than its packet", Main(1, [0xFF, 0xF8, 1, 2], [0, 2, 3]));
        Bad("a point that is none of its curve", Main(19, Convert.FromHexString("082A8648CE3D030107"), OpenPgpKit.Integer([4, .. RandomNumberGenerator.GetBytes(64)])));
        Bad("the point that is no point", Main(19, Convert.FromHexString("082A8648CE3D030107"), OpenPgpKit.Integer([0])));
        Bad("DSA beyond what there is", Main(17, Large(2048), Large(32), Large(2048), Large(2048)));
        Ends<NotSupportedException>("a key: a curve nobody has", () => OpenPgpKey.Open(Main(19, [3, 1, 2, 3], OpenPgpKit.Integer([4, 1, 2]))));
        Ends<NotSupportedException>("a key: a version nobody has", () => OpenPgpKey.Open(OpenPgpKit.Packet(6, [9, 1, 2, 3, 4, 1])));

        // Secret keys whose passphrase would be worked on for hours.
        var open = OpenPgpPacket.Read(annKey.Value.Open)[0].Body;
        void Protected(string what, params byte[] about) => Ends<InvalidDataException>("a passphrase: " + what, () => OpenPgpKey.Open(OpenPgpKit.Packet(5, [.. open, .. about, .. new byte[64]]), Phrase));
        Protected("a memory of 2 to the 31st", [254, 9, 4, .. new byte[16], 1, 4, 31]);
        Protected("255 times through two gigabytes", [254, 9, 4, .. new byte[16], 255, 4, 21]);
        Protected("not at all", [254, 9, 4, .. new byte[16], 0, 4, 16]);
        Protected("less memory than lanes", [254, 9, 4, .. new byte[16], 1, 64, 5]);
        Ends<PasswordException>("a passphrase: the most there is of the older way", () => OpenPgpKey.Open(OpenPgpKit.Packet(5, [.. open, 254, 9, 3, 8, .. new byte[8], 255, .. new byte[80]]), Phrase));
        Ends<InvalidDataException>("secret numbers of another key", () =>
        {
            var wrong = OpenPgpKit.Integer(RandomNumberGenerator.GetBytes(32));
            var key = OpenPgpKey.Open(OpenPgpKit.Packet(5, [.. open, 0, .. wrong, .. Sum(wrong)]));
            key.Unlocked(key.Find(annKey.Value.Fingerprint)!);
        });

        // Messages.
        var session = RandomNumberGenerator.GetBytes(32);
        var data = "What is to be known."u8.ToArray();
        void Message(string what, byte[] message) => Ends<InvalidDataException>("a message: " + what, () => Opened(message, ann));
        var sent = OpenPgpKit.Sent(annKey.Value, session);
        Message("nothing", []);
        Message("no message", annKey.Value.Open);
        Message("nothing within", sent);
        Message("of nothing", [.. sent, .. OpenPgpKit.Closed(session, [])]);
        Message("the key of another session", [.. sent, .. OpenPgpKit.Closed(RandomNumberGenerator.GetBytes(32), OpenPgpKit.Content(data))]);
        Message("a byte changed", [.. OpenPgpKit.Message(data, annKey.Value)[..^5], 1, 2, 3, 4, 5]);
        Message("cut short", OpenPgpKit.Message(data, annKey.Value)[..^5]);
        Message("a hundred megabytes packed", [.. sent, .. OpenPgpKit.Closed(session, OpenPgpKit.Content(new byte[100_000_000], packed: 2))]);
        Message("packed ten times", [.. sent, .. OpenPgpKit.Closed(session, OpenPgpKit.Content(data, packed: 10))]);
        Message("one key a thousand times", [.. Enumerable.Repeat(OpenPgpKit.Sent(annKey.Value with { Beside = annKey.Value.Beside! with { Close = (_, _, _) => annKey.Value.Beside!.Close!(new byte[31], new byte[20], true) } }, session), 1000).SelectMany(p => p), .. OpenPgpKit.Closed(session, OpenPgpKit.Content(data))]);
        Ends<NotSupportedException>("a message: with nothing that tells whether it was changed", () => Opened([.. sent, .. OpenPgpKit.Packet(9, new byte[100])], ann));
        var newer = OpenPgpKit.Message(data, catKey.Value);
        var pieces = OpenPgpPacket.Read(newer);
        Ends<InvalidDataException>("a message: pieces larger than they may be", () => Opened([.. pieces[0].ToArray(), .. OpenPgpKit.Packet(18, [.. pieces[1].Body[..3], 200, .. pieces[1].Body[4..]])], Secret(catKey.Value)));
        Ends<InvalidDataException>("a message: the last piece taken away", () => Opened([.. pieces[0].ToArray(), .. OpenPgpKit.Packet(18, pieces[1].Body[..^16])], Secret(catKey.Value)));

        // Manifests.
        void Manifested(string what, byte[] file) => Ends<InvalidDataException>("a manifest: " + what, () => Again("text", file, ann));
        Manifested("a key that is none", OpenPgpKit.Sealed(Plain(), true, [annKey.Value], (_, to) => OpenPgpKit.Message([1, 2, 3], to)));
        Manifested("no message", OpenPgpKit.Sealed(Plain(), true, [annKey.Value], (_, _) => [1, 2, 3]));
        Manifested("another key than the entries were enciphered with", OpenPgpKit.Sealed(Plain(), true, [annKey.Value], (_, to) => OpenPgpKit.Message(new byte[32], to)));
        Manifested("no key at all", Changed(OpenPgpKit.Sealed(Plain(), true, [annKey.Value]), ("META-INF/manifest.xml", b => Bytes(Encoding.UTF8.GetString(b!) is var text ? text[..text.IndexOf("<manifest:encrypted-key", StringComparison.Ordinal)] + text[(text.LastIndexOf("</manifest:encrypted-key>", StringComparison.Ordinal) + 25)..] : ""))));
        Is("a manifest: a key that is none before one that is", "none", Refusal(() => Again("text", OpenPgpKit.Sealed(Plain(), true, [benKey.Value, annKey.Value], (key, to) => to == benKey.Value ? [1, 2, 3] : OpenPgpKit.Message(key, to)), ann)));
        Ends<InvalidDataException>("a manifest: a password worked on for days", () => WordDocument.Open(Argon(10_000_000, 1 << 21, 4), "secret").Dispose());
        Ends<InvalidDataException>("a manifest: a password with less memory than lanes", () => WordDocument.Open(Argon(1, 8, 4), "secret").Dispose());

        // Signatures.
        string Judged(Func<OpenPgpMade, byte[]>? packet = null, Func<OpenPgpMade, byte[], byte[]>? value = null) => string.Join(' ', Read(OdfSigningKit.Sign(Plain(), new OdfSigning
        {
            Key = annKey.Value, Hash = "sha512", Packet = packet ?? (k => k.Open), Value = value ?? ((k, d) => OpenPgpKit.Sign(k, d)),
        })).Select(s => s.State));
        Is("a signature: a key that is none", "Unreadable", Judged(packet: _ => [1, 2, 3]));
        Is("a signature: a key cut short", "Unreadable", Judged(packet: k => k.Open[..40]));
        Is("a signature: none", "Changed", Judged(value: (_, _) => []));
        Is("a signature: that of a name instead", "Unreadable", Judged(value: (k, _) => k.Open));
        Is("a signature: a version nobody has", "Unreadable", Judged(value: (_, _) => OpenPgpKit.Packet(2, [9, 0, 1, 8])));
        Is("a signature: cut short", "Changed", Judged(value: (k, d) => OpenPgpKit.Packet(2, OpenPgpPacket.Read(OpenPgpKit.Sign(k, d))[0].Body[..^40])));
        Is("a signature: a key that says a thousand things of itself", "Untrusted", Judged(packet: k => [.. k.Open, .. Enumerable.Repeat(OpenPgpPacket.Read(k.Open)[2].ToArray(), 1000).SelectMany(p => p)]));

        // What a key says of itself is held against it as often as is needed for a file, not a million times: then it says nothing any more.
        var tries = new SignatureTries();
        Is("a signature: a key that came with it", "encrypts", Can(OpenPgpKey.Carried(annKey.Value.Open, tries)!));
        Is("a signature: how often the keys of a file are tried", 300 - 2, Enumerable.Range(0, 1000).Count(_ => tries.Take()));
        Is("a signature: a key that came with it after that", "", Can(OpenPgpKey.Carried(annKey.Value.Open, tries)!));

        // Signatures with keys of 16384 bits: to look whether such a number could be a key's would take ten seconds for each.
        Soon("twenty signatures with the largest keys there are", Twenty(OdfSigningKit.Sign(Plain(), new OdfSigning { Key = OpenPgpKit.Make(new OpenPgpMaking { Main = "huge", Beside = null }), Hash = "sha512" })));
        using (var key = RSA.Create(2048))
        {
            using var large = LargeCertificate(key);
            var text = Encoding.UTF8.GetString(Entry(OdfSigningKit.Sign(Plain(), new OdfSigning { Signer = Ann }), Document));
            text = text.Replace(Convert.ToBase64String(Ann.RawData), Convert.ToBase64String(large.RawData), StringComparison.Ordinal);
            var at = text.IndexOf("<SignatureValue>", StringComparison.Ordinal) + 16;
            text = text[..at] + Convert.ToBase64String([1, .. RandomNumberGenerator.GetBytes(2047)]) + text[text.IndexOf("</SignatureValue>", StringComparison.Ordinal)..];
            Soon("twenty signatures with certificates of such keys", Twenty(Changed(Plain(), (Document, _ => Bytes(text)))));
        }

        void Soon(string what, byte[] signatures)
        {
            var watch = Stopwatch.StartNew();
            Is(what, "20 Changed", Read(signatures) is var all ? $"{all.Count} {string.Join(' ', all.Select(s => s.State).Distinct())}" : "");
            Is(what + ", soon", true, watch.Elapsed < TimeSpan.FromMinutes(1));
        }

        static byte[] Twenty(byte[] file) => Changed(file, (Document, b => Bytes(Encoding.UTF8.GetString(b!) is var text && text.IndexOf("<Signature ", StringComparison.Ordinal) is var at && text.LastIndexOf("</document", StringComparison.Ordinal) is var end
            ? text[..at] + string.Concat(Enumerable.Repeat(text[at..end], 20)) + text[end..] : "")));

        // Bytes changed at random, always the same ones: nothing but the exceptions of the engine.
        var random = new Random(20261229);
        foreach (var made in new[] { annKey.Value, benKey.Value, catKey.Value, OpenPgpKit.Make(new OpenPgpMaking { Main = "p256", Beside = "p521" }) })
        {
            var (key, message, signature) = (Secret(made), OpenPgpKit.Message(data, made), OpenPgpKit.Sign(made, data));
            var part = key.Find(made.Fingerprint)!;
            for (var i = 0; i < 100; i++)
            {
                Survives(made.Open, b => Can(OpenPgpKey.OpenAll(b)[0]));
                Survives(message, b => Opened(b, key) is { } plain && !plain.AsSpan().SequenceEqual(data) ? throw new InvalidOperationException("Another content.") : "");
                Survives(signature, b => new OpenPgpSignature(OpenPgpPacket.Read(b)[0].Body).Holds(part, data).ToString());
            }
        }

        void Survives(byte[] bytes, Func<byte[], string> use)
        {
            var other = bytes.ToList();
            for (var n = random.Next(1, 4); n > 0; n--)
            {
                var at = random.Next(other.Count);
                switch (random.Next(4))
                {
                    case 0:
                        other[at] = (byte)random.Next(256);
                        break;
                    case 1:
                        other[at] = 255;
                        break;
                    case 2:
                        other.RemoveRange(at, Math.Min(other.Count - at - (at == 0 ? 1 : 0), random.Next(1, 40)));
                        break;
                    default:
                        other.InsertRange(at, other.GetRange(0, Math.Min(other.Count, random.Next(1, 200))));
                        break;
                }
            }
            var how = "";
            try
            {
                use([.. other]);
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or PasswordException)
            {
                // As it should.
            }
            catch (Exception e)
            {
                how = e.ToString();
            }
            Is("bytes changed at random", "", how);
        }
    }

    static byte[] Sum(byte[] bytes) => [(byte)(bytes.Sum(b => b) >> 8), (byte)bytes.Sum(b => b)];

    /// <summary>A file that wants its password to be worked on in such a way.</summary>
    static byte[] Argon(int rounds, int memory, int lanes)
    {
        using var document = WordDocument.Open(OdfSigningKit.Sign(Plain(macros: true), new OdfSigning { Signer = Ben, Macros = true }));
        return Changed(document.ToArray(WordFormat.OpenDocument, "secret"),
            Text("META-INF/manifest.xml", "argon2-iterations=\"3\"", $"argon2-iterations=\"{rounds}\""), Text("META-INF/manifest.xml", "argon2-memory=\"65536\"", $"argon2-memory=\"{memory}\""), Text("META-INF/manifest.xml", "argon2-lanes=\"4\"", $"argon2-lanes=\"{lanes}\""));
    }

    /// <summary>A certificate of a key of 16384 bits nobody has the secret of.</summary>
    internal static X509Certificate2 LargeCertificate(RSA authority)
    {
        var writer = new System.Formats.Asn1.AsnWriter(System.Formats.Asn1.AsnEncodingRules.DER);
        using (writer.PushSequence())
        {
            writer.WriteIntegerUnsigned([0x80, .. RandomNumberGenerator.GetBytes(2046), 1]);
            writer.WriteIntegerUnsigned([127, .. RandomNumberGenerator.GetBytes(6), 1]);
        }
        var key = new PublicKey(new Oid("1.2.840.113549.1.1.1"), new AsnEncodedData([5, 0]), new AsnEncodedData(writer.Encode()));
        var name = new X500DistinguishedName("CN=Large");
        return new CertificateRequest(name, key, HashAlgorithmName.SHA256).Create(name, X509SignatureGenerator.CreateForRSA(authority, RSASignaturePadding.Pkcs1), Noon.AddYears(-1), Noon.AddYears(9), [1, 2, 3]);
    }
}
