# Signatures

A digital signature tells who signed a file, and whether the file is still what was signed. FreeSlate checks, makes and removes
the signatures of Word, Excel and PowerPoint files (`.docx`, `.xlsx`, `.xlsb`, `.pptx`, their templates and the files with
macros), puts signature lines into documents and sheets, and does the same for macros, which are signed by themselves.

Files of OpenDocument are signed through the same classes, as [their guide](opendocument.md#passwords-keys-and-signatures)
tells. PDF files have [classes of their own](pdf.md).

The engine looks for nothing in the stores of the machine and asks no service. The program brings the certificate with its key
and says whom to trust.

- [Checking](#checking)
- [Signing](#signing)
- [Signature lines](#signature-lines)
- [Macros](#macros)
- [Saving a signed file](#saving-a-signed-file)
- [What a signature covers](#what-a-signature-covers)
- [How it is checked](#how-it-is-checked)
- [What is missing](#what-is-missing)

## Checking

```csharp
using FreeSlate;
using FreeSlate.Opc;

foreach (var signature in OfficeSignatures.Verify(File.ReadAllBytes("signed.docx")))
    Console.WriteLine($"{signature.Signer}: {signature.State}, {signature.Comment}");   // Ann Example: Untrusted, Approved after the meeting

var trust = new SignatureTrust { Roots = [new SignerCertificate(File.ReadAllBytes("authority.cer"))] };
using (var contract = WordDocument.Open("signed.docx"))
    Console.WriteLine($"{contract.IsSigned} {contract.VerifySignatures(trust)[0].State}");   // True Valid
```

`OfficeSignatures` takes the bytes of a file. An open document, workbook or presentation has `IsSigned` and `VerifySignatures`,
which tell of the file it was opened from.

| `State` | The file | The signer | Office says |
|---|---|---|---|
| `Valid` | is what was signed | is vouched for by somebody in `SignatureTrust` | valid signature |
| `Untrusted` | is what was signed | is not known | recoverable signature |
| `Expired` | is what was signed | has a certificate that has run out, or is not good yet | recoverable signature |
| `Changed` | is not what was signed | | invalid signature |
| `Unreadable` | | cannot be told: the signature is damaged, or made in a way that is not known | invalid signature |

`Findings` says in sentences what speaks against a signature, for instance which part was changed. The other properties give what
the signer said (`Time`, `Comment`, `Commitment`, `Role`, `Place`), the `Certificate`, and the parts that were signed
(`SignedParts`).

`SignatureTrust` names the authorities the program trusts. On a desktop it can take them from the machine's store (`X509Store`).
Lists of revoked certificates are not looked up.

## Signing

```csharp
using System.Security.Cryptography.X509Certificates;

using var certificate = X509CertificateLoader.LoadPkcs12FromFile("ann.pfx", "her password");
var ann = new DocumentSigner(certificate) { Comment = "Approved after the meeting", Commitment = SignatureCommitment.Approved };
File.WriteAllBytes("signed.docx", OfficeSignatures.Sign(File.ReadAllBytes("contract.docx"), ann));

using (var contract = WordDocument.Open("contract.docx"))        // or an open document, when it is saved
{
    contract.Insert(contract.Beginning!.Value, 0, "New: ");
    contract.Save("signed.docx", new OpenDocumentSecurity { Signers = [ann] });
}
```

Keys of RSA and of the curves P-256, P-384 and P-521 sign. A key the program cannot hand over, on a card, at a service or in a
browser, signs through a function: `new DocumentSigner(certificate, bytes => ...)`. Several people sign one after the other, and
new signatures leave the old ones as they are. An encrypted file is signed with its password at hand and stays encrypted.
`OfficeSignatures.Remove` takes away all signatures or one of them.

A signature counts as long as its certificate does, and longer where an authority the program trusts has stamped the time on it.
The program asks the authority, here with Microsoft's package `System.Security.Cryptography.Pkcs`:

```csharp
byte[] Stamp(byte[] signature)
{
    var request = Rfc3161TimestampRequest.CreateFromData(signature, HashAlgorithmName.SHA256, requestSignerCertificates: true);
    var question = new ByteArrayContent(request.Encode());
    question.Headers.ContentType = new("application/timestamp-query");
    using var answer = http.PostAsync("https://stamps.example.com", question).GetAwaiter().GetResult();
    return answer.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
}
var stamped = OfficeSignatures.Sign(File.ReadAllBytes("contract.docx"), new DocumentSigner(certificate) { TimeStamp = Stamp });
Console.WriteLine(OfficeSignatures.Verify(stamped)[0].StampedBy?.Name);   // Clock Example
```

Office changes some files as it opens them, and then takes its own change for one made after the signature. So a file gets these
things before its first signature:

- Content controls get the text of the data they are bound to, and the id of these data where several could be meant.
- A presentation without view settings gets them.
- A link to a place in the same file is written the way other programs write it, which Office reads alike.
- Relationships that lead nowhere go, where nothing names them, and those without an id get one.
- A sheet gets an identity of its own where another sheet has the same (`xr:uid`), which happens when sheets are added or copied.
- A map of XML data that is bound to a file says so in the words of Excel (`true` for `1`).
- A part with an apostrophe in its name gets another name, since Office finds an error in every signature on such a part.

Where a file cannot be signed so that Office agrees, `Sign` throws an `InvalidOperationException` with the reason, for instance
when a picture is missing that the document names.

## Signature lines

```csharp
Guid line;
using (var contract = WordDocument.Open("contract.docx"))
{
    line = contract.InsertSignatureLine(contract.Beginning!.Value, 0, "Ann Example", "Head of Examples");
    contract.Save("contract.docx");
}
var signed = OfficeSignatures.Sign(File.ReadAllBytes("contract.docx"), new DocumentSigner(certificate) { Line = line, Picture = File.ReadAllBytes("hand.png") });
foreach (var place in OfficeSignatures.Lines(signed))
    Console.WriteLine($"{place.Signer}: {OfficeSignatures.Verify(signed).Any(s => s.Line == place.Id)}");   // Ann Example: True
```

On a sheet `Worksheet.AddSignatureLine` puts one in, and a macro does it with `ActiveWorkbook.Signatures.AddSignatureLine`. What
stands on the line is the signer's name, another text (`DocumentSigner.Text`) or a picture, of the signer's hand for instance.

A signed line looks as in Word and Excel: the name or the picture, who signed by the certificate, and a note in red where the
signer is not known or something was changed. The property `SignatureTrust` of the document or workbook says whom to trust.
Once a document is changed its lines show as not signed, since it loses its signatures when it is saved.

## Macros

```csharp
var tools = OfficeSignatures.Sign(File.ReadAllBytes("tools.xlsm"), new DocumentSigner(certificate) { Scope = SignatureScope.Macros });
foreach (var signature in OfficeSignatures.VerifyMacros(tools))
    Console.WriteLine($"{signature.Kind}: {signature.Signer}, {signature.Judge(trust)}");   // Legacy: Ann Example, Valid, then Agile and V3
```

A project gets a signature of every generation: the one all versions of Office know, that of Office 2013 and that of Office 2021.
They cover the macros alone and stay good when the rest of the file is changed. A file whose macros were changed is saved without
them. The certificate has to be one for signing programs, or one that names no purpose at all.

`VerifyMacros` tells more than Excel does, whose `Workbook.VBASigned` is true for every signature a file has, also for a broken
one. An open workbook has the same in `Workbook.Macros.Signatures`.

## Saving a signed file

A signed file that is saved unchanged keeps its signatures, byte for byte. One that was changed is saved without them, as by
Office. Undoing the change brings them back. Programs that want to warn their users before the first change ask `IsSigned`.

## What a signature covers

It covers what makes up the document: texts, sheets, slides, pictures, styles, settings, macros. Office leaves out some parts: the
document's properties, its preview picture, its custom XML data, the signatures of its macros, and everything of a kind it does
not know. Those can be changed in a signed file without anybody being told. The engine covers and leaves out the same. Where
something is not covered that should be, as if it had been slipped in later, it calls the signature `Changed`.

The signatures are made as Office makes them: XML signatures with digests of SHA-256, the certificate and the time signed with
them (XAdES-EPES), and the properties Office adds.

## How it is checked

Only Office can say what Office takes for a valid signature. So Word, Excel and PowerPoint (16.0.20625) were asked through their
object models (`Document.Signatures` and its relatives), which tell apart whether the file was changed and whether the
certificate is trusted:

| Asked of Office | Answers |
|---|---|
| 383 kinds of relationships put into a signed file, to learn which ones have to be signed | the engine says the same |
| 437 kinds of parts in letters of their own, since a signature has to write a kind as Office does, whatever the file says | the same |
| 213 signatures of other forms: other certificates and digests, lists and names written otherwise, damaged parts | the same but for those below |
| 5,832 files of other projects, signed by the engine as they are | valid in all 5,727 that Office opens, but for 4 workbooks with option buttons |
| 1,322 of these files changed and signed by the engine, 1,185 it made of files of other formats, and 765 binary workbooks | the same, but for 4 with option buttons |
| 3,833 files the engine made from nothing or with one change each, for most of what it can do | the same, but for 5 with option buttons |
| 107 documents with content controls, whose texts Word may fill anew | the same |
| 12 files encrypted with a password: signed before or after, changed since, or not signed | the same |
| three files signed by Word, Excel and PowerPoint | valid, with a certificate that has run out |

`XlsxCheck small signatures` holds the engine to what was found out. The certificates were made for the tests and are in no store
of the machine.

The engine is stricter than Office in a few things, each of them a way to show a reader something the signer never saw:

- The list of the signed parts has to be signed itself. Office calls a signature valid that does not cover it.
- Whatever else a signature says of the file has to be true, also in a second list, which Office passes over.
- Digests of MD5 do not count, nor does a signature with a document type declaration.
- A relationship of a type Office does not know must be signed where the engine would follow it. Else a second document could
  stand in front of the signed one, or a picture in a place that was empty, in whatever way the signed part writes the id of it.

A file can also be made so that its signature asks for work without end: one large part named a hundred thousand times, or a
content control that looks for its data by a path that goes through them again and again. The engine counts such work and stops
where there is too much of it, which happened with none of some 6,000 real files; it says then that the signature cannot be
checked, or does not hold.

## What is missing

- Excel calls every signature broken on a workbook that has an option button among its form controls, also on one it has saved
  itself. Of one workbook with module sheets of Excel 95 it says now this, now that. Nothing can be done about it in the file.
- How Office draws a line signed by somebody it trusts was not measured, since no certificate was put into its stores; nor was
  how long it lets a signature with a time stamp count.
- Lines in the newer markup of Office (`a15:signatureLine`), which was found in no file so far, are listed, but drawn as not
  signed. The note on a signed line is in German or English.
- `.doc`, `.xls` and `.ppt` files are not signed. Of `.xls` files the signatures of the macros are read.
- Lists of revoked certificates are not looked up.
