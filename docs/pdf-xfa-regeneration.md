# First-open XFA regeneration

The catalog flag in both editions of ISO 32000 §7.7.2 is a request to derive a presentation from the XFA form. PDF 2.0 deprecates the flag and XFA. The [XFA specification, p. 21](https://pdfa.org/norm-refs/XFA-3_3.pdf#page=21) describes the relationship between stored PDF pages and a dynamic form. A document can contain useful artwork, annotations or signed revisions even when the flag is true. Applications choose explicitly whether to show a separate regenerated view.

## Selecting a view

```csharp
using var document = PdfDocument.OpenWithXfaRendering(
    source, notice => permitReplacement && !notice.HasAnnotations,
    password: password, token: cancellationToken);
if (document.XfaRendering == PdfXfaRenderingStatus.Rendered)
    ShowGeneratedPresentationIndicator();
```

The example keeps annotated pages. An application can approve replacement even for populated or annotated pages after informing the user. The notice reports the PDF version, stored page count and presence of content or annotation entries before reading the layout or offering an opening event. An approved view changes the in-memory page list only. The caller retains the source stream. Rendering does not save dataset edits or replace signed bytes. A signature on the stored document cannot attest to a script-generated screen presentation.

| Condition in explicit mode | Result |
| --- | --- |
| Missing, null or false flag | `NotRequested` preserves the stored view, including placeholders. |
| Non-Boolean value or requested form absent | `InvalidFlag` or `MissingForm` preserves the stored view. |
| Presentation prohibited or script delivery would violate copy permissions | `Restricted` prevents both approvals. |
| The application declines replacement | `Declined` keeps the stored view. |
| An opening program is refused | `ScriptDeclined` discards the candidate presentation. |
| The template, host reply, validation or bounded layout fails | `InvalidLayout` restores the stored pages. |
| Successful regeneration | `Rendered` displays the generated pages. |

Cancellation and unexpected host exceptions abort the open. The caller owns and disposes any host even when opening fails. The application must isolate the host and withhold effects until it accepts the result. Discarding a view cannot undo outside effects of a third-party host.

The ordinary `PdfDocument.Open` retains its compatibility behavior for blank pages and recognized placeholders. Existing PDF artwork and widgets take priority in this mode. Its `XfaRendering` property is null. Both opening paths leave programs disabled unless a separate host is explicitly supplied to `OpenWithXfaRendering`.

## Opening events

The [XFA opening sequence, p. 407](https://pdfa.org/norm-refs/XFA-3_3.pdf#page=407) informs the phase order. The supported pass expands form occurrences and their bindings, runs field and property calculations, validates, initializes in depth-first order, then evaluates [conditional page breaks, p. 363](https://pdfa.org/norm-refs/XFA-3_3.pdf#page=363). `IPdfXfaRenderingScripts` receives occurrence metadata for each grant before any source or scalar data is delivered. A local host may return a scalar value, a visibility change or the Boolean decision expected by the specific event. Shared bindings propagate values to eligible controls and draws. Visibility and break decisions belong to individual occurrences. Password controls and aliases do not deliver private values.

The supported XCI [event exclusions, p. 1397](https://pdfa.org/norm-refs/XFA-3_3.pdf#page=1397) and [script targets, p. 1469](https://pdfa.org/norm-refs/XFA-3_3.pdf#page=1469) filter local requests. A standalone profile can consider both client and server events locally. No remote server is contacted. The application can further restrict each grant by language, target, occurrence path and event. An unspecified language selects [FormCalc, p. 106](https://pdfa.org/norm-refs/XFA-3_3.pdf#page=106). The optional [Windows adapter](pdf-script-adapter.md) supports local JavaScript only and refuses FormCalc.

This profile supports one opening pass with up to 128 events, 65,536 UTF-8 bytes of program text in total, 4,096 UTF-16 code units per scalar and 500,000 traversal or propagation steps alongside the existing merge and layout budgets. It excludes general XFA DOM scripting, external references, submission, event bubbling, arbitrary listeners, dependency-driven recalculation, repeated post-layout events and server communication. Applications needing additional behavior must check the profile before enabling the view.

## Verification

The portable [XFA fixtures](../tools/PdfCheck/test_xfa_regeneration.py) use a recording host without executing program text. They compare both editions, stored and generated pages, repeated row breaks, malformed data, aliases, policy, cancellation and encrypted access. The [isolated harness](../tools/PdfScriptCheck/ScriptCheck.cs) additionally exercises synthetic approved JavaScript in a separate optional build.

When the explicit opening path keeps stored pages, a later widget lookup cannot silently populate a missing PDF value from XFA. Raw packet access remains subject to extraction rights. Applications selecting the separate PDF 2.0 policy for ignoring legacy forms and media receive no XFA packet list or dataset projection.
