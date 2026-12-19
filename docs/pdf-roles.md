# PDF product roles and referenced publications

This review covers clauses 1 through 6 of ISO 32000-1:2008 and ISO 32000-2:2020 with Errata Collection 3. Use the [source index](pdf-iso.md) to locate the original requirements and the [evidence register](pdf-chapters.md) for the latest test results.

## What the roles mean for FreeSlate

The scope is the representation of a PDF document and its processing. Hardware, particular user interface designs and general office file conversion quality have separate engineering checks. PDF diagnostics do not establish conformity of the application, of a different document, or of an external processor.

| Operation | 1.7 | 2.0 | Observable result |
|---|---|---|---|
| Inspect stored objects | 2.1, 2.2 | 6.2, 6.3 | The diagnostics distinguish a positive finding, an incomplete inspection and an inspection without detected violations. File recovery is reported independently. |
| Read and write together | 2.2–2.4 | 6.3.1, 6.3.2.1 | Read a file, append a change, reopen it and use it to create a new file. Verify header, effective version, active revision and access rights independently at every stage. |
| Render the document | 2.2 | 6.3.2.2 | Honour the selected optional content and show the applicable annotation appearance for the active usage. Retain the difference between displaying a note and painting an appearance. |
| Interact | 2.2 | 6.3.2.3 | Let the user switch a layer, update its radio group, render again and explicitly save the changed default. |
| Write new output | 2.3, 2.4 | 6.3.2.1 | Verify the new identifier, current catalog, page ownership, cross-reference offsets, output version, selected appearance and any navigation emitted. |
| Append an edit | 2.3, 2.4 | 6.3.2.1 | Keep every existing byte, write a new index and effective trailer, retain the first file identifier, and enforce encryption and signed edit restrictions. Old linearization hints describe the earlier prefix. A deleted note can still be recovered from earlier revisions. |

A 1.7 combined product has the responsibilities of both reader and writer. The feature checklist cannot by itself justify a declaration of 1.7 conformance. The 2.0 processor provisions apply according to the operations supported. Each such operation still carries the applicable requirements. A file must meet the applicable file requirements independently of the processor's supported features. A caller requesting an operation that needs authorization must supply it. Reading a PDF never starts a script, network request or external application.

[End-to-end tests](../tools/PdfCheck/test_product_roles.py) start in each edition with a red mark, two mutually exclusive layers and a green annotation. The amended PDF reopens with a blue mark, the correct layer disabled, the same green appearance and an unchanged original prefix. The static copy retains the two visible colours and has no live fields or layer controls. pypdf in strict mode checks the objects. MuPDF renders each stage and checks the colour samples. These small fixtures complement [the writer corpus](pdf-static-results.md), [incremental edit comparisons](pdf-incremental-results.md) and [the navigation checks](pdf-navigation-copy-results.md).

## Terminology and notation

Use the numbered definitions in the corresponding edition. File offsets and strings are byte-oriented until the relevant PDF entry or font mapping specifies an interpretation. A Unicode scalar and an encoded byte can have different lengths and roles. A cross-reference section can contain multiple subsections. A cross-reference stream can supplement a table in a hybrid revision. EC3 #149 supplies provisional labels for the section and subsection terms. An object stream contains eligible non-stream objects.

Examples use omissions and descriptive notation. The lexer treats an ellipsis in a string as data and rejects it where a numeric operand is required. Decimal points, case, names and delimiters have the syntax of the PDF file regardless of the interface locale. Unicode notation in the specification identifies a scalar. Its printed digits do not prescribe the corresponding number of bytes in the file. The tests include a supplementary character and a Unicode space inside a label. The XMP processor matches namespace URIs and local names independently of the prefix chosen by the author.

A test attached to a definition or an interpretive review checks an application of the concept. Definitions supply meaning for other provisions. Counting a definition as a distinct mandatory implementation feature would misstate the size of the task.

## Referenced publications

[The reference register](../catalog/format/pdf/references.tsv) records an edition, a printed source page and any EC3 correction, an abbreviated identifier, a disposition, an example where applicable, the names used in 4.2 and a description of the application. The same publication can be used differently in the two editions.

| Disposition | 1.7 | 2.0 | Interpretation |
|---|---:|---:|---|
| Applied | 32 | 36 | The register identifies a concrete use in a processor operation and a local example. |
| Limited | 40 | 39 | Part of the cited subject is implemented or used in a restricted context. |
| Passive | 4 | 2 | Stored data can be identified or inspected. Execution or retrieval stays under caller control. |
| External | 4 | 5 | The publication addresses an external workflow or a capability with no standalone local engine. |

Dated and undated references have different update rules. In the 2.0 edition, apply the dated publication as identified. For undated references use the applicable latest edition with amendments and corrections. EC3 #57 clarifies the rule. Other changes cover the ICC profile publication (#181), the date of technical note 5014 (#519), technical note 5902 (#553) and MathML Core (#719). The 4.2 shorthand lookup retains multiple entries where the same shorthand denotes more than one publication. RDF points to its use-site citation.

[The locator check](../tools/PdfCheck/iso_references.py) compares the identifiers with the locally supplied editions and correction annotations. [The binding tests](../tools/PdfCheck/test_pdf_references.py) require the right edition and an existing example for each non-external application. They also exercise the distinction between an RFC 1950 wrapper and bare RFC 1951 data, bad checksums and actual JPEG image rendering. These tests establish the stated uses. They leave the full technical content of external standards, other product profiles and untested implementations for separate qualification.
