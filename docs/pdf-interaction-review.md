# PDF interaction and package checks

The examples below cover ISO 32000-1:2008 and ISO 32000-2:2020 with Errata Collection 3. They exercise application behavior alongside the file-level diagnostics and the [optional PDF 2.0 deprecation policies](pdf-deprecations.md).

## Initial document and annotation dispatch

Section 12.3.5 Note 2 in PDF 1.7 addresses what the author puts on a collection's introductory page. The reader can test which document it shows. Assessing the quality of that introduction requires editorial judgment.

The [interaction controls](../tools/PdfCheck/test_iso_interaction.py) supply the same normal appearance and flags to the 26 PDF 1.7 annotation subtypes, both additional PDF 2.0 subtypes and a private control. They compare view and print pixels with the input map. Invisible suppresses the unrecognized subtype. Hidden suppresses every entry. Popup visibility depends on the note, and a Projection depends on its active parent. PrinterMark, TrapNet and Watermark have no interactive hit region. The grid isolates dispatch under §12.5.1. Dedicated §12.5.6, form and media cases cover subtype-specific payloads and active behavior.

## XDP transport and linked fields

The optional AcroForm XFA entry in PDF 1.7 §12.7.2 and PDF 2.0 §12.7.3 can contain one XML stream or named stream pairs. Approved regeneration and linked saves now verify the XDP root, packet labels, namespace bindings, singleton rules and actual stream boundaries. The [XFA 3.3 reference, chapter 23](https://pdfa.org/norm-refs/XFA-3_3.pdf#page=1041) describes the package. Ordinary inspection can still project data from some incomplete legacy forms. A malformed package stops the approved path before it offers a program to the host. A custom packet stays opaque. No external schema or resource is fetched.

The [transport tests](../tools/PdfCheck/test_xdp_transport.py) compare the reopened PDF field with its XML value and independently read the updated packet array. They cover an inherited namespace with an alternate prefix, UTF-8, both byte orders of UTF-16 and UTF-32, XML escaping and a mislabeled packet. The original preamble, template and closing streams retain their object references. Existing checks also reject a stale counterpart or duplicate widget action when saving under PDF 1.7 §12.7.8.

The Annex K.1 invoice example renders two and one hundred ordered records using the same template. Every row appears once and page count follows the data. The test uses [explicit layout approval](pdf-xfa-regeneration.md) without a script grant. Supported XFA processing remains bounded by the implemented binding, layout and schema rules.

## Rich text and certificate names

For PDF 1.7 §12.7.3.4, the [CSS2 name selection procedure](https://www.w3.org/TR/1998/REC-CSS2-19980512/fonts.html#font-selection) informs the search through declared families. The reader decodes quotes, comments, escaped characters and CSS hexadecimal escapes. It considers form resource keys, subset base names and font descriptor families, then compares local faces by style, variant, weight and stretch. Generic family keywords are distinct from quoted names. The [font controls](../tools/PdfCheck/test_rich_font_names.py) distinguish candidates by measured glyph advances. Installed fonts and fallback glyphs can vary across platforms.

In PDF 1.7 §12.7.4.5 and PDF 2.0 §12.7.5.5 the certificate seed URLType allows private extensions. Only the typed selector triggers the new check. The default Browser, private names, registered prefixes, caller evidence and unknown prefixes have separate controls. An empty name is invalid. With required evidence, an unverified registration leaves validation incomplete. Nothing contacts the enrollment site.

## Local FDF output

`PdfDocument.WriteFdfFile(path)` prepares the data before exclusively creating a local file with an FDF suffix. The CLI and viewer use this path. On macOS the writer sets the four-byte Finder type `46 44 46 20`, including the trailing space shown in [PDF 1.7 §12.7.7.1](https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=464), using the newly opened descriptor and [Darwin's FinderInfo attribute](https://github.com/apple-oss-distributions/xnu/blob/main/bsd/sys/xattr.h). Failure to set the type raises an I/O error. Stream-only callers own such filesystem metadata. The Windows run checked the exact code, file suffix, exclusive creation and reopened values. The test reads the native attribute conditionally on macOS, which remains unverified on this Windows host.

## PDF 2.0 opening fragments

For Annex O.2.2, process the permitted document opening action first. Supply the resulting page to `OpeningFragment(fragment, page)` for a passive sequence or to `ApplyOpeningFragment(fragment, page, inputs)` for explicitly bound FDF or XFDF imports. A later page parameter changes the view. A comment identifier still needs explicit page scope. Failed imports and later errors roll back the form changes. The [viewer controls](../tools/PdfViewerCheck/OpeningFragments.cs) cover relative positioning, deferred data requests and malformed parameters. The viewer never opens an embedded file or fetches a form-data URI solely because it occurs in the fragment.
