# PDF stream filters and external data

This review covers the reader, renderer and local validator for ISO 32000-1:2008 and ISO 32000-2:2020 with Errata Collection 3. It complements the [image codec comparisons](pdf-filter-results.md). The measurements refer to the fixtures and versions below. They do not establish conformance of arbitrary documents.

## Following the data

* Under 7.3.8.2 the local stream extent is always examined. When the stream has a non-null F entry the processor ignores the local payload. Its active filters and options are FFilter and FDecodeParms. The absence of that filter list means the external bytes are already decoded. The system never resolves a path, network address, application or action named by a PDF.
* An embedded file reached through a file specification is read with its own decryption, authorization and filters before the referring stream processes the extracted bytes. Cycles are errors. An unprovided source at any depth means an incomplete inspection. An explicitly supplied zero-length file is available and its filters are checked.
* A caller may bind the encoded data to the exact stream object and generation in the current revision. The bytes are copied on entry. An unused or mismatched binding cannot replace a local payload or an embedded file. The caller supplies any external evidence of identity or provenance. PDF encryption and signatures do not authenticate those external bytes. Historical revisions do not inherit caller bindings.
* For each stream, check parameter slots, indirect names, an empty array, singleton and multiple stages, abbreviated inline names, predictor dependencies and Crypt position. Inspect later declarations even if an earlier stage is unknown. A readable prefix can have its own encoding errors. Unknown stages and budget exhaustion are reported as limitations. Do not feed compressed bytes into a byte consumer that expects the fully decoded result.
* Fax data under 7.4.6 can be byte aligned or packed. Check pure one-dimensional, mixed and two-dimensional cases, optional and required line markers, tagged return-to-control sequences and Group 4 end-of-block codes. A false EndOfBlock permits termination by row count or exhaustion. Damaged-line substitution requires EndOfLine with nonnegative K and is bounded by the stated tolerance.
* The image consumer can retain a last JPEG, JPEG 2000 or JBIG2 codestream for colour and mask processing. Other consumers get sample bytes. Intermediate image grids come from the encoded data, independently of the final image dimensions. Tests include a final JBIG2 stripe, unaligned native JPEG 2000 precision, JPEG followed by RunLengthDecode or ASCIIHexDecode, and a JPEG-compressed attachment whose integrity fields cover the decompressed bytes. PDF 2.0 also forbids Crypt in an inline image. Both editions forbid JPX and JBIG2 there.

`PdfValidationReport.Filters` counts indexed stream declarations and executed inline image occurrences. It exposes the active chain, filter counts, the longest chain, supplied, embedded and missing external sources, and the number of unrecognized stages. A chain past the stage bound counts towards OverLimit without enumerating its stages. These statistics do not certify a successful decode. External counters describe the immediate binding of each object. Issue codes carry the outcome, including an unavailable dependency of an embedded file.

## Independent byte comparisons

On 18 December 2026 the [byte comparison](../tools/PdfCheck/pipeline_compare.py) generated twelve files in the two editions, containing 446 distinct fixture instances with 119,588 expected decoded bytes. The generator constructs the input bytes independently, encodes the filter chain in reverse, checks the stored payload with PyMuPDF and compares SHA-256 digests of FreeSlate extractions with the expected bytes. The two other readers are also compared byte for byte with that same expectation. For JPEG, Pillow 12.0.0 confirms the chosen samples before compression is used as an envelope. Every test document is reread unchanged.

| Cases in the two editions | Inputs | FreeSlate exact | MuPDF 1.28.2 exact | pypdf 6.13.2 exact |
|---|---:|---:|---:|---:|
| Ordered selections of one through three distinct general filters | 170 | 170 | 170 | 170 |
| Identity and nested envelopes, four through sixteen stages | 12 | 12 | 12 | 12 |
| LZW EarlyChange 0 at code width transitions | 28 | 28 | 28 | 8 |
| LZW EarlyChange 1 at code width transitions | 28 | 28 | 28 | 28 |
| TIFF prediction with Flate | 50 | 50 | 50 | 10 |
| TIFF prediction with LZW | 50 | 50 | 50 | 0 |
| PNG prediction with Flate | 50 | 50 | 50 | 26 |
| PNG prediction with LZW | 50 | 50 | 50 | 0 |
| Terminal JPEG and JPEG followed by a byte filter | 8 | 8 | 8 | 0 |
| Total | 446 | 446 | 446 | 254 |

The prediction cases cover one to five components at 1, 2, 4, 8 and 16 bits, including partial final bytes and all five PNG row tags. pypdf returned different bytes on 174 inputs and raised PdfStreamError on 18 more, including 14 EarlyChange 0 cases and four JPEG chains. The JSON report lists the edition, case index, category, library and result of each difference. The generator's expectation is independent of which readers agree with one another.

## Corpus and bounds

The same tool verified SHA-256 on all 6,512 corpus PDFs before independently looking up the current xref entries with MuPDF. Both readers counted 68,644 indexed streams. They agreed per document on 63,055 FlateDecode, 775 DCTDecode, 335 ASCII85Decode, four CCITTFaxDecode and one LZWDecode declarations. FreeSlate recorded 63,835 filtered streams, including 335 two-stage chains. One file also supplied 3,988 unfiltered inline image occurrences. Their count agrees with the BI operator count in the content pass. The independent stream count excludes inline images.

The 26,924 examined pages, 6,491 completed documents and per-document issue categories did not change from the preceding form checks. There were no caller-supplied external files, missing external sources or unknown stages in this corpus. Use the paired [external stream](../tools/PdfCheck/test_external_streams.py) and [pipeline](../tools/PdfCheck/test_filter_pipelines.py) controls for those branches.

The external input table permits 4,096 unique references and 128 MiB of supplied data combined. The decoder limits a chain to 16 filters, a dependency path to 64 streams and an individual expansion to 128 MiB. The document has a separate 512 MiB input and decoding budget. Intermediate image stages admit at most 100,000 samples along each axis, 40 million pixels per image and 160 million combined. An intermediate JPEG 2000 stage packs native samples from 1 through 38 bits with row alignment. Extended compositions without a baseline presentation remain unavailable as intermediate byte stages. The other [image codec limits](pdf-filter-results.md) still apply. The external API supplies stream data only. It does not retrieve remote documents, execute actions or supply keys.

After the [standard regression and corpus runs](pdf-conformance.md), point the tool at a shared file prefix for the three validation manifests.

```powershell
python -B tools/PdfCheck/pipeline_compare.py --corpus artifacts/pdf/sourcechain --out artifacts/pdf/sourcechain-pipeline.json
```

## Writing filter chains and scans

`PdfCollectionSession.AddFilteredFile` accepts a list in the order in which the consumer will decode the stream. [The writer](../src/FreeSlate/Pdf/FilterWriter.cs) applies it from the last element to the first, emits a single name or an array and inserts null parameter slots where needed. Encryption is applied afterwards. A pending member opens from the original bytes. CompressedSize, if available for a PDF 2.0 collection, uses the stored length. Input and encoded member bytes each have a separate 128 MiB session budget. The maximum chain length is 16. Encoding charges at most 512 MiB of stage and predictor inputs per file.

[Writing tests](../tools/PdfCheck/test_stream_writing.py) reopen copies with pypdf and MuPDF. They compare original lengths and MD5 bytes, decoding order, stored bytes, reopened data and protected copies. Separate routines read LZW codes and run headers. Both LZW width schedules, all TIFF and PNG selectors, one through sixteen bits per component at the five supported depths, incomplete ASCII tuples and exact literal and repetition boundaries are covered. In ASCII85 a zero quartet is written as `z`. The reader can recover a five-character zero tuple and validation reports the noncanonical representation.

[CCITT tests](../tools/PdfCheck/test_fax_writing.py) include 202 stored members across the two editions, comparing all decoded bytes with the input through MuPDF. They exercise Group 3, tagged mixtures of one- and two-dimensional lines and Group 4, both polarities, EOL, row alignment, return-to-control and end-of-block codes. A second check copies 80 strips into minimal TIFF directories and uses libtiff through Pillow. The byte-oriented writer refuses non-white unused bits because the scan format could not represent those bytes exactly. The decoder only attempts substitution for Group 3 streams with EOL and an explicit allowance. Damage is still reported even if the recovered bytes match the expected digest.

[JBIG2 writing](../src/FreeSlate/Pdf/JbigWriting.cs) uses a one-page embedded stream. Each region stores up to 4,096 tile placements. Each distinct bit pattern has its own symbol in a lossless MMR collective bitmap. [Tests](../tools/PdfCheck/test_jbig_writing.py) include a one-bit difference, repeated patterns, clipped edge tiles, bit-width transitions through 4,096 distinct IDs, segment numbers over 256, incomplete input and nested filters. The writer limits a page to 380,000 tile placements and 100,000 pixels per axis. The public `PdfJbig2Encoding.Encode` also returns a raw stream for a one-bit DeviceGray image XObject with no global segments.

[Ghostscript comparison](../tools/PdfCheck/bitonal_compare.py) wraps the raw compressed bytes in fresh PDF image XObjects and compares the resulting unscaled grayscale pages with the original bits. Ghostscript 10.08.1 reproduced all 37,547,620 pixels on 120 pages. Per edition this covers 12 JBIG2 images with 3,754,762 pixels and 48 CCITT images with 15,019,048 pixels. All input here is generated locally.

```powershell
python -B tools/PdfCheck/bitonal_compare.py --gs $env:GS_EXE --out artifacts/pdf/bitonal.json
```

## Writing scan pages

[RasterWriting](../src/FreeSlate/Pdf/RasterWriting.cs) creates one independent image XObject per page. The input comprises whole rows with 1, 2, 4, 8 or 16 bits per component and up to 40 million pixels per page, 100,000 pixels per axis and 8,191 pages. Original data including supplied profiles share a 128 MiB budget. The output is staged in memory. An invalid later page therefore leaves the destination empty. The caller chooses existing device colours or supplies a local ICC profile, which must match the sample colours. DeviceCMYK without a profile still reports a preview limitation. The encoder has no external colour profile dependency.

The [JPEG encoder](../src/FreeSlate/Pdf/DctWriting.cs) accepts eight-bit components. It stores a full-resolution, sequential or progressive frame, every coding and quantization table, and optional restart intervals. [Adobe Technical Note 5116](https://www.setec.org/~izaac/postscriptbooks/partners.adobe.com/asn/developer/pdfs/tn/5116.DCT_Filter.pdf), sections 13–18, informed the colour transforms and JPEG interchange conventions. The writer uses the PDF parameter for explicit transform choices. In four-channel conversion it complements CMY before transforming those three values and leaves K alone. A two-ink JPEG can only be written in PDF 1.7. Tests inspect the actual frame, component counts, scan headers, marker sequences, entropy and the PDF dictionary. The independent JPEG decoder in Pillow and the PDF decoder in MuPDF check the bytes. The sample tolerances of one for grayscale decoder differences and five against quality-100 source values apply to these fixtures.

[Native JPEG 2000 tests](../tools/PdfCheck/test_jpx_native.py) cover all 38 channel depths in signed and unsigned palette columns, reordered mixed-precision samples and direct residuals of one at every precision above 16 bits. Colour keys are compared before rounding. PDF 1.7 uses the chroma key in the JPX opacity box. PDF 2.0 ignores it. The PDF Mask array is checked independently. The [T.801 Opacity box](https://www.itu.int/rec/dologin_pub.asp?id=T-REC-T.801-200208-S%21%21PDF-E&lang=e&type=items) fixtures include sign extension of a 38-bit key and malformed lengths. An additional [OpenJPEG comparison](../tools/PdfCheck/jpx_compare.py) on 40 images with 1,072,045 channel samples reproduced the existing maxima of zero for reversible data and one for the irreversible transform.

[JPEG 2000 scan output](../tools/PdfCheck/test_jp2_writing.py) uses a lossless, single-layer codestream with reversible coding, independent tiles up to 64 by 64 pixels and no chroma subsampling. The [packet writer](../src/FreeSlate/Pdf/JpxWriting.cs) and [code-block encoder](../src/FreeSlate/Pdf/JpxBlock.cs) implement the arithmetic coding and bit-plane passes from [ITU-T T.800](https://www.itu.int/rec/dologin_pub.asp?id=T-REC-T.800-201906-S%21%21PDF-E&lang=e&type=items). The [container writer](../src/FreeSlate/Pdf/Jp2Writing.cs) chooses JP2 for device grayscale and RGB. A supplied profile selects a baseline JPX presentation with one codestream and a matching ICCBased PDF colour space. CMYK input requires a profile for this encoding. The supplied bytes retain their component order.

The tests use OpenJPEG through Pillow and the MuPDF image reader. They compare gray and RGB at tile boundaries, recover profiled CMYK components, check packed depths and empty packets and reject incompatible settings before output. Eight resolutions between 72 and 1,200 dpi, including 127.5 and 333.33, check the container display resolution, image XMP packet and page dimensions. The writer does not attempt arbitrary external JPX layers, embedded animation or lossy rate allocation.

### Vendor colours in JPX scans

The [vendor colour writer](../src/FreeSlate/Pdf/JpxVendorColor.cs) accepts `PdfRasterPage.JpxVendor` with `ColorSpace` set to `DeviceN` and `Jpeg2000` enabled. The [T.801 Annex M](https://www.itu.int/epublications/publication/itu-t-t-801-v3-2023-08-information-technology-jpeg-2000-image-coding-system-extensions) colour specification uses method 4. Supply the vendor’s `ColorSpaceId`, its `ReaderFeatureId` and any `Parameters` bytes defined for that space. The writer serializes the UUIDs in network order. It retains parameter bytes exactly, including embedded zeros. The reader requirements permit the vendor feature or the independent ICC description.

The second colour specification uses method 3 to meet the JPX baseline requirement. Supply `InputProfile` as a multichannel [ICC input LUT profile](https://archive.color.org/specification/ICC.1-2022-05.pdf#page=40) with two to fifteen channels, the matching xCLR signature and a device-to-PCS A2B0 table. `ProfileApproximation` is in the range 1 to 3. The writer checks profile structure, dimensions and a test point in the transform. The caller must establish the suitability of the profile, the accuracy of the approximation and the meaning of the vendor UUIDs and parameters.

In the PDF, `Colorants` lists the ink names in sample order. The PDF tint transform uses `AlternateSamples`, a table of 8-bit RGB or CMYK tuples. `GridPoints` defaults to two points per ink. The first ink varies fastest. A two-ink, two-point RGB table has four triples, starting at zero tint for both inks. Set `AlternateColorSpace` to `DeviceCMYK` for CMYK tuples. An optional page `IccProfile` describes the PDF alternate space. The xCLR input profile stays in the JPEG 2000 container.

The [tests](../tools/PdfCheck/test_jpx_vendor.py) compare recovered components with MuPDF from 2 through 15 channels, use OpenJPEG through Pillow for the two-channel codestream and check both ICC fallbacks with LittleCMS. They also compare rendered tints and require no output on a mismatched profile, table, invalid identifier or incompatible scan setting. These synthetic UUIDs have no asserted vendor meaning.
