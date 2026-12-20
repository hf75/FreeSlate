# PDF display and static export compared with independent readers

The 96 dpi audit covers **52 distinct originals, 88 pages and 104 static copies**. Every input was exported once in each edition. The audit checks the original against each reader and then compares each reader's own rendering before and after export. Differences between MuPDF and Poppler on the originals provide context for the measurements.

## Run locally

Use a current Release build of PdfCheck. The recorded run used PyMuPDF 1.28.2, Poppler 26.11.0 (`pdftoppm` on PATH), pypdf 6.13.2, NumPy and Pillow. The [sampling control](../tools/PdfCheck/quality_sampling.py) is self-contained and generates two tiny PDF files in temporary storage.

```powershell
$env:PDFCHECK_DLL = (Resolve-Path tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll).Path
python -B tools/PdfCheck/quality_sampling.py
python -B tools/PdfCheck/quality_compare.py --prefix artifacts/pdf/limits9final --out artifacts/pdf/display-quality.json
```

[quality_compare.py](../tools/PdfCheck/quality_compare.py) reads three local UTF-8 JSONL manifests produced by [PdfCheck validate](pdf.md) for directories. Append `-spec.jsonl`, `-generated.jsonl` and `-external.jsonl` to the same prefix. The corresponding source roots are `spec`, `artifacts/fidelity/docx/generated` and `artifacts/fidelity/docx/external`. Keep the same manifests when comparing builds. The script verifies each selected file's SHA-256 before use. The report identifies inputs by group and zero-based manifest row. It contains measurements without paths, document text or images. Raster files and static copies live in temporary directories, one document at a time.

| Collection and selection by effective PDF version | Originals | Pages | Pages with text |
| --- | ---: | ---: | ---: |
| All PDF 2.0 examples in the specification collection | 7 | 8 | 7 |
| All PDF 1.7 generated Office references | 29 | 61 | 61 |
| External PDF 1.7 references, first two by ascending SHA-256 per suite among documents with one to three pages | 16 | 19 | 16 |

The Office examples cover charts, drawings, text layout, headers and footers, equations, images, tables and forms. The PDF 2.0 examples include an incremental revision, an annotation, output intents and calibrated colour. The sample is weighted towards short Office files. Results apply to this corpus and installed fonts.

## Results

All 104 [static copies](pdf-static-results.md) passed validation, cross-reference checks, strict parsing by pypdf, reopening without repair in MuPDF and rendering in Poppler. Neither renderer reported diagnostics for any copy. The largest page dimension change was 0.000018 pt or less. Neither renderer found a pixel difference between the two export editions in the per-edition check. Poppler compares at 96 dpi, and [static_compare.py](../tools/PdfCheck/static_compare.py) caps the MuPDF edition check at 1,024 pixels on the longer side. All original-to-copy measurements below use 96 dpi throughout.

The mean absolute error (MAE) is the sum of absolute RGB channel differences divided by three times the number of pixels, on a 0 to 255 scale. The maximum is the worst individual page MAE. The next column counts pixels where any channel changed by more than 32. For the last two columns, a mark is any pixel with a channel below 215. A mark is unmatched if the other rendering has no corresponding mark within one pixel in any direction. The denominator is the number of marks on the respective side. A one-pixel difference in page extent is padded with white on the right or bottom. Larger size differences stop the run.

| Left to right | MAE | Maximum | Changed >32 | Unmatched left | Unmatched right |
| --- | ---: | ---: | ---: | ---: | ---: |
| MuPDF original to FreeSlate display | 0.376 | 1.512 | 0.099% | 0.281% | 0.001% |
| Poppler original to FreeSlate display | 2.145 | 8.301 | 1.936% | 0.128% | 0.275% |
| MuPDF original to Poppler original | 2.052 | 7.933 | 1.951% | 0.348% | 0.008% |
| MuPDF original to MuPDF copy, either edition | 1.076 | 4.754 | 1.215% | 0.205% | 0.000% |
| Poppler original to Poppler copy, either edition | 2.088 | 8.270 | 2.039% | 0.094% | 0.265% |

No page changed between blank and marked. A failed copy check or a change in blank status produces a nonzero exit code. The other differences are measured for review. In particular, a low global MAE can conceal a missing fine line.

FreeSlate and MuPDF agreed on **all 84 original pages with extracted text** after Unicode NFC normalization and whitespace removal. The remaining four pages had no extracted text. The origin comparison required identical non-space glyph sequences and covered 11,997 glyphs on 53 pages. Mean distance was 0.00089 pt. Ligatures can prevent these sequences from matching. In the picture and page border examples, FreeSlate reported a single glyph for multiple characters where MuPDF returned separate entries. Static export generally turns glyphs into contours. The text test covers the original document only.

Six PDF 2.0 originals produced FreeSlate font substitution warnings. On those same sources Poppler reported unavailable display fonts for Symbol and ArialUnicode. The two diagnostic mechanisms are independent. Matching text and locations cannot establish identical glyph outlines or font availability on another system.

## Visual review and targeted checks

* In the PDF 2.0 highlight example, FreeSlate and MuPDF display the yellow rectangle defined by the annotation's normal appearance. Poppler shows two black triangles on the original. The static copy retains the yellow rectangle. The calibrated colour example shows red and orange shapes in all three renderers, with visible edge sampling differences.
* The generated shapes example has artwork overlapping text in the original in both independent readers. The dense text on page five of the page border example produced the largest MuPDF copy MAE. The reviewed line endings and paragraph positions stayed aligned as glyph edges changed.
* Two generated chart documents account for 9,758 of 10,917 unmatched MuPDF marks against FreeSlate. The 3D charts include fine, pale gridlines in reduced raster images. Their apparent width changes across the renderers. The picture example had the highest FreeSlate to MuPDF page MAE. Some edges of fine embedded frames disappear and the dither pattern is more visible in FreeSlate. These images set `/Interpolate false`.

### Why the sampling check uses calculated pixels

ISO 32000-1:2008 §10.6.4 and ISO 32000-2:2020 §10.7.4 specify mapping device pixel centres back into the image and exclude averaging over the pixel area for this operation. When reducing an image this can skip source pixels. Both editions default `Interpolate` to false (§8.9.5.3 and Tables 89 and 87 respectively). PDF 2.0 treats the interpolation preference as a hint.

The control places a 67 × 47 RGB image twice at 21 × 13 pixels on a 120 × 90 page at 72 dpi. One placement omits the interpolation key and one explicitly disables interpolation. The expected source index on each axis is `floor((i + 0.5) * source / target)`. An independent calculation checks every pixel including the surrounding white area.

| Input edition | FreeSlate display mismatches | FreeSlate scan mismatches | MuPDF differences | Poppler differences |
| --- | ---: | ---: | ---: | ---: |
| PDF 1.7 | 0 | 0 | 546 | 616 |
| PDF 2.0 | 0 | 0 | 546 | 616 |

Only the two FreeSlate counts determine this control's exit status. The independent readers illustrate why one renderer's smoothing and pixel coverage cannot serve as the sole oracle. This audit covers visual static export and original text extraction. It makes no claim about preservation of interactive controls, accessibility, signatures or editability.
