# PDF image filter comparisons

See also the [filter pipeline and external stream checks](pdf-pipeline-results.md) for combined stages, sample bytes and terminal decoding.

These checks exercise both the image decoder and the PDF envelope. The edition-specific checks use ISO 32000-1:2008 and ISO 32000-2:2020 with Errata Collection 3. Counts describe the named examples.

The [image validation comparison](pdf-image-results.md) covers the indexed sample grids, independent size checks, proxies, masks and map registrations.

## 7.4.7 JBIG2

Run the following after a Release build of PdfCheck. Supply the original [ITU-T T.88 (2018) archive](https://www.itu.int/rec/T-REC-T.88-201808-I/en) as the last argument. The script reads only the Annex K conformance data from the archive and generates temporary PDF 2.0 files. It strips standalone file headers and end segments, separates global segments and sets the selected page association to one.

```powershell
python -B tools/PdfCheck/jbig_compare.py spec/downloads/pdf/itu-t88-2018.zip
```

All 19 checks passed on 17 December 2026. Image comparisons require an exact RGB match at 72 dpi, one point per source pixel. Rejections are counted separately.

| Input after PDF packaging | Outcome |
|---|---|
| TT1 pages 2 and 3, TT9, TT10 | All 8,087,464 pixels matched the supplied reconstructions. |
| TT1 page 1, original data | Rejected. Its Huffman ID table assigns codes to run lengths 0 and 1. The Annex H worked example uses lengths 1 and 2. |
| TT1 page 1, two ID table bytes set according to Annex H offset 009B | All 3,584 pixels matched. |
| TT2 through TT7, original data | Rejected. Each text region specifies five symbol instances with no dictionary references. Both Poppler and MuPDF also failed to match the supplied complete images. |
| TT2 through TT7, generic regions tested separately | All 18,216 pixels matched after removing the text rectangle from each reference. This comparison excludes the symbol dictionaries and text regions. |
| TT8 | The page and text region signal colour. The validator reported the forbidden extension and the renderer issued an explicit warning. |

The focused suite in [test_jbig_more.py](../tools/PdfCheck/test_jbig_more.py) checks six page refinements against MuPDF reference rows and the same six with stored intermediates. MuPDF did not support the intermediate generic region in this comparison. The inputs vary the two templates, line prediction and both adaptive locations. Separate controls exercise valid symbol dictionaries, text, comments, stripes, profiles and unknown extensions. A necessary extension that the decoder does not understand prevents the image from being presented as complete. Unknown profile constraints are an inspection limit.

## 7.4.8 DCTDecode

The two PDF editions describe baseline and progressive JPEG. The reader also accepts hierarchical JPEG as described in [ITU-T T.81, Annex J](https://www.w3.org/Graphics/JPEG/itu-t81.pdf). The validator reports these inputs under DctProcess. Damage in a supported scan is an ImagePayload error. A separate ImagePayloadUnsupported limitation identifies unavailable coding extensions.

```powershell
python -B tools/PdfCheck/dct_compare.py --out artifacts/pdf/dct-pixels.json
```

On 17 December 2026 the independent libjpeg comparison exercised 48 images and 289,260 individual samples. Each image went through a PDF image XObject with an identity Decode array to force the sample decoder. The comparison used the embedded raster before page scaling. It covered baseline and progressive encoding, odd dimensions, three quality settings, restart intervals of three and seven blocks and scans without restarts.

| Samples | Maximum absolute error out of 255 | Mean absolute error |
|---|---:|---:|
| Grayscale | 1 | 0.016 |
| RGB 4:4:4 | 2 | 0.042 |
| RGB 4:2:2 | 3 | 0.198 |
| RGB 4:2:0 | 3 | 0.083 |

The acceptance thresholds are one code value for grayscale and four for RGB. The [hierarchy tests](../tools/PdfCheck/test_dct_hierarchy.py) use independently coded single-block residuals, hand-coded signed differences, restart controls, all six differential SOF markers, separate channel orders and 16-bit wraparound. The single-block IDCT reference tolerance is one. Arithmetic and 12-bit scan tests also use Pillow and FFmpeg where supported.

## 7.4.9 JPXDecode

```powershell
python -B tools/PdfCheck/jpx_compare.py --out artifacts/pdf/jpx-pixels.json
```

OpenJPEG 2.5.4 and the managed PDF reader decoded 40 seeded images on 17 December 2026. A total of 1,072,045 independent channel samples covered five progression orders, grayscale and RGB, optional alpha, three quality layers, tiles with incomplete edges, precincts, both wavelets and the RGB coding transform. The maximum absolute error out of 255 was zero for reversible data and one for the irreversible transform. Both met the thresholds. The script compares the raster before page interpolation. The OpenJPEG comparison covers coding and file packaging that the encoder can generate.

The separate [container tests](../tools/PdfCheck/test_jpx_container.py) construct byte ranges and expected sample values for the [ITU-T T.801 Annex M](https://www.itu.int/rec/dologin_pub.asp?id=T-REC-T.801-200208-S%21%21PDF-E&lang=e&type=items) cases. A PDF uses the first, already composited baseline layer. The reader honours local fragment tables, earlier header references and channel associations without fetching external data. For extended JPX with no PDF baseline it can also register several codestreams, crop, scale, reuse and composite layers through the first display update. Such input retains a baseline error in validation. Animation, network access and indexed extended composition are excluded. [High-throughput JPEG 2000](https://www.itu.int/rec/dologin_pub.asp?id=T-REC-T.814-201906-I%21%21PDF-E&lang=e&type=items) has its own Part 15 coding. The reader reports that capability separately from an inconsistent capability marker. Neither base PDF edition nor the four reviewed technical specifications registers that coding for JPXDecode.

Tests include signed palette entries, wide samples, gamma, lookup tables, linear transforms, ICC alternatives, Lab offsets and illuminants. The colour tests use the published [ROMM RGB transform](https://registry.color.org/rgb-registry/files/ROMMRGB.pdf) and [extended sRGB coding](https://cdn.standards.iteh.ai/samples/10795/ae461684569b40bbbb2d9a22b1047f05/IEC-61966-2-1-1999-AMD1-2003.pdf#page=8). A PDF 1.7 CIEJab preview uses [CIECAM97s](https://markfairchild.org/PDFs/CIECAM97s.pdf#page=6) with a fully adapted equal-energy white, average surround, 20 cd/m² adapting luminance and 20% background. PDF 2.0 excludes that alternative. These are display conditions chosen for the preview. Document-specified PDF colour spaces still take precedence.
