# PDF print and colour checks

The results cover local print rasters and display scenes. No sheets were sent to a physical press. Width, dot gain, density and transfer curves are parameters of the proof. A successful comparison does not certify a printer or a stock of paper.

## Device strokes

`VectorStrokeAdjustment` works in the final device grid for Skia and the CSS grid for SVG. It splits cubic segments at internal extrema and moves incident controls with the endpoint. Pen dimensions follow the transformed axes. Dashes retain the user-space metric. Fill paths and clips keep their original geometry. A reusable vector copy leaves adjustment to its eventual device.

[Stroke tests](../tools/PdfCheck/test_stroke_adjustment.py) exercise thin, curved, closed and dashed paths, independent X and Y scaling, rotation, reflection, shear and the limits on subdivision. They check raster coverage at 72 to 288 dpi and inspect retained geometry separately.

### Object boundaries and the dash metric

[Object and coordinate tests](../tools/PdfCheck/test_graphic_objects.py) apply translation, rotation, scaling, reflection and shear inside forms. Independent inverse mappings and MuPDF supply interior and exterior reference pixels. In the 1.7 operator table, graphics state saves and restores belong outside text. The 2.0 table permits them inside a text object, with independent restoration of the text and line matrices. The permissive renderer keeps showing legacy input. Strict validation distinguishes the two grammars. The [four-pair test](../tools/PdfCheck/test_content_contract.py) covers all 24 nesting orders.

[Dash checks](../tools/PdfCheck/test_dash_objects.py) evaluate the positions of intervals on an ordinary page and in an isolated subtractive group. A zero-width pen consumes lengths in user units before forming its one-device-pixel envelope. The group is sampled at 144 or 216 dpi during the check. A 72 dpi preview resamples group data at the default 144 dpi, so a group hairline can look lighter than a direct stroke. A zero-length painted interval retains the tangent of a non-degenerate path. A true point subpath paints only with a round cap, independent of phase. Expanded projected caps and the remaining intervals form one stroke. The rewrite retains the original path if the path or subdivision budget is exhausted. An on interval continuing around the seam of a closed rectangle uses the specified join. The analytic miter corner in this fixture differs from MuPDF, which stopped at the two butt ends.

[Parameter checks](../tools/PdfCheck/test_state_dictionaries.py) distinguish the integer phase of a PDF 1.7 graphics state dictionary from the numeric phase of the operator or a PDF 2.0 dictionary. They use individual ink plates to check common and separate overprint flags and the priority of black generation, undercolour removal and transfer entries when indirect values resolve to null. The [clipping checks](../tools/PdfCheck/test_clip_order.py) test the timing of the intersection, both winding rules, overlapping translucent strokes and the lifetime of the current point.

## Per-ink output

`PdfDocument.RenderPlate` in FreeSlate.Skia returns ink amounts on one physical channel. `RenderPlates` returns the CMYK set and available named inks. Continuous ink samples run from 0 on paper to 255 at solid coverage. The optional dots use the same polarity. The CLI writes a positive-paper PNG, so the file stores 255 minus the amount of ink.

```powershell
$check = 'tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll'
dotnet $check plate input.pdf 1 Cyan 300 cyan.png
dotnet $check plate input.pdf 1 Black 600 black.png --dots
dotnet $check plate input.pdf 1 Yellow 300 coated.png --output-intent 0
dotnet $check plate input.pdf 1 Silver 300 silver.png --spots Silver,Varnish --gain
dotnet $check plate input.pdf 1 Magenta 300 press.png --profile press.icc
dotnet $check render input.pdf artifacts/pdf/proof 144 --proof press.icc
```

The plate command requires copy and high-quality print permission. It creates a new file and refuses to replace an existing one. The normal device accepts all spot colours. An empty set in `AvailableSpots` selects process-only output. If a colourant is unavailable, an ordinary DeviceN uses the composite alternate. NChannel substitutes each unavailable ink independently. `UseInkMixingHints` enables an optional laydown model on white paper. Individual ink coverage, overprint, knockout and opacity have separate tests.

The page scene is composited at half-float precision. A second device pass assigns the topmost contributing object on each channel. Opaque paints can select individual transfer functions, screens and halftone origins. Transparent contributions select device defaults. HTO is transformed on graphics state installation. `Calibration` holds a 256-entry ink table per colourant. Transfer and calibration precede bilevel screening. Reusable plate output is limited to 40 million pixels per plane. A plate set has a total limit of 80 million channel samples and 36 unique inks.

[The independent comparison](../tools/PdfCheck/plate_compare.py) uses a MuPDF CMYK device with active separations, including an explicit empty separation set on process-only pages to enable overprint. The reference renderer was PyMuPDF 1.28.2. At 72 and 144 dpi, every sample in **144 plates** fell within the fixed tolerances of one 8-bit step for direct opaque paints and three for blends and gradients.

| Input | Plates | Samples | Maximum error |
| --- | ---: | ---: | ---: |
| CMYK patches, strokes and images | 24 | 648,000 | 1 |
| Spot and overprint | 20 | 540,000 | 1 |
| Multiply and partial opacity | 8 | 216,000 | 3 |
| Four isolated and knockout combinations | 32 | 864,000 | 2 |
| Mixed DeviceN patches and overprints | 20 | 540,000 | 1 |
| DeviceN images and gradients | 20 | 540,000 | 2 |
| Two DeviceN group modes | 20 | 540,000 | 3 |
| Total | 144 | 3,888,000 | 3 |

### Many colourants and reserved names

The advisory for more than 32 DeviceN colourants follows Annex C. The reader shares the 65,536 operand limit across sources. It also bounds the total samples, mesh row storage, patch storage and interpolation work. A calculator tint transform has its own operand stack limit. [Wide colourant tests](../tools/PdfCheck/test_ink_domains.py) use singleton axes of a sampled function to make the last ink observable without allocating an exponentially large table. They probe path state reset up to 1,024 inks, 65 and 257 component images, base palettes and a 65 component lattice, including a truncated unused vertex. Per-plate output keeps named inks. The interactive overprint preview can approximate pages with more than 16 distinct plates and reports that limitation.

[Registration and invisible inks](../tools/PdfCheck/test_special_inks.py) check every process plate and a named spot. A missing spot in ordinary DeviceN passes the whole sample, including the values in None slots, to the alternate function. The all-None case leaves existing paint untouched. NChannel can instead identify the process set and unavailable spots independently. The four reserved CMYK names keep their process identities even in a permuted subset with no Process entry.

## Trapping

`TrapNetworks(page)` reports all stored normal appearances. The date policy distinguishes a comparison of timestamps from verification of the full resource list. The array policy compares content, resources, nested form resources and OPI entries, saved annotation states and object revision ownership. A stale network prevents plate output by default. `--trap-state` selects another defined appearance for one job. `--omit-traps` removes stored traps from the job without editing the PDF.

For local RIP output the caller may supply a `PdfTrapJob`. A pre-existing network has to be omitted before regenerating. The job defines physical spreads, a black threshold, coverage change threshold, per-ink neutral densities and optional rectangular zones measured in points from the top left of the rotated crop. The implementation spreads lighter ink under a denser adjoining colour. It reads from the original ink rasters throughout and stops at another boundary or unprinted paper. Parameters are supplied by the caller. Embedded PJTF references are inspected as data. No job-ticket programs or external files are run. The PDF 2.0 deprecation of trap networks does not remove legacy reading support.

```powershell
$job = '{"Width":0.25,"BlackWidth":0.4,"Zones":[{"Left":20,"Top":10,"Width":150,"Height":100}]}'
dotnet $check plate input.pdf 1 Yellow 600 zone.png --omit-traps --trapping $job
```

[Registration tests](../tools/PdfCheck/test_trapping.py) offset separately rendered plates by one point along both axes. At 72, 144 and 216 dpi the simulated gap was one, two and three pixels respectively. The trapped case left zero gaps. Further checks cover shared components, named ink densities, zone limits, calibration, screening, stored appearances and [later incremental replacements](../tools/PdfCheck/test_trap_networks.py).

## ICC transforms

For the 1.7 target, Table 67 identifies ICC.1:2004-10, profile version 4.2. The corrected PDF 2.0 Table 66 (issue 181) identifies the v2 and v4 header families. The 4.3 specification used here is ICC.1:2010. The [directory checks](../tools/PdfCheck/test_icc_directory.py) follow [ICC.1:2001-04, sections 6.1–6.3](https://archive.color.org/files/ICC_Minor_Revision_for_Web.pdf#page=21) and [ICC.1:2010, sections 7–8](https://www.color.org/specification/ICC1v43_2010-12.pdf#page=35). They cover the header, including the [version 4 decimal digits and reserved bytes](https://archive.color.org/specification/ICC.1-2022-05.pdf#page=34), date, D50 illuminant, default intent, common and class-specific tags, aligned non-overlapping extents, shared payloads and nonzero profile IDs. The digest check blanks the flags, intent and ID fields before hashing. Private payloads remain opaque. These checks do not certify every possible tag payload.

[Fallback examples](../tools/PdfCheck/test_icc_alternates.py) cover an indirect null, an explicit named ink, bounds, plate identity and a wrong metadata object. A [calibration match](../tools/PdfCheck/test_native_profiles.py) can use either a shared stream or identical decoded profile bytes at different object numbers. A matching destination retains the original device channels. A distinct profile requires conversion, even if its header describes the same family. The nonzero overprint test runs before quantisation. It distinguishes exact zero from a positive value that rounds to zero.

See the [earlier ICC specifications](https://www.color.org/old-specs/) and the [ICC version history](https://www.color.org/v4spec/). Both readers support earlier profiles. A later minor version alone does not force the alternate. Unsupported later data can fall back to the declared alternate or the matching device space.

`PdfColorProfile.ConvertTo` uses D50 connection values between profiles and preserves floating precision before device encoding. The source path supports matrices, curves, legacy tables, AToB and DToB. Output adds inverse curves and matrices, BToA and BToD for the selected intent. Lookup tables indexed by Lab use trilinear interpolation, consistent with [LittleCMS's output path](https://github.com/mm2/Little-CMS/blob/lcms2.17/src/cmsio1.c). Unknown multi-process elements are reported as limits. Curve sets, matrices, colour lookup tables and paired ACS markers are tested separately from later or proprietary extensions.

The [LittleCMS comparison](../tools/PdfCheck/icc_compare.py) measured all four intents on Windows sRGB, a generated sRGB profile and the Windows SWOP profile. Without black point compensation all 327,680 components in 24 transforms were within one step of LittleCMS 2.17.

A second run enabled the library's built-in compensation. Six of 24 transforms exceeded the three-step threshold. The largest difference was 24 in perceptual and saturation CMYK to RGB. The [LittleCMS estimator](https://github.com/mm2/Little-CMS/blob/lcms2.17/src/cmssamp.c) can use a different local black for those intents. The [independent ramp comparison](../tools/PdfCheck/icc_bpc_compare.py) therefore uses uncorrected LittleCMS 2.20 transforms, a perceptual local black for an output-capable CMYK source, a 256-sample device round trip, and a NumPy polynomial fit. This checks the steps of [the published black point compensation algorithm](https://archive.color.org/files/BlackPointCompensation.pdf) individually. All 86,016 component values in six compensated conversions differed by at most one step. Absolute colorimetric conversion bypasses compensation.

```powershell
$profiles = "$env:WINDIR/System32/spool/drivers/color"
python -B tools/PdfCheck/plate_compare.py --out artifacts/pdf/plate-compare.json
python -B tools/PdfCheck/icc_compare.py --rgb "$profiles/sRGB Color Space Profile.icm" --cmyk "$profiles/RSWOP.icm" --out artifacts/pdf/icc-compare.json
python -B tools/PdfCheck/icc_bpc_compare.py --rgb "$profiles/sRGB Color Space Profile.icm" --cmyk "$profiles/RSWOP.icm" --out artifacts/pdf/icc-ramp.json
```

[Calibrated colour tests](../tools/PdfCheck/test_calibrated_output.py) use a separate Bradford adaptation and check 432 samples against displays and process plates, including warm and cool source whites and black point compensation on and off. [Output intent tests](../tools/PdfCheck/test_output_intents.py) exercise page overrides, multiple local profiles, resource defaults, embedded files, checksum and channel mismatches and spectral ink names. An explicit `--output-intent` selects by zero-based index. URLs alone cannot trigger a profile download.

## Optional content and the viewport

For ListMode VisiblePages the input is the set of page rectangles with positive visible area, including partially visible facing pages. The [reference walk](../src/FreeSlate/Pdf/LayerUsage.cs) keeps group membership independent of the current toggle state or usage event. It visits referenced appearance states and icons, alternate images, nested masks, patterns and selected glyphs. An unsupported program outside a compatibility section retains the author's full list with a diagnostic. See the [positive and negative fixtures](../tools/PdfCheck/test_layer_usage.py).

The [native harness](../tools/PdfViewerCheck/Program.cs) checks the selected layer controls after changes of document, scroll offset, zoom, spread layout and reading direction. Thirteen checks passed in each of four consecutive runs. The [browser checks](../tools/PdfCheck/viewer_web_check.py) use the generated section boxes, stylesheet and production viewer script. All 14 sets of visible page numbers matched in both Chrome and Edge, including partial strips and horizontal scrolling. These checks use a fresh local profile and generated PDFs.

```powershell
python -B tools/PdfCheck/viewer_fixtures.py artifacts/pdf/interactive
dotnet run -c Release --project tools/PdfViewerCheck -- artifacts/pdf/interactive
python -B tools/PdfCheck/viewer_web_check.py --browser "$env:ProgramFiles/Google/Chrome/Application/chrome.exe" --out artifacts/pdf/spread-chrome.json
python -B tools/PdfCheck/viewer_web_check.py --browser "${env:ProgramFiles(x86)}/Microsoft/Edge/Application/msedge.exe" --out artifacts/pdf/spread-edge.json
```

### Layer expressions and usage

The checks in [test_layer_expressions.py](../tools/PdfCheck/test_layer_expressions.py) use 1,024 levels of indirect arrays with shared branches. Both evaluation and inspection use explicit stacks. Validation also visits operands after a decisive result. It rejects a back edge and validates the arity of each operator. Unmatched intent is ignored even below a negation. A named properties resource with an unrelated dictionary can use the same OC tag without hiding content.

The [usage cases](../tools/PdfCheck/test_layer_initial.py) compare initial layer state, manual changes, language and explicitly supplied user attributes. No account data is read from the system. Usage recommendations apply only to listed groups. A hidden text run advances the following glyph and retains its clip. Panel order checks cover shared 512-level collections, cycles and inherited null entries. An explicit empty order hides all controls. An explicit empty RBGroups array disables the inherited radio behavior.

`ReadPageWithInitialLayers` previews the default configuration without changing the open view. Independent placement of PDF 1.7 target graphics uses this initial state. For PDF 2.0 target graphics, a reference capture also applies the Print event from the default configuration. Interactive printing from the viewer instead uses the print event over the current view, restoring that view on completion.

## Tiling

The [cell state tests](../tools/PdfCheck/test_pattern_devices.py) distinguish a local device setting from an inherited page setting. Setting flatness inside a tiling cell or invoking an explicit device parameter through `gs` produces an advisory for PDF 1.7 and an error for PDF 2.0. The latter includes the halftone origin added to Table 52 by issue 260. A colourless stencil ignores transfer and screening, even in nested streams. Its permitted opacity still affects the result.

[Device grid fitting](../src/FreeSlate/Rendering/VectorTileGrid.cs) takes place at raster replay or at the 96 dpi CSS viewport for SVG. A later CSS scale or browser zoom resamples that output. For vector PDF export the original matrix is retained. Types 1 and 3 use a pair of integer device vectors of the original orientation. For Type 1 the separate cell transform limits displacement of all four corners of the painted BBox to one pixel, including cells larger than the repeat. Type 2 keeps the original affine geometry and fractional phase. A projected pattern boundary with zero height or width occupies one device pixel in that direction.

[Grid tests](../tools/PdfCheck/test_tiling_grid.py) check rotated, skewed and reflected repeats. The mean absolute green-channel difference at the matching integer displacement stayed below one step in both directions for each of 18 raster cases at 72, 144 and 216 dpi. Type 2 kept cumulative phase error within one pixel over at least twelve consecutive cells at each resolution. Tests of the SVG attributes measure displacement after composing the step and cell transforms. Negative steps and nonzero origins exercise placement of all overlapping neighbours. There is a 4,096-copy limit per period and the replay budget includes nested copies.

```powershell
python -B tools/PdfCheck/test_tiling_grid.py --examples artifacts/pdf/tiles-geometry
python -B tools/PdfCheck/compare.py artifacts/pdf/tiles-geometry --out artifacts/pdf/tiles-spread --dpi 96 --svg --browser "$env:ProgramFiles/Google/Chrome/Application/chrome.exe"
```

Across the twelve generated pages Chrome and Skia had a mean ink match of 97.118% at 96 dpi. The nine rotations, reflections and shears scored at least 99.63%. The three offset overlap cases all scored 88.63%, with the same three red, blue and white control pixels in Chrome, Skia, MuPDF and Poppler. MuPDF's standalone SVG rendering made the pattern regions solid black in this particular comparison. This result is excluded from the browser metric.

On the existing patterned Type 3 glyph page (`TextEffects_TextOutline/ours.pdf`) the ink matches were as follows.

| dpi | MuPDF to native | MuPDF to Chrome | Native to Chrome | MuPDF to Poppler | MuPDF PDF to MuPDF SVG |
|---|---|---|---|---|---|
| 96 | 95.138% | 91.269% | 94.898% | 12.232% | 47.565% |
| 144 | 96.176% | 96.815% | 97.634% | 11.234% | 47.293% |
| 288 | 98.305% | 96.002% | 97.351% | 10.228% | 42.785% |

At 288 dpi the browser requires a whole number of CSS pixels. Its raw screenshot has two extra columns and one extra row. The comparator records the rounding margins and measures the requested viewport without rescaling.

## Shadings and patch edges

For [all seven shading families](../tools/PdfCheck/test_shading_bounds.py), colour values are limited after interpolation or function evaluation in the declared colour space. The nonlinear Separation example distinguishes this order from clipping display channels at the end. The same tests check a null mesh function, invalid unused dictionaries and an invisible ink in a four-channel transparency group. A separate [Indexed test](../tools/PdfCheck/test_graphics_iso.py) compares base-space interpolation against a lookup table with a contrasting intermediate index.

The [domain checks](../tools/PdfCheck/test_gradient_domain.py) include reversed parameters, both extension flags, narrow intervals, non-nested circles, coincident axes and a nearly tangent cone. The independent 48-digit quadratic reference checked 11,088 radial samples, all within one grey level. Four steep powers at 432 dpi stayed within two levels. Function and general two-circle shadings use the raster sample position. AntiAlias requests use four premultiplied samples per output pixel within the shading budget. Exceeding the extra sample budget gives a warning.

[GradientKnots](../src/FreeSlate/Pdf/GradientKnots.cs) retains sampled-function knots and two distinct limits at stitching boundaries. An early raster-only fallback caused new processing limits on 20 external files and one specification. The [vector regression](../tools/PdfCheck/test_gradient_stops.py) includes 48 page-sized gradients and a reversed nested sample table. Rechecking all 824 pages of the 21 affected files restored the earlier outcomes. The full 6,512-file comparison then showed no new diagnostic codes or reduced page coverage.

[Mesh probes](../tools/PdfCheck/test_mesh_precision.py) evaluate the boundary cubics independently by de Casteljau subdivision and invert the coordinate functions by bisection. At 144 and 576 dpi, the transformed triangle, lattice, Coons and tensor interiors differed by at most one channel level. All 600 boundary samples fell within 0.6 raster pixels of the cubic, including the half-pixel centre rule. Separate tests cover each continuation direction, folds, patch order and a discontinuous function after interpolation. The [record tests](../tools/PdfCheck/test_mesh_records.py) also validate unused mesh streams.

[Patch refinement](../src/FreeSlate/Pdf/MeshPatches.cs) uses a bicubic net in raster coordinates. For a parameter cell of side h the bound for position interpolation is h² times the sum of the suprema of the norms of the two pure second derivatives and twice the mixed derivative, divided by eight. This follows by Taylor expansion about the interpolated point and the variance bound h²/4 on each axis. The control-net differences bound these derivatives. Connected edges share the finest required dyadic subdivision, including reversed edges. The geometric target is 1/16 raster pixel, distinct from the final pixel sampling error. Refinement stops with a diagnostic above 2,048 subdivisions on an axis. The patch cap is 65,535 and the page budgets are 160 million mesh/shading work units and 32 million raster samples, up to 16 million per shading.

## Soft masks on images

The [source-sample tests](../tools/PdfCheck/test_mask_sources.py) exercise PDF 1.7 §11.6.5.3 and PDF 2.0 §11.6.5.2. With Matte the sample dimensions must agree. A malformed unequal pair produces a validation error, with a tolerant rendering that ignores the invalid matte. Without Matte, independently interpolated grids share the same transformed unit square. The rotated and unrotated nonlinear Separation cases stayed within three channel levels along the tested lines. Separate plate checks distinguish zero shape from zero opacity when selecting transfer functions.

```powershell
python -B tools/PdfCheck/test_mask_sources.py --examples artifacts/pdf/mask-grid
python -B tools/PdfCheck/compare.py artifacts/pdf/mask-grid --out artifacts/pdf/masks-compare --dpi 96 144 288 --svg --browser "$env:ProgramFiles/Google/Chrome/Application/chrome.exe"
```

All 24 document-resolution pairs completed. Native versus Chrome ink match was 100% at each resolution. SSIM was 0.99618, 0.99561 and 0.99443, respectively. Ink match measures coverage and can conceal colour differences. For example, the first palette entry in the RGB fixture has premultiplied samples (64, 32, 12) on black with alpha 128/255. Removing the black matte before compositing on white adds 127 to each stored value. At (20, 45) points at 96 dpi the expected (191, 159, 139) matched both Chrome and Skia. MuPDF gave (189, 142, 132) and Poppler gave (159, 143, 133). Indexed Lab also differed between engines. The unit tests use the base components, ranges and alpha in the file to check the computation directly.

## Transparency groups and masks

[Process groups](../tools/PdfCheck/test_process_groups.py) cover both editions, including the sixteen standard modes, page and isolated CMYK, inherited print space, RGB and gray children, RGB and CMYK profile data, spot tints, a non-isolated group on a partly transparent backdrop, knockout, overprint and a device transfer. The independent Python implementation uses unassociated colours and computes the compositing equation directly. The [row compositor](../src/FreeSlate/Pdf/ProcessCanvas.cs) carries premultiplied components and tracks group contribution separately from background alpha. The first three lightnesses represent the complements of C, M and Y. K has its own channel. Shape, opacity and the independent spot plates stay separate.

The [soft-mask fixtures](../tools/PdfCheck/test_group_masks.py) cover a nested alpha mask in a transformed luminosity mask, independent BC, isolation, transfer after luminosity, source image samples, the named ink alternate and CIE Y derived from the composited ICC sample. A profile containing only the device-to-PCS lookup fails the bidirectional check in 11.3.4. The validator checks profile direction declarations and the presence of the matrix and tone curves for matrix profiles. Actual destination parsing is also required for conversions into that space. Unsupported inverses fall back with a diagnostic. In a luminosity mask, weighted process ink plus black is clamped once. For example (1, .25, .1, .4) on white produces gray 219 after masking a black object. Reducing the channels to RGB before weighting gives a different result.

```powershell
python -B tools/PdfCheck/test_process_groups.py --examples artifacts/pdf/native-group-pages
python -B tools/PdfCheck/test_group_masks.py --examples artifacts/pdf/native-group-pages
python -B tools/PdfCheck/compare.py artifacts/pdf/native-group-pages --out artifacts/pdf/groups-browser --dpi 96 144 288 --svg --browser "$env:ProgramFiles/Google/Chrome/Application/chrome.exe"
```

All 42 document-resolution pairs completed. Chrome versus native ink match was 100% in all three aggregates. SSIM was 0.99996, 1.00000 and 1.00000. Both backends receive the same converted component raster. The MuPDF-to-Chrome ink match was 71.530%, 74.645% and 75.730%. MuPDF-to-Poppler match was 63.621%, 74.597% and 63.981%. These unprofiled process conversions, masks and knockout cases are assessed by the numerical tests as well as by external rendering of the exported copies. The separate comparison against MuPDF plate output also passed on all 144 plates. A regression with an inverse transfer on an opaque process group revealed double application during colour replay. The test now checks the ink value on each side of the change and a blank area.

Ordinary display groups stay in the vector scene. Native process conversion uses the requested shading resolution or plate dpi at the outer boundary, with subpixel sampling up to four million output pixels. The interpreter limits a raster to 8,192 per side and about 16 million pixels and reports reduced resolution. Component storage and processing have separate budgets of 256 MiB and 500 million work units. Glyph labels, text positions and links remain available. Scaling an already exported SVG can expose the raster resolution. Output profiles, actual ink mixing and interpolation at edges can change the screen appearance.

## Device coverage and separation simulation

The optional `PdfPlateOptions.ScanConversion` mode implements the device grid of ISO 32000-1 clause 10.6.4 and ISO 32000-2 clause 10.7.4. The display and default continuous-tone proof keep antialiasing. On the device grid, path outlines and interiors contribute whole pixels. A clip and its marks are converted separately before intersection. Sampled images use the inverse transform at pixel centres. Glyphs keep their own rasterisation and Skia handles zero-width hairlines. Nonzero strokes use the expanded outline including dashes and caps. The same choice applies to the screen selector raster.

```powershell
dotnet $check plate input.pdf 1 Black 300 black-device.png --scan --dots
dotnet $check simulate input.pdf 1 144 page.png --scan
dotnet $check simulate input.pdf 1 144 page-spot.png --spot-color Orange F16D24 --profile press.icc
python -B tools/PdfCheck/scan_compare.py --count 64 --seed 1074
```

[Device examples](../tools/PdfCheck/test_scan_conversion.py) check subpixel strips, integral boundaries, degenerate paths, disjoint subpixel clips, winding, partially covered screen selectors, image sampling and pattern phase. [An independent pixel test](../tools/PdfCheck/scan_compare.py) uses the separating axis theorem on an integer grid of sixteenths of a pixel. Across 64 pages, 4,480 triangles and 691,200 pixels, the 107,648 marked pixels and all paper pixels matched. This exact comparison covers linear triangles. Curves use the renderer's device flatness setting and bounded subdivision for remaining curved segments. Geometry uses the precision of the retained Skia paths. A proof can reject excessive work, including over 250,000 repeated cells, one million work units in one path or 32 million in one raster pass. Image resampling also limits each decoded source to 40 million pixels and the total source and destination work to 400 million per pass.

The [spot rank test](../tools/PdfCheck/test_spot_order.py) evaluates every one of the 21 predefined spot functions independently at 64 positions per cell, with every possible white pixel count. The 1,365 cells matched. [Named screen checks](../tools/PdfCheck/test_screen_choice.py) include ordered PDF 2.0 alternatives and a device threshold of 60,000. A named proprietary screen with no usable local definition falls back to the device default. In a Type 5 screen both a nonprimary component and its default need transfer functions.

`PdfDocument.SimulateSeparations` in FreeSlate.Skia returns an sRGB preview, the actual ink names, profile choice and limitations. The press can use an explicit local CMYK profile or the page's effective CMYK output intent. It uses nominal CMYK when no usable subtractive profile is supplied. A referenced colourant table can identify a process condition without opening external locations. The simulated process model is CMYK. A nonstandard table is reported as a limitation. Each caller-supplied spot maps a PDF name to a solid sRGB value in `0xRRGGBB` format. A spot without such a definition uses its PDF alternate. Tints of the selected spots interpolate between paper and the solid's XYZ value. Independent process ramps come from the press profile or the nominal single-ink RGB conversion. The renderer multiplies the white-normalised D50 XYZ contributions, restores the reference white and converts to sRGB. `--dots` combines the screened results. This is a local simulation on white paper. It has no measurements of the physical ink, paper or their spectral interaction.

[Simulation tests](../tools/PdfCheck/test_simulated_press.py) compare process overprint and knockout, spot dilution and alternates, pages with different embedded press conditions, a supplied profile, external references, screened output and invalid choices. Gray conversion tests include saturated CMYK, images and groups. Black is included before clipping the weighted sum. Unremapped DeviceGray uses the black plate even with a CMYK profile.

## Painting one object in parts

ISO 32000-1 and ISO 32000-2, 11.6–11.7. The [combined painting cases](../tools/PdfCheck/test_combined_paint.py) distinguish a path painted by B, B*, b or b* from consecutive fill and stroke instructions. The fixtures also cover filled and stroked glyphs in rendering modes 2 and 6. With both overprint flags set and equal alpha constants, the solid paints contribute inside a common group before applying object opacity and blending. Inside a transparency group or when transparency parameters are active, unequal constants or a single enabled overprint flag cause the stroke shape to remove the fill contribution in the overlap. This also affects an ink left unpainted by the stroke.

For a fully opaque normal operation outside a transparency group, the rule in 8.5.3.1 (EC3 issue 103) instead preserves the result of filling and then stroking. A regression in this distinction changed cyan on the inner half of an overprinting magenta outline with a non-overprinting magenta fill. The unchanged prepress test and two new controls cover both models. With MuPDF 1.28.2 and active separations, all 120 sampled cyan and magenta values matched in the opaque case, including separate and combined paths in both editions.

[Colour conversion cases](../tools/PdfCheck/test_group_conversion.py) check the rendering intent, black generation and undercolour removal in force when invoking a form. Reusing an image after changing these parameters has a separate cache entry. [Compositing cases](../tools/PdfCheck/test_compositing.py) evaluate the source and result alpha, knockout, shape, opacity, mask precedence and image sample grids. A PDF 2.0 soft-mask image carrying ID or OPI contributes a deprecation advisory. Neither entry changes the image samples.

[Pattern cases](../tools/PdfCheck/test_pattern_transparency.py) compare non-isolated tiles on two different backdrops and on process plates. A tile that depends on its backdrop is evaluated at its actual position. Overlap between cells precedes the pattern object's own opacity and soft mask. Uncoloured cells may set transparency without setting a colour. A shading pattern starts with the stream's initial graphics state and may override it locally. The repeated dependent path has a budget of 65,536 cells. The combined solid-paint tests do not establish precision for every combination of patterned text, curved edges and physical ink screening.

## Production boundaries and stored plates

`PdfDocument.PageInfo` retains the source rectangles. `PageBoundaries` reports the intersection of each frame with the media, and distinguishes an inherited crop from a default derived from the media. A frame outside the media has no effective area. Use `Size(page, box)`, `ReadPage(page, box)` or `PdfPlateOptions.Box` to choose a frame. The default is CropBox. A production run may select BleedBox. TrimBox supplies the final trim placement. `ReadBoundaryPreview` creates a separate media-sized scene. Its screen guidelines respect the defined boxes, default user units, RGB style, width, dash lengths and phase zero. A missing style can use application defaults. A missing box gets no guideline.

The viewer exposes this under **PDF-Optionen → Dokument → Seitenrahmen und Farbauszüge**. Individual guides can be hidden. The proof uses the bleed frame, with the document's copy and high-quality print permissions. `PdfCheck boundaries source.pdf 1 proof.png` produces a 72 dpi illustration and reports the geometry. Its optional JSON accepts `Show` as a list of box names, a `Defaults` map and a `Dpi` setting. With `Frame` instead it renders only the selected page area. Both `plate` and `simulate` accept `--box BleedBox` or another frame.

A page with SeparationInfo is already one colourant of a sheet. `PageSeparations` returns the declared ordering and checks reciprocal membership. PDF 2.0 deprecates this feature. Rendering such a set associates gray coverage with its specified ink. The stored page group replaces process separation of a composite page. Individual plate access rejects an absent or ambiguous name. Previewing a group uses its actual component in each Separation or DeviceN tint function. Supplied spot solids override those alternates. A missing spot alternate falls back to black with an explicit limitation, and incompatible output sizes cannot be combined. Device transfer, calibration and screening remain per plate.

`test_page_boundaries.py` compares pixel locations for all four rotations, width scaling, even and odd dash arrays, defaulted and inherited values, media intersections and bleed output. `test_preseparated.py` covers both file editions, mismatched orders, gray images, screened output, alternate ramps and coloured marks in paths, images and gradients. The diagnostic distinguishes declared resources from sampled process and named ink usage. These checks do not certify every possible colour conversion on a physical press.

## Legacy external program data

`PdfDocument.ReadPostScriptXObject(objectNumber, languageLevel)` implements PDF 1.7 Table 88 as a passive reader. Both `PS` and `Form` with `Subtype2 /PS` are accepted. For a known level-one target it uses the optional `Level1` stream. Other targets receive the primary program. The [byte comparisons](../tools/PdfCheck/test_ps_fragments.py) include binary data and line endings, copy restrictions, malformed alternatives and the PDF 2.0 rejection. The `ps-fragment` probe returns base64 in JSON. The content is untrusted program data. FreeSlate never executes the program or splices it into the flattened print output.

[InspectPostScriptResources](../src/FreeSlate/Pdf/PostScriptResources.cs) reads one selected program with copy permission. For example, `PdfCheck ps-resources source.pdf 1 2 Outer Target` inspects `Target` inside the page-one form `Outer` for language level two. Omit the form name for a direct page resource. A form's explicit resource dictionary replaces the page dictionary. A missing dictionary uses the page's resources. The page number starts at one, and offsets into the selected decoded bytes start at zero.

The [lexical checks](../tools/PdfCheck/test_ps_resources.py) compare literal font operands with `BaseFont` values. They identify Type 1 and TrueType matches, other font kinds, duplicate base names, resource keys used as names and possible references to PDF procedure sets. Findings omit private operands and report procedure nesting. An indirect operand or category stays unresolved in the original `References` list. `TextScanned` describes only static inspection. Dynamic definitions, control flow and operator redefinition can change runtime behaviour. Binary continuations and malformed literals stop inspection. The pass is bounded to 4 MiB, 250,000 tokens and 2,048 candidate references.

[`DerivedReferences`](../src/FreeSlate/Pdf/PostScriptOperands.cs) records additional candidates at the operator offset. The [controls](../tools/PdfCheck/test_ps_operands.py) cover literal name conversion, scalar bindings, simple stack operations, font matrices and procedure sets. An unknown operation or procedure boundary clears the local evidence. This pass retains at most 128 stack entries and 128 bindings, with one million work units and 2,048 findings. It never follows a branch, loads an external font or executes a procedure.

## Flattening for PostScript

ISO 32000-1 Annex K describes an irreversible conversion for opaque printing. The [Level 3 writer](../src/FreeSlate.Skia/PdfPostScript.cs) first evaluates the Print event and flattens each selected page onto white. It uses alternate colour values for spot inks by default. Supply `SpotColors` to decide which inks the press can use before combining the plates. An empty map selects process inks only. `SimulatePress`, a local ICC profile, a selected output intent or stored separations can also request a press proof. A rendered job contains no live form controls, selectable text, editable layers or executable input programs.

Each output page uses one opaque RGB image. Its CIEBasedABC definition decodes the [sRGB transfer curve](https://www.w3.org/TR/css-color-4/#color-conversion-code) and uses the linear primaries adapted to the ICC D50 white point. The tests compare the columns with LittleCMS. The matrix order and image operators follow chapters 4 and 8 of the [PostScript Language Reference](https://www.adobe.com/jp/print/postscript/pdfs/PLRM.pdf). The program rounds both the paper and the painting extent to the same output pixels. Source DPI controls the stored image resolution. A test with a 62.75 point side previously left one paper row unpainted at 144 dpi.

The writer requires extraction and high-quality print permission, a writable empty destination, 1–9,600 dpi, at most 40 million raster pixels per page, at most 65,536 pixels per side and a job of at most 256 MiB. Separation proofs retain their own channel limits. Preparation is staged before the destination is written. Like other stream exports, an I/O failure during the final copy may leave a partial output.

```sh
dotnet run --project tools/PdfCheck -- postscript input.pdf new-job.ps options.json
python -B -m unittest discover -s tools/PdfCheck -p test_postscript.py
python -B tools/PdfCheck/postscript_compare.py --gs path/to/gswin64c.exe --out results.json
```

For example, `{"Dpi":144,"Box":"CropBox","Pages":[2,1],"SpotColors":{"Rose":33023}}` paints page two before page one and supplies a solid RGB value for one spot.

[The independent comparison](../tools/PdfCheck/postscript_compare.py) ran the same generated jobs in [Ghostscript 10.08.1](https://github.com/ArtifexSoftware/ghostpdl-downloads/releases/tag/gs10081) with the png16m device at 72, 144 and 288 dpi. All 27 jobs produced their expected 33 pages. Among 6,323,022 RGB channel samples, 1,932 differed by one step, none by more. The set covers CalRGB, two PDF versions, colour ramps, translucent paints, annotations, rotation, fractional paper sizes and spot decisions. Ghostscript is a test-only interpreter. No physical printer was used.

## Colour plates and retained inks

The 20 illustrations of PDF 1.7 Annex L are informative. `test_colour_plates.py` uses original artwork and numeric counterparts. Its eleven tests cover primary lights and print channels, profiled RGB, Lab axes, clipping and four rendering intents, two- and four-ink images, coloured and stencil tiles, axial and radial shading, a deformed Coons patch, isolation, knockout, group alpha, all sixteen blend modes in both paint orders, and overprinting. The Coons test inverts a known boundary analytically. The radial tests solve the two-circle equation separately at the four sample locations of each output pixel.

In the last example (also PDF 2.0 Figure 75) an implicit non-isolated group must retain selected backdrop inks before Screen is applied. Previously an ordinary blend layer started from transparent black and lost the retained magenta ink. The component compositor now uses the current row as the initial backdrop and removes its residual contribution before applying the outer blend. At an intersection with partial backdrop alpha, only the overlapping part selects the backdrop.

`python -B tools/PdfCheck/overprint_compare.py path/to/gswin64c.exe` checks all eight combinations of opacity, overprint and Screen on a CMYK ramp. The comparison covers 30,720 interior channel values per edition, with no samples omitted inside those regions. Each must agree with the arithmetic within one level and with at least one external renderer within three. Both editions passed. The largest difference was one level from the formula, three from Ghostscript 10.08.1, and five from MuPDF 1.28.2 with separations enabled. A single magenta value per edition exceeded three levels against MuPDF at (112, 55). FreeSlate gave 225, the formula and Ghostscript gave 224, and MuPDF gave 220 with 222 directly above and below. This is a digital comparison at 72 dpi.

## Halftone and transfer selection through transparency

`PdfPlateOptions.HalftoneSelection` defaults to `Classic` (11.7.5.2 and Annex N.2). The settings of a transparent topmost paint fall back to the page defaults. A mixed tiling cell must pass the opacity test as a whole. A transparent hole in the pattern does not cover the previous object.

`ObjectBased` is the optional alternative in PDF 2.0 Annex N.3. It assigns per-ink settings after composition using the topmost contributing elementary object. Soft masks including their transfer curves, image alpha, clipping, knockout, group opacity, and template gaps all affect this decision. An overprint keeps the earlier settings on retained channels. Where no mark has owned a channel, an overprinting object that marks another colourant can supply its settings. Ordinary painted areas with the default selector still take priority. A halftone component can specify a transfer for a spot ink. A primary TR or TR2 function alone does not set that spot transfer.

Use `--halftones classic` or `--halftones object` on `plate` and `simulate`. Add `--dots` for screened output. The viewer offers both choices under **Seitenrahmen und Farbauszüge → Druckvorschau**. Changing them does not modify the source. These are digital proofs at the selected resolution.

All 12 tests in `test_screen_selection.py` and 56 related checks passed. The headless viewer exercised default selection, named-ink retention, switching to dots and returning to the guide view.

## Resolving the group blending space

`PdfDocument.GroupBlendingSpaces` and `PdfCheck group-colors file.pdf page [--output-intent index]` report the invocation tree used to paint a page. A form object can occur several times with distinct parents. This trace is sensitive to visible content and the selected local output condition. The separate Annex Q check inspects stored programs, including hidden ones.

For 2.0 the implementation follows 11.7.2 and the decision diagram in Annex P. An isolated group can resolve a named space, a CIE-based default or the nearest compatible CIE ancestor, across intervening groups with different channel counts. Non-isolated groups and isolated groups without CS inherit the direct parent's choice. The ordinary display assumes RGB. An explicitly selected, compatible local output intent with conversion in both directions can be used as the page blend space. Individual source profiles may have a forward transform only. A luminosity mask starts an independent hierarchy.

The group decision also applies to ordinary colour operators, palette bases, images and shading computations. An ICC CMYK group accepts direct named process tints and preserves overprinting. Image reuse keys include the ancestor spaces. Switching rendering intent in a nested form retains the parent's selected colourants even if no forward table is supplied for that intent. Entering a genuinely different space still uses the rendering intent at invocation.

`test_blend_selection.py` combines ten numeric and structural probes. A shared descendant alternately sees normal and swapped RGB primaries, including traversal through an intermediate group of another size. The conversion test in `test_group_conversion.py` additionally distinguishes the 1.7 and 2.0 device-space rules from explicit calibrated input and checks all three inverse transforms.

## Numeric function checks

The [numeric interface](../src/FreeSlate/Pdf/FunctionSamples.cs) evaluates a stored function before colour conversion. It uses the same implementation as rendering and requires extraction permission. [Value tests](../tools/PdfCheck/test_function_values.py) cover every permitted sample depth, reversed Encode and Decode, 1,024 input axes of which only two vary, 100 exponential outputs, and independent calculator stacks of 100 and 256 entries. A sampled function uses interpolation taps only for varying axes. A byte array can hold fewer than 2^34 bits, so at most 33 axes can each have two or more samples.

The stitching checks use both sides of each interior cut, a last singleton in both editions, a first singleton only in PDF 2.0 and the single-piece constant-domain case. The first singleton maps to the first encoding coordinate, including on an effective edition upgrade. A shared chain of 4,096 nested functions exercises iterative preparation and selection. Child domains clip after each mapping, and return values meet the intervening ranges from innermost to outermost. An unselected cycle fails during preparation.

The [calculator comparison](../tools/PdfCheck/calculator_compare.py) uses 45 fixed expressions covering all 42 operators on a 2,049-point input grid in each edition. Ghostscript 10.08.1 runs only the built-in expressions in a separate process. The comparison checks 184,410 values. Discrete and exact dyadic results have zero tolerance. The single-precision reference is printed at a fixed scale of 2^20. The tolerances are 0.00006 degree for atan and 0.0000015 for the remaining inexact cases. The maximum difference was about 0.00001525 degree. All values met their respective bounds.

The batch limit is 65,536 rows and two million input and output scalars combined. The evaluator bounds preparation at 16,384 distinct nodes and two million work units, interpolation at 1,048,576 combinations per point and calculator stack space at 256 entries. The tests do not establish numerical equivalence for arbitrary programs.

## Forms and imported pages

Form definitions are checked even outside the page tree. In PDF 1.0 a name is required and must identify the object in the active resource dictionary. In PDF 1.0 and 1.1 the page supplies the actual resource lookup. If the local dictionary repeats a resource under a different name, the validator reports the mismatch. Independent forms use their own dictionary, required in PDF 2.0 under correction 292. Correction 463 concerns the two different ways to associate a form with the structure tree. Both parent keys are checked even on a form that has never been invoked.

Ordinary viewing and printing use the local proxy. For section 8.10.4 the caller may explicitly supply a list of `PdfReferenceUpdate` objects to `PdfDocument.ReadPageWithReferences` or to `PdfRevisionEdit.ReferencePages`. Select the host form by object number and provide an already open target document, or omit the target to select the embedded file on that reference. No file path or URL is opened based on document data. These are library and PdfCheck operations. The desktop viewer uses the ordinary proxy.

* Resolve a zero-based page index or an exact unique page label. Reject the wrong permanent identifier and warn if the revision identifier has changed. Unavailable targets keep the local proxy during viewing. An explicit refresh fails before writing the incremental suffix.
* Content remains in target page coordinates, even outside the target crop. The enclosing form retains its own matrix, bounding rectangle, group and membership. Normal printable appearances are placed as subsidiary forms using the transformed appearance bounds, state and stored blend mode. Field actions and interactive annotations are omitted. Optional graphics retain the captured membership for the target edition. Newly registered snapshot groups retain the host configuration choices.
* The temporary view binds copies without changing the source index. A persistent refresh requires modification rights on the host and extraction rights on the target. For a signed host, use the temporary view if extraction is permitted. Make any required version upgrade explicitly. The source must have a stored page and self-contained graphics. Dynamic XFA layout, external streams and target edits that have not been saved are outside this operation. The earlier revision, shared resources and hidden graphics can remain present in a new copy. A refresh is unsuitable for redaction.

`test_reference_pages.py` compares the temporary rendering with the new proxy for both editions, an embedded target, local layer choices, altered identifiers and failure cases. MuPDF independently opened the encrypted incremental copy, checked that the original revision still formed its prefix and confirmed the selected colours. Two page-only comparisons at 72 dpi were byte-exact. With rotated annotation appearances, 40 of 10,800 pixels per edition differed on two vertical edges, with maximum difference 15/255. MuPDF reported a transformed right edge at 69.99999237 pt for 70 pt. Every placed edge was within 0.00001 pt and all interior samples agreed. The check bounds coverage separately from vector coordinates. At 1-bit coverage the same rounding can move a raster edge by one pixel. Strict pypdf logs a nonzero first cross-reference subsection for these incremental saves. Sections 7.5.4 and 7.5.6 allow the added section to begin above zero when object zero is unchanged.

Run `reference-view host.pdf preview.png 5 target.pdf` or `refresh-reference host.pdf copy.pdf 5 target.pdf` with PdfCheck. Replace the final argument with `--embedded` for the file stored on the reference. The commands require new output paths.

## Device colour, transfer and multilevel halftones

[Colour planes](../tools/PdfCheck/test_device_grid.py) compare 453,600 output components in the two editions against independent conversions on 120 by 90 grids. [Alternate colours](../tools/PdfCheck/test_gray_alternates.py) retain CMYK primaries and the black channel for gray conversion, including nested tints and images. For example, 100% cyan with 36% black gives a gray sample of 87 out of 255. Converting that colour through clipped display RGB first had given 114. [Transfer checks](../tools/PdfCheck/test_device_transfer.py) cover all 256 byte inputs and exact mid-gray. Effective function ranges clip before the output check. These probes cannot establish the range of an arbitrary function on all real inputs.

`PdfDocument.ScreenHalftoneLevels` accepts a caller's row-major additive plane from 0 to 65,535 and returns the actual codes on a device with 2 to 65,536 evenly spaced levels. White has code `levels - 1`. The threshold selects the lower or higher adjacent code after transfer. A zero threshold counts as one in its original precision. The earlier `ScreenHalftone` API still returns 0 or 255. A reusable result requires copy permission. [Endpoint tests](../tools/PdfCheck/test_halftone_levels.py) compare all 65,536 inputs at six level counts per edition, including the full 16-bit range. The 1.7 rule for implicit gray correction of a spot ink outside a composite screen is absent after EC3 issue 311. Explicit component correction takes precedence in both editions.

[Screen probes](../tools/PdfCheck/test_screen_ranks.py) check all 21 named functions over each possible count of white samples in a 16 by 16 cell. Positive angles turn towards positive device y. The precise option evaluates the angle and frequency without snapping the axes. Its rank map has 256 by 256 samples. The ordinary option rounds the cell vectors and also uses a bounded rank map above a 1,024 pixel period. For extremely short periods it uses at least one device pixel. Threshold tiling has independent checks in the original two-vector basis, including common factors, large translated origins and two unequal rectangles. [Further controls](../tools/PdfCheck/test_device_tolerance.py) check composite nesting, the default flatness at zero and the error on each RGB gradient channel. These are digital proofs. No physical press was used.

Use `PdfPlateOptions.ScreenLevels` for two to 256 steps per ink. The optional Dots plane reports ink amounts scaled to 0 through 255. The earlier Bilevel choice selects two levels. In the viewer, **Druckvorschau** offers the level count next to **Rasterpunkte anzeigen** and the independent area sampling option **Flächen bis zum Pixelrand füllen**. This changes neither the PDF nor its print settings. [RGB rendering](../tools/PdfCheck/test_device_raster.py) uses the same device scan converter for `PdfPageResult.DevicePng` and `render --scan`. The test compared 108,000 RGB pixels across two resolutions and both editions and separately checked reflected and rotated images.

```powershell
'[0,21845,43690,65535]' | dotnet $check screen-levels input.pdf 1 H 300 4 4
dotnet $check plate input.pdf 1 Cyan 300 cyan.png --levels 4 --scan
dotnet $check simulate input.pdf 1 144 paper.png --levels 4 --scan
dotnet $check render input.pdf rgb-output 144 1 --scan
```

## Transparency in the two core editions

[Endpoint checks](../tools/PdfCheck/test_blend_endpoints.py) and [component grids](../tools/PdfCheck/test_blend_planes.py) compare the blend tables of 11.3.5. At backdrop zero and source one, ColorDodge returns one in PDF 1.7 and zero in PDF 2.0. At backdrop one and source zero the corresponding ColorBurn results are zero and one. The two sets of RGB grids cover 786,432 component comparisons and the non-separable gray grids cover 21,632 locations. The allowed rounding error is one output level. Separate checks use partial source and backdrop alpha.

* The renderer uses the effective source edition. Two fixed [SkSL](https://skia.org/docs/user/sksl/) programs in [PdfBlendEndpoints](../src/FreeSlate.Skia/PdfBlendEndpoints.cs) implement the legacy endpoints for premultiplied samples. No shader source comes from the input file.
* A static copy renders the entire affected page to an image when it still contains an active legacy dodge or burn operation or when exporting such a modern operation to PDF 1.7. This preserves the appearance at the cost of vector resolution and selectable page text. The raster uses the requested resolution or 300 dpi by default, bounded by 16,384 pixels per side and about 40 million pixels. MuPDF reads all four source and target combinations in the test. Internal navigation survives when requested.
* HTML draws the affected legacy page through the component renderer at the configured shading resolution. It retains text labels and links. Modern pages can use the CSS modes. A colour mode inside a purely alpha mask has no effect on the page colour. The [preference tests](../tools/PdfCheck/test_blend_preferences.py) distinguish an unsupported name in a file from the reader's fallback, and separately report the PDF 2.0 retirement of array-form BM.

[Placed pages](../tools/PdfCheck/test_placed_groups.py) preserve their own group inside the proxy. The page on paper has an isolated initial backdrop. On placement a non-isolated page inherits the parent's blending space. A nested group retains knockout independently of the outer group. [Invocation tests](../tools/PdfCheck/test_form_transparency_scope.py) draw a shared group at multiple positions and compare an ordinary form's separate paints with a transparency group's single contribution.

[Mask tests](../tools/PdfCheck/test_mask_alpha_values.py) measure the alpha of overlapping paints before the transfer, compare the result inside and outside the form bounds, and exercise both ends of a transfer that exceeds the unit interval. The interpreter retains image samples for a parent process group even while a nested mask is evaluated independently. A luminosity mask nested within an alpha mask re-enables colour conversion and None cancels its effect. The image cache distinguishes an alpha invocation from a colour invocation in either order.

## Overprinting in a device group and on named plates

[Plate comparisons](../tools/PdfCheck/test_compatible_plates.py) cover retained and marked components of a path, a stencil, a sampled image and a shading. For example, with 60% cyan and zero source cyan in nonzero overprint mode, Screen receives the retained 60% as its second input. The output is 36% cyan at full opacity and 48% at half opacity. The check compares a default device page with an explicit CMYK group in both editions. An unprofiled RGB screen preview can still report a CMYK conversion or complex overprint approximation. Those limitations are checked separately from plate values.

The [spot grid](../tools/PdfCheck/test_spot_blends.py) makes 192 comparisons across 16 blend modes, three cases per named ink, implicit and explicit RGB groups and two editions. A white-preserving separable mode applies to a spot. Other modes use Normal on that plate. The [group probes](../tools/PdfCheck/test_group_inks.py) distinguish a separately available ink from a process name that must use an alternate in a different blending space. A mixed additive NChannel sample keeps its real process component values and its own spot coverage. [Missing-ink checks](../tools/PdfCheck/test_missing_group_inks.py) compare six planes with two, one and no spot inks available. The rendering uses the individual substitutes for the missing inks and keeps the remaining physical channels.
