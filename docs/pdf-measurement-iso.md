# PDF page measurements and geospatial features

## 12.9 Measurement and number formats

`test_measurement_paths.py` combines path lengths, a concave polygon, distant origins and explicit closing points. `MeasurePath` selects the last matching viewport at the first vertex. All subsequent edges use the same units. The reported area is the absolute signed area. Traversing the same polygon in reverse leaves it unchanged. Oppositely wound loops in a self-intersecting path can cancel.

The tests cover lettered prefixes and suffixes, fixed and variable precision, decimal ties and propagation of fractional remainders. The initial units, signed coordinate differences and slope are available when the axes are incomparable. Operations needing a common scale are then absent.

The focused commands below use the active build selected by `PDFCHECK_DLL`.

```powershell
Push-Location tools/PdfCheck
python -B -m unittest test_measurement_paths test_measurement_usage test_measurements test_map_display
Pop-Location
```

## ISO 32000-2 section 12.10

Geospatial registrations preserve source coordinates and optional display coordinates separately. A neatline limits the conversion domain and the default covers the unit square. World-space registration can use an affine fit to noncoplanar controls. A projected matrix uses the PDF row-vector convention and a two-dimensional input has zero height. Point cloud attributes follow their declared column order. Preferred linear, area and angular units keep the US survey foot distinct from the international foot. The acre conversion uses the international definition. Height is never rescaled by a horizontal preference.

The built-in offline conversions operate within each datum. WGS 84 uses EPSG 4326 and 4979, Web Mercator 3857, World Mercator 3395 and UTM zones 32601–32660 and 32701–32760. ETRS89 uses 4258, 4937 and UTM 25828–25838. NAD83 uses 4269, UTM 26901–26923 and CONUS Albers 5070. A WKT 1 root AUTHORITY or WKT 2 root ID can identify the coordinate system. A nested datum identifier does not identify a projection. The parser checks structure and explicit identifiers, without compiling arbitrary WKT definitions.

An optional `PdfMapTransform` supplies other display conversions, including datum changes, when provided by the caller. The test host implements a synthetic conversion to prove the callback boundary. It adds no built-in projections. A missing conversion leaves the display position unavailable. A failed in-domain implementation or an out-of-range position never falls through to the host. Ambiguous three-dimensional controls do not establish an extrapolated volume.

The focused fixtures `test_geo_registration.py` and `test_map_host.py` cover units, control points, authority resolution, map scope, supported and unavailable transforms, and host boundaries. Independent local PROJ 9.8.1 comparisons with network access disabled exercised 7,194 forward and inverse positions across 156 projected identifiers. Maximum observed discrepancies were below 5.59 × 10⁻⁹ metres and 5.69 × 10⁻¹⁴ degrees. These figures describe the sampled positions.
