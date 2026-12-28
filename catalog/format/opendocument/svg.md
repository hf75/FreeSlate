# svg: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0`

10 elements with 30 attributes. Full detail (types and values of the attributes): [svg.json](svg.json)

### svg:definition-src

- Specification: §16.27
- Attributes: `xlink:actuate`, `xlink:href`!, `xlink:type`!
- Parents: `style:font-face`

### svg:desc

- Specification: §10.3.18
- Parents: `dr3d:scene`, `draw:area-circle`, `draw:area-polygon`, `draw:area-rectangle`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:layer`, `draw:line`, `draw:measure`, `draw:page`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`
- Holds text

### svg:font-face-format

- Specification: §16.28
- Attributes: `svg:string`
- Parents: `svg:font-face-uri`

### svg:font-face-name

- Specification: §16.25
- Attributes: `svg:name`
- Parents: `svg:font-face-src`

### svg:font-face-src

- Specification: §16.24
- Children: `svg:font-face-name`, `svg:font-face-uri`
- Parents: `style:font-face`

### svg:font-face-uri

- Specification: §16.26
- Attributes: `xlink:actuate`, `xlink:href`!, `xlink:type`!
- Children: `svg:font-face-format`
- Parents: `svg:font-face-src`

### svg:linearGradient

- Specification: §16.42.2
- Attributes: `draw:display-name`, `draw:name`!, `svg:gradientTransform`, `svg:gradientUnits`, `svg:spreadMethod`, `svg:x1`, `svg:x2`, `svg:y1`, `svg:y2`
- Children: `svg:stop`
- Parents: `office:styles`

### svg:radialGradient

- Specification: §16.42.3
- Attributes: `draw:display-name`, `draw:name`!, `svg:cx`, `svg:cy`, `svg:fx`, `svg:fy`, `svg:gradientTransform`, `svg:gradientUnits`, `svg:r`, `svg:spreadMethod`
- Children: `svg:stop`
- Parents: `office:styles`

### svg:stop

- Specification: §16.42.4
- Attributes: `svg:offset`!, `svg:stop-color`, `svg:stop-opacity`
- Parents: `svg:linearGradient`, `svg:radialGradient`

### svg:title

- Specification: §10.3.17
- Parents: `dr3d:scene`, `draw:area-circle`, `draw:area-polygon`, `draw:area-rectangle`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:layer`, `draw:line`, `draw:measure`, `draw:page`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`
- Holds text

`!` marks required attributes.
