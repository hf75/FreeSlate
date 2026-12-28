# chart: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:chart:1.0`

25 elements with 90 attributes. Full detail (types and values of the attributes): [chart.json](chart.json)

### chart:axis

- Specification: §11.9
- Attributes: `chart:dimension`!, `chart:name`, `chart:style-name`
- Children: `chart:categories`, `chart:grid`, `chart:title`
- Parents: `chart:plot-area`

### chart:categories

- Specification: §11.10
- Attributes: `table:cell-range-address`
- Parents: `chart:axis`

### chart:chart

- Specification: §11.1
- Attributes: `chart:class`!, `chart:column-mapping`, `chart:row-mapping`, `chart:style-name`, `svg:height`, `svg:width`, `xlink:href`, `xlink:type`, `xml:id`
- Children: `chart:footer`, `chart:legend`, `chart:plot-area`, `chart:subtitle`, `chart:title`, `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `table:table`
- Parents: `office:chart`

### chart:coordinate-region

- Specification: §11.3
- Attributes: `svg:height`, `svg:width`, `svg:x`, `svg:y`
- Parents: `chart:plot-area`

### chart:data-label

- Specification: §11.15
- Attributes: `chart:style-name`, `svg:x`, `svg:y`
- Children: `text:p`
- Parents: `chart:data-point`, `chart:series`

### chart:data-point

- Specification: §11.14
- Attributes: `chart:repeated`, `chart:style-name`, `xml:id`
- Children: `chart:data-label`
- Parents: `chart:series`

### chart:domain

- Specification: §11.13
- Attributes: `table:cell-range-address`
- Parents: `chart:series`

### chart:equation

- Specification: §11.19
- Attributes: `chart:automatic-content`, `chart:display-equation`, `chart:display-r-square`, `chart:style-name`, `svg:x`, `svg:y`
- Children: `text:p`
- Parents: `chart:regression-curve`

### chart:error-indicator

- Specification: §11.17
- Attributes: `chart:dimension`!, `chart:style-name`
- Parents: `chart:series`

### chart:floor

- Specification: §11.8
- Attributes: `chart:style-name`, `svg:width`
- Parents: `chart:plot-area`

### chart:footer

- Specification: §11.2.3
- Attributes: `chart:style-name`, `svg:x`, `svg:y`, `table:cell-range`
- Children: `text:p`
- Parents: `chart:chart`

### chart:grid

- Specification: §11.11
- Attributes: `chart:class`, `chart:style-name`
- Parents: `chart:axis`

### chart:label-separator

- Specification: §17.24
- Children: `text:p`
- Parents: `style:chart-properties`

### chart:legend

- Specification: §11.4
- Attributes: `chart:legend-align`, `chart:legend-position`, `chart:style-name`, `style:legend-expansion`, `style:legend-expansion-aspect-ratio`, `svg:height`, `svg:width`, `svg:x`, `svg:y`
- Children: `text:p`
- Parents: `chart:chart`

### chart:mean-value

- Specification: §11.16
- Attributes: `chart:style-name`
- Parents: `chart:series`

### chart:plot-area

- Specification: §11.5
- Attributes: `chart:data-source-has-labels`, `chart:style-name`, `dr3d:ambient-color`, `dr3d:distance`, `dr3d:focal-length`, `dr3d:lighting-mode`, `dr3d:projection`, `dr3d:shade-mode`, `dr3d:shadow-slant`, `dr3d:transform`, `dr3d:vpn`, `dr3d:vrp`, `dr3d:vup`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:cell-range-address`, `xml:id`
- Children: `chart:axis`, `chart:coordinate-region`, `chart:floor`, `chart:series`, `chart:stock-gain-marker`, `chart:stock-loss-marker`, `chart:stock-range-line`, `chart:wall`, `dr3d:light`
- Parents: `chart:chart`

### chart:regression-curve

- Specification: §11.18
- Attributes: `chart:style-name`
- Children: `chart:equation`
- Parents: `chart:series`

### chart:series

- Specification: §11.12
- Attributes: `chart:attached-axis`, `chart:class`, `chart:label-cell-address`, `chart:style-name`, `chart:values-cell-range-address`, `xml:id`
- Children: `chart:data-label`, `chart:data-point`, `chart:domain`, `chart:error-indicator`, `chart:mean-value`, `chart:regression-curve`
- Parents: `chart:plot-area`

### chart:stock-gain-marker

- Specification: §11.20
- Attributes: `chart:style-name`
- Parents: `chart:plot-area`

### chart:stock-loss-marker

- Specification: §11.21
- Attributes: `chart:style-name`
- Parents: `chart:plot-area`

### chart:stock-range-line

- Specification: §11.22
- Attributes: `chart:style-name`
- Parents: `chart:plot-area`

### chart:subtitle

- Specification: §11.2.2
- Attributes: `chart:style-name`, `svg:x`, `svg:y`, `table:cell-range`
- Children: `text:p`
- Parents: `chart:chart`

### chart:symbol-image

- Specification: §17.23
- Attributes: `xlink:href`!
- Parents: `style:chart-properties`

### chart:title

- Specification: §11.2.1
- Attributes: `chart:style-name`, `svg:x`, `svg:y`, `table:cell-range`
- Children: `text:p`
- Parents: `chart:axis`, `chart:chart`

### chart:wall

- Specification: §11.7
- Attributes: `chart:style-name`, `svg:width`
- Parents: `chart:plot-area`

`!` marks required attributes.
