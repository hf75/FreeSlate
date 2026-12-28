# dr3d: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0`

6 elements with 78 attributes. Full detail (types and values of the attributes): [dr3d.json](dr3d.json)

### dr3d:cube

- Specification: §10.5.4
- Attributes: `dr3d:max-edge`, `dr3d:min-edge`, `dr3d:transform`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:style-name`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `xml:id`
- Parents: `dr3d:scene`

### dr3d:extrude

- Specification: §10.5.6
- Attributes: `dr3d:transform`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:style-name`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:d`!, `svg:viewBox`!, `xml:id`
- Parents: `dr3d:scene`

### dr3d:light

- Specification: §10.5.3
- Attributes: `dr3d:diffuse-color`, `dr3d:direction`!, `dr3d:enabled`, `dr3d:specular`
- Parents: `chart:plot-area`, `dr3d:scene`

### dr3d:rotate

- Specification: §10.5.7
- Attributes: `dr3d:transform`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:style-name`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:d`!, `svg:viewBox`!, `xml:id`
- Parents: `dr3d:scene`

### dr3d:scene

- Specification: §10.5.2
- Attributes: `dr3d:ambient-color`, `dr3d:distance`, `dr3d:focal-length`, `dr3d:lighting-mode`, `dr3d:projection`, `dr3d:shade-mode`, `dr3d:shadow-slant`, `dr3d:transform`, `dr3d:vpn`, `dr3d:vrp`, `dr3d:vup`, `draw:caption-id`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:style-name`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `dr3d:cube`, `dr3d:extrude`, `dr3d:light`, `dr3d:rotate`, `dr3d:scene`, `dr3d:sphere`, `draw:glue-point`, `svg:desc`, `svg:title`
- Parents: `chart:chart`, `dr3d:scene`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### dr3d:sphere

- Specification: §10.5.5
- Attributes: `dr3d:center`, `dr3d:size`, `dr3d:transform`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:style-name`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `xml:id`
- Parents: `dr3d:scene`

`!` marks required attributes.
