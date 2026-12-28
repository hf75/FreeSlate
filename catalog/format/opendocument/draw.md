# draw: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:drawing:1.0`

44 elements with 614 attributes. Full detail (types and values of the attributes): [draw.json](draw.json)

### draw:a

- Specification: §10.4.12
- Attributes: `office:name`, `office:server-map`, `office:target-frame-name`, `office:title`, `xlink:actuate`, `xlink:href`!, `xlink:show`, `xlink:type`!, `xml:id`
- Children: `dr3d:scene`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`
- Parents: `chart:chart`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:applet

- Attributes: `draw:archive`, `draw:code`, `draw:may-script`, `draw:object`, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`, `xml:id`
- Children: `draw:param`
- Parents: `draw:frame`

### draw:area-circle

- Specification: §10.4.13.4
- Attributes: `draw:nohref`, `office:name`, `office:target-frame-name`, `svg:cx`!, `svg:cy`!, `svg:r`!, `xlink:href`, `xlink:show`, `xlink:type`
- Children: `office:event-listeners`, `svg:desc`, `svg:title`
- Parents: `draw:image-map`

### draw:area-polygon

- Specification: §10.4.13.5
- Attributes: `draw:nohref`, `draw:points`!, `office:name`, `office:target-frame-name`, `svg:height`!, `svg:viewBox`!, `svg:width`!, `svg:x`!, `svg:y`!, `xlink:href`, `xlink:show`, `xlink:type`
- Children: `office:event-listeners`, `svg:desc`, `svg:title`
- Parents: `draw:image-map`

### draw:area-rectangle

- Specification: §10.4.13.3
- Attributes: `draw:nohref`, `office:name`, `office:target-frame-name`, `svg:height`!, `svg:width`!, `svg:x`!, `svg:y`!, `xlink:href`, `xlink:show`, `xlink:type`
- Children: `office:event-listeners`, `svg:desc`, `svg:title`
- Parents: `draw:image-map`

### draw:caption

- Specification: §10.3.11
- Attributes: `draw:caption-id`, `draw:caption-point-x`, `draw:caption-point-y`, `draw:class-names`, `draw:corner-radius`, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:circle

- Specification: §10.3.8
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:end-angle`, `draw:id`, `draw:kind`, `draw:layer`, `draw:name`, `draw:start-angle`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:cx`, `svg:cy`, `svg:height`, `svg:r`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:connector

- Specification: §10.3.10
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:end-glue-point`, `draw:end-shape`, `draw:id`, `draw:layer`, `draw:line-skew`, `draw:name`, `draw:start-glue-point`, `draw:start-shape`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:type`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:d`, `svg:viewBox`!, `svg:x1`, `svg:x2`, `svg:y1`, `svg:y2`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:contour-path

- Specification: §10.4.11.3
- Attributes: `draw:recreate-on-edit`!, `svg:d`!, `svg:height`, `svg:viewBox`!, `svg:width`
- Parents: `draw:frame`

### draw:contour-polygon

- Specification: §10.4.11.2
- Attributes: `draw:points`!, `draw:recreate-on-edit`!, `svg:height`, `svg:viewBox`!, `svg:width`
- Parents: `draw:frame`

### draw:control

- Specification: §10.3.13
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:control`!, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `svg:desc`, `svg:title`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:custom-shape

- Specification: §10.6.1
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:data`, `draw:engine`, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:enhanced-geometry`, `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:ellipse

- Specification: §10.3.9
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:end-angle`, `draw:id`, `draw:kind`, `draw:layer`, `draw:name`, `draw:start-angle`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:cx`, `svg:cy`, `svg:height`, `svg:rx`, `svg:ry`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:enhanced-geometry

- Specification: §10.6.2
- Attributes: `dr3d:projection`, `dr3d:shade-mode`, `draw:concentric-gradient-fill-allowed`, `draw:enhanced-path`, `draw:extrusion`, `draw:extrusion-allowed`, `draw:extrusion-brightness`, `draw:extrusion-color`, `draw:extrusion-depth`, `draw:extrusion-diffusion`, `draw:extrusion-first-light-direction`, `draw:extrusion-first-light-harsh`, `draw:extrusion-first-light-level`, `draw:extrusion-light-face`, `draw:extrusion-metal`, `draw:extrusion-number-of-line-segments`, `draw:extrusion-origin`, `draw:extrusion-rotation-angle`, `draw:extrusion-rotation-center`, `draw:extrusion-second-light-direction`, `draw:extrusion-second-light-harsh`, `draw:extrusion-second-light-level`, `draw:extrusion-shininess`, `draw:extrusion-skew`, `draw:extrusion-specularity`, `draw:extrusion-viewpoint`, `draw:glue-point-leaving-directions`, `draw:glue-point-type`, `draw:glue-points`, `draw:mirror-horizontal`, `draw:mirror-vertical`, `draw:modifiers`, `draw:path-stretchpoint-x`, `draw:path-stretchpoint-y`, `draw:text-areas`, `draw:text-path`, `draw:text-path-allowed`, `draw:text-path-mode`, `draw:text-path-same-letter-heights`, `draw:text-path-scale`, `draw:text-rotate-angle`, `draw:type`, `svg:viewBox`
- Children: `draw:equation`, `draw:handle`
- Parents: `draw:custom-shape`

### draw:equation

- Specification: §10.2.5
- Attributes: `draw:formula`, `draw:name`
- Parents: `draw:enhanced-geometry`

### draw:fill-image

- Specification: §16.42.6
- Attributes: `draw:display-name`, `draw:name`!, `svg:height`, `svg:width`, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`
- Children: `office:binary-data`
- Parents: `office:styles`

### draw:floating-frame

- Specification: §10.4.10
- Attributes: `draw:frame-name`, `xlink:actuate`, `xlink:href`!, `xlink:show`, `xlink:type`!, `xml:id`
- Parents: `draw:frame`

### draw:frame

- Specification: §10.4.2
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:copy-of`, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class`, `presentation:class-names`, `presentation:placeholder`, `presentation:style-name`, `presentation:user-transformed`, `style:rel-height`, `style:rel-width`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:applet`, `draw:contour-path`, `draw:contour-polygon`, `draw:floating-frame`, `draw:glue-point`, `draw:image`, `draw:image-map`, `draw:object`, `draw:object-ole`, `draw:plugin`, `draw:text-box`, `office:event-listeners`, `svg:desc`, `svg:title`, `table:table`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:image`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:g

- Specification: §10.3.15
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:id`, `draw:name`, `draw:style-name`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:glue-point`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:event-listeners`, `svg:desc`, `svg:title`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:glue-point

- Specification: §10.3.16
- Attributes: `draw:align`, `draw:escape-direction`!, `draw:id`!, `svg:x`!, `svg:y`!
- Parents: `dr3d:scene`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`

### draw:gradient

- Specification: §16.42.1
- Attributes: `draw:angle`, `draw:border`, `draw:cx`, `draw:cy`, `draw:display-name`, `draw:end-color`, `draw:end-intensity`, `draw:name`, `draw:start-color`, `draw:start-intensity`, `draw:style`!
- Parents: `office:styles`

### draw:handle

- Specification: §10.6.3
- Attributes: `draw:handle-mirror-horizontal`, `draw:handle-mirror-vertical`, `draw:handle-polar`, `draw:handle-position`!, `draw:handle-radius-range-maximum`, `draw:handle-radius-range-minimum`, `draw:handle-range-x-maximum`, `draw:handle-range-x-minimum`, `draw:handle-range-y-maximum`, `draw:handle-range-y-minimum`, `draw:handle-switched`
- Parents: `draw:enhanced-geometry`

### draw:hatch

- Specification: §16.42.5
- Attributes: `draw:color`, `draw:display-name`, `draw:distance`, `draw:name`!, `draw:rotation`, `draw:style`!
- Parents: `office:styles`

### draw:image

- Specification: §10.4.4
- Attributes: `draw:filter-name`, `draw:mime-type`, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`, `xml:id`
- Children: `office:binary-data`, `text:list`, `text:p`
- Parents: `draw:frame`

### draw:image-map

- Specification: §10.4.13.2
- Children: `draw:area-circle`, `draw:area-polygon`, `draw:area-rectangle`
- Parents: `draw:frame`

### draw:layer

- Specification: §10.2.3
- Attributes: `draw:display`, `draw:name`!, `draw:protected`
- Children: `svg:desc`, `svg:title`
- Parents: `draw:layer-set`

### draw:layer-set

- Specification: §10.2.2
- Children: `draw:layer`
- Parents: `draw:page`, `office:master-styles`, `style:master-page`

### draw:line

- Specification: §10.3.3
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:x1`!, `svg:x2`!, `svg:y1`!, `svg:y2`!, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:marker

- Specification: §16.42.8
- Attributes: `draw:display-name`, `draw:name`!, `svg:d`!, `svg:viewBox`!
- Parents: `office:styles`

### draw:measure

- Specification: §10.3.12
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:x1`!, `svg:x2`!, `svg:y1`!, `svg:y2`!, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:object

- Specification: §10.4.6.2
- Attributes: `draw:notify-on-update-of-ranges`, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`, `xml:id`
- Children: `math:math`, `office:document`
- Parents: `draw:frame`

### draw:object-ole

- Specification: §10.4.6.3
- Attributes: `draw:class-id`, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`, `xml:id`
- Children: `office:binary-data`
- Parents: `draw:frame`

### draw:opacity

- Specification: §16.42.7
- Attributes: `draw:angle`, `draw:border`, `draw:cx`, `draw:cy`, `draw:display-name`, `draw:end`, `draw:name`, `draw:start`, `draw:style`!
- Parents: `office:styles`

### draw:page

- Specification: §10.2.4
- Attributes: `draw:id`, `draw:master-page-name`!, `draw:name`, `draw:nav-order`, `draw:style-name`, `presentation:presentation-page-layout-name`, `presentation:use-date-time-name`, `presentation:use-footer-name`, `presentation:use-header-name`, `xml:id`
- Children: `anim:animate`, `anim:animateColor`, `anim:animateMotion`, `anim:animateTransform`, `anim:audio`, `anim:command`, `anim:iterate`, `anim:par`, `anim:seq`, `anim:set`, `anim:transitionFilter`, `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:layer-set`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:forms`, `presentation:animations`, `presentation:notes`, `svg:desc`, `svg:title`
- Parents: `office:drawing`, `office:presentation`

### draw:page-thumbnail

- Specification: §10.3.14
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:name`, `draw:page-number`, `draw:style-name`, `draw:transform`, `draw:z-index`, `presentation:class`, `presentation:class-names`, `presentation:placeholder`, `presentation:style-name`, `presentation:user-transformed`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `svg:desc`, `svg:title`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:param

- Specification: §10.4.9
- Attributes: `draw:name`, `draw:value`
- Parents: `draw:applet`, `draw:plugin`

### draw:path

- Specification: §10.3.7
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:d`!, `svg:height`, `svg:viewBox`!, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:plugin

- Specification: §10.4.8
- Attributes: `draw:mime-type`, `xlink:actuate`, `xlink:href`!, `xlink:show`, `xlink:type`!, `xml:id`
- Children: `draw:param`
- Parents: `draw:frame`

### draw:polygon

- Specification: §10.3.5
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:name`, `draw:points`!, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:viewBox`!, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:polyline

- Specification: §10.3.4
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:id`, `draw:layer`, `draw:name`, `draw:points`!, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:viewBox`!, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:rect

- Specification: §10.3.2
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:corner-radius`, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:rx`, `svg:ry`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:regular-polygon

- Specification: §10.3.6
- Attributes: `draw:caption-id`, `draw:class-names`, `draw:concave`, `draw:corners`!, `draw:id`, `draw:layer`, `draw:name`, `draw:sharpness`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `draw:glue-point`, `office:event-listeners`, `svg:desc`, `svg:title`, `text:list`, `text:p`
- Parents: `chart:chart`, `draw:a`, `draw:g`, `draw:page`, `draw:text-box`, `office:text`, `presentation:notes`, `style:handout-master`, `style:master-page`, `table:covered-table-cell`, `table:shapes`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### draw:stroke-dash

- Specification: §16.42.9
- Attributes: `draw:display-name`, `draw:distance`, `draw:dots1`, `draw:dots1-length`, `draw:dots2`, `draw:dots2-length`, `draw:name`!, `draw:style`
- Parents: `office:styles`

### draw:text-box

- Specification: §10.4.3
- Attributes: `draw:chain-next-name`, `draw:corner-radius`, `fo:max-height`, `fo:max-width`, `fo:min-height`, `fo:min-width`, `text:id`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `table:table`, `text:alphabetical-index`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:h`, `text:illustration-index`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:section`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:user-index`
- Parents: `draw:frame`

`!` marks required attributes.
