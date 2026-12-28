# style: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:style:1.0`

43 elements with 703 attributes. Full detail (types and values of the attributes): [style.json](style.json)

### style:background-image

- Specification: §17.3
- Attributes: `draw:opacity`, `style:filter-name`, `style:position`, `style:repeat`, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`
- Children: `office:binary-data`
- Parents: `style:graphic-properties`, `style:header-footer-properties`, `style:page-layout-properties`, `style:paragraph-properties`, `style:section-properties`, `style:table-cell-properties`, `style:table-properties`, `style:table-row-properties`

### style:chart-properties

- Specification: §17.22
- Attributes: `chart:angle-offset`, `chart:auto-position`, `chart:auto-size`, `chart:axis-label-position`, `chart:axis-position`, `chart:connect-bars`, `chart:data-label-number`, `chart:data-label-series`, `chart:data-label-symbol`, `chart:data-label-text`, `chart:deep`, `chart:display-label`, `chart:error-category`, `chart:error-lower-indicator`, `chart:error-lower-limit`, `chart:error-lower-range`, `chart:error-margin`, `chart:error-percentage`, `chart:error-upper-indicator`, `chart:error-upper-limit`, `chart:error-upper-range`, `chart:gap-width`, `chart:group-bars-per-axis`, `chart:hole-size`, `chart:include-hidden-cells`, `chart:interpolation`, `chart:interval-major`, `chart:interval-minor-divisor`, `chart:japanese-candle-stick`, `chart:label-arrangement`, `chart:label-position`, `chart:label-position-negative`, `chart:lines`, `chart:link-data-style-to-source`, `chart:logarithmic`, `chart:maximum`, `chart:mean-value`, `chart:minimum`, `chart:origin`, `chart:overlap`, `chart:percentage`, `chart:pie-offset`, `chart:regression-force-intercept`, `chart:regression-intercept-value`, `chart:regression-max-degree`, `chart:regression-moving-type`, `chart:regression-name`, `chart:regression-period`, `chart:regression-type`, `chart:reverse-direction`, `chart:right-angled-axes`, `chart:scale-text`, `chart:series-source`, `chart:solid-type`, `chart:sort-by-x-values`, `chart:spline-order`, `chart:spline-resolution`, `chart:stacked`, `chart:symbol-height`, `chart:symbol-name`, `chart:symbol-type`, `chart:symbol-width`, `chart:text-overlap`, `chart:three-dimensional`, `chart:tick-mark-position`, `chart:tick-marks-major-inner`, `chart:tick-marks-major-outer`, `chart:tick-marks-minor-inner`, `chart:tick-marks-minor-outer`, `chart:treat-empty-cells`, `chart:vertical`, `chart:visible`, `style:direction`, `style:rotation-angle`, `text:line-break`
- Children: `chart:label-separator`, `chart:symbol-image`
- Parents: `style:default-style`, `style:style`

### style:column

- Specification: §17.13
- Attributes: `fo:end-indent`, `fo:space-after`, `fo:space-before`, `fo:start-indent`, `style:rel-width`!
- Parents: `style:columns`

### style:column-sep

- Specification: §17.14
- Attributes: `style:color`, `style:height`, `style:style`, `style:vertical-align`, `style:width`!
- Parents: `style:columns`

### style:columns

- Specification: §17.12
- Attributes: `fo:column-count`!, `fo:column-gap`
- Children: `style:column`, `style:column-sep`
- Parents: `style:graphic-properties`, `style:page-layout-properties`, `style:section-properties`

### style:default-page-layout

- Specification: §16.8
- Children: `style:footer-style`, `style:header-style`, `style:page-layout-properties`
- Parents: `office:styles`

### style:default-style

- Specification: §16.4
- Attributes: `style:family`
- Children: `style:chart-properties`, `style:drawing-page-properties`, `style:graphic-properties`, `style:paragraph-properties`, `style:ruby-properties`, `style:section-properties`, `style:table-cell-properties`, `style:table-column-properties`, `style:table-properties`, `style:table-row-properties`, `style:text-properties`
- Parents: `office:styles`

### style:drawing-page-properties

- Specification: §17.25
- Attributes: `draw:background-size`, `draw:fill`, `draw:fill-color`, `draw:fill-gradient-name`, `draw:fill-hatch-name`, `draw:fill-hatch-solid`, `draw:fill-image-height`, `draw:fill-image-name`, `draw:fill-image-ref-point`, `draw:fill-image-ref-point-x`, `draw:fill-image-ref-point-y`, `draw:fill-image-width`, `draw:gradient-step-count`, `draw:opacity`, `draw:opacity-name`, `draw:secondary-fill-color`, `draw:tile-repeat-offset`, `presentation:background-objects-visible`, `presentation:background-visible`, `presentation:display-date-time`, `presentation:display-footer`, `presentation:display-header`, `presentation:display-page-number`, `presentation:duration`, `presentation:transition-speed`, `presentation:transition-style`, `presentation:transition-type`, `presentation:visibility`, `smil:direction`, `smil:fadeColor`, `smil:subtype`, `smil:type`, `style:repeat`, `svg:fill-rule`
- Children: `presentation:sound`
- Parents: `style:default-style`, `style:style`

### style:drop-cap

- Specification: §17.9
- Attributes: `style:distance`, `style:length`, `style:lines`, `style:style-name`
- Parents: `style:paragraph-properties`

### style:font-face

- Specification: §16.23
- Attributes: `style:font-adornments`, `style:font-charset`, `style:font-family-generic`, `style:font-pitch`, `style:name`!, `svg:accent-height`, `svg:alphabetic`, `svg:ascent`, `svg:bbox`, `svg:cap-height`, `svg:descent`, `svg:font-family`, `svg:font-size`, `svg:font-stretch`, `svg:font-style`, `svg:font-variant`, `svg:font-weight`, `svg:hanging`, `svg:ideographic`, `svg:mathematical`, `svg:overline-position`, `svg:overline-thickness`, `svg:panose-1`, `svg:slope`, `svg:stemh`, `svg:stemv`, `svg:strikethrough-position`, `svg:strikethrough-thickness`, `svg:underline-position`, `svg:underline-thickness`, `svg:unicode-range`, `svg:units-per-em`, `svg:v-alphabetic`, `svg:v-hanging`, `svg:v-ideographic`, `svg:v-mathematical`, `svg:widths`, `svg:x-height`
- Children: `svg:definition-src`, `svg:font-face-src`
- Parents: `office:font-face-decls`

### style:footer

- Specification: §16.12
- Attributes: `style:display`
- Children: `style:region-center`, `style:region-left`, `style:region-right`, `table:table`, `text:alphabetical-index`, `text:alphabetical-index-auto-mark-file`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:dde-connection-decls`, `text:h`, `text:illustration-index`, `text:index-title`, `text:list`, `text:object-index`, `text:p`, `text:section`, `text:sequence-decls`, `text:table-index`, `text:table-of-content`, `text:tracked-changes`, `text:user-field-decls`, `text:user-index`, `text:variable-decls`
- Parents: `style:master-page`

### style:footer-first

- Specification: §16.13
- Attributes: `style:display`
- Children: `style:region-center`, `style:region-left`, `style:region-right`, `table:table`, `text:alphabetical-index`, `text:alphabetical-index-auto-mark-file`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:dde-connection-decls`, `text:h`, `text:illustration-index`, `text:index-title`, `text:list`, `text:object-index`, `text:p`, `text:section`, `text:sequence-decls`, `text:table-index`, `text:table-of-content`, `text:tracked-changes`, `text:user-field-decls`, `text:user-index`, `text:variable-decls`
- Parents: `style:master-page`

### style:footer-left

- Specification: §16.15
- Attributes: `style:display`
- Children: `style:region-center`, `style:region-left`, `style:region-right`, `table:table`, `text:alphabetical-index`, `text:alphabetical-index-auto-mark-file`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:dde-connection-decls`, `text:h`, `text:illustration-index`, `text:index-title`, `text:list`, `text:object-index`, `text:p`, `text:section`, `text:sequence-decls`, `text:table-index`, `text:table-of-content`, `text:tracked-changes`, `text:user-field-decls`, `text:user-index`, `text:variable-decls`
- Parents: `style:master-page`

### style:footer-style

- Specification: §16.7
- Children: `style:header-footer-properties`
- Parents: `style:default-page-layout`, `style:page-layout`

### style:footnote-sep

- Specification: §17.4
- Attributes: `style:adjustment`, `style:color`, `style:distance-after-sep`, `style:distance-before-sep`, `style:line-style`, `style:rel-width`, `style:width`
- Parents: `style:page-layout-properties`

### style:graphic-properties

- Specification: §17.21
- Attributes: `dr3d:ambient-color`, `dr3d:back-scale`, `dr3d:backface-culling`, `dr3d:close-back`, `dr3d:close-front`, `dr3d:depth`, `dr3d:diffuse-color`, `dr3d:edge-rounding`, `dr3d:edge-rounding-mode`, `dr3d:emissive-color`, `dr3d:end-angle`, `dr3d:horizontal-segments`, `dr3d:lighting-mode`, `dr3d:normals-direction`, `dr3d:normals-kind`, `dr3d:shadow`, `dr3d:shininess`, `dr3d:specular-color`, `dr3d:texture-filter`, `dr3d:texture-generation-mode-x`, `dr3d:texture-generation-mode-y`, `dr3d:texture-kind`, `dr3d:texture-mode`, `dr3d:vertical-segments`, `draw:auto-grow-height`, `draw:auto-grow-width`, `draw:blue`, `draw:caption-angle`, `draw:caption-angle-type`, `draw:caption-escape`, `draw:caption-escape-direction`, `draw:caption-fit-line-length`, `draw:caption-gap`, `draw:caption-line-length`, `draw:caption-type`, `draw:color-inversion`, `draw:color-mode`, `draw:contrast`, `draw:decimal-places`, `draw:draw-aspect`, `draw:end-guide`, `draw:end-line-spacing-horizontal`, `draw:end-line-spacing-vertical`, `draw:fill`, `draw:fill-color`, `draw:fill-gradient-name`, `draw:fill-hatch-name`, `draw:fill-hatch-solid`, `draw:fill-image-height`, `draw:fill-image-name`, `draw:fill-image-ref-point`, `draw:fill-image-ref-point-x`, `draw:fill-image-ref-point-y`, `draw:fill-image-width`, `draw:fit-to-contour`, `draw:fit-to-size`, `draw:frame-display-border`, `draw:frame-display-scrollbar`, `draw:frame-margin-horizontal`, `draw:frame-margin-vertical`, `draw:gamma`, `draw:gradient-step-count`, `draw:green`, `draw:guide-distance`, `draw:guide-overhang`, `draw:image-opacity`, `draw:line-distance`, `draw:luminance`, `draw:marker-end`, `draw:marker-end-center`, `draw:marker-end-width`, `draw:marker-start`, `draw:marker-start-center`, `draw:marker-start-width`, `draw:measure-align`, `draw:measure-vertical-align`, `draw:ole-draw-aspect`, `draw:opacity`, `draw:opacity-name`, `draw:parallel`, `draw:placing`, `draw:red`, `draw:secondary-fill-color`, `draw:shadow`, `draw:shadow-color`, `draw:shadow-offset-x`, `draw:shadow-offset-y`, `draw:shadow-opacity`, `draw:show-unit`, `draw:start-guide`, `draw:start-line-spacing-horizontal`, `draw:start-line-spacing-vertical`, `draw:stroke`, `draw:stroke-dash`, `draw:stroke-dash-names`, `draw:stroke-linejoin`, `draw:symbol-color`, `draw:textarea-horizontal-align`, `draw:textarea-vertical-align`, `draw:tile-repeat-offset`, `draw:unit`, `draw:visible-area-height`, `draw:visible-area-left`, `draw:visible-area-top`, `draw:visible-area-width`, `draw:wrap-influence-on-position`, `fo:background-color`, `fo:border`, `fo:border-bottom`, `fo:border-left`, `fo:border-right`, `fo:border-top`, `fo:clip`, `fo:margin`, `fo:margin-bottom`, `fo:margin-left`, `fo:margin-right`, `fo:margin-top`, `fo:max-height`, `fo:max-width`, `fo:min-height`, `fo:min-width`, `fo:padding`, `fo:padding-bottom`, `fo:padding-left`, `fo:padding-right`, `fo:padding-top`, `fo:wrap-option`, `style:background-transparency`, `style:border-line-width`, `style:border-line-width-bottom`, `style:border-line-width-left`, `style:border-line-width-right`, `style:border-line-width-top`, `style:editable`, `style:flow-with-text`, `style:horizontal-pos`, `style:horizontal-rel`, `style:mirror`, `style:number-wrapped-paragraphs`, `style:overflow-behavior`, `style:print-content`, `style:protect`, `style:rel-height`, `style:rel-width`, `style:repeat`, `style:run-through`, `style:shadow`, `style:shrink-to-fit`, `style:vertical-pos`, `style:vertical-rel`, `style:wrap`, `style:wrap-contour`, `style:wrap-contour-mode`, `style:wrap-dynamic-threshold`, `style:writing-mode`, `svg:fill-rule`, `svg:height`, `svg:stroke-color`, `svg:stroke-linecap`, `svg:stroke-opacity`, `svg:stroke-width`, `svg:width`, `svg:x`, `svg:y`, `text:anchor-page-number`, `text:anchor-type`, `text:animation`, `text:animation-delay`, `text:animation-direction`, `text:animation-repeat`, `text:animation-start-inside`, `text:animation-steps`, `text:animation-stop-inside`
- Children: `style:background-image`, `style:columns`, `text:list-style`
- Parents: `style:default-style`, `style:style`

### style:handout-master

- Specification: §10.2.1
- Attributes: `draw:style-name`, `presentation:presentation-page-layout-name`, `presentation:use-date-time-name`, `presentation:use-footer-name`, `presentation:use-header-name`, `style:page-layout-name`!
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`
- Parents: `office:master-styles`

### style:header

- Specification: §16.10
- Attributes: `style:display`
- Children: `style:region-center`, `style:region-left`, `style:region-right`, `table:table`, `text:alphabetical-index`, `text:alphabetical-index-auto-mark-file`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:dde-connection-decls`, `text:h`, `text:illustration-index`, `text:index-title`, `text:list`, `text:object-index`, `text:p`, `text:section`, `text:sequence-decls`, `text:table-index`, `text:table-of-content`, `text:tracked-changes`, `text:user-field-decls`, `text:user-index`, `text:variable-decls`
- Parents: `style:master-page`

### style:header-first

- Specification: §16.11
- Attributes: `style:display`
- Children: `style:region-center`, `style:region-left`, `style:region-right`, `table:table`, `text:alphabetical-index`, `text:alphabetical-index-auto-mark-file`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:dde-connection-decls`, `text:h`, `text:illustration-index`, `text:index-title`, `text:list`, `text:object-index`, `text:p`, `text:section`, `text:sequence-decls`, `text:table-index`, `text:table-of-content`, `text:tracked-changes`, `text:user-field-decls`, `text:user-index`, `text:variable-decls`
- Parents: `style:master-page`

### style:header-footer-properties

- Specification: §17.5
- Attributes: `fo:background-color`, `fo:border`, `fo:border-bottom`, `fo:border-left`, `fo:border-right`, `fo:border-top`, `fo:margin`, `fo:margin-bottom`, `fo:margin-left`, `fo:margin-right`, `fo:margin-top`, `fo:min-height`, `fo:padding`, `fo:padding-bottom`, `fo:padding-left`, `fo:padding-right`, `fo:padding-top`, `style:border-line-width`, `style:border-line-width-bottom`, `style:border-line-width-left`, `style:border-line-width-right`, `style:border-line-width-top`, `style:dynamic-spacing`, `style:shadow`, `svg:height`
- Children: `style:background-image`
- Parents: `style:footer-style`, `style:header-style`

### style:header-left

- Specification: §16.14
- Attributes: `style:display`
- Children: `style:region-center`, `style:region-left`, `style:region-right`, `table:table`, `text:alphabetical-index`, `text:alphabetical-index-auto-mark-file`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:dde-connection-decls`, `text:h`, `text:illustration-index`, `text:index-title`, `text:list`, `text:object-index`, `text:p`, `text:section`, `text:sequence-decls`, `text:table-index`, `text:table-of-content`, `text:tracked-changes`, `text:user-field-decls`, `text:user-index`, `text:variable-decls`
- Parents: `style:master-page`

### style:header-style

- Specification: §16.6
- Children: `style:header-footer-properties`
- Parents: `style:default-page-layout`, `style:page-layout`

### style:list-level-label-alignment

- Specification: §17.20
- Attributes: `fo:margin-left`, `fo:text-indent`, `text:label-followed-by`!, `text:list-tab-stop-position`
- Parents: `style:list-level-properties`

### style:list-level-properties

- Specification: §17.19
- Attributes: `fo:height`, `fo:text-align`, `fo:width`, `style:font-name`, `style:vertical-pos`, `style:vertical-rel`, `svg:y`, `text:list-level-position-and-space-mode`, `text:min-label-distance`, `text:min-label-width`, `text:space-before`
- Children: `style:list-level-label-alignment`
- Parents: `text:list-level-style-bullet`, `text:list-level-style-image`, `text:list-level-style-number`, `text:outline-level-style`

### style:map

- Specification: §16.3
- Attributes: `style:apply-style-name`!, `style:base-cell-address`, `style:condition`!
- Parents: `number:boolean-style`, `number:currency-style`, `number:date-style`, `number:number-style`, `number:percentage-style`, `number:text-style`, `number:time-style`, `style:style`

### style:master-page

- Specification: §16.9
- Attributes: `draw:style-name`, `style:display-name`, `style:name`!, `style:next-style-name`, `style:page-layout-name`!
- Children: `anim:animate`, `anim:animateColor`, `anim:animateMotion`, `anim:animateTransform`, `anim:audio`, `anim:command`, `anim:iterate`, `anim:par`, `anim:seq`, `anim:set`, `anim:transitionFilter`, `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:layer-set`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:forms`, `presentation:notes`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`
- Parents: `office:master-styles`

### style:page-layout

- Specification: §16.5
- Attributes: `style:name`!, `style:page-usage`
- Children: `style:footer-style`, `style:header-style`, `style:page-layout-properties`
- Parents: `office:automatic-styles`

### style:page-layout-properties

- Specification: §17.2
- Attributes: `fo:background-color`, `fo:border`, `fo:border-bottom`, `fo:border-left`, `fo:border-right`, `fo:border-top`, `fo:margin`, `fo:margin-bottom`, `fo:margin-left`, `fo:margin-right`, `fo:margin-top`, `fo:padding`, `fo:padding-bottom`, `fo:padding-left`, `fo:padding-right`, `fo:padding-top`, `fo:page-height`, `fo:page-width`, `style:border-line-width`, `style:border-line-width-bottom`, `style:border-line-width-left`, `style:border-line-width-right`, `style:border-line-width-top`, `style:first-page-number`, `style:footnote-max-height`, `style:layout-grid-base-height`, `style:layout-grid-base-width`, `style:layout-grid-color`, `style:layout-grid-display`, `style:layout-grid-lines`, `style:layout-grid-mode`, `style:layout-grid-print`, `style:layout-grid-ruby-below`, `style:layout-grid-ruby-height`, `style:layout-grid-snap-to`, `style:layout-grid-standard-mode`, `style:num-format`, `style:num-letter-sync`, `style:num-prefix`, `style:num-suffix`, `style:paper-tray-name`, `style:print`, `style:print-orientation`, `style:print-page-order`, `style:register-truth-ref-style-name`, `style:scale-to`, `style:scale-to-X`, `style:scale-to-Y`, `style:scale-to-pages`, `style:shadow`, `style:table-centering`, `style:writing-mode`
- Children: `style:background-image`, `style:columns`, `style:footnote-sep`
- Parents: `style:default-page-layout`, `style:page-layout`

### style:paragraph-properties

- Specification: §17.6
- Attributes: `fo:background-color`, `fo:border`, `fo:border-bottom`, `fo:border-left`, `fo:border-right`, `fo:border-top`, `fo:break-after`, `fo:break-before`, `fo:hyphenation-keep`, `fo:hyphenation-ladder-count`, `fo:keep-together`, `fo:keep-with-next`, `fo:line-height`, `fo:margin`, `fo:margin-bottom`, `fo:margin-left`, `fo:margin-right`, `fo:margin-top`, `fo:orphans`, `fo:padding`, `fo:padding-bottom`, `fo:padding-left`, `fo:padding-right`, `fo:padding-top`, `fo:text-align`, `fo:text-align-last`, `fo:text-indent`, `fo:widows`, `style:auto-text-indent`, `style:background-transparency`, `style:border-line-width`, `style:border-line-width-bottom`, `style:border-line-width-left`, `style:border-line-width-right`, `style:border-line-width-top`, `style:contextual-spacing`, `style:font-independent-line-spacing`, `style:join-border`, `style:justify-single-word`, `style:line-break`, `style:line-height-at-least`, `style:line-spacing`, `style:page-number`, `style:punctuation-wrap`, `style:register-true`, `style:shadow`, `style:snap-to-layout-grid`, `style:tab-stop-distance`, `style:text-autospace`, `style:vertical-align`, `style:writing-mode`, `style:writing-mode-automatic`, `text:line-number`, `text:number-lines`
- Children: `style:background-image`, `style:drop-cap`, `style:tab-stops`
- Parents: `style:default-style`, `style:style`

### style:presentation-page-layout

- Specification: §16.43
- Attributes: `style:display-name`, `style:name`!
- Children: `presentation:placeholder`
- Parents: `office:styles`

### style:region-center

- Specification: §16.17
- Children: `text:p`
- Parents: `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### style:region-left

- Specification: §16.16
- Children: `text:p`
- Parents: `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### style:region-right

- Specification: §16.18
- Children: `text:p`
- Parents: `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### style:ruby-properties

- Specification: §17.10
- Attributes: `style:ruby-align`, `style:ruby-position`
- Parents: `style:default-style`, `style:style`

### style:section-properties

- Specification: §17.11
- Attributes: `fo:background-color`, `fo:margin-left`, `fo:margin-right`, `style:editable`, `style:protect`, `style:writing-mode`, `text:dont-balance-text-columns`
- Children: `style:background-image`, `style:columns`, `text:notes-configuration`
- Parents: `style:default-style`, `style:style`

### style:style

- Specification: §16.2
- Attributes: `style:auto-update`, `style:class`, `style:data-style-name`, `style:default-outline-level`, `style:display-name`, `style:family`, `style:list-level`, `style:list-style-name`, `style:master-page-name`, `style:name`!, `style:next-style-name`, `style:parent-style-name`, `style:percentage-data-style-name`
- Children: `style:chart-properties`, `style:drawing-page-properties`, `style:graphic-properties`, `style:map`, `style:paragraph-properties`, `style:ruby-properties`, `style:section-properties`, `style:table-cell-properties`, `style:table-column-properties`, `style:table-properties`, `style:table-row-properties`, `style:text-properties`
- Parents: `office:automatic-styles`, `office:styles`

### style:tab-stop

- Specification: §17.8
- Attributes: `style:char`, `style:leader-color`, `style:leader-style`, `style:leader-text`, `style:leader-text-style`, `style:leader-type`, `style:leader-width`, `style:position`!, `style:type`
- Parents: `style:tab-stops`

### style:tab-stops

- Specification: §17.7
- Children: `style:tab-stop`
- Parents: `style:paragraph-properties`

### style:table-cell-properties

- Specification: §17.18
- Attributes: `fo:background-color`, `fo:border`, `fo:border-bottom`, `fo:border-left`, `fo:border-right`, `fo:border-top`, `fo:padding`, `fo:padding-bottom`, `fo:padding-left`, `fo:padding-right`, `fo:padding-top`, `fo:wrap-option`, `style:border-line-width`, `style:border-line-width-bottom`, `style:border-line-width-left`, `style:border-line-width-right`, `style:border-line-width-top`, `style:cell-protect`, `style:decimal-places`, `style:diagonal-bl-tr`, `style:diagonal-bl-tr-widths`, `style:diagonal-tl-br`, `style:diagonal-tl-br-widths`, `style:direction`, `style:glyph-orientation-vertical`, `style:print-content`, `style:repeat-content`, `style:rotation-align`, `style:rotation-angle`, `style:shadow`, `style:shrink-to-fit`, `style:text-align-source`, `style:vertical-align`, `style:writing-mode`
- Children: `style:background-image`
- Parents: `style:default-style`, `style:style`

### style:table-column-properties

- Specification: §17.16
- Attributes: `fo:break-after`, `fo:break-before`, `style:column-width`, `style:rel-column-width`, `style:use-optimal-column-width`
- Parents: `style:default-style`, `style:style`

### style:table-properties

- Specification: §17.15
- Attributes: `fo:background-color`, `fo:break-after`, `fo:break-before`, `fo:keep-with-next`, `fo:margin`, `fo:margin-bottom`, `fo:margin-left`, `fo:margin-right`, `fo:margin-top`, `style:may-break-between-rows`, `style:page-number`, `style:rel-width`, `style:shadow`, `style:width`, `style:writing-mode`, `table:align`, `table:border-model`, `table:display`, `table:tab-color`
- Children: `style:background-image`
- Parents: `style:default-style`, `style:style`

### style:table-row-properties

- Specification: §17.17
- Attributes: `fo:background-color`, `fo:break-after`, `fo:break-before`, `fo:keep-together`, `style:min-row-height`, `style:row-height`, `style:use-optimal-row-height`
- Children: `style:background-image`
- Parents: `style:default-style`, `style:style`

### style:text-properties

- Specification: §16.29.29
- Attributes: `fo:background-color`, `fo:color`, `fo:country`, `fo:font-family`, `fo:font-size`, `fo:font-style`, `fo:font-variant`, `fo:font-weight`, `fo:hyphenate`, `fo:hyphenation-push-char-count`, `fo:hyphenation-remain-char-count`, `fo:language`, `fo:letter-spacing`, `fo:script`, `fo:text-shadow`, `fo:text-transform`, `style:country-asian`, `style:country-complex`, `style:font-charset`, `style:font-charset-asian`, `style:font-charset-complex`, `style:font-family-asian`, `style:font-family-complex`, `style:font-family-generic`, `style:font-family-generic-asian`, `style:font-family-generic-complex`, `style:font-name`, `style:font-name-asian`, `style:font-name-complex`, `style:font-pitch`, `style:font-pitch-asian`, `style:font-pitch-complex`, `style:font-relief`, `style:font-size-asian`, `style:font-size-complex`, `style:font-size-rel`, `style:font-size-rel-asian`, `style:font-size-rel-complex`, `style:font-style-asian`, `style:font-style-complex`, `style:font-style-name`, `style:font-style-name-asian`, `style:font-style-name-complex`, `style:font-weight-asian`, `style:font-weight-complex`, `style:language-asian`, `style:language-complex`, `style:letter-kerning`, `style:rfc-language-tag`, `style:rfc-language-tag-asian`, `style:rfc-language-tag-complex`, `style:script-asian`, `style:script-complex`, `style:script-type`, `style:text-blinking`, `style:text-combine`, `style:text-combine-end-char`, `style:text-combine-start-char`, `style:text-emphasize`, `style:text-line-through-color`, `style:text-line-through-mode`, `style:text-line-through-style`, `style:text-line-through-text`, `style:text-line-through-text-style`, `style:text-line-through-type`, `style:text-line-through-width`, `style:text-outline`, `style:text-overline-color`, `style:text-overline-mode`, `style:text-overline-style`, `style:text-overline-type`, `style:text-overline-width`, `style:text-position`, `style:text-rotation-angle`, `style:text-rotation-scale`, `style:text-scale`, `style:text-underline-color`, `style:text-underline-mode`, `style:text-underline-style`, `style:text-underline-type`, `style:text-underline-width`, `style:use-window-font-color`, `text:condition`, `text:display`
- Parents: `number:boolean-style`, `number:currency-style`, `number:date-style`, `number:number-style`, `number:percentage-style`, `number:text-style`, `number:time-style`, `style:default-style`, `style:style`, `text:list-level-style-bullet`, `text:list-level-style-number`, `text:outline-level-style`

`!` marks required attributes.
