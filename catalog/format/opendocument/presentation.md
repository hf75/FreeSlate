# presentation: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:presentation:1.0`

20 elements with 80 attributes. Full detail (types and values of the attributes): [presentation.json](presentation.json)

### presentation:animation-group

- Specification: §10.8.9
- Children: `presentation:dim`, `presentation:hide-shape`, `presentation:hide-text`, `presentation:play`, `presentation:show-shape`, `presentation:show-text`
- Parents: `presentation:animations`

### presentation:animations

- Specification: §10.8.1
- Children: `presentation:animation-group`, `presentation:dim`, `presentation:hide-shape`, `presentation:hide-text`, `presentation:play`, `presentation:show-shape`, `presentation:show-text`
- Parents: `draw:page`

### presentation:date-time

- Specification: §10.9.3.5
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### presentation:date-time-decl

- Specification: §10.9.3.6
- Attributes: `presentation:name`!, `presentation:source`!, `style:data-style-name`
- Parents: `office:presentation`
- Holds text

### presentation:dim

- Specification: §10.8.7
- Attributes: `draw:color`!, `draw:shape-id`!
- Children: `presentation:sound`
- Parents: `presentation:animation-group`, `presentation:animations`

### presentation:event-listener

- Specification: §10.9.2
- Attributes: `presentation:action`!, `presentation:direction`, `presentation:effect`, `presentation:speed`, `presentation:start-scale`, `presentation:verb`, `script:event-name`!, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`
- Children: `presentation:sound`
- Parents: `office:event-listeners`

### presentation:footer

- Specification: §10.9.3.3
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### presentation:footer-decl

- Specification: §10.9.3.4
- Attributes: `presentation:name`!
- Parents: `office:presentation`
- Holds text

### presentation:header

- Specification: §10.9.3.1
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### presentation:header-decl

- Specification: §10.9.3.2
- Attributes: `presentation:name`!
- Parents: `office:presentation`
- Holds text

### presentation:hide-shape

- Specification: §10.8.5
- Attributes: `draw:shape-id`!, `presentation:delay`, `presentation:direction`, `presentation:effect`, `presentation:path-id`, `presentation:speed`, `presentation:start-scale`
- Children: `presentation:sound`
- Parents: `presentation:animation-group`, `presentation:animations`

### presentation:hide-text

- Specification: §10.8.6
- Attributes: `draw:shape-id`!, `presentation:delay`, `presentation:direction`, `presentation:effect`, `presentation:path-id`, `presentation:speed`, `presentation:start-scale`
- Children: `presentation:sound`
- Parents: `presentation:animation-group`, `presentation:animations`

### presentation:notes

- Specification: §16.19
- Attributes: `draw:style-name`, `presentation:use-date-time-name`, `presentation:use-footer-name`, `presentation:use-header-name`, `style:page-layout-name`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:forms`
- Parents: `draw:page`, `style:master-page`

### presentation:placeholder

- Specification: §16.44
- Attributes: `presentation:object`!, `svg:height`!, `svg:width`!, `svg:x`!, `svg:y`!
- Parents: `style:presentation-page-layout`

### presentation:play

- Specification: §10.8.8
- Attributes: `draw:shape-id`!, `presentation:speed`
- Parents: `presentation:animation-group`, `presentation:animations`

### presentation:settings

- Specification: §10.9.3.7
- Attributes: `presentation:animations`, `presentation:endless`, `presentation:force-manual`, `presentation:full-screen`, `presentation:mouse-as-pen`, `presentation:mouse-visible`, `presentation:pause`, `presentation:show`, `presentation:show-end-of-presentation-slide`, `presentation:show-logo`, `presentation:start-page`, `presentation:start-with-navigator`, `presentation:stay-on-top`, `presentation:transition-on-click`
- Children: `presentation:show`
- Parents: `office:presentation`

### presentation:show

- Specification: §10.9.3.8
- Attributes: `presentation:name`!, `presentation:pages`!
- Parents: `presentation:settings`

### presentation:show-shape

- Specification: §10.8.3
- Attributes: `draw:shape-id`!, `presentation:delay`, `presentation:direction`, `presentation:effect`, `presentation:path-id`, `presentation:speed`, `presentation:start-scale`
- Children: `presentation:sound`
- Parents: `presentation:animation-group`, `presentation:animations`

### presentation:show-text

- Attributes: `draw:shape-id`!, `presentation:delay`, `presentation:direction`, `presentation:effect`, `presentation:path-id`, `presentation:speed`, `presentation:start-scale`
- Children: `presentation:sound`
- Parents: `presentation:animation-group`, `presentation:animations`

### presentation:sound

- Specification: §10.8.2
- Attributes: `presentation:play-full`, `xlink:actuate`, `xlink:href`!, `xlink:show`, `xlink:type`!, `xml:id`
- Parents: `presentation:dim`, `presentation:event-listener`, `presentation:hide-shape`, `presentation:hide-text`, `presentation:show-shape`, `presentation:show-text`, `style:drawing-page-properties`

`!` marks required attributes.
