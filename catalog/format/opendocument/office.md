# office: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:office:1.0`

28 elements with 52 attributes. Full detail (types and values of the attributes): [office.json](office.json)

### office:annotation

- Specification: §14.1
- Attributes: `draw:caption-point-x`, `draw:caption-point-y`, `draw:class-names`, `draw:corner-radius`, `draw:id`, `draw:layer`, `draw:name`, `draw:style-name`, `draw:text-style-name`, `draw:transform`, `draw:z-index`, `office:display`, `office:name`, `presentation:class-names`, `presentation:style-name`, `svg:height`, `svg:width`, `svg:x`, `svg:y`, `table:end-cell-address`, `table:end-x`, `table:end-y`, `table:table-background`, `text:anchor-page-number`, `text:anchor-type`, `xml:id`
- Children: `dc:creator`, `dc:date`, `meta:creator-initials`, `meta:date-string`, `text:list`, `text:p`
- Parents: `table:covered-table-cell`, `table:table-cell`, `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### office:annotation-end

- Specification: §14.2
- Attributes: `office:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### office:automatic-styles

- Specification: §3.15.3
- Children: `number:boolean-style`, `number:currency-style`, `number:date-style`, `number:number-style`, `number:percentage-style`, `number:text-style`, `number:time-style`, `style:page-layout`, `style:style`, `text:list-style`
- Parents: `office:document`, `office:document-content`, `office:document-styles`

### office:binary-data

- Specification: §10.4.5
- Parents: `draw:fill-image`, `draw:image`, `draw:object-ole`, `style:background-image`, `text:list-level-style-image`
- Holds text

### office:body

- Specification: §3.3
- Children: `office:chart`, `office:database`, `office:drawing`, `office:image`, `office:presentation`, `office:spreadsheet`, `office:text`
- Parents: `office:document`, `office:document-content`

### office:change-info

- Specification: §5.5.7
- Children: `dc:creator`, `dc:date`, `text:p`
- Parents: `table:cell-content-change`, `table:deletion`, `table:insertion`, `table:movement`, `text:deletion`, `text:format-change`, `text:insertion`

### office:chart

- Specification: §3.8
- Children: `chart:chart`, `table:calculation-settings`, `table:consolidation`, `table:content-validations`, `table:data-pilot-tables`, `table:database-ranges`, `table:dde-links`, `table:label-ranges`, `table:named-expressions`, `text:alphabetical-index-auto-mark-file`, `text:dde-connection-decls`, `text:sequence-decls`, `text:user-field-decls`, `text:variable-decls`
- Parents: `office:body`

### office:database

- Specification: §12.1
- Children: `db:data-source`, `db:forms`, `db:queries`, `db:reports`, `db:schema-definition`, `db:table-representations`
- Parents: `office:body`

### office:dde-source

- Specification: §14.7.5
- Attributes: `office:automatic-update`, `office:conversion-mode`, `office:dde-application`!, `office:dde-item`!, `office:dde-topic`!, `office:name`
- Parents: `table:dde-link`, `table:table`, `text:section`

### office:document

- Attributes: `grddl:transformation`, `office:mimetype`!, `office:version`!
- Children: `office:automatic-styles`, `office:body`, `office:font-face-decls`, `office:master-styles`, `office:meta`, `office:scripts`, `office:settings`, `office:styles`
- Parents: `db:component`, `draw:object`

### office:document-content

- Specification: §3.1.3.2
- Attributes: `grddl:transformation`, `office:version`!
- Children: `office:automatic-styles`, `office:body`, `office:font-face-decls`, `office:scripts`

### office:document-meta

- Specification: §3.1.3.4
- Attributes: `grddl:transformation`, `office:version`!
- Children: `office:meta`

### office:document-settings

- Specification: §3.1.3.5
- Attributes: `grddl:transformation`, `office:version`!
- Children: `office:settings`

### office:document-styles

- Specification: §3.1.3.3
- Attributes: `grddl:transformation`, `office:version`!
- Children: `office:automatic-styles`, `office:font-face-decls`, `office:master-styles`, `office:styles`

### office:drawing

- Specification: §3.5
- Children: `draw:page`, `table:calculation-settings`, `table:consolidation`, `table:content-validations`, `table:data-pilot-tables`, `table:database-ranges`, `table:dde-links`, `table:label-ranges`, `table:named-expressions`, `text:alphabetical-index-auto-mark-file`, `text:dde-connection-decls`, `text:sequence-decls`, `text:user-field-decls`, `text:variable-decls`
- Parents: `office:body`

### office:event-listeners

- Specification: §10.3.19
- Children: `presentation:event-listener`, `script:event-listener`
- Parents: `draw:area-circle`, `draw:area-polygon`, `draw:area-rectangle`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `form:button`, `form:checkbox`, `form:combobox`, `form:date`, `form:file`, `form:fixed-text`, `form:form`, `form:formatted-text`, `form:frame`, `form:generic-control`, `form:grid`, `form:hidden`, `form:image`, `form:image-frame`, `form:listbox`, `form:number`, `form:password`, `form:radio`, `form:text`, `form:textarea`, `form:time`, `form:value-range`, `office:scripts`, `table:content-validation`, `text:a`, `text:execute-macro`

### office:font-face-decls

- Specification: §3.14
- Children: `style:font-face`
- Parents: `office:document`, `office:document-content`, `office:document-styles`

### office:forms

- Specification: §13.2
- Attributes: `form:apply-design-mode`, `form:automatic-focus`
- Children: `form:form`, `xforms:model`
- Parents: `draw:page`, `office:text`, `presentation:notes`, `style:master-page`, `table:table`

### office:image

- Specification: §3.9
- Children: `draw:frame`
- Parents: `office:body`

### office:master-styles

- Specification: §3.15.4
- Children: `draw:layer-set`, `style:handout-master`, `style:master-page`
- Parents: `office:document`, `office:document-styles`

### office:meta

- Specification: §3.2
- Children: `dc:creator`, `dc:date`, `dc:description`, `dc:language`, `dc:subject`, `dc:title`, `meta:auto-reload`, `meta:creation-date`, `meta:document-statistic`, `meta:editing-cycles`, `meta:editing-duration`, `meta:generator`, `meta:hyperlink-behaviour`, `meta:initial-creator`, `meta:keyword`, `meta:print-date`, `meta:printed-by`, `meta:template`, `meta:user-defined`
- Parents: `office:document`, `office:document-meta`

### office:presentation

- Specification: §3.6
- Children: `draw:page`, `presentation:date-time-decl`, `presentation:footer-decl`, `presentation:header-decl`, `presentation:settings`, `table:calculation-settings`, `table:consolidation`, `table:content-validations`, `table:data-pilot-tables`, `table:database-ranges`, `table:dde-links`, `table:label-ranges`, `table:named-expressions`, `text:alphabetical-index-auto-mark-file`, `text:dde-connection-decls`, `text:sequence-decls`, `text:user-field-decls`, `text:variable-decls`
- Parents: `office:body`

### office:script

- Specification: §3.13
- Attributes: `script:language`!
- Parents: `office:scripts`
- Holds text

### office:scripts

- Specification: §3.12
- Children: `office:event-listeners`, `office:script`
- Parents: `office:document`, `office:document-content`

### office:settings

- Specification: §3.10
- Children: `config:config-item-set`
- Parents: `office:document`, `office:document-settings`

### office:spreadsheet

- Specification: §3.7
- Attributes: `table:protection-key`, `table:protection-key-digest-algorithm`, `table:structure-protected`
- Children: `table:calculation-settings`, `table:consolidation`, `table:content-validations`, `table:data-pilot-tables`, `table:database-ranges`, `table:dde-links`, `table:label-ranges`, `table:named-expressions`, `table:table`, `table:tracked-changes`, `text:alphabetical-index-auto-mark-file`, `text:dde-connection-decls`, `text:sequence-decls`, `text:user-field-decls`, `text:variable-decls`
- Parents: `office:body`

### office:styles

- Specification: §3.15.2
- Children: `draw:fill-image`, `draw:gradient`, `draw:hatch`, `draw:marker`, `draw:opacity`, `draw:stroke-dash`, `number:boolean-style`, `number:currency-style`, `number:date-style`, `number:number-style`, `number:percentage-style`, `number:text-style`, `number:time-style`, `style:default-page-layout`, `style:default-style`, `style:presentation-page-layout`, `style:style`, `svg:linearGradient`, `svg:radialGradient`, `table:table-template`, `text:bibliography-configuration`, `text:linenumbering-configuration`, `text:list-style`, `text:notes-configuration`, `text:outline-style`
- Parents: `office:document`, `office:document-styles`

### office:text

- Specification: §3.4
- Attributes: `text:global`, `text:use-soft-page-breaks`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:forms`, `table:calculation-settings`, `table:consolidation`, `table:content-validations`, `table:data-pilot-tables`, `table:database-ranges`, `table:dde-links`, `table:label-ranges`, `table:named-expressions`, `table:table`, `text:alphabetical-index`, `text:alphabetical-index-auto-mark-file`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:dde-connection-decls`, `text:h`, `text:illustration-index`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:page-sequence`, `text:section`, `text:sequence-decls`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:tracked-changes`, `text:user-field-decls`, `text:user-index`, `text:variable-decls`
- Parents: `office:body`

`!` marks required attributes.
