# table: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:table:1.0`

98 elements with 321 attributes. Full detail (types and values of the attributes): [table.json](table.json)

### table:background

- Specification: §16.22
- Attributes: `table:style-name`!
- Parents: `table:table-template`

### table:body

- Specification: §16.21.6
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:calculation-settings

- Specification: §9.4.1
- Attributes: `table:automatic-find-labels`, `table:case-sensitive`, `table:null-year`, `table:precision-as-shown`, `table:search-criteria-must-apply-to-whole-cell`, `table:use-regular-expressions`, `table:use-wildcards`
- Children: `table:iteration`, `table:null-date`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`

### table:cell-address

- Specification: §9.9.18
- Attributes: `table:column`!, `table:row`!, `table:table`!
- Parents: `table:cell-content-change`, `table:cell-content-deletion`

### table:cell-content-change

- Specification: §9.9.17
- Attributes: `table:acceptance-state`, `table:id`!, `table:rejecting-change-id`
- Children: `office:change-info`, `table:cell-address`, `table:deletions`, `table:dependencies`, `table:previous`
- Parents: `table:tracked-changes`

### table:cell-content-deletion

- Specification: §9.9.7
- Attributes: `table:id`
- Children: `table:cell-address`, `table:change-track-table-cell`
- Parents: `table:deletions`

### table:cell-range-source

- Specification: §9.3.1
- Attributes: `table:filter-name`, `table:filter-options`, `table:last-column-spanned`!, `table:last-row-spanned`!, `table:name`!, `table:refresh-delay`, `xlink:actuate`, `xlink:href`!, `xlink:type`!
- Parents: `table:covered-table-cell`, `table:table-cell`

### table:change-deletion

- Specification: §9.9.8
- Attributes: `table:id`
- Parents: `table:deletions`

### table:change-track-table-cell

- Specification: §9.9.16
- Attributes: `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`, `table:cell-address`, `table:formula`, `table:matrix-covered`, `table:number-matrix-columns-spanned`, `table:number-matrix-rows-spanned`
- Children: `text:p`
- Parents: `table:cell-content-deletion`, `table:previous`

### table:consolidation

- Specification: §9.7
- Attributes: `table:function`!, `table:link-to-source-data`, `table:source-cell-range-addresses`!, `table:target-cell-address`!, `table:use-labels`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`

### table:content-validation

- Specification: §9.4.5
- Attributes: `table:allow-empty-cell`, `table:base-cell-address`, `table:condition`, `table:display-list`, `table:name`!
- Children: `office:event-listeners`, `table:error-macro`, `table:error-message`, `table:help-message`
- Parents: `table:content-validations`

### table:content-validations

- Specification: §9.4.4
- Children: `table:content-validation`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`

### table:covered-table-cell

- Specification: §9.1.5
- Attributes: `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`, `table:content-validation-name`, `table:formula`, `table:number-columns-repeated`, `table:protect`, `table:protected`, `table:style-name`, `xhtml:about`, `xhtml:content`, `xhtml:datatype`, `xhtml:property`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `table:cell-range-source`, `table:detective`, `table:table`, `text:alphabetical-index`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:h`, `text:illustration-index`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:section`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:user-index`
- Parents: `table:table-row`

### table:cut-offs

- Specification: §9.9.10
- Children: `table:insertion-cut-off`, `table:movement-cut-off`
- Parents: `table:deletion`

### table:data-pilot-display-info

- Specification: §9.6.13
- Attributes: `table:data-field`!, `table:display-member-mode`!, `table:enabled`!, `table:member-count`!
- Parents: `table:data-pilot-level`

### table:data-pilot-field

- Specification: §9.6.7
- Attributes: `table:function`, `table:is-data-layout-field`, `table:orientation`, `table:selected-page`, `table:source-field-name`!, `table:used-hierarchy`
- Children: `table:data-pilot-field-reference`, `table:data-pilot-groups`, `table:data-pilot-level`
- Parents: `table:data-pilot-table`

### table:data-pilot-field-reference

- Specification: §9.6.16
- Attributes: `table:field-name`!, `table:member-name`, `table:member-type`, `table:type`!
- Parents: `table:data-pilot-field`

### table:data-pilot-group

- Specification: §9.6.18
- Attributes: `table:name`!
- Children: `table:data-pilot-group-member`
- Parents: `table:data-pilot-groups`

### table:data-pilot-group-member

- Specification: §9.6.19
- Attributes: `table:name`!
- Parents: `table:data-pilot-group`

### table:data-pilot-groups

- Specification: §9.6.17
- Attributes: `table:date-end`, `table:date-start`, `table:end`, `table:grouped-by`, `table:source-field-name`!, `table:start`, `table:step`
- Children: `table:data-pilot-group`
- Parents: `table:data-pilot-field`

### table:data-pilot-layout-info

- Specification: §9.6.15
- Attributes: `table:add-empty-lines`!, `table:layout-mode`!
- Parents: `table:data-pilot-level`

### table:data-pilot-level

- Specification: §9.6.8
- Attributes: `table:show-empty`
- Children: `table:data-pilot-display-info`, `table:data-pilot-layout-info`, `table:data-pilot-members`, `table:data-pilot-sort-info`, `table:data-pilot-subtotals`
- Parents: `table:data-pilot-field`

### table:data-pilot-member

- Specification: §9.6.12
- Attributes: `table:display`, `table:name`!, `table:show-details`
- Parents: `table:data-pilot-members`

### table:data-pilot-members

- Specification: §9.6.11
- Children: `table:data-pilot-member`
- Parents: `table:data-pilot-level`

### table:data-pilot-sort-info

- Specification: §9.6.14
- Attributes: `table:data-field`, `table:order`!, `table:sort-mode`
- Parents: `table:data-pilot-level`

### table:data-pilot-subtotal

- Specification: §9.6.10
- Attributes: `table:function`!
- Parents: `table:data-pilot-subtotals`

### table:data-pilot-subtotals

- Specification: §9.6.9
- Children: `table:data-pilot-subtotal`
- Parents: `table:data-pilot-level`

### table:data-pilot-table

- Specification: §9.6.3
- Attributes: `table:application-data`, `table:buttons`, `table:drill-down-on-double-click`, `table:grand-total`, `table:identify-categories`, `table:ignore-empty-rows`, `table:name`!, `table:show-filter-button`, `table:target-range-address`!
- Children: `table:data-pilot-field`, `table:database-source-query`, `table:database-source-sql`, `table:database-source-table`, `table:source-cell-range`, `table:source-service`
- Parents: `table:data-pilot-tables`

### table:data-pilot-tables

- Specification: §9.6.2
- Children: `table:data-pilot-table`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`

### table:database-range

- Specification: §9.4.15
- Attributes: `table:contains-header`, `table:display-filter-buttons`, `table:has-persistent-data`, `table:is-selection`, `table:name`, `table:on-update-keep-size`, `table:on-update-keep-styles`, `table:orientation`, `table:refresh-delay`, `table:target-range-address`!
- Children: `table:database-source-query`, `table:database-source-sql`, `table:database-source-table`, `table:filter`, `table:sort`, `table:subtotal-rules`
- Parents: `table:database-ranges`

### table:database-ranges

- Specification: §9.4.14
- Children: `table:database-range`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`

### table:database-source-query

- Specification: §9.4.18
- Attributes: `table:database-name`!, `table:query-name`!
- Parents: `table:data-pilot-table`, `table:database-range`

### table:database-source-sql

- Specification: §9.4.16
- Attributes: `table:database-name`!, `table:parse-sql-statement`, `table:sql-statement`!
- Parents: `table:data-pilot-table`, `table:database-range`

### table:database-source-table

- Specification: §9.4.17
- Attributes: `table:database-name`!, `table:database-table-name`!
- Parents: `table:data-pilot-table`, `table:database-range`

### table:dde-link

- Specification: §14.7.4
- Children: `office:dde-source`, `table:table`
- Parents: `table:dde-links`

### table:dde-links

- Specification: §9.8
- Children: `table:dde-link`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`

### table:deletion

- Specification: §9.9.9
- Attributes: `table:acceptance-state`, `table:id`!, `table:multi-deletion-spanned`, `table:position`!, `table:rejecting-change-id`, `table:table`, `table:type`!
- Children: `office:change-info`, `table:cut-offs`, `table:deletions`, `table:dependencies`
- Parents: `table:tracked-changes`

### table:deletions

- Specification: §9.9.6
- Children: `table:cell-content-deletion`, `table:change-deletion`
- Parents: `table:cell-content-change`, `table:deletion`, `table:insertion`, `table:movement`

### table:dependencies

- Specification: §9.9.4
- Children: `table:dependency`
- Parents: `table:cell-content-change`, `table:deletion`, `table:insertion`, `table:movement`

### table:dependency

- Specification: §9.9.5
- Attributes: `table:id`!
- Parents: `table:dependencies`

### table:desc

- Specification: §9.1.14
- Parents: `table:table`
- Holds text

### table:detective

- Specification: §9.3.2
- Children: `table:highlighted-range`, `table:operation`
- Parents: `table:covered-table-cell`, `table:table-cell`

### table:error-macro

- Specification: §9.4.8
- Attributes: `table:execute`
- Parents: `table:content-validation`

### table:error-message

- Specification: §9.4.7
- Attributes: `table:display`, `table:message-type`, `table:title`
- Children: `text:p`
- Parents: `table:content-validation`

### table:even-columns

- Specification: §16.21.9
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:even-rows

- Specification: §16.21.7
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:filter

- Specification: §9.5.2
- Attributes: `table:condition-source`, `table:condition-source-range-address`, `table:display-duplicates`, `table:target-range-address`
- Children: `table:filter-and`, `table:filter-condition`, `table:filter-or`
- Parents: `table:database-range`, `table:source-cell-range`

### table:filter-and

- Specification: §9.5.3
- Children: `table:filter-condition`, `table:filter-or`
- Parents: `table:filter`, `table:filter-or`

### table:filter-condition

- Specification: §9.5.5
- Attributes: `table:case-sensitive`, `table:data-type`, `table:field-number`!, `table:operator`!, `table:value`!
- Children: `table:filter-set-item`
- Parents: `table:filter`, `table:filter-and`, `table:filter-or`

### table:filter-or

- Specification: §9.5.4
- Children: `table:filter-and`, `table:filter-condition`
- Parents: `table:filter`, `table:filter-and`

### table:filter-set-item

- Specification: §9.5.6
- Attributes: `table:value`!
- Parents: `table:filter-condition`

### table:first-column

- Specification: §16.21.4
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:first-row

- Specification: §16.21.2
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:help-message

- Specification: §9.4.6
- Attributes: `table:display`, `table:title`
- Children: `text:p`
- Parents: `table:content-validation`

### table:highlighted-range

- Specification: §9.3.4
- Attributes: `table:cell-range-address`, `table:contains-error`, `table:direction`, `table:marked-invalid`
- Parents: `table:detective`

### table:insertion

- Specification: §9.9.3
- Attributes: `table:acceptance-state`, `table:count`, `table:id`!, `table:position`!, `table:rejecting-change-id`, `table:table`, `table:type`!
- Children: `office:change-info`, `table:deletions`, `table:dependencies`
- Parents: `table:tracked-changes`

### table:insertion-cut-off

- Specification: §9.9.11
- Attributes: `table:id`!, `table:position`!
- Parents: `table:cut-offs`

### table:iteration

- Specification: §9.4.3
- Attributes: `table:maximum-difference`, `table:status`, `table:steps`
- Parents: `table:calculation-settings`

### table:label-range

- Specification: §9.4.9
- Attributes: `table:data-cell-range-address`!, `table:label-cell-range-address`!, `table:orientation`!
- Parents: `table:label-ranges`

### table:label-ranges

- Specification: §9.4.10
- Children: `table:label-range`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`

### table:last-column

- Specification: §16.21.5
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:last-row

- Specification: §16.21.3
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:movement

- Specification: §9.9.13
- Attributes: `table:acceptance-state`, `table:id`!, `table:rejecting-change-id`
- Children: `office:change-info`, `table:deletions`, `table:dependencies`, `table:source-range-address`, `table:target-range-address`
- Parents: `table:tracked-changes`

### table:movement-cut-off

- Specification: §9.9.12
- Attributes: `table:end-position`, `table:position`, `table:start-position`
- Parents: `table:cut-offs`

### table:named-expression

- Specification: §9.4.13
- Attributes: `table:base-cell-address`, `table:expression`!, `table:name`!
- Parents: `table:named-expressions`

### table:named-expressions

- Specification: §9.4.11
- Children: `table:named-expression`, `table:named-range`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`, `table:table`

### table:named-range

- Specification: §9.4.12
- Attributes: `table:base-cell-address`, `table:cell-range-address`!, `table:name`!, `table:range-usable-as`
- Parents: `table:named-expressions`

### table:null-date

- Specification: §9.4.2
- Attributes: `table:date-value`, `table:value-type`
- Parents: `table:calculation-settings`

### table:odd-columns

- Specification: §16.21.10
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:odd-rows

- Specification: §16.21.8
- Attributes: `table:paragraph-style-name`, `table:style-name`!
- Parents: `table:table-template`

### table:operation

- Specification: §9.3.3
- Attributes: `table:index`!, `table:name`!
- Parents: `table:detective`

### table:previous

- Specification: §9.9.19
- Attributes: `table:id`
- Children: `table:change-track-table-cell`
- Parents: `table:cell-content-change`

### table:scenario

- Specification: §9.2.7
- Attributes: `table:border-color`, `table:comment`, `table:copy-back`, `table:copy-formulas`, `table:copy-styles`, `table:display-border`, `table:is-active`!, `table:protected`, `table:scenario-ranges`!
- Parents: `table:table`

### table:shapes

- Specification: §9.2.8
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`
- Parents: `table:table`

### table:sort

- Specification: §9.4.19
- Attributes: `table:algorithm`, `table:bind-styles-to-content`, `table:case-sensitive`, `table:country`, `table:embedded-number-behavior`, `table:language`, `table:rfc-language-tag`, `table:script`, `table:target-range-address`
- Children: `table:sort-by`
- Parents: `table:database-range`

### table:sort-by

- Specification: §9.4.20
- Attributes: `table:data-type`, `table:field-number`!, `table:order`
- Parents: `table:sort`

### table:sort-groups

- Specification: §9.4.22
- Attributes: `table:data-type`, `table:order`
- Parents: `table:subtotal-rules`

### table:source-cell-range

- Specification: §9.6.5
- Attributes: `table:cell-range-address`, `table:name`
- Children: `table:filter`
- Parents: `table:data-pilot-table`

### table:source-range-address

- Specification: §9.9.14
- Attributes: `table:column`, `table:end-column`, `table:end-row`, `table:end-table`, `table:row`, `table:start-column`, `table:start-row`, `table:start-table`, `table:table`
- Parents: `table:movement`

### table:source-service

- Specification: §9.6.6
- Attributes: `table:name`!, `table:object-name`!, `table:password`, `table:source-name`!, `table:user-name`
- Parents: `table:data-pilot-table`

### table:subtotal-field

- Specification: §9.4.24
- Attributes: `table:field-number`!, `table:function`!
- Parents: `table:subtotal-rule`

### table:subtotal-rule

- Specification: §9.4.23
- Attributes: `table:group-by-field-number`!
- Children: `table:subtotal-field`
- Parents: `table:subtotal-rules`

### table:subtotal-rules

- Specification: §9.4.21
- Attributes: `table:bind-styles-to-content`, `table:case-sensitive`, `table:page-breaks-on-group-change`
- Children: `table:sort-groups`, `table:subtotal-rule`
- Parents: `table:database-range`

### table:table

- Specification: §9.1.2
- Attributes: `table:is-sub-table`, `table:name`, `table:print`, `table:print-ranges`, `table:protected`, `table:protection-key`, `table:protection-key-digest-algorithm`, `table:style-name`, `table:template-name`, `table:use-banding-columns-styles`, `table:use-banding-rows-styles`, `table:use-first-column-styles`, `table:use-first-row-styles`, `table:use-last-column-styles`, `table:use-last-row-styles`, `xml:id`
- Children: `office:dde-source`, `office:forms`, `table:desc`, `table:named-expressions`, `table:scenario`, `table:shapes`, `table:table-column`, `table:table-column-group`, `table:table-columns`, `table:table-header-columns`, `table:table-header-rows`, `table:table-row`, `table:table-row-group`, `table:table-rows`, `table:table-source`, `table:title`, `text:soft-page-break`
- Parents: `chart:chart`, `draw:frame`, `draw:text-box`, `office:spreadsheet`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:dde-link`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### table:table-cell

- Specification: §9.1.4
- Attributes: `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`, `table:content-validation-name`, `table:formula`, `table:number-columns-repeated`, `table:number-columns-spanned`, `table:number-matrix-columns-spanned`, `table:number-matrix-rows-spanned`, `table:number-rows-spanned`, `table:protect`, `table:protected`, `table:style-name`, `xhtml:about`, `xhtml:content`, `xhtml:datatype`, `xhtml:property`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `table:cell-range-source`, `table:detective`, `table:table`, `text:alphabetical-index`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:h`, `text:illustration-index`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:section`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:user-index`
- Parents: `table:table-row`

### table:table-column

- Specification: §9.1.6
- Attributes: `table:default-cell-style-name`, `table:number-columns-repeated`, `table:style-name`, `table:visibility`, `xml:id`
- Parents: `table:table`, `table:table-column-group`, `table:table-columns`, `table:table-header-columns`

### table:table-column-group

- Specification: §9.1.10
- Attributes: `table:display`
- Children: `table:table-column`, `table:table-column-group`, `table:table-columns`, `table:table-header-columns`
- Parents: `table:table`, `table:table-column-group`

### table:table-columns

- Specification: §9.1.12
- Children: `table:table-column`
- Parents: `table:table`, `table:table-column-group`

### table:table-header-columns

- Specification: §9.1.11
- Children: `table:table-column`
- Parents: `table:table`, `table:table-column-group`

### table:table-header-rows

- Specification: §9.1.7
- Children: `table:table-row`, `text:soft-page-break`
- Parents: `table:table`, `table:table-row-group`

### table:table-row

- Specification: §9.1.3
- Attributes: `table:default-cell-style-name`, `table:number-rows-repeated`, `table:style-name`, `table:visibility`, `xml:id`
- Children: `table:covered-table-cell`, `table:table-cell`
- Parents: `table:table`, `table:table-header-rows`, `table:table-row-group`, `table:table-rows`

### table:table-row-group

- Specification: §9.1.9
- Attributes: `table:display`
- Children: `table:table-header-rows`, `table:table-row`, `table:table-row-group`, `table:table-rows`, `text:soft-page-break`
- Parents: `table:table`, `table:table-row-group`

### table:table-rows

- Specification: §9.1.8
- Children: `table:table-row`, `text:soft-page-break`
- Parents: `table:table`, `table:table-row-group`

### table:table-source

- Specification: §9.2.6
- Attributes: `table:filter-name`, `table:filter-options`, `table:mode`, `table:refresh-delay`, `table:table-name`, `xlink:actuate`, `xlink:href`!, `xlink:type`!
- Parents: `table:table`

### table:table-template

- Specification: §16.20
- Attributes: `table:first-row-end-column`!, `table:first-row-start-column`!, `table:last-row-end-column`!, `table:last-row-start-column`!, `table:name`!
- Children: `table:background`, `table:body`, `table:even-columns`, `table:even-rows`, `table:first-column`, `table:first-row`, `table:last-column`, `table:last-row`, `table:odd-columns`, `table:odd-rows`
- Parents: `office:styles`

### table:target-range-address

- Specification: §9.9.15
- Attributes: `table:column`, `table:end-column`, `table:end-row`, `table:end-table`, `table:row`, `table:start-column`, `table:start-row`, `table:start-table`, `table:table`
- Parents: `table:movement`

### table:title

- Specification: §9.1.13
- Parents: `table:table`
- Holds text

### table:tracked-changes

- Specification: §9.9.2
- Attributes: `table:track-changes`
- Children: `table:cell-content-change`, `table:deletion`, `table:insertion`, `table:movement`
- Parents: `office:spreadsheet`

`!` marks required attributes.
