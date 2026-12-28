# text: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:text:1.0`

183 elements with 551 attributes. Full detail (types and values of the attributes): [text.json](text.json)

### text:a

- Specification: §6.1.8
- Attributes: `office:name`, `office:target-frame-name`, `office:title`, `text:style-name`, `text:visited-style-name`, `xlink:actuate`, `xlink:href`!, `xlink:show`, `xlink:type`!
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `office:annotation-end`, `office:event-listeners`, `presentation:date-time`, `presentation:footer`, `presentation:header`, `text:alphabetical-index-mark`, `text:alphabetical-index-mark-end`, `text:alphabetical-index-mark-start`, `text:author-initials`, `text:author-name`, `text:bibliography-mark`, `text:bookmark`, `text:bookmark-end`, `text:bookmark-ref`, `text:bookmark-start`, `text:change`, `text:change-end`, `text:change-start`, `text:chapter`, `text:character-count`, `text:conditional-text`, `text:creation-date`, `text:creation-time`, `text:creator`, `text:database-display`, `text:database-name`, `text:database-next`, `text:database-row-number`, `text:database-row-select`, `text:date`, `text:dde-connection`, `text:description`, `text:drop-down`, `text:editing-cycles`, `text:editing-duration`, `text:execute-macro`, `text:expression`, `text:file-name`, `text:hidden-paragraph`, `text:hidden-text`, `text:image-count`, `text:initial-creator`, `text:keywords`, `text:line-break`, `text:measure`, `text:meta`, `text:meta-field`, `text:modification-date`, `text:modification-time`, `text:note`, `text:note-ref`, `text:object-count`, `text:page-continuation`, `text:page-count`, `text:page-number`, `text:page-variable-get`, `text:page-variable-set`, `text:paragraph-count`, `text:placeholder`, `text:print-date`, `text:print-time`, `text:printed-by`, `text:reference-mark`, `text:reference-mark-end`, `text:reference-mark-start`, `text:reference-ref`, `text:ruby`, `text:s`, `text:script`, `text:sender-city`, `text:sender-company`, `text:sender-country`, `text:sender-email`, `text:sender-fax`, `text:sender-firstname`, `text:sender-initials`, `text:sender-lastname`, `text:sender-phone-private`, `text:sender-phone-work`, `text:sender-position`, `text:sender-postal-code`, `text:sender-state-or-province`, `text:sender-street`, `text:sender-title`, `text:sequence`, `text:sequence-ref`, `text:sheet-name`, `text:soft-page-break`, `text:span`, `text:subject`, `text:tab`, `text:table-count`, `text:table-formula`, `text:template-name`, `text:text-input`, `text:time`, `text:title`, `text:toc-mark`, `text:toc-mark-end`, `text:toc-mark-start`, `text:user-defined`, `text:user-field-get`, `text:user-field-input`, `text:user-index-mark`, `text:user-index-mark-end`, `text:user-index-mark-start`, `text:variable-get`, `text:variable-input`, `text:variable-set`, `text:word-count`
- Parents: `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:alphabetical-index

- Specification: §8.8
- Attributes: `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `text:alphabetical-index-source`, `text:index-body`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:alphabetical-index-auto-mark-file

- Specification: §8.8.3
- Attributes: `xlink:href`!, `xlink:type`!
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### text:alphabetical-index-entry-template

- Specification: §8.8.4
- Attributes: `text:outline-level`!, `text:style-name`!
- Children: `text:index-entry-chapter`, `text:index-entry-page-number`, `text:index-entry-span`, `text:index-entry-tab-stop`, `text:index-entry-text`
- Parents: `text:alphabetical-index-source`

### text:alphabetical-index-mark

- Specification: §8.1.10
- Attributes: `text:key1`, `text:key1-phonetic`, `text:key2`, `text:key2-phonetic`, `text:main-entry`, `text:string-value`!, `text:string-value-phonetic`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:alphabetical-index-mark-end

- Specification: §8.1.9
- Attributes: `text:id`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:alphabetical-index-mark-start

- Specification: §8.1.8
- Attributes: `text:id`!, `text:key1`, `text:key1-phonetic`, `text:key2`, `text:key2-phonetic`, `text:main-entry`, `text:string-value-phonetic`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:alphabetical-index-source

- Specification: §8.8.2
- Attributes: `fo:country`, `fo:language`, `fo:script`, `style:rfc-language-tag`, `text:alphabetical-separators`, `text:capitalize-entries`, `text:combine-entries`, `text:combine-entries-with-dash`, `text:combine-entries-with-pp`, `text:comma-separated`, `text:ignore-case`, `text:index-scope`, `text:main-entry-style-name`, `text:relative-tab-stop-position`, `text:sort-algorithm`, `text:use-keys-as-entries`
- Children: `text:alphabetical-index-entry-template`, `text:index-title-template`
- Parents: `text:alphabetical-index`

### text:author-initials

- Specification: §7.3.7.2
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:author-name

- Specification: §7.3.7.1
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:bibliography

- Specification: §8.9
- Attributes: `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `text:bibliography-source`, `text:index-body`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:bibliography-configuration

- Specification: §16.31.6
- Attributes: `fo:country`, `fo:language`, `fo:script`, `style:rfc-language-tag`, `text:numbered-entries`, `text:prefix`, `text:sort-algorithm`, `text:sort-by-position`, `text:suffix`
- Children: `text:sort-key`
- Parents: `office:styles`

### text:bibliography-entry-template

- Specification: §8.9.3
- Attributes: `text:bibliography-type`!, `text:style-name`!
- Children: `text:index-entry-bibliography`, `text:index-entry-span`, `text:index-entry-tab-stop`
- Parents: `text:bibliography-source`

### text:bibliography-mark

- Specification: §8.1.11
- Attributes: `text:address`, `text:annote`, `text:author`, `text:bibliography-type`!, `text:booktitle`, `text:chapter`, `text:custom1`, `text:custom2`, `text:custom3`, `text:custom4`, `text:custom5`, `text:edition`, `text:editor`, `text:howpublished`, `text:identifier`, `text:institution`, `text:isbn`, `text:issn`, `text:journal`, `text:month`, `text:note`, `text:number`, `text:organizations`, `text:pages`, `text:publisher`, `text:report-type`, `text:school`, `text:series`, `text:title`, `text:url`, `text:volume`, `text:year`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:bibliography-source

- Specification: §8.9.2
- Children: `text:bibliography-entry-template`, `text:index-title-template`
- Parents: `text:bibliography`

### text:bookmark

- Specification: §6.2.1.2
- Attributes: `text:name`!, `xml:id`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:bookmark-end

- Specification: §6.2.1.4
- Attributes: `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:bookmark-ref

- Specification: §7.7.6
- Attributes: `text:ref-name`, `text:reference-format`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:bookmark-start

- Specification: §6.2.1.3
- Attributes: `text:name`!, `xhtml:about`, `xhtml:content`, `xhtml:datatype`, `xhtml:property`, `xml:id`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:change

- Specification: §5.5.8.4
- Attributes: `text:change-id`!
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### text:change-end

- Specification: §5.5.8.3
- Attributes: `text:change-id`!
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### text:change-start

- Specification: §5.5.8.2
- Attributes: `text:change-id`!
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### text:changed-region

- Specification: §5.5.3
- Attributes: `text:id`, `xml:id`!
- Children: `text:deletion`, `text:format-change`, `text:insertion`
- Parents: `text:tracked-changes`

### text:chapter

- Specification: §7.3.8
- Attributes: `text:display`!, `text:outline-level`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:character-count

- Specification: §7.5.18.5
- Attributes: `style:num-format`, `style:num-letter-sync`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:conditional-text

- Specification: §7.7.3
- Attributes: `text:condition`!, `text:current-value`, `text:string-value-if-false`!, `text:string-value-if-true`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:creation-date

- Specification: §7.5.3
- Attributes: `style:data-style-name`, `text:date-value`, `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:creation-time

- Specification: §7.5.4
- Attributes: `style:data-style-name`, `text:fixed`, `text:time-value`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:creator

- Specification: §7.5.17
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:database-display

- Specification: §7.6.3
- Attributes: `style:data-style-name`, `text:column-name`!, `text:database-name`, `text:table-name`!, `text:table-type`
- Children: `form:connection-resource`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:database-name

- Specification: §7.6.7
- Attributes: `text:database-name`, `text:table-name`!, `text:table-type`
- Children: `form:connection-resource`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:database-next

- Specification: §7.6.4
- Attributes: `text:condition`, `text:database-name`, `text:table-name`!, `text:table-type`
- Children: `form:connection-resource`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:database-row-number

- Specification: §7.6.6
- Attributes: `style:num-format`, `style:num-letter-sync`, `text:database-name`, `text:table-name`!, `text:table-type`, `text:value`
- Children: `form:connection-resource`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:database-row-select

- Specification: §7.6.5
- Attributes: `text:condition`, `text:database-name`, `text:row-number`, `text:table-name`!, `text:table-type`
- Children: `form:connection-resource`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:date

- Specification: §7.3.2
- Attributes: `style:data-style-name`, `text:date-adjust`, `text:date-value`, `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:dde-connection

- Specification: §7.7.12
- Attributes: `text:connection-name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:dde-connection-decl

- Specification: §14.7.3
- Attributes: `office:automatic-update`, `office:dde-application`!, `office:dde-item`!, `office:dde-topic`!, `office:name`!
- Parents: `text:dde-connection-decls`

### text:dde-connection-decls

- Specification: §14.7.2
- Children: `text:dde-connection-decl`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### text:deletion

- Specification: §5.5.5
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:change-info`, `table:table`, `text:alphabetical-index`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:h`, `text:illustration-index`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:section`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:user-index`
- Parents: `text:changed-region`

### text:description

- Specification: §7.5.5
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:drop-down

- Specification: §7.4.16
- Attributes: `text:name`!
- Children: `text:label`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:editing-cycles

- Specification: §7.5.13
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:editing-duration

- Specification: §7.5.14
- Attributes: `style:data-style-name`, `text:duration`, `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:execute-macro

- Specification: §7.7.10
- Attributes: `text:name`
- Children: `office:event-listeners`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:expression

- Specification: §7.4.14
- Attributes: `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`, `style:data-style-name`, `text:display`, `text:formula`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:file-name

- Specification: §7.3.9
- Attributes: `text:display`, `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:format-change

- Specification: §5.5.6
- Children: `office:change-info`
- Parents: `text:changed-region`

### text:h

- Specification: §5.1.2
- Attributes: `text:class-names`, `text:cond-style-name`, `text:id`, `text:is-list-header`, `text:outline-level`!, `text:restart-numbering`, `text:start-value`, `text:style-name`, `xhtml:about`, `xhtml:content`, `xhtml:datatype`, `xhtml:property`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `office:annotation-end`, `presentation:date-time`, `presentation:footer`, `presentation:header`, `text:a`, `text:alphabetical-index-mark`, `text:alphabetical-index-mark-end`, `text:alphabetical-index-mark-start`, `text:author-initials`, `text:author-name`, `text:bibliography-mark`, `text:bookmark`, `text:bookmark-end`, `text:bookmark-ref`, `text:bookmark-start`, `text:change`, `text:change-end`, `text:change-start`, `text:chapter`, `text:character-count`, `text:conditional-text`, `text:creation-date`, `text:creation-time`, `text:creator`, `text:database-display`, `text:database-name`, `text:database-next`, `text:database-row-number`, `text:database-row-select`, `text:date`, `text:dde-connection`, `text:description`, `text:drop-down`, `text:editing-cycles`, `text:editing-duration`, `text:execute-macro`, `text:expression`, `text:file-name`, `text:hidden-paragraph`, `text:hidden-text`, `text:image-count`, `text:initial-creator`, `text:keywords`, `text:line-break`, `text:measure`, `text:meta`, `text:meta-field`, `text:modification-date`, `text:modification-time`, `text:note`, `text:note-ref`, `text:number`, `text:object-count`, `text:page-continuation`, `text:page-count`, `text:page-number`, `text:page-variable-get`, `text:page-variable-set`, `text:paragraph-count`, `text:placeholder`, `text:print-date`, `text:print-time`, `text:printed-by`, `text:reference-mark`, `text:reference-mark-end`, `text:reference-mark-start`, `text:reference-ref`, `text:ruby`, `text:s`, `text:script`, `text:sender-city`, `text:sender-company`, `text:sender-country`, `text:sender-email`, `text:sender-fax`, `text:sender-firstname`, `text:sender-initials`, `text:sender-lastname`, `text:sender-phone-private`, `text:sender-phone-work`, `text:sender-position`, `text:sender-postal-code`, `text:sender-state-or-province`, `text:sender-street`, `text:sender-title`, `text:sequence`, `text:sequence-ref`, `text:sheet-name`, `text:soft-page-break`, `text:span`, `text:subject`, `text:tab`, `text:table-count`, `text:table-formula`, `text:template-name`, `text:text-input`, `text:time`, `text:title`, `text:toc-mark`, `text:toc-mark-end`, `text:toc-mark-start`, `text:user-defined`, `text:user-field-get`, `text:user-field-input`, `text:user-index-mark`, `text:user-index-mark-end`, `text:user-index-mark-start`, `text:variable-get`, `text:variable-input`, `text:variable-set`, `text:word-count`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:list-header`, `text:list-item`, `text:note-body`, `text:numbered-paragraph`, `text:section`
- Holds text

### text:hidden-paragraph

- Specification: §7.7.11
- Attributes: `text:condition`!, `text:is-hidden`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:hidden-text

- Specification: §7.7.4
- Attributes: `text:condition`!, `text:is-hidden`, `text:string-value`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:illustration-index

- Specification: §8.4
- Attributes: `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `text:illustration-index-source`, `text:index-body`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:illustration-index-entry-template

- Specification: §8.4.3
- Attributes: `text:style-name`!
- Children: `text:index-entry-chapter`, `text:index-entry-link-end`, `text:index-entry-link-start`, `text:index-entry-page-number`, `text:index-entry-span`, `text:index-entry-tab-stop`, `text:index-entry-text`
- Parents: `text:illustration-index-source`

### text:illustration-index-source

- Specification: §8.4.2
- Attributes: `text:caption-sequence-format`, `text:caption-sequence-name`, `text:index-scope`, `text:relative-tab-stop-position`, `text:use-caption`
- Children: `text:illustration-index-entry-template`, `text:index-title-template`
- Parents: `text:illustration-index`

### text:image-count

- Specification: §7.5.18.7
- Attributes: `style:num-format`, `style:num-letter-sync`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:index-body

- Specification: §8.2.2
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `table:table`, `text:alphabetical-index`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:h`, `text:illustration-index`, `text:index-title`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:section`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:user-index`
- Parents: `text:alphabetical-index`, `text:bibliography`, `text:illustration-index`, `text:object-index`, `text:table-index`, `text:table-of-content`, `text:user-index`

### text:index-entry-bibliography

- Specification: §8.13.5
- Attributes: `text:bibliography-data-field`!, `text:style-name`
- Parents: `text:bibliography-entry-template`

### text:index-entry-chapter

- Specification: §8.13.1
- Attributes: `text:display`, `text:outline-level`, `text:style-name`
- Parents: `text:alphabetical-index-entry-template`, `text:illustration-index-entry-template`, `text:object-index-entry-template`, `text:table-index-entry-template`, `text:table-of-content-entry-template`, `text:user-index-entry-template`

### text:index-entry-link-end

- Specification: §8.13.8
- Attributes: `text:style-name`
- Parents: `text:illustration-index-entry-template`, `text:object-index-entry-template`, `text:table-index-entry-template`, `text:table-of-content-entry-template`, `text:user-index-entry-template`

### text:index-entry-link-start

- Specification: §8.13.7
- Attributes: `text:style-name`
- Parents: `text:illustration-index-entry-template`, `text:object-index-entry-template`, `text:table-index-entry-template`, `text:table-of-content-entry-template`, `text:user-index-entry-template`

### text:index-entry-page-number

- Specification: §8.13.3
- Attributes: `text:style-name`
- Parents: `text:alphabetical-index-entry-template`, `text:illustration-index-entry-template`, `text:object-index-entry-template`, `text:table-index-entry-template`, `text:table-of-content-entry-template`, `text:user-index-entry-template`

### text:index-entry-span

- Specification: §8.13.4
- Attributes: `text:style-name`
- Parents: `text:alphabetical-index-entry-template`, `text:bibliography-entry-template`, `text:illustration-index-entry-template`, `text:object-index-entry-template`, `text:table-index-entry-template`, `text:table-of-content-entry-template`, `text:user-index-entry-template`
- Holds text

### text:index-entry-tab-stop

- Specification: §8.13.6
- Attributes: `style:leader-char`, `style:position`, `style:type`, `text:style-name`
- Parents: `text:alphabetical-index-entry-template`, `text:bibliography-entry-template`, `text:illustration-index-entry-template`, `text:object-index-entry-template`, `text:table-index-entry-template`, `text:table-of-content-entry-template`, `text:user-index-entry-template`

### text:index-entry-text

- Specification: §8.13.2
- Attributes: `text:style-name`
- Parents: `text:alphabetical-index-entry-template`, `text:illustration-index-entry-template`, `text:object-index-entry-template`, `text:table-index-entry-template`, `text:table-of-content-entry-template`, `text:user-index-entry-template`

### text:index-source-style

- Specification: §8.11
- Attributes: `text:style-name`!
- Parents: `text:index-source-styles`

### text:index-source-styles

- Specification: §8.10
- Attributes: `text:outline-level`!
- Children: `text:index-source-style`
- Parents: `text:table-of-content-source`, `text:user-index-source`

### text:index-title

- Specification: §8.2.3
- Attributes: `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `table:table`, `text:alphabetical-index`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:h`, `text:illustration-index`, `text:index-title`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:section`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:user-index`
- Parents: `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `text:index-body`, `text:index-title`

### text:index-title-template

- Specification: §8.12
- Attributes: `text:style-name`
- Parents: `text:alphabetical-index-source`, `text:bibliography-source`, `text:illustration-index-source`, `text:object-index-source`, `text:table-index-source`, `text:table-of-content-source`, `text:user-index-source`
- Holds text

### text:initial-creator

- Specification: §7.5.2
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:insertion

- Specification: §5.5.4
- Children: `office:change-info`
- Parents: `text:changed-region`

### text:keywords

- Specification: §7.5.12
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:label

- Specification: §7.4.17
- Attributes: `text:current-selected`, `text:value`
- Parents: `text:drop-down`

### text:line-break

- Specification: §6.1.5
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:linenumbering-configuration

- Specification: §16.31.1
- Attributes: `style:num-format`, `style:num-letter-sync`, `text:count-empty-lines`, `text:count-in-text-boxes`, `text:increment`, `text:number-lines`, `text:number-position`, `text:offset`, `text:restart-on-page`, `text:style-name`
- Children: `text:linenumbering-separator`
- Parents: `office:styles`

### text:linenumbering-separator

- Specification: §16.31.2
- Attributes: `text:increment`
- Parents: `text:linenumbering-configuration`
- Holds text

### text:list

- Specification: §5.3.1
- Attributes: `text:continue-list`, `text:continue-numbering`, `text:style-name`, `xml:id`
- Children: `text:list-header`, `text:list-item`
- Parents: `draw:caption`, `draw:circle`, `draw:connector`, `draw:custom-shape`, `draw:ellipse`, `draw:image`, `draw:line`, `draw:measure`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `draw:text-box`, `office:annotation`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:list-header`, `text:list-item`, `text:note-body`, `text:section`

### text:list-header

- Specification: §5.3.3
- Attributes: `xml:id`
- Children: `text:h`, `text:list`, `text:number`, `text:p`, `text:soft-page-break`
- Parents: `text:list`

### text:list-item

- Specification: §5.3.4
- Attributes: `text:start-value`, `text:style-override`, `xml:id`
- Children: `text:h`, `text:list`, `text:number`, `text:p`, `text:soft-page-break`
- Parents: `text:list`

### text:list-level-style-bullet

- Specification: §16.33
- Attributes: `style:num-prefix`, `style:num-suffix`, `text:bullet-char`!, `text:bullet-relative-size`, `text:level`!, `text:style-name`
- Children: `style:list-level-properties`, `style:text-properties`
- Parents: `text:list-style`

### text:list-level-style-image

- Specification: §16.35
- Attributes: `text:level`!, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`
- Children: `office:binary-data`, `style:list-level-properties`
- Parents: `text:list-style`

### text:list-level-style-number

- Specification: §16.34
- Attributes: `style:num-format`, `style:num-letter-sync`, `style:num-prefix`, `style:num-suffix`, `text:display-levels`, `text:level`!, `text:start-value`, `text:style-name`
- Children: `style:list-level-properties`, `style:text-properties`
- Parents: `text:list-style`

### text:list-style

- Specification: §16.32
- Attributes: `style:display-name`, `style:name`!, `text:consecutive-numbering`
- Children: `text:list-level-style-bullet`, `text:list-level-style-image`, `text:list-level-style-number`
- Parents: `office:automatic-styles`, `office:styles`, `style:graphic-properties`

### text:measure

- Specification: §7.7.13
- Attributes: `text:kind`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:meta

- Specification: §6.1.9
- Attributes: `xhtml:about`, `xhtml:content`, `xhtml:datatype`, `xhtml:property`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `office:annotation-end`, `presentation:date-time`, `presentation:footer`, `presentation:header`, `text:a`, `text:alphabetical-index-mark`, `text:alphabetical-index-mark-end`, `text:alphabetical-index-mark-start`, `text:author-initials`, `text:author-name`, `text:bibliography-mark`, `text:bookmark`, `text:bookmark-end`, `text:bookmark-ref`, `text:bookmark-start`, `text:change`, `text:change-end`, `text:change-start`, `text:chapter`, `text:character-count`, `text:conditional-text`, `text:creation-date`, `text:creation-time`, `text:creator`, `text:database-display`, `text:database-name`, `text:database-next`, `text:database-row-number`, `text:database-row-select`, `text:date`, `text:dde-connection`, `text:description`, `text:drop-down`, `text:editing-cycles`, `text:editing-duration`, `text:execute-macro`, `text:expression`, `text:file-name`, `text:hidden-paragraph`, `text:hidden-text`, `text:image-count`, `text:initial-creator`, `text:keywords`, `text:line-break`, `text:measure`, `text:meta`, `text:meta-field`, `text:modification-date`, `text:modification-time`, `text:note`, `text:note-ref`, `text:object-count`, `text:page-continuation`, `text:page-count`, `text:page-number`, `text:page-variable-get`, `text:page-variable-set`, `text:paragraph-count`, `text:placeholder`, `text:print-date`, `text:print-time`, `text:printed-by`, `text:reference-mark`, `text:reference-mark-end`, `text:reference-mark-start`, `text:reference-ref`, `text:ruby`, `text:s`, `text:script`, `text:sender-city`, `text:sender-company`, `text:sender-country`, `text:sender-email`, `text:sender-fax`, `text:sender-firstname`, `text:sender-initials`, `text:sender-lastname`, `text:sender-phone-private`, `text:sender-phone-work`, `text:sender-position`, `text:sender-postal-code`, `text:sender-state-or-province`, `text:sender-street`, `text:sender-title`, `text:sequence`, `text:sequence-ref`, `text:sheet-name`, `text:soft-page-break`, `text:span`, `text:subject`, `text:tab`, `text:table-count`, `text:table-formula`, `text:template-name`, `text:text-input`, `text:time`, `text:title`, `text:toc-mark`, `text:toc-mark-end`, `text:toc-mark-start`, `text:user-defined`, `text:user-field-get`, `text:user-field-input`, `text:user-index-mark`, `text:user-index-mark-end`, `text:user-index-mark-start`, `text:variable-get`, `text:variable-input`, `text:variable-set`, `text:word-count`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:meta-field

- Specification: §7.5.19
- Attributes: `style:data-style-name`, `xml:id`!
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `office:annotation-end`, `presentation:date-time`, `presentation:footer`, `presentation:header`, `text:a`, `text:alphabetical-index-mark`, `text:alphabetical-index-mark-end`, `text:alphabetical-index-mark-start`, `text:author-initials`, `text:author-name`, `text:bibliography-mark`, `text:bookmark`, `text:bookmark-end`, `text:bookmark-ref`, `text:bookmark-start`, `text:change`, `text:change-end`, `text:change-start`, `text:chapter`, `text:character-count`, `text:conditional-text`, `text:creation-date`, `text:creation-time`, `text:creator`, `text:database-display`, `text:database-name`, `text:database-next`, `text:database-row-number`, `text:database-row-select`, `text:date`, `text:dde-connection`, `text:description`, `text:drop-down`, `text:editing-cycles`, `text:editing-duration`, `text:execute-macro`, `text:expression`, `text:file-name`, `text:hidden-paragraph`, `text:hidden-text`, `text:image-count`, `text:initial-creator`, `text:keywords`, `text:line-break`, `text:measure`, `text:meta`, `text:meta-field`, `text:modification-date`, `text:modification-time`, `text:note`, `text:note-ref`, `text:object-count`, `text:page-continuation`, `text:page-count`, `text:page-number`, `text:page-variable-get`, `text:page-variable-set`, `text:paragraph-count`, `text:placeholder`, `text:print-date`, `text:print-time`, `text:printed-by`, `text:reference-mark`, `text:reference-mark-end`, `text:reference-mark-start`, `text:reference-ref`, `text:ruby`, `text:s`, `text:script`, `text:sender-city`, `text:sender-company`, `text:sender-country`, `text:sender-email`, `text:sender-fax`, `text:sender-firstname`, `text:sender-initials`, `text:sender-lastname`, `text:sender-phone-private`, `text:sender-phone-work`, `text:sender-position`, `text:sender-postal-code`, `text:sender-state-or-province`, `text:sender-street`, `text:sender-title`, `text:sequence`, `text:sequence-ref`, `text:sheet-name`, `text:soft-page-break`, `text:span`, `text:subject`, `text:tab`, `text:table-count`, `text:table-formula`, `text:template-name`, `text:text-input`, `text:time`, `text:title`, `text:toc-mark`, `text:toc-mark-end`, `text:toc-mark-start`, `text:user-defined`, `text:user-field-get`, `text:user-field-input`, `text:user-index-mark`, `text:user-index-mark-end`, `text:user-index-mark-start`, `text:variable-get`, `text:variable-input`, `text:variable-set`, `text:word-count`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:modification-date

- Specification: §7.5.16
- Attributes: `style:data-style-name`, `text:date-value`, `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:modification-time

- Specification: §7.5.15
- Attributes: `style:data-style-name`, `text:fixed`, `text:time-value`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:note

- Specification: §6.3.2
- Attributes: `text:id`, `text:note-class`!
- Children: `text:note-body`, `text:note-citation`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:note-body

- Specification: §6.3.4
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `table:table`, `text:alphabetical-index`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:h`, `text:illustration-index`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:section`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:user-index`
- Parents: `text:note`

### text:note-citation

- Specification: §6.3.3
- Attributes: `text:label`
- Parents: `text:note`
- Holds text

### text:note-continuation-notice-backward

- Specification: §16.31.5
- Parents: `text:notes-configuration`
- Holds text

### text:note-continuation-notice-forward

- Specification: §16.31.4
- Parents: `text:notes-configuration`
- Holds text

### text:note-ref

- Specification: §7.7.7
- Attributes: `text:note-class`!, `text:ref-name`, `text:reference-format`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:notes-configuration

- Specification: §16.31.3
- Attributes: `style:num-format`, `style:num-letter-sync`, `style:num-prefix`, `style:num-suffix`, `text:citation-body-style-name`, `text:citation-style-name`, `text:default-style-name`, `text:footnotes-position`, `text:master-page-name`, `text:note-class`!, `text:start-numbering-at`, `text:start-value`
- Children: `text:note-continuation-notice-backward`, `text:note-continuation-notice-forward`
- Parents: `office:styles`, `style:section-properties`

### text:number

- Specification: §6.1.10
- Parents: `text:h`, `text:list-header`, `text:list-item`, `text:numbered-paragraph`
- Holds text

### text:numbered-paragraph

- Attributes: `text:continue-numbering`, `text:level`, `text:list-id`!, `text:start-value`, `text:style-name`, `xml:id`
- Children: `text:h`, `text:number`, `text:p`
- Parents: `draw:text-box`, `office:text`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:object-count

- Specification: §7.5.18.8
- Attributes: `style:num-format`, `style:num-letter-sync`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:object-index

- Specification: §8.6
- Attributes: `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `text:index-body`, `text:object-index-source`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:object-index-entry-template

- Specification: §8.6.3
- Attributes: `text:style-name`!
- Children: `text:index-entry-chapter`, `text:index-entry-link-end`, `text:index-entry-link-start`, `text:index-entry-page-number`, `text:index-entry-span`, `text:index-entry-tab-stop`, `text:index-entry-text`
- Parents: `text:object-index-source`

### text:object-index-source

- Specification: §8.6.2
- Attributes: `text:index-scope`, `text:relative-tab-stop-position`, `text:use-chart-objects`, `text:use-draw-objects`, `text:use-math-objects`, `text:use-other-objects`, `text:use-spreadsheet-objects`
- Children: `text:index-title-template`, `text:object-index-entry-template`
- Parents: `text:object-index`

### text:outline-level-style

- Specification: §16.37
- Attributes: `style:num-format`, `style:num-letter-sync`, `style:num-prefix`, `style:num-suffix`, `text:display-levels`, `text:level`!, `text:start-value`, `text:style-name`
- Children: `style:list-level-properties`, `style:text-properties`
- Parents: `text:outline-style`

### text:outline-style

- Specification: §16.36
- Attributes: `style:name`!
- Children: `text:outline-level-style`
- Parents: `office:styles`

### text:p

- Specification: §5.1.3
- Attributes: `text:class-names`, `text:cond-style-name`, `text:id`, `text:style-name`, `xhtml:about`, `xhtml:content`, `xhtml:datatype`, `xhtml:property`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `office:annotation-end`, `presentation:date-time`, `presentation:footer`, `presentation:header`, `text:a`, `text:alphabetical-index-mark`, `text:alphabetical-index-mark-end`, `text:alphabetical-index-mark-start`, `text:author-initials`, `text:author-name`, `text:bibliography-mark`, `text:bookmark`, `text:bookmark-end`, `text:bookmark-ref`, `text:bookmark-start`, `text:change`, `text:change-end`, `text:change-start`, `text:chapter`, `text:character-count`, `text:conditional-text`, `text:creation-date`, `text:creation-time`, `text:creator`, `text:database-display`, `text:database-name`, `text:database-next`, `text:database-row-number`, `text:database-row-select`, `text:date`, `text:dde-connection`, `text:description`, `text:drop-down`, `text:editing-cycles`, `text:editing-duration`, `text:execute-macro`, `text:expression`, `text:file-name`, `text:hidden-paragraph`, `text:hidden-text`, `text:image-count`, `text:initial-creator`, `text:keywords`, `text:line-break`, `text:measure`, `text:meta`, `text:meta-field`, `text:modification-date`, `text:modification-time`, `text:note`, `text:note-ref`, `text:object-count`, `text:page-continuation`, `text:page-count`, `text:page-number`, `text:page-variable-get`, `text:page-variable-set`, `text:paragraph-count`, `text:placeholder`, `text:print-date`, `text:print-time`, `text:printed-by`, `text:reference-mark`, `text:reference-mark-end`, `text:reference-mark-start`, `text:reference-ref`, `text:ruby`, `text:s`, `text:script`, `text:sender-city`, `text:sender-company`, `text:sender-country`, `text:sender-email`, `text:sender-fax`, `text:sender-firstname`, `text:sender-initials`, `text:sender-lastname`, `text:sender-phone-private`, `text:sender-phone-work`, `text:sender-position`, `text:sender-postal-code`, `text:sender-state-or-province`, `text:sender-street`, `text:sender-title`, `text:sequence`, `text:sequence-ref`, `text:sheet-name`, `text:soft-page-break`, `text:span`, `text:subject`, `text:tab`, `text:table-count`, `text:table-formula`, `text:template-name`, `text:text-input`, `text:time`, `text:title`, `text:toc-mark`, `text:toc-mark-end`, `text:toc-mark-start`, `text:user-defined`, `text:user-field-get`, `text:user-field-input`, `text:user-index-mark`, `text:user-index-mark-end`, `text:user-index-mark-start`, `text:variable-get`, `text:variable-input`, `text:variable-set`, `text:word-count`
- Parents: `chart:data-label`, `chart:equation`, `chart:footer`, `chart:label-separator`, `chart:legend`, `chart:subtitle`, `chart:title`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:custom-shape`, `draw:ellipse`, `draw:image`, `draw:line`, `draw:measure`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `draw:text-box`, `form:textarea`, `office:annotation`, `office:change-info`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `style:region-center`, `style:region-left`, `style:region-right`, `table:change-track-table-cell`, `table:covered-table-cell`, `table:error-message`, `table:help-message`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:list-header`, `text:list-item`, `text:note-body`, `text:numbered-paragraph`, `text:section`
- Holds text

### text:page

- Specification: §5.2.2
- Attributes: `text:master-page-name`!
- Parents: `text:page-sequence`

### text:page-continuation

- Specification: §7.3.5
- Attributes: `text:select-page`!, `text:string-value`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:page-count

- Specification: §7.5.18.2
- Attributes: `style:num-format`, `style:num-letter-sync`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:page-number

- Specification: §7.3.4
- Attributes: `style:num-format`, `style:num-letter-sync`, `text:fixed`, `text:page-adjust`, `text:select-page`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:page-sequence

- Specification: §5.2
- Children: `text:page`
- Parents: `office:text`

### text:page-variable-get

- Specification: §7.7.1.3
- Attributes: `style:num-format`, `style:num-letter-sync`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:page-variable-set

- Specification: §7.7.1.2
- Attributes: `text:active`, `text:page-adjust`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:paragraph-count

- Specification: §7.5.18.3
- Attributes: `style:num-format`, `style:num-letter-sync`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:placeholder

- Specification: §7.7.2
- Attributes: `text:description`, `text:placeholder-type`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:print-date

- Specification: §7.5.8
- Attributes: `style:data-style-name`, `text:date-value`, `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:print-time

- Specification: §7.5.7
- Attributes: `style:data-style-name`, `text:fixed`, `text:time-value`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:printed-by

- Specification: §7.5.9
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:reference-mark

- Specification: §6.2.2.2
- Attributes: `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:reference-mark-end

- Specification: §6.2.2.4
- Attributes: `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:reference-mark-start

- Specification: §6.2.2.3
- Attributes: `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:reference-ref

- Specification: §7.7.5
- Attributes: `text:ref-name`, `text:reference-format`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:ruby

- Specification: §6.4
- Attributes: `text:style-name`
- Children: `text:ruby-base`, `text:ruby-text`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:ruby-base

- Specification: §6.4.2
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `office:annotation-end`, `presentation:date-time`, `presentation:footer`, `presentation:header`, `text:a`, `text:alphabetical-index-mark`, `text:alphabetical-index-mark-end`, `text:alphabetical-index-mark-start`, `text:author-initials`, `text:author-name`, `text:bibliography-mark`, `text:bookmark`, `text:bookmark-end`, `text:bookmark-ref`, `text:bookmark-start`, `text:change`, `text:change-end`, `text:change-start`, `text:chapter`, `text:character-count`, `text:conditional-text`, `text:creation-date`, `text:creation-time`, `text:creator`, `text:database-display`, `text:database-name`, `text:database-next`, `text:database-row-number`, `text:database-row-select`, `text:date`, `text:dde-connection`, `text:description`, `text:drop-down`, `text:editing-cycles`, `text:editing-duration`, `text:execute-macro`, `text:expression`, `text:file-name`, `text:hidden-paragraph`, `text:hidden-text`, `text:image-count`, `text:initial-creator`, `text:keywords`, `text:line-break`, `text:measure`, `text:meta`, `text:meta-field`, `text:modification-date`, `text:modification-time`, `text:note`, `text:note-ref`, `text:object-count`, `text:page-continuation`, `text:page-count`, `text:page-number`, `text:page-variable-get`, `text:page-variable-set`, `text:paragraph-count`, `text:placeholder`, `text:print-date`, `text:print-time`, `text:printed-by`, `text:reference-mark`, `text:reference-mark-end`, `text:reference-mark-start`, `text:reference-ref`, `text:ruby`, `text:s`, `text:script`, `text:sender-city`, `text:sender-company`, `text:sender-country`, `text:sender-email`, `text:sender-fax`, `text:sender-firstname`, `text:sender-initials`, `text:sender-lastname`, `text:sender-phone-private`, `text:sender-phone-work`, `text:sender-position`, `text:sender-postal-code`, `text:sender-state-or-province`, `text:sender-street`, `text:sender-title`, `text:sequence`, `text:sequence-ref`, `text:sheet-name`, `text:soft-page-break`, `text:span`, `text:subject`, `text:tab`, `text:table-count`, `text:table-formula`, `text:template-name`, `text:text-input`, `text:time`, `text:title`, `text:toc-mark`, `text:toc-mark-end`, `text:toc-mark-start`, `text:user-defined`, `text:user-field-get`, `text:user-field-input`, `text:user-index-mark`, `text:user-index-mark-end`, `text:user-index-mark-start`, `text:variable-get`, `text:variable-input`, `text:variable-set`, `text:word-count`
- Parents: `text:ruby`
- Holds text

### text:ruby-text

- Specification: §6.4.3
- Attributes: `text:style-name`
- Parents: `text:ruby`
- Holds text

### text:s

- Specification: §6.1.3
- Attributes: `text:c`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:script

- Specification: §7.7.9
- Attributes: `script:language`, `xlink:href`, `xlink:type`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:section

- Specification: §5.4
- Attributes: `text:condition`, `text:display`, `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:dde-source`, `table:table`, `text:alphabetical-index`, `text:bibliography`, `text:change`, `text:change-end`, `text:change-start`, `text:h`, `text:illustration-index`, `text:list`, `text:numbered-paragraph`, `text:object-index`, `text:p`, `text:section`, `text:section-source`, `text:soft-page-break`, `text:table-index`, `text:table-of-content`, `text:user-index`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:section-source

- Specification: §5.4.2
- Attributes: `text:filter-name`, `text:section-name`, `xlink:href`, `xlink:show`, `xlink:type`
- Parents: `text:section`

### text:sender-city

- Specification: §7.3.6.13
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-company

- Specification: §7.3.6.10
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-country

- Specification: §7.3.6.15
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-email

- Specification: §7.3.6.7
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-fax

- Specification: §7.3.6.9
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-firstname

- Specification: §7.3.6.2
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-initials

- Specification: §7.3.6.4
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-lastname

- Specification: §7.3.6.3
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-phone-private

- Specification: §7.3.6.8
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-phone-work

- Specification: §7.3.6.11
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-position

- Specification: §7.3.6.6
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-postal-code

- Specification: §7.3.6.14
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-state-or-province

- Specification: §7.3.6.16
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-street

- Specification: §7.3.6.12
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sender-title

- Specification: §7.3.6.5
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sequence

- Specification: §7.4.13
- Attributes: `style:num-format`, `style:num-letter-sync`, `text:formula`, `text:name`!, `text:ref-name`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sequence-decl

- Specification: §7.4.12
- Attributes: `text:display-outline-level`!, `text:name`!, `text:separation-character`
- Parents: `text:sequence-decls`

### text:sequence-decls

- Specification: §7.4.11
- Children: `text:sequence-decl`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### text:sequence-ref

- Specification: §7.7.8
- Attributes: `text:ref-name`, `text:reference-format`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:sheet-name

- Specification: §7.3.11
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:soft-page-break

- Specification: §5.6
- Parents: `draw:text-box`, `office:text`, `table:covered-table-cell`, `table:table`, `table:table-cell`, `table:table-header-rows`, `table:table-row-group`, `table:table-rows`, `text:a`, `text:deletion`, `text:h`, `text:index-body`, `text:index-title`, `text:list-header`, `text:list-item`, `text:meta`, `text:meta-field`, `text:note-body`, `text:p`, `text:ruby-base`, `text:section`, `text:span`

### text:sort-key

- Specification: §16.31.7
- Attributes: `text:key`!, `text:sort-ascending`
- Parents: `text:bibliography-configuration`

### text:span

- Specification: §6.1.7
- Attributes: `text:class-names`, `text:style-name`
- Children: `dr3d:scene`, `draw:a`, `draw:caption`, `draw:circle`, `draw:connector`, `draw:control`, `draw:custom-shape`, `draw:ellipse`, `draw:frame`, `draw:g`, `draw:line`, `draw:measure`, `draw:page-thumbnail`, `draw:path`, `draw:polygon`, `draw:polyline`, `draw:rect`, `draw:regular-polygon`, `office:annotation`, `office:annotation-end`, `presentation:date-time`, `presentation:footer`, `presentation:header`, `text:a`, `text:alphabetical-index-mark`, `text:alphabetical-index-mark-end`, `text:alphabetical-index-mark-start`, `text:author-initials`, `text:author-name`, `text:bibliography-mark`, `text:bookmark`, `text:bookmark-end`, `text:bookmark-ref`, `text:bookmark-start`, `text:change`, `text:change-end`, `text:change-start`, `text:chapter`, `text:character-count`, `text:conditional-text`, `text:creation-date`, `text:creation-time`, `text:creator`, `text:database-display`, `text:database-name`, `text:database-next`, `text:database-row-number`, `text:database-row-select`, `text:date`, `text:dde-connection`, `text:description`, `text:drop-down`, `text:editing-cycles`, `text:editing-duration`, `text:execute-macro`, `text:expression`, `text:file-name`, `text:hidden-paragraph`, `text:hidden-text`, `text:image-count`, `text:initial-creator`, `text:keywords`, `text:line-break`, `text:measure`, `text:meta`, `text:meta-field`, `text:modification-date`, `text:modification-time`, `text:note`, `text:note-ref`, `text:object-count`, `text:page-continuation`, `text:page-count`, `text:page-number`, `text:page-variable-get`, `text:page-variable-set`, `text:paragraph-count`, `text:placeholder`, `text:print-date`, `text:print-time`, `text:printed-by`, `text:reference-mark`, `text:reference-mark-end`, `text:reference-mark-start`, `text:reference-ref`, `text:ruby`, `text:s`, `text:script`, `text:sender-city`, `text:sender-company`, `text:sender-country`, `text:sender-email`, `text:sender-fax`, `text:sender-firstname`, `text:sender-initials`, `text:sender-lastname`, `text:sender-phone-private`, `text:sender-phone-work`, `text:sender-position`, `text:sender-postal-code`, `text:sender-state-or-province`, `text:sender-street`, `text:sender-title`, `text:sequence`, `text:sequence-ref`, `text:sheet-name`, `text:soft-page-break`, `text:span`, `text:subject`, `text:tab`, `text:table-count`, `text:table-formula`, `text:template-name`, `text:text-input`, `text:time`, `text:title`, `text:toc-mark`, `text:toc-mark-end`, `text:toc-mark-start`, `text:user-defined`, `text:user-field-get`, `text:user-field-input`, `text:user-index-mark`, `text:user-index-mark-end`, `text:user-index-mark-start`, `text:variable-get`, `text:variable-input`, `text:variable-set`, `text:word-count`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:subject

- Specification: §7.5.11
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:tab

- Specification: §6.1.4
- Attributes: `text:tab-ref`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:table-count

- Specification: §7.5.18.6
- Attributes: `style:num-format`, `style:num-letter-sync`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:table-formula

- Attributes: `style:data-style-name`, `text:display`, `text:formula`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:table-index

- Specification: §8.5
- Attributes: `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `text:index-body`, `text:table-index-source`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:table-index-entry-template

- Specification: §8.5.3
- Attributes: `text:style-name`!
- Children: `text:index-entry-chapter`, `text:index-entry-link-end`, `text:index-entry-link-start`, `text:index-entry-page-number`, `text:index-entry-span`, `text:index-entry-tab-stop`, `text:index-entry-text`
- Parents: `text:table-index-source`

### text:table-index-source

- Specification: §8.5.2
- Attributes: `text:caption-sequence-format`, `text:caption-sequence-name`, `text:index-scope`, `text:relative-tab-stop-position`, `text:use-caption`
- Children: `text:index-title-template`, `text:table-index-entry-template`
- Parents: `text:table-index`

### text:table-of-content

- Specification: §8.3
- Attributes: `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `text:index-body`, `text:table-of-content-source`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:table-of-content-entry-template

- Specification: §8.3.3
- Attributes: `text:outline-level`!, `text:style-name`!
- Children: `text:index-entry-chapter`, `text:index-entry-link-end`, `text:index-entry-link-start`, `text:index-entry-page-number`, `text:index-entry-span`, `text:index-entry-tab-stop`, `text:index-entry-text`
- Parents: `text:table-of-content-source`

### text:table-of-content-source

- Specification: §8.3.2
- Attributes: `text:index-scope`, `text:outline-level`, `text:relative-tab-stop-position`, `text:use-index-marks`, `text:use-index-source-styles`, `text:use-outline-level`
- Children: `text:index-source-styles`, `text:index-title-template`, `text:table-of-content-entry-template`
- Parents: `text:table-of-content`

### text:template-name

- Specification: §7.3.10
- Attributes: `text:display`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:text-input

- Specification: §7.4.15
- Attributes: `text:description`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:time

- Specification: §7.3.3
- Attributes: `style:data-style-name`, `text:fixed`, `text:time-adjust`, `text:time-value`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:title

- Specification: §7.5.10
- Attributes: `text:fixed`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:toc-mark

- Specification: §8.1.4
- Attributes: `text:outline-level`, `text:string-value`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:toc-mark-end

- Specification: §8.1.3
- Attributes: `text:id`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:toc-mark-start

- Specification: §8.1.2
- Attributes: `text:id`!, `text:outline-level`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:tracked-changes

- Specification: §5.5.2
- Attributes: `text:track-changes`
- Children: `text:changed-region`
- Parents: `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### text:user-defined

- Specification: §7.5.6
- Attributes: `office:boolean-value`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `style:data-style-name`, `text:fixed`, `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:user-field-decl

- Specification: §7.4.8
- Attributes: `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`, `text:formula`, `text:name`!
- Parents: `text:user-field-decls`

### text:user-field-decls

- Specification: §7.4.7
- Children: `text:user-field-decl`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### text:user-field-get

- Specification: §7.4.9
- Attributes: `style:data-style-name`, `text:display`, `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:user-field-input

- Specification: §7.4.10
- Attributes: `style:data-style-name`, `text:description`, `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:user-index

- Specification: §8.7
- Attributes: `text:name`!, `text:protected`, `text:protection-key`, `text:protection-key-digest-algorithm`, `text:style-name`, `xml:id`
- Children: `text:index-body`, `text:user-index-source`
- Parents: `draw:text-box`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`, `table:covered-table-cell`, `table:table-cell`, `text:deletion`, `text:index-body`, `text:index-title`, `text:note-body`, `text:section`

### text:user-index-entry-template

- Specification: §8.7.3
- Attributes: `text:outline-level`!, `text:style-name`!
- Children: `text:index-entry-chapter`, `text:index-entry-link-end`, `text:index-entry-link-start`, `text:index-entry-page-number`, `text:index-entry-span`, `text:index-entry-tab-stop`, `text:index-entry-text`
- Parents: `text:user-index-source`

### text:user-index-mark

- Specification: §8.1.7
- Attributes: `text:index-name`!, `text:outline-level`, `text:string-value`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:user-index-mark-end

- Specification: §8.1.6
- Attributes: `text:id`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:user-index-mark-start

- Specification: §8.1.5
- Attributes: `text:id`!, `text:index-name`!, `text:outline-level`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`

### text:user-index-source

- Specification: §8.7.2
- Attributes: `text:copy-outline-levels`, `text:index-name`!, `text:index-scope`, `text:relative-tab-stop-position`, `text:use-floating-frames`, `text:use-graphics`, `text:use-index-marks`, `text:use-index-source-styles`, `text:use-objects`, `text:use-tables`
- Children: `text:index-source-styles`, `text:index-title-template`, `text:user-index-entry-template`
- Parents: `text:user-index`

### text:variable-decl

- Specification: §7.4.3
- Attributes: `office:value-type`!, `text:name`!
- Parents: `text:variable-decls`

### text:variable-decls

- Specification: §7.4.2
- Children: `text:variable-decl`
- Parents: `office:chart`, `office:drawing`, `office:presentation`, `office:spreadsheet`, `office:text`, `style:footer`, `style:footer-first`, `style:footer-left`, `style:header`, `style:header-first`, `style:header-left`

### text:variable-get

- Specification: §7.4.5
- Attributes: `style:data-style-name`, `text:display`, `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:variable-input

- Specification: §7.4.6
- Attributes: `office:value-type`!, `style:data-style-name`, `text:description`, `text:display`, `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:variable-set

- Specification: §7.4.4
- Attributes: `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`, `style:data-style-name`, `text:display`, `text:formula`, `text:name`!
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

### text:word-count

- Specification: §7.5.18.4
- Attributes: `style:num-format`, `style:num-letter-sync`
- Parents: `text:a`, `text:h`, `text:meta`, `text:meta-field`, `text:p`, `text:ruby-base`, `text:span`
- Holds text

`!` marks required attributes.
