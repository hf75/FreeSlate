# meta: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:meta:1.0`

15 elements with 29 attributes. Full detail (types and values of the attributes): [meta.json](meta.json)

### meta:auto-reload

- Specification: §4.3.2.13
- Attributes: `meta:delay`, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`
- Parents: `office:meta`

### meta:creation-date

- Specification: §4.3.2.9
- Parents: `office:meta`
- Holds text

### meta:creator-initials

- Specification: §14.4
- Parents: `office:annotation`
- Holds text

### meta:date-string

- Specification: §14.3
- Parents: `office:annotation`
- Holds text

### meta:document-statistic

- Specification: §4.3.2.18
- Attributes: `meta:cell-count`, `meta:character-count`, `meta:draw-count`, `meta:frame-count`, `meta:image-count`, `meta:non-whitespace-character-count`, `meta:object-count`, `meta:ole-object-count`, `meta:page-count`, `meta:paragraph-count`, `meta:row-count`, `meta:sentence-count`, `meta:syllable-count`, `meta:table-count`, `meta:word-count`
- Parents: `office:meta`

### meta:editing-cycles

- Specification: §4.3.2.16
- Parents: `office:meta`
- Holds text

### meta:editing-duration

- Specification: §4.3.2.17
- Parents: `office:meta`
- Holds text

### meta:generator

- Specification: §4.3.2.1
- Parents: `office:meta`
- Holds text

### meta:hyperlink-behaviour

- Specification: §4.3.2.14
- Attributes: `office:target-frame-name`, `xlink:show`
- Parents: `office:meta`

### meta:initial-creator

- Specification: §4.3.2.6
- Parents: `office:meta`
- Holds text

### meta:keyword

- Specification: §4.3.2.5
- Parents: `office:meta`
- Holds text

### meta:print-date

- Specification: §4.3.2.11
- Parents: `office:meta`
- Holds text

### meta:printed-by

- Specification: §4.3.2.8
- Parents: `office:meta`
- Holds text

### meta:template

- Specification: §4.3.2.12
- Attributes: `meta:date`, `xlink:actuate`, `xlink:href`!, `xlink:title`, `xlink:type`!
- Parents: `office:meta`

### meta:user-defined

- Specification: §4.3.3
- Attributes: `meta:name`!, `meta:value-type`
- Parents: `office:meta`
- Holds text

`!` marks required attributes.
