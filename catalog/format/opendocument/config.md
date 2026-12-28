# config: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:config:1.0`

5 elements with 6 attributes. Full detail (types and values of the attributes): [config.json](config.json)

### config:config-item

- Specification: §3.10.3
- Attributes: `config:name`!, `config:type`!
- Parents: `config:config-item-map-entry`, `config:config-item-set`
- Holds text

### config:config-item-map-entry

- Specification: §3.10.5
- Attributes: `config:name`
- Children: `config:config-item`, `config:config-item-map-indexed`, `config:config-item-map-named`, `config:config-item-set`
- Parents: `config:config-item-map-indexed`, `config:config-item-map-named`

### config:config-item-map-indexed

- Specification: §3.10.4
- Attributes: `config:name`!
- Children: `config:config-item-map-entry`
- Parents: `config:config-item-map-entry`, `config:config-item-set`

### config:config-item-map-named

- Specification: §3.10.6
- Attributes: `config:name`!
- Children: `config:config-item-map-entry`
- Parents: `config:config-item-map-entry`, `config:config-item-set`

### config:config-item-set

- Specification: §3.10.2
- Attributes: `config:name`!
- Children: `config:config-item`, `config:config-item-map-indexed`, `config:config-item-map-named`, `config:config-item-set`
- Parents: `config:config-item-map-entry`, `config:config-item-set`, `office:settings`

`!` marks required attributes.
