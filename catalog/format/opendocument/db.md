# db: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:database:1.0`

50 elements with 122 attributes. Full detail (types and values of the attributes): [db.json](db.json)

### db:application-connection-settings

- Specification: §12.15
- Attributes: `db:append-table-alias-name`, `db:boolean-comparison-mode`, `db:enable-sql92-check`, `db:ignore-driver-privileges`, `db:is-table-name-length-limited`, `db:max-row-count`, `db:suppress-version-columns`, `db:use-catalog`
- Children: `db:data-source-settings`, `db:table-filter`, `db:table-type-filter`
- Parents: `db:data-source`

### db:auto-increment

- Specification: §12.10
- Attributes: `db:additional-column-statement`, `db:row-retrieving-statement`
- Parents: `db:driver-settings`

### db:character-set

- Specification: §12.12
- Attributes: `db:encoding`
- Parents: `db:driver-settings`, `db:table-setting`

### db:column

- Specification: §12.35
- Attributes: `db:default-cell-style-name`, `db:description`, `db:name`!, `db:style-name`, `db:title`, `db:visible`, `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`
- Parents: `db:columns`

### db:column-definition

- Specification: §12.40
- Attributes: `db:data-type`, `db:is-autoincrement`, `db:is-empty-allowed`, `db:is-nullable`, `db:name`!, `db:precision`, `db:scale`, `db:type-name`, `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`
- Parents: `db:column-definitions`

### db:column-definitions

- Specification: §12.39
- Children: `db:column-definition`
- Parents: `db:table-definition`

### db:columns

- Specification: §12.34
- Children: `db:column`
- Parents: `db:query`, `db:table-representation`

### db:component

- Specification: §12.25.5
- Attributes: `db:as-template`, `db:description`, `db:name`!, `db:title`, `xlink:actuate`, `xlink:href`, `xlink:show`, `xlink:type`
- Children: `math:math`, `office:document`
- Parents: `db:component-collection`, `db:forms`, `db:reports`

### db:component-collection

- Specification: §12.25.4
- Attributes: `db:description`, `db:name`!, `db:title`
- Children: `db:component`, `db:component-collection`
- Parents: `db:component-collection`, `db:forms`, `db:reports`

### db:connection-data

- Specification: §12.3
- Children: `db:connection-resource`, `db:database-description`, `db:login`
- Parents: `db:data-source`

### db:connection-resource

- Specification: §12.7
- Attributes: `xlink:actuate`, `xlink:href`!, `xlink:show`, `xlink:type`!
- Parents: `db:connection-data`

### db:data-source

- Specification: §12.2
- Children: `db:application-connection-settings`, `db:connection-data`, `db:driver-settings`
- Parents: `office:database`

### db:data-source-setting

- Specification: §12.23
- Attributes: `db:data-source-setting-is-list`, `db:data-source-setting-name`!, `db:data-source-setting-type`!
- Children: `db:data-source-setting-value`
- Parents: `db:data-source-settings`

### db:data-source-setting-value

- Specification: §12.24
- Parents: `db:data-source-setting`
- Holds text

### db:data-source-settings

- Specification: §12.22
- Children: `db:data-source-setting`
- Parents: `db:application-connection-settings`

### db:database-description

- Specification: §12.4
- Children: `db:file-based-database`, `db:server-database`
- Parents: `db:connection-data`

### db:delimiter

- Specification: §12.11
- Attributes: `db:decimal`, `db:field`, `db:string`, `db:thousand`
- Parents: `db:driver-settings`, `db:table-setting`

### db:driver-settings

- Specification: §12.9
- Attributes: `db:base-dn`, `db:is-first-row-header-line`, `db:parameter-name-substitution`, `db:show-deleted`, `db:system-driver-settings`
- Children: `db:auto-increment`, `db:character-set`, `db:delimiter`, `db:table-settings`
- Parents: `db:data-source`

### db:file-based-database

- Specification: §12.5
- Attributes: `db:extension`, `db:media-type`!, `xlink:href`!, `xlink:type`!
- Parents: `db:database-description`

### db:filter-statement

- Specification: §12.30
- Attributes: `db:apply-command`, `db:command`!
- Parents: `db:query`, `db:table-representation`

### db:forms

- Specification: §12.25.2
- Children: `db:component`, `db:component-collection`
- Parents: `office:database`

### db:index

- Specification: §12.46
- Attributes: `db:catalog-name`, `db:is-clustered`, `db:is-unique`, `db:name`!
- Children: `db:index-columns`
- Parents: `db:indices`

### db:index-column

- Specification: §12.48
- Attributes: `db:is-ascending`, `db:name`!
- Parents: `db:index-columns`

### db:index-columns

- Specification: §12.47
- Children: `db:index-column`
- Parents: `db:index`

### db:indices

- Specification: §12.45
- Children: `db:index`
- Parents: `db:table-definition`

### db:key

- Specification: §12.42
- Attributes: `db:delete-rule`, `db:name`, `db:referenced-table-name`, `db:type`!, `db:update-rule`
- Children: `db:key-columns`
- Parents: `db:keys`

### db:key-column

- Specification: §12.44
- Attributes: `db:name`, `db:related-column-name`
- Parents: `db:key-columns`

### db:key-columns

- Specification: §12.43
- Children: `db:key-column`
- Parents: `db:key`

### db:keys

- Specification: §12.41
- Children: `db:key`
- Parents: `db:table-definition`

### db:login

- Specification: §12.8
- Attributes: `db:is-password-required`, `db:login-timeout`, `db:use-system-user`, `db:user-name`
- Parents: `db:connection-data`

### db:order-statement

- Specification: §12.29
- Attributes: `db:apply-command`, `db:command`!
- Parents: `db:query`, `db:table-representation`

### db:queries

- Specification: §12.26
- Children: `db:query`, `db:query-collection`
- Parents: `office:database`

### db:query

- Specification: §12.28
- Attributes: `db:command`!, `db:default-row-style-name`, `db:description`, `db:escape-processing`, `db:name`!, `db:style-name`, `db:title`
- Children: `db:columns`, `db:filter-statement`, `db:order-statement`, `db:update-table`
- Parents: `db:queries`, `db:query-collection`

### db:query-collection

- Specification: §12.27
- Attributes: `db:description`, `db:name`!, `db:title`
- Children: `db:query`, `db:query-collection`
- Parents: `db:queries`, `db:query-collection`

### db:reports

- Specification: §12.25.3
- Children: `db:component`, `db:component-collection`
- Parents: `office:database`

### db:schema-definition

- Specification: §12.36
- Children: `db:table-definitions`
- Parents: `office:database`

### db:server-database

- Specification: §12.6
- Attributes: `db:database-name`, `db:hostname`, `db:local-socket`, `db:port`, `db:type`!
- Parents: `db:database-description`

### db:table-definition

- Specification: §12.38
- Attributes: `db:catalog-name`, `db:name`!, `db:schema-name`, `db:type`
- Children: `db:column-definitions`, `db:indices`, `db:keys`
- Parents: `db:table-definitions`

### db:table-definitions

- Specification: §12.37
- Children: `db:table-definition`
- Parents: `db:schema-definition`

### db:table-exclude-filter

- Specification: §12.18
- Children: `db:table-filter-pattern`
- Parents: `db:table-filter`

### db:table-filter

- Specification: §12.16
- Children: `db:table-exclude-filter`, `db:table-include-filter`
- Parents: `db:application-connection-settings`

### db:table-filter-pattern

- Specification: §12.19
- Parents: `db:table-exclude-filter`, `db:table-include-filter`
- Holds text

### db:table-include-filter

- Specification: §12.17
- Children: `db:table-filter-pattern`
- Parents: `db:table-filter`

### db:table-representation

- Specification: §12.33
- Attributes: `db:catalog-name`, `db:default-row-style-name`, `db:description`, `db:name`!, `db:schema-name`, `db:style-name`, `db:title`
- Children: `db:columns`, `db:filter-statement`, `db:order-statement`
- Parents: `db:table-representations`

### db:table-representations

- Specification: §12.32
- Children: `db:table-representation`
- Parents: `office:database`

### db:table-setting

- Specification: §12.14
- Attributes: `db:is-first-row-header-line`, `db:show-deleted`
- Children: `db:character-set`, `db:delimiter`
- Parents: `db:table-settings`

### db:table-settings

- Specification: §12.13
- Children: `db:table-setting`
- Parents: `db:driver-settings`

### db:table-type

- Specification: §12.21
- Parents: `db:table-type-filter`
- Holds text

### db:table-type-filter

- Specification: §12.20
- Children: `db:table-type`
- Parents: `db:application-connection-settings`

### db:update-table

- Specification: §12.31
- Attributes: `db:catalog-name`, `db:name`!, `db:schema-name`
- Parents: `db:query`

`!` marks required attributes.
