# form: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:form:1.0`

30 elements with 396 attributes. Full detail (types and values of the attributes): [form.json](form.json)

### form:button

- Specification: §13.5.15
- Attributes: `form:button-type`, `form:control-implementation`, `form:default-button`, `form:delay-for-repeat`, `form:disabled`, `form:focus-on-click`, `form:id`, `form:image-align`, `form:image-data`, `form:image-position`, `form:label`, `form:name`, `form:printable`, `form:repeat`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:toggle`, `form:value`, `form:xforms-submission`, `office:target-frame`, `xforms:bind`, `xlink:href`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:checkbox

- Specification: §13.5.17
- Attributes: `form:control-implementation`, `form:current-state`, `form:data-field`, `form:disabled`, `form:id`, `form:image-align`, `form:image-position`, `form:is-tristate`, `form:label`, `form:linked-cell`, `form:name`, `form:printable`, `form:state`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `form:visual-effect`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:column`, `form:form`

### form:column

- Specification: §13.5.23
- Attributes: `form:control-implementation`, `form:label`, `form:name`, `form:text-style-name`
- Children: `form:checkbox`, `form:combobox`, `form:date`, `form:formatted-text`, `form:listbox`, `form:number`, `form:text`, `form:textarea`, `form:time`
- Parents: `form:grid`

### form:combobox

- Specification: §13.5.11
- Attributes: `form:auto-complete`, `form:control-implementation`, `form:convert-empty-to-null`, `form:current-value`, `form:data-field`, `form:disabled`, `form:dropdown`, `form:id`, `form:linked-cell`, `form:list-source`, `form:list-source-type`, `form:max-length`, `form:name`, `form:printable`, `form:readonly`, `form:size`, `form:source-cell-range`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:item`, `form:properties`, `office:event-listeners`
- Parents: `form:column`, `form:form`

### form:connection-resource

- Specification: §7.6.2
- Attributes: `xlink:href`!
- Parents: `form:form`, `text:database-display`, `text:database-name`, `text:database-next`, `text:database-row-number`, `text:database-row-select`

### form:date

- Specification: §13.5.8
- Attributes: `form:control-implementation`, `form:convert-empty-to-null`, `form:current-value`, `form:data-field`, `form:delay-for-repeat`, `form:disabled`, `form:id`, `form:linked-cell`, `form:max-length`, `form:max-value`, `form:min-value`, `form:name`, `form:printable`, `form:readonly`, `form:repeat`, `form:spin-button`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:column`, `form:form`

### form:file

- Specification: §13.5.5
- Attributes: `form:control-implementation`, `form:current-value`, `form:disabled`, `form:id`, `form:linked-cell`, `form:max-length`, `form:name`, `form:printable`, `form:readonly`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:fixed-text

- Specification: §13.5.10
- Attributes: `form:control-implementation`, `form:disabled`, `form:for`, `form:id`, `form:label`, `form:multi-line`, `form:name`, `form:printable`, `form:title`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:form

- Specification: §13.3
- Attributes: `form:allow-deletes`, `form:allow-inserts`, `form:allow-updates`, `form:apply-filter`, `form:command`, `form:command-type`, `form:control-implementation`, `form:datasource`, `form:detail-fields`, `form:enctype`, `form:escape-processing`, `form:filter`, `form:ignore-result`, `form:master-fields`, `form:method`, `form:name`, `form:navigation-mode`, `form:order`, `form:tab-cycle`, `office:target-frame`, `xlink:actuate`, `xlink:href`, `xlink:type`
- Children: `form:button`, `form:checkbox`, `form:combobox`, `form:connection-resource`, `form:date`, `form:file`, `form:fixed-text`, `form:form`, `form:formatted-text`, `form:frame`, `form:generic-control`, `form:grid`, `form:hidden`, `form:image`, `form:image-frame`, `form:listbox`, `form:number`, `form:password`, `form:properties`, `form:radio`, `form:text`, `form:textarea`, `form:time`, `form:value-range`, `office:event-listeners`
- Parents: `form:form`, `office:forms`

### form:formatted-text

- Specification: §13.5.6
- Attributes: `form:control-implementation`, `form:convert-empty-to-null`, `form:current-value`, `form:data-field`, `form:delay-for-repeat`, `form:disabled`, `form:id`, `form:linked-cell`, `form:max-length`, `form:max-value`, `form:min-value`, `form:name`, `form:printable`, `form:readonly`, `form:repeat`, `form:spin-button`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:validation`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:column`, `form:form`

### form:frame

- Specification: §13.5.19
- Attributes: `form:control-implementation`, `form:disabled`, `form:for`, `form:id`, `form:label`, `form:name`, `form:printable`, `form:title`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:generic-control

- Specification: §13.5.25
- Attributes: `form:control-implementation`, `form:id`, `form:name`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:grid

- Specification: §13.5.22
- Attributes: `form:control-implementation`, `form:disabled`, `form:id`, `form:name`, `form:printable`, `form:tab-index`, `form:tab-stop`, `form:title`, `xforms:bind`, `xml:id`!
- Children: `form:column`, `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:hidden

- Specification: §13.5.21
- Attributes: `form:control-implementation`, `form:id`, `form:name`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:image

- Specification: §13.5.16
- Attributes: `form:button-type`, `form:control-implementation`, `form:disabled`, `form:id`, `form:image-data`, `form:name`, `form:printable`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `office:target-frame`, `xforms:bind`, `xlink:href`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:image-frame

- Specification: §13.5.20
- Attributes: `form:control-implementation`, `form:data-field`, `form:disabled`, `form:id`, `form:image-data`, `form:name`, `form:printable`, `form:readonly`, `form:title`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:item

- Specification: §13.5.12
- Attributes: `form:label`
- Parents: `form:combobox`
- Holds text

### form:list-property

- Specification: §13.9
- Attributes: `form:property-name`!, `office:value-type`
- Children: `form:list-value`
- Parents: `form:properties`

### form:list-value

- Specification: §13.10
- Attributes: `office:boolean-value`!, `office:currency`, `office:date-value`!, `office:string-value`!, `office:time-value`!, `office:value`!
- Parents: `form:list-property`

### form:listbox

- Specification: §13.5.13
- Attributes: `form:bound-column`, `form:control-implementation`, `form:data-field`, `form:disabled`, `form:dropdown`, `form:id`, `form:linked-cell`, `form:list-linkage-type`, `form:list-source`, `form:list-source-type`, `form:multiple`, `form:name`, `form:printable`, `form:size`, `form:source-cell-range`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:xforms-list-source`, `xforms:bind`, `xml:id`!
- Children: `form:option`, `form:properties`, `office:event-listeners`
- Parents: `form:column`, `form:form`

### form:number

- Specification: §13.5.7
- Attributes: `form:control-implementation`, `form:convert-empty-to-null`, `form:current-value`, `form:data-field`, `form:delay-for-repeat`, `form:disabled`, `form:id`, `form:linked-cell`, `form:max-length`, `form:max-value`, `form:min-value`, `form:name`, `form:printable`, `form:readonly`, `form:repeat`, `form:spin-button`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:column`, `form:form`

### form:option

- Specification: §13.5.14
- Attributes: `form:current-selected`, `form:label`, `form:selected`, `form:value`
- Parents: `form:listbox`
- Holds text

### form:password

- Specification: §13.5.4
- Attributes: `form:control-implementation`, `form:convert-empty-to-null`, `form:disabled`, `form:echo-char`, `form:id`, `form:linked-cell`, `form:max-length`, `form:name`, `form:printable`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:properties

- Specification: §13.7
- Children: `form:list-property`, `form:property`
- Parents: `form:button`, `form:checkbox`, `form:combobox`, `form:date`, `form:file`, `form:fixed-text`, `form:form`, `form:formatted-text`, `form:frame`, `form:generic-control`, `form:grid`, `form:hidden`, `form:image`, `form:image-frame`, `form:listbox`, `form:number`, `form:password`, `form:radio`, `form:text`, `form:textarea`, `form:time`, `form:value-range`

### form:property

- Specification: §13.8
- Attributes: `form:property-name`!, `office:boolean-value`, `office:currency`, `office:date-value`, `office:string-value`, `office:time-value`, `office:value`, `office:value-type`
- Parents: `form:properties`

### form:radio

- Specification: §13.5.18
- Attributes: `form:control-implementation`, `form:current-selected`, `form:data-field`, `form:disabled`, `form:id`, `form:image-align`, `form:image-position`, `form:label`, `form:linked-cell`, `form:name`, `form:printable`, `form:selected`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `form:visual-effect`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

### form:text

- Specification: §13.5.2
- Attributes: `form:control-implementation`, `form:convert-empty-to-null`, `form:current-value`, `form:data-field`, `form:disabled`, `form:id`, `form:linked-cell`, `form:max-length`, `form:name`, `form:printable`, `form:readonly`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:column`, `form:form`

### form:textarea

- Specification: §13.5.3
- Attributes: `form:control-implementation`, `form:convert-empty-to-null`, `form:current-value`, `form:data-field`, `form:disabled`, `form:id`, `form:linked-cell`, `form:max-length`, `form:name`, `form:printable`, `form:readonly`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`, `text:p`
- Parents: `form:column`, `form:form`

### form:time

- Specification: §13.5.9
- Attributes: `form:control-implementation`, `form:convert-empty-to-null`, `form:current-value`, `form:data-field`, `form:delay-for-repeat`, `form:disabled`, `form:id`, `form:linked-cell`, `form:max-length`, `form:max-value`, `form:min-value`, `form:name`, `form:printable`, `form:readonly`, `form:repeat`, `form:spin-button`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:column`, `form:form`

### form:value-range

- Specification: §13.5.24
- Attributes: `form:control-implementation`, `form:delay-for-repeat`, `form:disabled`, `form:id`, `form:linked-cell`, `form:max-value`, `form:min-value`, `form:name`, `form:orientation`, `form:page-step-size`, `form:printable`, `form:repeat`, `form:step-size`, `form:tab-index`, `form:tab-stop`, `form:title`, `form:value`, `xforms:bind`, `xml:id`!
- Children: `form:properties`, `office:event-listeners`
- Parents: `form:form`

`!` marks required attributes.
