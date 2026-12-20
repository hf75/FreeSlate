# xxpim: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2020/pivotNov2020`

- Source: [MS-XLSX] v20261118 §5.29
- Office version: 2021
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 3 | 3 | 0 | 2 | 0 | 0 | 5 | 0 |

Full detail (content models, attribute types, defaults): [xxpim.json](xxpim.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xxpim:dataFieldFutureData`](#xxpimdatafieldfuturedata) ◆ | `xxpim:CT_DataFieldFutureData` | 2 | 0 | 0 | MS-XLSX §2.4.93 p.137 |
| [`xxpim:ignorableAfterVersion`](#xxpimignorableafterversion) ◆ | `xxpim:CT_Ignorable` | 1 | 0 | 0 | MS-XLSX §2.4.94 p.137 |
| [`xxpim:implicitMeasureSupport`](#xxpimimplicitmeasuresupport) ◆ | `xsd:boolean` | 0 | 0 | 0 | MS-XLSX §2.4.91 p.136 |

◆ declared globally (can be the root element of a part)

## Element details

### xxpim:dataFieldFutureData

- Type: `xxpim:CT_DataFieldFutureData`
- Attributes: `sourceField`!, `version`!
- Specification: MS-XLSX §2.4.93 p.137

### xxpim:ignorableAfterVersion

- Type: `xxpim:CT_Ignorable`
- Attributes: `version`!
- Specification: MS-XLSX §2.4.94 p.137

### xxpim:implicitMeasureSupport

- Type: `xsd:boolean` (text: `xsd:boolean`)
- Specification: MS-XLSX §2.4.91 p.136

`!` marks required attributes.
