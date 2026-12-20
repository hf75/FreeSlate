# xxpvi: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo`

- Source: [MS-XLSX] v20261118 §5.32
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 5 | 0 | 0 | 2 | 0 | 0 | 4 | 0 |

Full detail (content models, attribute types, defaults): [xxpvi.json](xxpvi.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xxpvi:cacheVersionInfo`](#xxpvicacheversioninfo) ◆ | `xxpvi:CT_CacheVersionInfo` | 0 | 2 | 0 | MS-XLSX §2.4.95 p.137 |
| [`xxpvi:lastRefreshFeature`](#xxpvilastrefreshfeature) | `xsd:string` | 0 | 0 | 1 |  |
| [`xxpvi:lastUpdateFeature`](#xxpvilastupdatefeature) | `xsd:string` | 0 | 0 | 1 |  |
| [`xxpvi:pivotVersionInfo`](#xxpvipivotversioninfo) ◆ | `xxpvi:CT_PivotVersionInfo` | 0 | 2 | 0 | MS-XLSX §2.4.96 p.138 |
| [`xxpvi:requiredFeature`](#xxpvirequiredfeature) | `xsd:string` | 0 | 0 | 2 |  |

◆ declared globally (can be the root element of a part)

## Element details

### xxpvi:cacheVersionInfo

- Type: `xxpvi:CT_CacheVersionInfo`
- Children: `xxpvi:requiredFeature`, `xxpvi:lastRefreshFeature`
- Specification: MS-XLSX §2.4.95 p.137

### xxpvi:lastRefreshFeature

- Type: `xsd:string` (text: `xsd:string`)
- Parents: `xxpvi:cacheVersionInfo`

### xxpvi:lastUpdateFeature

- Type: `xsd:string` (text: `xsd:string`)
- Parents: `xxpvi:pivotVersionInfo`

### xxpvi:pivotVersionInfo

- Type: `xxpvi:CT_PivotVersionInfo`
- Children: `xxpvi:requiredFeature`, `xxpvi:lastUpdateFeature`
- Specification: MS-XLSX §2.4.96 p.138

### xxpvi:requiredFeature

- Type: `xsd:string` (text: `xsd:string`)
- Parents: `xxpvi:cacheVersionInfo`, `xxpvi:pivotVersionInfo`

`!` marks required attributes.
