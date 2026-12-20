# xxl21: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021`

- Source: [MS-XLSX] v20261118 §5.34
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 3 | 4 | 0 | 2 | 0 | 0 | 3 | 0 |

Full detail (content models, attribute types, defaults): [xxl21.json](xxl21.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xxl21:absoluteUrl`](#xxl21absoluteurl) | `xxl21:CT_AlternateUrl` | 1 | 0 | 1 | MS-XLSX §2.6.227 p.315 |
| [`xxl21:alternateUrls`](#xxl21alternateurls) ◆ | `xxl21:CT_ExternalBookAlternateUrls` | 2 | 2 | 0 | MS-XLSX §2.4.97 p.138 |
| [`xxl21:relativeUrl`](#xxl21relativeurl) | `xxl21:CT_AlternateUrl` | 1 | 0 | 1 | MS-XLSX §2.6.227 p.315 |

◆ declared globally (can be the root element of a part)

## Element details

### xxl21:absoluteUrl

- Type: `xxl21:CT_AlternateUrl`
- Attributes: `r:id`!
- Parents: `xxl21:alternateUrls`
- Specification: MS-XLSX §2.6.227 p.315

### xxl21:alternateUrls

- Type: `xxl21:CT_ExternalBookAlternateUrls`
- Attributes: `driveId`, `itemId`
- Children: `xxl21:absoluteUrl`, `xxl21:relativeUrl`
- Specification: MS-XLSX §2.4.97 p.138

### xxl21:relativeUrl

- Type: `xxl21:CT_AlternateUrl`
- Attributes: `r:id`!
- Parents: `xxl21:alternateUrls`
- Specification: MS-XLSX §2.6.227 p.315

`!` marks required attributes.
