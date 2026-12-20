# xlwcv: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion`

- Source: [MS-XLSX] v20261118 §5.42
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 1 | 2 | 0 | 2 | 0 | 0 | 3 | 0 |

Full detail (content models, attribute types, defaults): [xlwcv.json](xlwcv.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlwcv:version`](#xlwcvversion) ◆ | `xlwcv:CT_Version` | 2 | 0 | 0 | MS-XLSX §2.4.107 p.141 |

◆ declared globally (can be the root element of a part)

## Element details

### xlwcv:version

- Type: `xlwcv:CT_Version`
- Attributes: `setVersion`, `warnBelowVersion`
- Specification: MS-XLSX §2.4.107 p.141

`!` marks required attributes.
