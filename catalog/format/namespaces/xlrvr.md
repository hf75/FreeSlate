# xlrvr: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2020/richvaluerefresh`

- Source: [MS-XLSX] v20261118 §5.31
- Office version: 2021
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 2 | 3 | 0 | 2 | 0 | 0 | 3 | 0 |

Full detail (content models, attribute types, defaults): [xlrvr.json](xlrvr.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlrvr:refreshInterval`](#xlrvrrefreshinterval) | `xlrvr:CT_RichValueRefreshInterval` | 3 | 0 | 1 | MS-XLSX §2.6.221 p.312 |
| [`xlrvr:refreshIntervals`](#xlrvrrefreshintervals) ◆ | `xlrvr:CT_RichValueRefreshIntervals` | 0 | 1 | 0 | MS-XLSX §2.4.92 p.137 |

◆ declared globally (can be the root element of a part)

## Element details

### xlrvr:refreshInterval

- Type: `xlrvr:CT_RichValueRefreshInterval`
- Attributes: `interval`!, `resourceIdInt`, `resourceIdStr`
- Parents: `xlrvr:refreshIntervals`
- Specification: MS-XLSX §2.6.221 p.312

### xlrvr:refreshIntervals

- Type: `xlrvr:CT_RichValueRefreshIntervals`
- Children: `xlrvr:refreshInterval`
- Specification: MS-XLSX §2.4.92 p.137

`!` marks required attributes.
