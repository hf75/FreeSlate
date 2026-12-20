# xprd: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData`

- Source: [MS-XLSX] v20261118 §5.33
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 1 | 3 | 0 | 1 | 0 | 0 | 2 | 0 |

Full detail (content models, attribute types, defaults): [xprd.json](xprd.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xprd:richInfo`](#xprdrichinfo) ◆ | `xprd:CT_PivotCacheRichInfo` | 3 | 0 | 0 | MS-XLSX §2.4.115 p.143 |

◆ declared globally (can be the root element of a part)

## Element details

### xprd:richInfo

- Type: `xprd:CT_PivotCacheRichInfo`
- Attributes: `pivotCacheGuid`!, `pivotIgnoreInvalidCache`, `r:id`
- Specification: MS-XLSX §2.4.115 p.143

`!` marks required attributes.
