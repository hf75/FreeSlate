# xlpds: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2025/pivotDataSource`

- Source: [MS-XLSX] v20261118 §5.45
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 1 | 1 | 0 | 1 | 0 | 0 | 2 | 0 |

Full detail (content models, attribute types, defaults): [xlpds.json](xlpds.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlpds:pivotCacheDataSource`](#xlpdspivotcachedatasource) ◆ | `xlpds:CT_PivotCacheDataSource` | 1 | 1 | 0 | MS-XLSX §2.4.112 p.142 |

◆ declared globally (can be the root element of a part)

## Element details

### xlpds:pivotCacheDataSource

- Type: `xlpds:CT_PivotCacheDataSource`
- Attributes: `ref`
- Children: `xne:f`
- Specification: MS-XLSX §2.4.112 p.142

`!` marks required attributes.
