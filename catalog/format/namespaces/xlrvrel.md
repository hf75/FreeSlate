# xlrvrel: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel`

- Source: [MS-XLSX] v20261118 §5.35
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 3 | 1 | 0 | 2 | 0 | 0 | 3 | 0 |

Full detail (content models, attribute types, defaults): [xlrvrel.json](xlrvrel.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlrvrel:extLst`](#xlrvrelextlst) | `x:CT_ExtensionList` | 0 | 1 | 1 |  |
| [`xlrvrel:rel`](#xlrvrelrel) | `xlrvrel:CT_RichValueRelRelationship` | 1 | 0 | 1 | MS-XLSX §2.6.241 p.323 |
| [`xlrvrel:richValueRels`](#xlrvrelrichvaluerels) ◆ | `xlrvrel:CT_RichValueRels` | 0 | 2 | 0 | MS-XLSX §2.4.100 p.139 |

◆ declared globally (can be the root element of a part)

## Element details

### xlrvrel:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xlrvrel:richValueRels`

### xlrvrel:rel

- Type: `xlrvrel:CT_RichValueRelRelationship`
- Attributes: `r:id`!
- Parents: `xlrvrel:richValueRels`
- Specification: MS-XLSX §2.6.241 p.323

### xlrvrel:richValueRels

- Type: `xlrvrel:CT_RichValueRels`
- Children: `xlrvrel:rel`, `xlrvrel:extLst`
- Specification: MS-XLSX §2.4.100 p.139

`!` marks required attributes.
