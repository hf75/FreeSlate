# sle: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/drawing/2010/slicer`

- Source: [MS-XLSX] v20261118 §5.2
- Office version: 2010
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 2 | 1 | 0 | 1 | 0 | 0 | 2 | 0 |

Full detail (content models, attribute types, defaults): [sle.json](sle.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`sle:extLst`](#sleextlst) | `a:CT_OfficeArtExtensionList` | 0 | 1 | 1 |  |
| [`sle:slicer`](#sleslicer) ◆ | `sle:CT_Slicer` | 1 | 1 | 0 | MS-XLSX §2.4.37 p.121 |

◆ declared globally (can be the root element of a part)

## Element details

### sle:extLst

- Type: `a:CT_OfficeArtExtensionList`
- Children: `a:ext`
- Parents: `sle:slicer`

### sle:slicer

- Type: `sle:CT_Slicer`
- Attributes: `name`!
- Children: `sle:extLst`
- Specification: MS-XLSX §2.4.37 p.121

`!` marks required attributes.
