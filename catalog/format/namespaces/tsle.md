# tsle: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/drawing/2012/timeslicer`

- Source: [MS-XLSX] v20261118 §5.7
- Office version: 2013
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 2 | 1 | 0 | 1 | 0 | 0 | 2 | 0 |

Full detail (content models, attribute types, defaults): [tsle.json](tsle.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`tsle:extLst`](#tsleextlst) | `a:CT_OfficeArtExtensionList` | 0 | 1 | 1 |  |
| [`tsle:timeslicer`](#tsletimeslicer) ◆ | `tsle:CT_Timeline` | 1 | 1 | 0 | MS-XLSX §2.4.65 p.129 |

◆ declared globally (can be the root element of a part)

## Element details

### tsle:extLst

- Type: `a:CT_OfficeArtExtensionList`
- Children: `a:ext`
- Parents: `tsle:timeslicer`

### tsle:timeslicer

- Type: `tsle:CT_Timeline`
- Attributes: `name`!
- Children: `tsle:extLst`
- Specification: MS-XLSX §2.4.65 p.129

`!` marks required attributes.
