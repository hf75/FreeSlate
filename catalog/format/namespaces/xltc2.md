# xltc2: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2020/threadedcomments2`

- Source: [MS-XLSX] v20261118 §5.30
- Office version: 2021
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 3 | 3 | 0 | 2 | 0 | 0 | 2 | 0 |

Full detail (content models, attribute types, defaults): [xltc2.json](xltc2.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xltc2:checksum`](#xltc2checksum) | `xsd:unsignedInt` | 0 | 0 | 0 |  |
| [`xltc2:extLst`](#xltc2extlst) | `x:CT_ExtensionList` | 0 | 1 | 1 |  |
| [`xltc2:hyperlink`](#xltc2hyperlink) | `xltc2:CT_CommentHyperlink` | 3 | 1 | 0 | MS-XLSX §2.6.219 p.311 |

◆ declared globally (can be the root element of a part)

## Element details

### xltc2:checksum

- Type: `xsd:unsignedInt` (text: `xsd:unsignedInt`)

### xltc2:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xltc2:hyperlink`

### xltc2:hyperlink

- Type: `xltc2:CT_CommentHyperlink`
- Attributes: `length`!, `startIndex`!, `url`!
- Children: `xltc2:extLst`
- Specification: MS-XLSX §2.6.219 p.311

`!` marks required attributes.
