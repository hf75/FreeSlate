# xda: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray`

- Source: [MS-XLSX] v20261118 §5.25
- Office version: 2019
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 2 | 2 | 0 | 1 | 0 | 0 | 2 | 0 |

Full detail (content models, attribute types, defaults): [xda.json](xda.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xda:dynamicArrayProperties`](#xdadynamicarrayproperties) ◆ | `xda:CT_DynamicArrayProperties` | 2 | 1 | 0 | MS-XLSX §2.4.87 p.135 |
| [`xda:extLst`](#xdaextlst) | `x:CT_ExtensionList` | 0 | 1 | 1 |  |

◆ declared globally (can be the root element of a part)

## Element details

### xda:dynamicArrayProperties

- Type: `xda:CT_DynamicArrayProperties`
- Attributes: `fCollapsed`, `fDynamic`
- Children: `xda:extLst`
- Specification: MS-XLSX §2.4.87 p.135

### xda:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xda:dynamicArrayProperties`

`!` marks required attributes.
