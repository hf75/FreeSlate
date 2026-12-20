# xlrdwi: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage`

- Source: [MS-XLSX] v20261118 §5.28
- Office version: 2021
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 6 | 3 | 0 | 3 | 0 | 0 | 4 | 0 |

Full detail (content models, attribute types, defaults): [xlrdwi.json](xlrdwi.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlrdwi:address`](#xlrdwiaddress) | `xlrdwi:CT_WebImageSupportingRichDataRelationship` | 1 | 0 | 1 | MS-XLSX §2.6.218 p.310 |
| [`xlrdwi:blip`](#xlrdwiblip) | `xlrdwi:CT_WebImageSupportingRichDataRelationship` | 1 | 0 | 1 | MS-XLSX §2.6.218 p.310 |
| [`xlrdwi:extLst`](#xlrdwiextlst) | `x:CT_ExtensionList` | 0 | 1 | 1 |  |
| [`xlrdwi:moreImagesAddress`](#xlrdwimoreimagesaddress) | `xlrdwi:CT_WebImageSupportingRichDataRelationship` | 1 | 0 | 1 | MS-XLSX §2.6.218 p.310 |
| [`xlrdwi:webImageSrd`](#xlrdwiwebimagesrd) | `xlrdwi:CT_WebImageSupportingRichData` | 0 | 3 | 1 | MS-XLSX §2.6.217 p.310 |
| [`xlrdwi:webImagesSrd`](#xlrdwiwebimagessrd) ◆ | `xlrdwi:CT_WebImagesSupportingRichData` | 0 | 2 | 0 | MS-XLSX §2.4.90 p.136 |

◆ declared globally (can be the root element of a part)

## Element details

### xlrdwi:address

- Type: `xlrdwi:CT_WebImageSupportingRichDataRelationship`
- Attributes: `r:id`!
- Parents: `xlrdwi:webImageSrd`
- Specification: MS-XLSX §2.6.218 p.310

### xlrdwi:blip

- Type: `xlrdwi:CT_WebImageSupportingRichDataRelationship`
- Attributes: `r:id`!
- Parents: `xlrdwi:webImageSrd`
- Specification: MS-XLSX §2.6.218 p.310

### xlrdwi:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xlrdwi:webImagesSrd`

### xlrdwi:moreImagesAddress

- Type: `xlrdwi:CT_WebImageSupportingRichDataRelationship`
- Attributes: `r:id`!
- Parents: `xlrdwi:webImageSrd`
- Specification: MS-XLSX §2.6.218 p.310

### xlrdwi:webImageSrd

- Type: `xlrdwi:CT_WebImageSupportingRichData`
- Children: `xlrdwi:address`, `xlrdwi:moreImagesAddress`, `xlrdwi:blip`
- Parents: `xlrdwi:webImagesSrd`
- Specification: MS-XLSX §2.6.217 p.310

### xlrdwi:webImagesSrd

- Type: `xlrdwi:CT_WebImagesSupportingRichData`
- Children: `xlrdwi:webImageSrd`, `xlrdwi:extLst`
- Specification: MS-XLSX §2.4.90 p.136

`!` marks required attributes.
