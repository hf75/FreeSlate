# xlrd: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2017/richdata`

- Source: [MS-XLSX] v20261118 §5.21
- Office version: 2019
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 9 | 8 | 0 | 8 | 2 | 12 | 13 | 0 |

Full detail (content models, attribute types, defaults): [xlrd.json](xlrd.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlrd:extLst`](#xlrdextlst) | `x:CT_ExtensionList` | 0 | 1 | 2 |  |
| [`xlrd:fb`](#xlrdfb) | `xlrd:CT_RichValueFallback` | 1 | 0 | 1 | MS-XLSX §2.6.178 p.287 |
| [`xlrd:k`](#xlrdk) | `xlrd:CT_Key` | 2 | 0 | 1 | MS-XLSX §2.6.163 p.278 |
| [`xlrd:rv`](#xlrdrv) | `xlrd:CT_RichValue` | 1 | 2 | 1 | MS-XLSX §2.6.175 p.286 |
| [`xlrd:rvData`](#xlrdrvdata) ◆ | `xlrd:CT_RichValueData` | 1 | 2 | 0 | MS-XLSX §2.4.77 p.132 |
| [`xlrd:rvStructures`](#xlrdrvstructures) ◆ | `xlrd:CT_RichValueStructures` | 1 | 2 | 0 | MS-XLSX §2.4.78 p.133 |
| [`xlrd:rvb`](#xlrdrvb) ◆ | `xlrd:CT_RichValueBlock` | 1 | 0 | 0 | MS-XLSX §2.4.76 p.132 |
| [`xlrd:s`](#xlrds) | `xlrd:CT_RichValueStructure` | 1 | 1 | 1 | MS-XLSX §2.6.180 p.288 |
| [`xlrd:v`](#xlrdv) | `xlrd:CT_Value` | 0 | 0 | 1 | MS-XLSX §2.6.198 p.298 |

◆ declared globally (can be the root element of a part)

## Simple types

| Simple type | Definition | Values | Specification |
|---|---|---|---|
| `xlrd:ST_RichValueFallbackType` | restriction of x:ST_Xstring | `b`, `n`, `e`, `s` | MS-XLSX §2.7.34 p.359 |
| `xlrd:ST_RichValueValueType` | restriction of x:ST_Xstring | `d`, `i`, `b`, `e`, `s`, `r`, `a`, `spb` | MS-XLSX §2.7.35 p.360 |

## Element details

### xlrd:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xlrd:rvData`, `xlrd:rvStructures`

### xlrd:fb

- Type: `xlrd:CT_RichValueFallback` (text: `xsd:string`)
- Attributes: `t`
- Parents: `xlrd:rv`
- Specification: MS-XLSX §2.6.178 p.287

### xlrd:k

- Type: `xlrd:CT_Key`
- Attributes: `n`!, `t`
- Parents: `xlrd:s`
- Specification: MS-XLSX §2.6.163 p.278

### xlrd:rv

- Type: `xlrd:CT_RichValue`
- Attributes: `s`!
- Children: `xlrd:fb`, `xlrd:v`
- Parents: `xlrd:rvData`
- Specification: MS-XLSX §2.6.175 p.286

### xlrd:rvData

- Type: `xlrd:CT_RichValueData`
- Attributes: `count`!
- Children: `xlrd:rv`, `xlrd:extLst`
- Specification: MS-XLSX §2.4.77 p.132

### xlrd:rvStructures

- Type: `xlrd:CT_RichValueStructures`
- Attributes: `count`!
- Children: `xlrd:s`, `xlrd:extLst`
- Specification: MS-XLSX §2.4.78 p.133

### xlrd:rvb

- Type: `xlrd:CT_RichValueBlock`
- Attributes: `i`!
- Specification: MS-XLSX §2.4.76 p.132

### xlrd:s

- Type: `xlrd:CT_RichValueStructure`
- Attributes: `t`!
- Children: `xlrd:k`
- Parents: `xlrd:rvStructures`
- Specification: MS-XLSX §2.6.180 p.288

### xlrd:v

- Type: `xlrd:CT_Value` (text: `x:ST_Xstring`)
- Parents: `xlrd:rv`
- Specification: MS-XLSX §2.6.198 p.298

`!` marks required attributes.
