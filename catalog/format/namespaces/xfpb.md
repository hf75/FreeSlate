# xfpb: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag`

- Source: [MS-XLSX] v20261118 §5.36
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 13 | 14 | 0 | 14 | 0 | 0 | 17 | 0 |

Full detail (content models, attribute types, defaults): [xfpb.json](xfpb.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xfpb:DXFComplement`](#xfpbdxfcomplement) ◆ | `xfpb:CT_DXFComplement` | 1 | 0 | 0 | MS-XLSX §2.4.103 p.140 |
| [`xfpb:FeaturePropertyBags`](#xfpbfeaturepropertybags) ◆ | `xfpb:CT_FeaturePropertyBags` | 1 | 3 | 0 | MS-XLSX §2.4.98 p.138 |
| [`xfpb:a`](#xfpba) | `xfpb:CT_ArrayFeatureProperty` | 1 | 6 | 1 | MS-XLSX §2.6.229 p.316 |
| [`xfpb:b`](#xfpbb) | `xfpb:CT_BoolFeatureProperty`, `xsd:boolean` | 1 | 0 | 2 | MS-XLSX §2.6.231 p.317 |
| [`xfpb:bag`](#xfpbbag) | `xfpb:CT_FeaturePropertyBag` | 4 | 7 | 1 | MS-XLSX §2.6.233 p.318 |
| [`xfpb:bagExt`](#xfpbbagext) | `xfpb:CT_BagExtensions` | 0 | 1 | 1 | MS-XLSX §2.6.240 p.322 |
| [`xfpb:bagId`](#xfpbbagid) | `xfpb:CT_BagFeatureProperty`, `xsd:unsignedInt` | 1 | 0 | 2 | MS-XLSX §2.6.230 p.317 |
| [`xfpb:d`](#xfpbd) | `xfpb:CT_DecimalFeatureProperty`, `xsd:double` | 1 | 0 | 2 | MS-XLSX §2.6.232 p.318 |
| [`xfpb:extLst`](#xfpbextlst) | `x:CT_ExtensionList` | 0 | 1 | 2 |  |
| [`xfpb:i`](#xfpbi) | `xfpb:CT_IntFeatureProperty`, `xsd:integer` | 1 | 0 | 2 | MS-XLSX §2.6.235 p.320 |
| [`xfpb:rel`](#xfpbrel) | `xfpb:CT_RelFeatureProperty`, `r:ST_RelationshipId` | 1 | 0 | 2 | MS-XLSX §2.6.236 p.321 |
| [`xfpb:s`](#xfpbs) | `xfpb:CT_StringFeatureProperty`, `xsd:string` | 1 | 0 | 2 | MS-XLSX §2.6.237 p.321 |
| [`xfpb:xfComplement`](#xfpbxfcomplement) ◆ | `xfpb:CT_XfComplement` | 1 | 0 | 0 | MS-XLSX §2.4.99 p.138 |

◆ declared globally (can be the root element of a part)

## Element details

### xfpb:DXFComplement

- Type: `xfpb:CT_DXFComplement`
- Attributes: `i`!
- Specification: MS-XLSX §2.4.103 p.140

### xfpb:FeaturePropertyBags

- Type: `xfpb:CT_FeaturePropertyBags`
- Attributes: `count`
- Children: `xfpb:bagExt`, `xfpb:bag`, `xfpb:extLst`
- Specification: MS-XLSX §2.4.98 p.138

### xfpb:a

- Type: `xfpb:CT_ArrayFeatureProperty`
- Attributes: `k`!
- Children: `xfpb:bagId`, `xfpb:i`, `xfpb:s`, `xfpb:b`, `xfpb:d`, `xfpb:rel`
- Parents: `xfpb:bag`
- Specification: MS-XLSX §2.6.229 p.316

### xfpb:b

- Type: `xfpb:CT_BoolFeatureProperty`, `xsd:boolean` (text: `xsd:boolean`)
- Attributes: `k`!
- Parents: `xfpb:a`, `xfpb:bag`
- Specification: MS-XLSX §2.6.231 p.317

### xfpb:bag

- Type: `xfpb:CT_FeaturePropertyBag`
- Attributes: `att`, `bagExtId`, `extRef`, `type`!
- Children: `xfpb:a`, `xfpb:bagId`, `xfpb:i`, `xfpb:s`, `xfpb:b`, `xfpb:d`, `xfpb:rel`
- Parents: `xfpb:FeaturePropertyBags`
- Specification: MS-XLSX §2.6.233 p.318

### xfpb:bagExt

- Type: `xfpb:CT_BagExtensions`
- Children: `xfpb:extLst`
- Parents: `xfpb:FeaturePropertyBags`
- Specification: MS-XLSX §2.6.240 p.322

### xfpb:bagId

- Type: `xfpb:CT_BagFeatureProperty`, `xsd:unsignedInt` (text: `xsd:unsignedInt`)
- Attributes: `k`!
- Parents: `xfpb:a`, `xfpb:bag`
- Specification: MS-XLSX §2.6.230 p.317

### xfpb:d

- Type: `xfpb:CT_DecimalFeatureProperty`, `xsd:double` (text: `xsd:double`)
- Attributes: `k`!
- Parents: `xfpb:a`, `xfpb:bag`
- Specification: MS-XLSX §2.6.232 p.318

### xfpb:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xfpb:FeaturePropertyBags`, `xfpb:bagExt`

### xfpb:i

- Type: `xfpb:CT_IntFeatureProperty`, `xsd:integer` (text: `xsd:integer`)
- Attributes: `k`!
- Parents: `xfpb:a`, `xfpb:bag`
- Specification: MS-XLSX §2.6.235 p.320

### xfpb:rel

- Type: `xfpb:CT_RelFeatureProperty`, `r:ST_RelationshipId` (text: `r:ST_RelationshipId`)
- Attributes: `k`!
- Parents: `xfpb:a`, `xfpb:bag`
- Specification: MS-XLSX §2.6.236 p.321

### xfpb:s

- Type: `xfpb:CT_StringFeatureProperty`, `xsd:string` (text: `xsd:string`)
- Attributes: `k`!
- Parents: `xfpb:a`, `xfpb:bag`
- Specification: MS-XLSX §2.6.237 p.321

### xfpb:xfComplement

- Type: `xfpb:CT_XfComplement`
- Attributes: `i`!
- Specification: MS-XLSX §2.4.99 p.138

`!` marks required attributes.
