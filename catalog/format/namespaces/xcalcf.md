# xcalcf: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures`

- Source: [MS-XLSX] v20261118 §5.22
- Office version: 2019
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 2 | 1 | 0 | 2 | 0 | 0 | 3 | 0 |

Full detail (content models, attribute types, defaults): [xcalcf.json](xcalcf.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xcalcf:calcFeatures`](#xcalcfcalcfeatures) ◆ | `xcalcf:CT_CalcFeatures` | 0 | 1 | 0 | MS-XLSX §2.4.82 p.134 |
| [`xcalcf:feature`](#xcalcffeature) | `xcalcf:CT_CalcFeature` | 1 | 0 | 1 | MS-XLSX §2.6.199 p.298 |

◆ declared globally (can be the root element of a part)

## Element details

### xcalcf:calcFeatures

- Type: `xcalcf:CT_CalcFeatures`
- Children: `xcalcf:feature`
- Specification: MS-XLSX §2.4.82 p.134

### xcalcf:feature

- Type: `xcalcf:CT_CalcFeature`
- Attributes: `name`!
- Parents: `xcalcf:calcFeatures`
- Specification: MS-XLSX §2.6.199 p.298

`!` marks required attributes.
