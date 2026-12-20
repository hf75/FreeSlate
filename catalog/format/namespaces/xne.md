# xne: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/excel/2006/main`

- Source: [MS-XLSX] v20261118 §5.1
- Office version: ?
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 3 | 7 | 0 | 2 | 2 | 0 | 7 | 0 |

Full detail (content models, attribute types, defaults): [xne.json](xne.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xne:f`](#xnef) ◆ | `x:ST_Formula` | 0 | 0 | 9 | MS-XLSX §2.4.3 p.111 |
| [`xne:ref`](#xneref) ◆ | `xne:CT_Ref` | 3 | 0 | 0 | MS-XLSX §2.4.4 p.111 |
| [`xne:sqref`](#xnesqref) ◆ | `xne:CT_Sqref` | 4 | 0 | 5 | MS-XLSX §2.4.5 p.111 |

◆ declared globally (can be the root element of a part)

## Simple types

| Simple type | Definition | Values | Specification |
|---|---|---|---|
| `xne:ST_Ref` | restriction of xsd:string |  | MS-XLSX §2.7.1 p.337 |
| `xne:ST_Sqref` | list of xne:ST_Ref |  | MS-XLSX §2.7.2 p.337 |

## Element details

### xne:f

- Type: `x:ST_Formula` (text: `x:ST_Formula`)
- Parents: `x14:cfRule`, `x14:cfvo`, `x14:formula1`, `x14:formula2`, `x14:sparkline`, `x14:sparklineGroup`, `x14:userEdit`, `x15:webExtension`, `xlpds:pivotCacheDataSource`
- Specification: MS-XLSX §2.4.3 p.111

### xne:ref

- Type: `xne:CT_Ref` (text: `xne:ST_Ref`)
- Attributes: `adjust`, `adjusted`, `edited`
- Specification: MS-XLSX §2.4.4 p.111

### xne:sqref

- Type: `xne:CT_Sqref` (text: `xne:ST_Sqref`)
- Attributes: `adjust`, `adjusted`, `edited`, `split`
- Parents: `x14:conditionalFormatting`, `x14:dataValidation`, `x14:ignoredError`, `x14:protectedRange`, `x14:sparkline`
- Specification: MS-XLSX §2.4.5 p.111

`!` marks required attributes.
