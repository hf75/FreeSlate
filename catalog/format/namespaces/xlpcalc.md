# xlpcalc: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation`

- Source: [MS-XLSX] v20261118 §5.40
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 7 | 7 | 0 | 7 | 1 | 5 | 13 | 0 |

Full detail (content models, attribute types, defaults): [xlpcalc.json](xlpcalc.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlpcalc:aggregationInfo`](#xlpcalcaggregationinfo) ◆ | `xlpcalc:CT_AggregationInfo` | 2 | 0 | 0 | MS-XLSX §2.4.104 p.140 |
| [`xlpcalc:featureSupportInfo`](#xlpcalcfeaturesupportinfo) ◆ | `xlpcalc:CT_FeatureSupport` | 1 | 0 | 0 | MS-XLSX §2.4.105 p.140 |
| [`xlpcalc:pivotAreaReferenceSubtotals`](#xlpcalcpivotareareferencesubtotals) ◆ | `xlpcalc:CT_PivotAreaReferenceSubtotals` | 0 | 1 | 0 | MS-XLSX §2.4.111 p.142 |
| [`xlpcalc:pivotFieldSubtotalLineItems`](#xlpcalcpivotfieldsubtotallineitems) ◆ | `xlpcalc:CT_PivotTableSubtotalLineItems` | 0 | 1 | 0 | MS-XLSX §2.4.113 p.142 |
| [`xlpcalc:pivotFieldSubtotals`](#xlpcalcpivotfieldsubtotals) ◆ | `xlpcalc:CT_PivotFieldSubtotals` | 0 | 1 | 0 | MS-XLSX §2.4.114 p.143 |
| [`xlpcalc:subtotal`](#xlpcalcsubtotal) | `xlpcalc:CT_PivotItemSubtotal`, `xlpcalc:CT_PivotSubtotalType` | 2 | 0 | 2 | MS-XLSX §2.6.269 p.336; MS-XLSX §2.6.270 p.336 |
| [`xlpcalc:subtotalLineItem`](#xlpcalcsubtotallineitem) | `xlpcalc:CT_PivotItemSubtotal` | 2 | 0 | 1 | MS-XLSX §2.6.269 p.336 |

◆ declared globally (can be the root element of a part)

## Simple types

| Simple type | Definition | Values | Specification |
|---|---|---|---|
| `xlpcalc:ST_AggregationType` | restriction of xsd:string | `distinctCount`, `median`, `distinctDuplicates`, `countValuesDuplicated`, `countRepeatValues` | MS-XLSX §2.7.39 p.363 |

## Element details

### xlpcalc:aggregationInfo

- Type: `xlpcalc:CT_AggregationInfo`
- Attributes: `aggregationType`!, `sourceField`!
- Specification: MS-XLSX §2.4.104 p.140

### xlpcalc:featureSupportInfo

- Type: `xlpcalc:CT_FeatureSupport`
- Attributes: `featureName`!
- Specification: MS-XLSX §2.4.105 p.140

### xlpcalc:pivotAreaReferenceSubtotals

- Type: `xlpcalc:CT_PivotAreaReferenceSubtotals`
- Children: `xlpcalc:subtotal`
- Specification: MS-XLSX §2.4.111 p.142

### xlpcalc:pivotFieldSubtotalLineItems

- Type: `xlpcalc:CT_PivotTableSubtotalLineItems`
- Children: `xlpcalc:subtotalLineItem`
- Specification: MS-XLSX §2.4.113 p.142

### xlpcalc:pivotFieldSubtotals

- Type: `xlpcalc:CT_PivotFieldSubtotals`
- Children: `xlpcalc:subtotal`
- Specification: MS-XLSX §2.4.114 p.143

### xlpcalc:subtotal

- Type: `xlpcalc:CT_PivotItemSubtotal`, `xlpcalc:CT_PivotSubtotalType`
- Attributes: `itemLocation`!, `subtotalType`!
- Parents: `xlpcalc:pivotAreaReferenceSubtotals`, `xlpcalc:pivotFieldSubtotals`
- Specification: MS-XLSX §2.6.269 p.336; MS-XLSX §2.6.270 p.336

### xlpcalc:subtotalLineItem

- Type: `xlpcalc:CT_PivotItemSubtotal`
- Attributes: `itemLocation`!, `subtotalType`!
- Parents: `xlpcalc:pivotFieldSubtotalLineItems`
- Specification: MS-XLSX §2.6.269 p.336

`!` marks required attributes.
