# xlrd2: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2`

- Source: [MS-XLSX] v20261118 §5.20
- Office version: 2019
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 34 | 55 | 0 | 35 | 5 | 22 | 47 | 0 |

Full detail (content models, attribute types, defaults): [xlrd2.json](xlrd2.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlrd2:a`](#xlrd2a) | `xlrd2:CT_Array`, `xlrd2:CT_SupportingPropertyBagArray` | 3 | 1 | 2 | MS-XLSX §2.6.157 p.274; MS-XLSX §2.6.189 p.293 |
| [`xlrd2:arrayData`](#xlrd2arraydata) ◆ | `xlrd2:CT_ArrayData` | 1 | 2 | 0 | MS-XLSX §2.4.74 p.132 |
| [`xlrd2:customFilter`](#xlrd2customfilter) | `xlrd2:CT_CustomRichFilter` | 3 | 0 | 1 | MS-XLSX §2.6.160 p.276 |
| [`xlrd2:customFilters`](#xlrd2customfilters) | `xlrd2:CT_CustomRichFilters` | 1 | 2 | 1 | MS-XLSX §2.6.161 p.276 |
| [`xlrd2:dateGroupItem`](#xlrd2dategroupitem) | `xlrd2:CT_RichDateGroupItem` | 8 | 0 | 1 | MS-XLSX §2.6.164 p.279 |
| [`xlrd2:dxfs`](#xlrd2dxfs) | `x:CT_Dxfs` | 1 | 1 | 1 |  |
| [`xlrd2:dynamicFilter`](#xlrd2dynamicfilter) | `xlrd2:CT_DynamicRichFilter` | 6 | 0 | 1 | MS-XLSX §2.6.162 p.277 |
| [`xlrd2:extLst`](#xlrd2extlst) | `x:CT_ExtensionList` | 0 | 1 | 11 |  |
| [`xlrd2:filter`](#xlrd2filter) | `xlrd2:CT_RichFilter` | 4 | 0 | 1 | MS-XLSX §2.6.165 p.279 |
| [`xlrd2:filterColumn`](#xlrd2filtercolumn) ◆ | `xlrd2:CT_RichFilterColumn` | 0 | 5 | 0 | MS-XLSX §2.4.83 p.134 |
| [`xlrd2:filters`](#xlrd2filters) | `xlrd2:CT_RichFilters` | 0 | 3 | 1 | MS-XLSX §2.6.166 p.280 |
| [`xlrd2:flag`](#xlrd2flag) | `xlrd2:CT_RichValueTypeReservedKeyFlag` | 2 | 0 | 1 | MS-XLSX §2.6.185 p.291 |
| [`xlrd2:global`](#xlrd2global) | `xlrd2:CT_RichValueGlobalType` | 0 | 2 | 1 | MS-XLSX §2.6.179 p.288 |
| [`xlrd2:k`](#xlrd2k) | `xlrd2:CT_SupportingPropertyBagKey` | 2 | 0 | 1 | MS-XLSX §2.6.193 p.295 |
| [`xlrd2:key`](#xlrd2key) | `xlrd2:CT_RichValueTypeReservedKey` | 1 | 1 | 1 | MS-XLSX §2.6.184 p.290 |
| [`xlrd2:keyFlags`](#xlrd2keyflags) | `xlrd2:CT_RichValueTypeKeyFlags` | 0 | 1 | 2 | MS-XLSX §2.6.183 p.290 |
| [`xlrd2:rPr`](#xlrd2rpr) | `xlrd2:CT_RichFormatProperty` | 2 | 0 | 1 | MS-XLSX §2.6.168 p.281 |
| [`xlrd2:rSty`](#xlrd2rsty) | `xlrd2:CT_RichStyle` | 1 | 1 | 1 | MS-XLSX §2.6.170 p.283 |
| [`xlrd2:richProperties`](#xlrd2richproperties) | `xlrd2:CT_RichFormatProperties` | 0 | 1 | 1 | MS-XLSX §2.6.167 p.281 |
| [`xlrd2:richSortCondition`](#xlrd2richsortcondition) ◆ | `xlrd2:CT_RichSortCondition` | 8 | 0 | 0 | MS-XLSX §2.4.84 p.134 |
| [`xlrd2:richStyleSheet`](#xlrd2richstylesheet) ◆ | `xlrd2:CT_RichStylesheet` | 0 | 4 | 0 | MS-XLSX §2.4.75 p.132 |
| [`xlrd2:richStyles`](#xlrd2richstyles) | `xlrd2:CT_RichStyles` | 0 | 1 | 1 | MS-XLSX §2.6.172 p.284 |
| [`xlrd2:rpv`](#xlrd2rpv) | `xlrd2:CT_RichStylePropertyValue` | 1 | 0 | 1 | MS-XLSX §2.6.171 p.283 |
| [`xlrd2:rvTypesInfo`](#xlrd2rvtypesinfo) ◆ | `xlrd2:CT_RichValueTypesInfo` | 0 | 3 | 0 | MS-XLSX §2.4.79 p.133 |
| [`xlrd2:s`](#xlrd2s) | `xlrd2:CT_SupportingPropertyBagStructure` | 0 | 1 | 1 | MS-XLSX §2.6.195 p.296 |
| [`xlrd2:spb`](#xlrd2spb) | `xlrd2:CT_SupportingPropertyBag` | 1 | 1 | 1 | MS-XLSX §2.6.188 p.292 |
| [`xlrd2:spbArrays`](#xlrd2spbarrays) | `xlrd2:CT_SupportingPropertyBagArrayData` | 1 | 2 | 1 | MS-XLSX §2.6.190 p.294 |
| [`xlrd2:spbData`](#xlrd2spbdata) | `xlrd2:CT_SupportingPropertyBagData` | 1 | 2 | 1 | MS-XLSX §2.6.192 p.295 |
| [`xlrd2:spbStructures`](#xlrd2spbstructures) ◆ | `xlrd2:CT_SupportingPropertyBagStructures` | 1 | 2 | 0 | MS-XLSX §2.4.80 p.133 |
| [`xlrd2:supportingPropertyBags`](#xlrd2supportingpropertybags) ◆ | `xlrd2:CT_SupportingPropertyBags` | 0 | 2 | 0 | MS-XLSX §2.4.81 p.133 |
| [`xlrd2:top10`](#xlrd2top10) | `xlrd2:CT_RichTop10` | 5 | 0 | 1 | MS-XLSX §2.6.174 p.285 |
| [`xlrd2:type`](#xlrd2type) | `xlrd2:CT_RichValueType` | 1 | 2 | 1 | MS-XLSX §2.6.182 p.289 |
| [`xlrd2:types`](#xlrd2types) | `xlrd2:CT_RichValueTypes` | 0 | 1 | 1 | MS-XLSX §2.6.186 p.291 |
| [`xlrd2:v`](#xlrd2v) | `xlrd2:CT_SupportingPropertyBagValue`, `xlrd2:CT_SupportingPropertyBagArrayValue`, `xlrd2:CT_ArrayValue` | 1 | 0 | 2 | MS-XLSX §2.6.197 p.297; MS-XLSX §2.6.191 p.294; MS-XLSX §2.6.159 p.275 |

◆ declared globally (can be the root element of a part)

## Simple types

| Simple type | Definition | Values | Specification |
|---|---|---|---|
| `xlrd2:ST_ArrayValueType` | restriction of x:ST_Xstring | `d`, `i`, `b`, `e`, `s`, `r`, `a` | MS-XLSX §2.7.32 p.358 |
| `xlrd2:ST_RichFilterKey` | restriction of x:ST_Xstring |  | MS-XLSX §2.7.38 p.362 |
| `xlrd2:ST_RichFormatPropertyType` | restriction of x:ST_Xstring | `b`, `n`, `i`, `s` | MS-XLSX §2.7.33 p.359 |
| `xlrd2:ST_SupportingPropertyBagArrayValueType` | restriction of x:ST_Xstring | `d`, `i`, `b`, `s`, `spb` | MS-XLSX §2.7.36 p.361 |
| `xlrd2:ST_SupportingPropertyBagValueType` | restriction of x:ST_Xstring | `d`, `i`, `b`, `s`, `spb`, `spba` | MS-XLSX §2.7.37 p.361 |

## Element details

### xlrd2:a

- Type: `xlrd2:CT_Array`, `xlrd2:CT_SupportingPropertyBagArray`
- Attributes: `c`, `count`!, `r`!
- Children: `xlrd2:v`
- Parents: `xlrd2:arrayData`, `xlrd2:spbArrays`
- Specification: MS-XLSX §2.6.157 p.274; MS-XLSX §2.6.189 p.293

### xlrd2:arrayData

- Type: `xlrd2:CT_ArrayData`
- Attributes: `count`!
- Children: `xlrd2:a`, `xlrd2:extLst`
- Specification: MS-XLSX §2.4.74 p.132

### xlrd2:customFilter

- Type: `xlrd2:CT_CustomRichFilter`
- Attributes: `key`, `operator`, `val`
- Parents: `xlrd2:customFilters`
- Specification: MS-XLSX §2.6.160 p.276

### xlrd2:customFilters

- Type: `xlrd2:CT_CustomRichFilters`
- Attributes: `and`
- Children: `xlrd2:customFilter`, `xlrd2:extLst`
- Parents: `xlrd2:filterColumn`
- Specification: MS-XLSX §2.6.161 p.276

### xlrd2:dateGroupItem

- Type: `xlrd2:CT_RichDateGroupItem`
- Attributes: `dateTimeGrouping`!, `day`, `hour`, `key`, `minute`, `month`, `second`, `year`!
- Parents: `xlrd2:filters`
- Specification: MS-XLSX §2.6.164 p.279

### xlrd2:dxfs

- Type: `x:CT_Dxfs`
- Attributes: `count`
- Children: `x:dxf`
- Parents: `xlrd2:richStyleSheet`

### xlrd2:dynamicFilter

- Type: `xlrd2:CT_DynamicRichFilter`
- Attributes: `key`, `maxVal`, `maxValIso`, `type`!, `val`, `valIso`
- Parents: `xlrd2:filterColumn`
- Specification: MS-XLSX §2.6.162 p.277

### xlrd2:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xlrd2:arrayData`, `xlrd2:customFilters`, `xlrd2:filterColumn`, `xlrd2:filters`, `xlrd2:global`, `xlrd2:richStyleSheet`, `xlrd2:rvTypesInfo`, `xlrd2:spbArrays`, `xlrd2:spbData`, `xlrd2:spbStructures`, `xlrd2:type`

### xlrd2:filter

- Type: `xlrd2:CT_RichFilter`
- Attributes: `blank`, `key`, `nodata`, `val`
- Parents: `xlrd2:filters`
- Specification: MS-XLSX §2.6.165 p.279

### xlrd2:filterColumn

- Type: `xlrd2:CT_RichFilterColumn`
- Children: `xlrd2:filters`, `xlrd2:top10`, `xlrd2:customFilters`, `xlrd2:dynamicFilter`, `xlrd2:extLst`
- Specification: MS-XLSX §2.4.83 p.134

### xlrd2:filters

- Type: `xlrd2:CT_RichFilters`
- Children: `xlrd2:filter`, `xlrd2:dateGroupItem`, `xlrd2:extLst`
- Parents: `xlrd2:filterColumn`
- Specification: MS-XLSX §2.6.166 p.280

### xlrd2:flag

- Type: `xlrd2:CT_RichValueTypeReservedKeyFlag`
- Attributes: `name`!, `value`!
- Parents: `xlrd2:key`
- Specification: MS-XLSX §2.6.185 p.291

### xlrd2:global

- Type: `xlrd2:CT_RichValueGlobalType`
- Children: `xlrd2:keyFlags`, `xlrd2:extLst`
- Parents: `xlrd2:rvTypesInfo`
- Specification: MS-XLSX §2.6.179 p.288

### xlrd2:k

- Type: `xlrd2:CT_SupportingPropertyBagKey`
- Attributes: `n`!, `t`
- Parents: `xlrd2:s`
- Specification: MS-XLSX §2.6.193 p.295

### xlrd2:key

- Type: `xlrd2:CT_RichValueTypeReservedKey`
- Attributes: `name`!
- Children: `xlrd2:flag`
- Parents: `xlrd2:keyFlags`
- Specification: MS-XLSX §2.6.184 p.290

### xlrd2:keyFlags

- Type: `xlrd2:CT_RichValueTypeKeyFlags`
- Children: `xlrd2:key`
- Parents: `xlrd2:global`, `xlrd2:type`
- Specification: MS-XLSX §2.6.183 p.290

### xlrd2:rPr

- Type: `xlrd2:CT_RichFormatProperty`
- Attributes: `n`!, `t`!
- Parents: `xlrd2:richProperties`
- Specification: MS-XLSX §2.6.168 p.281

### xlrd2:rSty

- Type: `xlrd2:CT_RichStyle`
- Attributes: `dxfid`
- Children: `xlrd2:rpv`
- Parents: `xlrd2:richStyles`
- Specification: MS-XLSX §2.6.170 p.283

### xlrd2:richProperties

- Type: `xlrd2:CT_RichFormatProperties`
- Children: `xlrd2:rPr`
- Parents: `xlrd2:richStyleSheet`
- Specification: MS-XLSX §2.6.167 p.281

### xlrd2:richSortCondition

- Type: `xlrd2:CT_RichSortCondition`
- Attributes: `customList`, `descending`, `dxfId`, `iconId`, `iconSet`, `ref`!, `richSortKey`, `sortBy`
- Specification: MS-XLSX §2.4.84 p.134

### xlrd2:richStyleSheet

- Type: `xlrd2:CT_RichStylesheet`
- Children: `xlrd2:dxfs`, `xlrd2:richProperties`, `xlrd2:richStyles`, `xlrd2:extLst`
- Specification: MS-XLSX §2.4.75 p.132

### xlrd2:richStyles

- Type: `xlrd2:CT_RichStyles`
- Children: `xlrd2:rSty`
- Parents: `xlrd2:richStyleSheet`
- Specification: MS-XLSX §2.6.172 p.284

### xlrd2:rpv

- Type: `xlrd2:CT_RichStylePropertyValue` (text: `xsd:string`)
- Attributes: `i`!
- Parents: `xlrd2:rSty`
- Specification: MS-XLSX §2.6.171 p.283

### xlrd2:rvTypesInfo

- Type: `xlrd2:CT_RichValueTypesInfo`
- Children: `xlrd2:global`, `xlrd2:types`, `xlrd2:extLst`
- Specification: MS-XLSX §2.4.79 p.133

### xlrd2:s

- Type: `xlrd2:CT_SupportingPropertyBagStructure`
- Children: `xlrd2:k`
- Parents: `xlrd2:spbStructures`
- Specification: MS-XLSX §2.6.195 p.296

### xlrd2:spb

- Type: `xlrd2:CT_SupportingPropertyBag`
- Attributes: `s`!
- Children: `xlrd2:v`
- Parents: `xlrd2:spbData`
- Specification: MS-XLSX §2.6.188 p.292

### xlrd2:spbArrays

- Type: `xlrd2:CT_SupportingPropertyBagArrayData`
- Attributes: `count`!
- Children: `xlrd2:a`, `xlrd2:extLst`
- Parents: `xlrd2:supportingPropertyBags`
- Specification: MS-XLSX §2.6.190 p.294

### xlrd2:spbData

- Type: `xlrd2:CT_SupportingPropertyBagData`
- Attributes: `count`!
- Children: `xlrd2:spb`, `xlrd2:extLst`
- Parents: `xlrd2:supportingPropertyBags`
- Specification: MS-XLSX §2.6.192 p.295

### xlrd2:spbStructures

- Type: `xlrd2:CT_SupportingPropertyBagStructures`
- Attributes: `count`!
- Children: `xlrd2:s`, `xlrd2:extLst`
- Specification: MS-XLSX §2.4.80 p.133

### xlrd2:supportingPropertyBags

- Type: `xlrd2:CT_SupportingPropertyBags`
- Children: `xlrd2:spbArrays`, `xlrd2:spbData`
- Specification: MS-XLSX §2.4.81 p.133

### xlrd2:top10

- Type: `xlrd2:CT_RichTop10`
- Attributes: `filterVal`, `key`, `percent`, `top`, `val`!
- Parents: `xlrd2:filterColumn`
- Specification: MS-XLSX §2.6.174 p.285

### xlrd2:type

- Type: `xlrd2:CT_RichValueType`
- Attributes: `name`!
- Children: `xlrd2:keyFlags`, `xlrd2:extLst`
- Parents: `xlrd2:types`
- Specification: MS-XLSX §2.6.182 p.289

### xlrd2:types

- Type: `xlrd2:CT_RichValueTypes`
- Children: `xlrd2:type`
- Parents: `xlrd2:rvTypesInfo`
- Specification: MS-XLSX §2.6.186 p.291

### xlrd2:v

- Type: `xlrd2:CT_SupportingPropertyBagValue`, `xlrd2:CT_SupportingPropertyBagArrayValue`, `xlrd2:CT_ArrayValue` (text: `x:ST_Xstring`)
- Attributes: `t`
- Parents: `xlrd2:a`, `xlrd2:spb`
- Specification: MS-XLSX §2.6.197 p.297; MS-XLSX §2.6.191 p.294; MS-XLSX §2.6.159 p.275

`!` marks required attributes.
