# xnsv: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews`

- Source: [MS-XLSX] v20261118 §5.26
- Office version: 2021
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 11 | 29 | 0 | 6 | 0 | 0 | 9 | 0 |

Full detail (content models, attribute types, defaults): [xnsv.json](xnsv.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xnsv:columnFilter`](#xnsvcolumnfilter) | `xnsv:CT_ColumnFilter` | 2 | 3 | 1 | MS-XLSX §2.6.209 p.304 |
| [`xnsv:dxf`](#xnsvdxf) | `x:CT_Dxf` | 0 | 7 | 2 |  |
| [`xnsv:extLst`](#xnsvextlst) | `x:CT_ExtensionList` | 0 | 1 | 5 |  |
| [`xnsv:filter`](#xnsvfilter) | `x:CT_FilterColumn` | 3 | 7 | 1 |  |
| [`xnsv:namedSheetView`](#xnsvnamedsheetview) | `xnsv:CT_NamedSheetView` | 2 | 2 | 1 | MS-XLSX §2.6.210 p.305 |
| [`xnsv:namedSheetViews`](#xnsvnamedsheetviews) ◆ | `xnsv:CT_NamedSheetViews` | 0 | 2 | 0 | MS-XLSX §2.4.88 p.135 |
| [`xnsv:nsvFilter`](#xnsvnsvfilter) | `xnsv:CT_NsvFilter` | 3 | 3 | 1 | MS-XLSX §2.6.212 p.307 |
| [`xnsv:richSortCondition`](#xnsvrichsortcondition) | `xlrd2:CT_RichSortCondition` | 8 | 0 | 1 | MS-XLSX §2.6.169 p.281 |
| [`xnsv:sortCondition`](#xnsvsortcondition) | `x14:CT_SortCondition` | 7 | 0 | 1 | MS-XLSX §2.6.61 p.205 |
| [`xnsv:sortRule`](#xnsvsortrule) | `xnsv:CT_SortRule` | 2 | 3 | 1 | MS-XLSX §2.6.213 p.308 |
| [`xnsv:sortRules`](#xnsvsortrules) | `xnsv:CT_SortRules` | 2 | 2 | 1 | MS-XLSX §2.6.214 p.308 |

◆ declared globally (can be the root element of a part)

## Element details

### xnsv:columnFilter

- Type: `xnsv:CT_ColumnFilter`
- Attributes: `colId`!, `id`
- Children: `xnsv:dxf`, `xnsv:filter`, `xnsv:extLst`
- Parents: `xnsv:nsvFilter`
- Specification: MS-XLSX §2.6.209 p.304

### xnsv:dxf

- Type: `x:CT_Dxf`
- Children: `x:font`, `x:numFmt`, `x:fill`, `x:alignment`, `x:border`, `x:protection`, `x:extLst`
- Parents: `xnsv:columnFilter`, `xnsv:sortRule`

### xnsv:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xnsv:columnFilter`, `xnsv:namedSheetView`, `xnsv:namedSheetViews`, `xnsv:nsvFilter`, `xnsv:sortRules`

### xnsv:filter

- Type: `x:CT_FilterColumn`
- Attributes: `colId`!, `hiddenButton`, `showButton`
- Children: `x:filters`, `x:top10`, `x:customFilters`, `x:dynamicFilter`, `x:colorFilter`, `x:iconFilter`, `x:extLst`
- Parents: `xnsv:columnFilter`

### xnsv:namedSheetView

- Type: `xnsv:CT_NamedSheetView`
- Attributes: `id`!, `name`!
- Children: `xnsv:nsvFilter`, `xnsv:extLst`
- Parents: `xnsv:namedSheetViews`
- Specification: MS-XLSX §2.6.210 p.305

### xnsv:namedSheetViews

- Type: `xnsv:CT_NamedSheetViews`
- Children: `xnsv:namedSheetView`, `xnsv:extLst`
- Specification: MS-XLSX §2.4.88 p.135

### xnsv:nsvFilter

- Type: `xnsv:CT_NsvFilter`
- Attributes: `filterId`!, `ref`, `tableId`
- Children: `xnsv:columnFilter`, `xnsv:sortRules`, `xnsv:extLst`
- Parents: `xnsv:namedSheetView`
- Specification: MS-XLSX §2.6.212 p.307

### xnsv:richSortCondition

- Type: `xlrd2:CT_RichSortCondition`
- Attributes: `customList`, `descending`, `dxfId`, `iconId`, `iconSet`, `ref`!, `richSortKey`, `sortBy`
- Parents: `xnsv:sortRule`
- Specification: MS-XLSX §2.6.169 p.281

### xnsv:sortCondition

- Type: `x14:CT_SortCondition`
- Attributes: `customList`, `descending`, `dxfId`, `iconId`, `iconSet`, `ref`!, `sortBy`
- Parents: `xnsv:sortRule`
- Specification: MS-XLSX §2.6.61 p.205

### xnsv:sortRule

- Type: `xnsv:CT_SortRule`
- Attributes: `colId`!, `id`
- Children: `xnsv:dxf`, `xnsv:sortCondition`, `xnsv:richSortCondition`
- Parents: `xnsv:sortRules`
- Specification: MS-XLSX §2.6.213 p.308

### xnsv:sortRules

- Type: `xnsv:CT_SortRules`
- Attributes: `caseSensitive`, `sortMethod`
- Children: `xnsv:sortRule`, `xnsv:extLst`
- Parents: `xnsv:nsvFilter`
- Specification: MS-XLSX §2.6.214 p.308

`!` marks required attributes.
