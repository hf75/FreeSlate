# xr: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2014/revision`

- Source: [MS-XLSX] v20261118 §5.15
- Office version: 2016
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 1 | 5 | 1 | 1 | 1 | 0 | 4 | 0 |

Full detail (content models, attribute types, defaults): [xr.json](xr.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xr:revisionPtr`](#xrrevisionptr) ◆ | `xr:CT_RevisionPtr` | 5 | 0 | 0 | MS-XLSX §2.4.72 p.131 |

◆ declared globally (can be the root element of a part)

## Global attributes

Attributes this namespace adds to elements of other namespaces.

| Attribute | Type | Specification |
|---|---|---|
| `xr:uid` | `x:ST_Guid` | MS-XLSX §2.5.10 p.147 |

## Simple types

| Simple type | Definition | Values | Specification |
|---|---|---|---|
| `xr:ST_Xrevid` | restriction of xsd:unsignedLong |  | MS-XLSX §2.7.31 p.358 |

## Element details

### xr:revisionPtr

- Type: `xr:CT_RevisionPtr`
- Attributes: `documentId`!, `revIDLastSave`!, `xr10:uidLastSave`, `xr6:coauthVersionLast`, `xr6:coauthVersionMax`
- Specification: MS-XLSX §2.4.72 p.131

`!` marks required attributes.
