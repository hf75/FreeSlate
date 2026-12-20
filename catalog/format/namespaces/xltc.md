# xltc: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments`

- Source: [MS-XLSX] v20261118 §5.23
- Office version: 2019
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 8 | 14 | 0 | 6 | 0 | 0 | 8 | 0 |

Full detail (content models, attribute types, defaults): [xltc.json](xltc.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xltc:ThreadedComments`](#xltcthreadedcomments) ◆ | `xltc:CT_ThreadedComments` | 0 | 2 | 0 | MS-XLSX §2.4.86 p.135 |
| [`xltc:extLst`](#xltcextlst) | `x:CT_ExtensionList`, `xsd:anyType` | 0 | 2 | 4 |  |
| [`xltc:mention`](#xltcmention) | `xltc:CT_Mention` | 4 | 0 | 1 | MS-XLSX §2.6.202 p.300 |
| [`xltc:mentions`](#xltcmentions) | `xltc:CT_ThreadedCommentMentions` | 0 | 1 | 1 | MS-XLSX §2.6.206 p.303 |
| [`xltc:person`](#xltcperson) | `xltc:CT_Person` | 4 | 1 | 1 | MS-XLSX §2.6.203 p.300 |
| [`xltc:personList`](#xltcpersonlist) ◆ | `xltc:CT_PersonList` | 0 | 2 | 0 | MS-XLSX §2.4.85 p.135 |
| [`xltc:text`](#xltctext) | `x:ST_Xstring` | 0 | 0 | 1 |  |
| [`xltc:threadedComment`](#xltcthreadedcomment) | `xltc:CT_ThreadedComment` | 6 | 3 | 1 | MS-XLSX §2.6.205 p.302 |

◆ declared globally (can be the root element of a part)

## Element details

### xltc:ThreadedComments

- Type: `xltc:CT_ThreadedComments`
- Children: `xltc:threadedComment`, `xltc:extLst`
- Specification: MS-XLSX §2.4.86 p.135

### xltc:extLst

- Type: `x:CT_ExtensionList`, `xsd:anyType`
- Children: `x:ext`, `any(##any)`
- Parents: `xltc:ThreadedComments`, `xltc:person`, `xltc:personList`, `xltc:threadedComment`

### xltc:mention

- Type: `xltc:CT_Mention`
- Attributes: `length`!, `mentionId`!, `mentionpersonId`!, `startIndex`!
- Parents: `xltc:mentions`
- Specification: MS-XLSX §2.6.202 p.300

### xltc:mentions

- Type: `xltc:CT_ThreadedCommentMentions`
- Children: `xltc:mention`
- Parents: `xltc:threadedComment`
- Specification: MS-XLSX §2.6.206 p.303

### xltc:person

- Type: `xltc:CT_Person`
- Attributes: `displayName`!, `id`!, `providerId`, `userId`
- Children: `xltc:extLst`
- Parents: `xltc:personList`
- Specification: MS-XLSX §2.6.203 p.300

### xltc:personList

- Type: `xltc:CT_PersonList`
- Children: `xltc:person`, `xltc:extLst`
- Specification: MS-XLSX §2.4.85 p.135

### xltc:text

- Type: `x:ST_Xstring` (text: `x:ST_Xstring`)
- Parents: `xltc:threadedComment`

### xltc:threadedComment

- Type: `xltc:CT_ThreadedComment`
- Attributes: `dT`, `done`, `id`!, `parentId`, `personId`!, `ref`
- Children: `xltc:text`, `xltc:mentions`, `xltc:extLst`
- Parents: `xltc:ThreadedComments`
- Specification: MS-XLSX §2.6.205 p.302

`!` marks required attributes.
