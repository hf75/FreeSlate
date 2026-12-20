# xlmsforms: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2023/msForms`

- Source: [MS-XLSX] v20261118 §5.37
- Office version: M365
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 4 | 5 | 0 | 4 | 0 | 0 | 4 | 0 |

Full detail (content models, attribute types, defaults): [xlmsforms.json](xlmsforms.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlmsforms:extLst`](#xlmsformsextlst) | `x:CT_ExtensionList` | 0 | 1 | 2 |  |
| [`xlmsforms:msForm`](#xlmsformsmsform) | `xlmsforms:CT_MsForm` | 4 | 2 | 0 | MS-XLSX §2.6.243 p.324 |
| [`xlmsforms:question`](#xlmsformsquestion) | `xlmsforms:CT_Question` | 1 | 1 | 0 | MS-XLSX §2.6.246 p.325 |
| [`xlmsforms:syncedQuestionId`](#xlmsformssyncedquestionid) | `x:ST_Xstring` | 0 | 0 | 1 |  |

◆ declared globally (can be the root element of a part)

## Element details

### xlmsforms:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xlmsforms:msForm`, `xlmsforms:question`

### xlmsforms:msForm

- Type: `xlmsforms:CT_MsForm`
- Attributes: `id`!, `isFormConnected`, `latestEventMarker`, `maxResponseId`
- Children: `xlmsforms:syncedQuestionId`, `xlmsforms:extLst`
- Specification: MS-XLSX §2.6.243 p.324

### xlmsforms:question

- Type: `xlmsforms:CT_Question`
- Attributes: `id`!
- Children: `xlmsforms:extLst`
- Specification: MS-XLSX §2.6.246 p.325

### xlmsforms:syncedQuestionId

- Type: `x:ST_Xstring` (text: `x:ST_Xstring`)
- Parents: `xlmsforms:msForm`

`!` marks required attributes.
