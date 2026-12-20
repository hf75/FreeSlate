# xlpy: SpreadsheetML (XLSX)

`http://schemas.microsoft.com/office/spreadsheetml/2023/python`

- Source: [MS-XLSX] v20261118 §5.39
- Office version: ?
- In scope: yes

| Elements | Attributes | Global attributes | Complex types | Simple types | Enum values | Spec sections | Office notes |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 7 | 2 | 0 | 5 | 0 | 0 | 6 | 0 |

Full detail (content models, attribute types, defaults): [xlpy.json](xlpy.json)

## Elements

| Element | Type | Attributes | Children | Parents | Specification |
|---|---|---:|---:|---:|---|
| [`xlpy:code`](#xlpycode) | `x:ST_Xstring` | 0 | 0 | 2 |  |
| [`xlpy:environmentDefinition`](#xlpyenvironmentdefinition) | `xlpy:CT_PythonEnvironmentDefinition` | 1 | 2 | 1 | MS-XLSX §2.6.250 p.327 |
| [`xlpy:extLst`](#xlpyextlst) | `x:CT_ExtensionList` | 0 | 1 | 3 |  |
| [`xlpy:initialization`](#xlpyinitialization) | `xlpy:CT_PythonInitialization` | 1 | 1 | 1 | MS-XLSX §2.6.251 p.328 |
| [`xlpy:python`](#xlpypython) ◆ | `xlpy:CT_Python` | 0 | 3 | 0 | MS-XLSX §2.4.102 p.139 |
| [`xlpy:pythonScript`](#xlpypythonscript) | `xlpy:CT_PythonScript` | 0 | 2 | 1 | MS-XLSX §2.6.252 p.328 |
| [`xlpy:pythonScripts`](#xlpypythonscripts) | `xlpy:CT_PythonScripts` | 0 | 1 | 1 | MS-XLSX §2.6.253 p.329 |

◆ declared globally (can be the root element of a part)

## Element details

### xlpy:code

- Type: `x:ST_Xstring` (text: `x:ST_Xstring`)
- Parents: `xlpy:initialization`, `xlpy:pythonScript`

### xlpy:environmentDefinition

- Type: `xlpy:CT_PythonEnvironmentDefinition`
- Attributes: `id`
- Children: `xlpy:initialization`, `xlpy:extLst`
- Parents: `xlpy:python`
- Specification: MS-XLSX §2.6.250 p.327

### xlpy:extLst

- Type: `x:CT_ExtensionList`
- Children: `x:ext`
- Parents: `xlpy:environmentDefinition`, `xlpy:python`, `xlpy:pythonScript`

### xlpy:initialization

- Type: `xlpy:CT_PythonInitialization`
- Attributes: `userModified`
- Children: `xlpy:code`
- Parents: `xlpy:environmentDefinition`
- Specification: MS-XLSX §2.6.251 p.328

### xlpy:python

- Type: `xlpy:CT_Python`
- Children: `xlpy:environmentDefinition`, `xlpy:pythonScripts`, `xlpy:extLst`
- Specification: MS-XLSX §2.4.102 p.139

### xlpy:pythonScript

- Type: `xlpy:CT_PythonScript`
- Children: `xlpy:code`, `xlpy:extLst`
- Parents: `xlpy:pythonScripts`
- Specification: MS-XLSX §2.6.252 p.328

### xlpy:pythonScripts

- Type: `xlpy:CT_PythonScripts`
- Children: `xlpy:pythonScript`
- Parents: `xlpy:python`
- Specification: MS-XLSX §2.6.253 p.329

`!` marks required attributes.
