# NextSem VBA Programming (Offline Repo — BCA-2023)

100% Offline Repository for learning **VBA & LibreOffice Basic** — designed for **BCA-2023** students (**LibreOffice Writer First**, then **Calc / Excel VBA**).

## Quick Start (100% Offline)
1. Double-click [`index.html`](./index.html) to open the **Offline VBA Study Portal** in any browser (no internet or server required).
2. **1-Click Install All Lessons Directly Into LibreOffice Writer (`My Macros → Standard`)**:
   Run in PowerShell:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install-libreoffice-macros.ps1
   ```
   Then reopen **LibreOffice Writer** and run any lesson directly via `Tools → Macros → Run Macro... → My Macros → Standard → Lesson01_...` (or edit them in `Tools → Macros → Organize Macros → Basic`).

## Curriculum Modules
### Phase 1: LibreOffice Writer Basics (Easy → Medium)
| # | File | Topic | Level |
|---|------|-------|-------|
| 00 | `lessons/00-writer-inbuilt-keywords-guide.bas` | LibreOffice Writer Inbuilt Keywords & Objects Cheat Sheet | Reference |
| 01 | `lessons/01-writer-insert-first-text.bas` | Connect to Writer (`ThisComponent`) & Insert First Text | Super Easy |
| 02 | `lessons/02-writer-read-document-text.bas` | How to Read Text from a Writer Document (`oDoc.Text.String`) | Super Easy |
| 03 | `lessons/03-writer-insert-at-start-and-end.bas` | Insert Text at Start or End Without Erasing Old Text | Easy |
| 04 | `lessons/04-writer-insert-lines-and-paragraphs.bas` | Insert Multiple Lines & New Paragraphs (`Chr(10)` / Break) | Easy |
| 05 | `lessons/05-writer-read-and-edit-selection.bas` | Read & Edit Only the Selected Text (`ViewCursor`) | Easy |
| 06 | `lessons/06-writer-read-paragraphs-loop.bas` | Read Writer Document Paragraph by Paragraph | Easy |
| 07 | `lessons/07-writer-formatting-bold-size-color.bas` | Change Text Style (Bold, Font Size & Color) | Easy-Medium |
| 08 | `lessons/08-writer-paragraph-alignment-page-break.bas` | Paragraph Alignment, Spacing & Page Break | Medium |
| 09 | `lessons/09-writer-find-and-replace.bas` | Find & Replace Text Across Writer | Medium |
| 10 | `lessons/10-writer-insert-edit-table.bas` | Create & Fill a Table in Writer (`TextTable`) | Medium |
| 11 | `lessons/11-writer-count-words-and-save.bas` | Count Words/Paragraphs & Save `.odt` File | Medium |

### Phase 2 & 3: Core VBA / Basic & Calc / Excel
| # | File | Topic | Phase |
|---|------|-------|-------|
| 12 | `lessons/12-vba-variables-datatypes.bas` | Variables, Data Types & `InputBox` | Core VBA / Basic |
| 13 | `lessons/13-vba-if-else-select-case.bas` | `If...Then...Else` & `Select Case` | Control Flow |
| 14 | `lessons/14-vba-loops-for-while.bas` | `For...Next` Multiplication Table in Writer | Control Flow |
| 15 | `lessons/15-vba-sub-and-function.bas` | `Sub` vs `Function` (`ByVal` / `ByRef`) | Procedures |
| 16 | `lessons/16-vba-arrays-and-strings.bas` | Arrays & String Functions (`Split`, `UCase`, `Trim`) | Data Structures |
| 17 | `lessons/17-calc-excel-cells-ranges.bas` | Calc `getCellByPosition` & Excel `Range` / `Cells` | Calc / Excel VBA |

> **Note:** Printable A4 PDF workbooks are stored on Google Drive (`1FsBP3EVy0BJZ0X90qA_kh1_P3_R8u-cP`) — never committed to GitHub.
