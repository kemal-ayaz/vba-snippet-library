# VBA Snippet Library for Excel

A personal library of reusable Excel VBA procedures with a UserForm to search, view, copy, add, update and delete them.

![Snippet Library form](docs/snippet_library_form.png)

## What is inside
- **Snippet Library form.** Opens when the workbook opens (Ctrl+Shift+L to open it again). Type in the search box to filter the list by name or description, pick a snippet to see its code, then:
  - **Copy** puts the code on the clipboard.
  - **Update** saves the edited code over the selected snippet. If the procedure name in the code changed, the snippet is renamed.
  - **Delete** removes the selected snippet after a confirmation.
  - **Save as new** adds the code as a new snippet. The name is read from the `Sub` or `Function` line; for a code fragment without a procedure the form asks for a name.
  - The first comment line of the code is the snippet's description, so there is no separate description field.
- **71 ready-made snippets in 8 modules.** They cover ranges and tables, formatting, sheet protection, text cleaning, files and folders, closed-workbook reading with ADO, and dictionaries.
- **Self-tests.** `TestSnippets.RunAllTests` runs 76 checks: the library functions on a temporary sheet, and add/update/rename/delete in the snippet store.
- **Git-friendly export.** Every save writes all VBA components to `src/` and all stored snippets to `snippets/` (one file per category), so changes can be reviewed in Git.

## How it works
- Snippets are stored as text in the table `tblSnippets` on the hidden sheet `Snippets` (Name, Category, Description, Code, Updated). Code fragments that do not compile on their own can be stored too.
- `SnippetStore` holds the data logic: find, add, update, delete, read the procedure name and description from code, export, and copy to the clipboard. The form only calls these procedures.
- `ImportSnippetsFromModules` reads every procedure from the `lib*` modules through the VBA editor's object model (`ProcOfLine`, `ProcStartLine`, `ProcBodyLine`) and loads it into the table, together with the comment block above it.
- Every change in the form is saved to the workbook immediately.
- Copying uses the Windows clipboard API directly (64-bit safe declarations), which avoids the known MSForms `DataObject` clipboard problems.

## Library modules
| Module | Contents |
|---|---|
| `libRanges` | Last row/column (safe on empty sheets), table row counts, clearing tables, writing and slicing 2D arrays, transposing, sorting, filtering, unhiding, copying values, formats and validation |
| `libFormat` | Borders, fill, text format, wrapping, alignment, autofit, column width, freeze panes, scrolling, sheet visibility, font |
| `libProtection` | Protect and unprotect a sheet, lock cells and hide formulas |
| `libText` | Clean text (non-printing characters, non-breaking spaces), blank check, word count, safe file names, language tag normalization (`en_us` → `en-US`) |
| `libFiles` | File and folder pickers, path helpers, file/folder exists, recursive file search, new workbook helpers, open/close workbook by name |
| `libExternal` | Read a cell or a whole sheet from a closed workbook with ADO; count words the way Word does |
| `libCollections` | Dictionary helpers: count values, distinct values, print contents |
| `libApp` | Performance mode that saves and restores Excel settings, a stopwatch, a Yes/No prompt |

Design choices: `Option Explicit` everywhere; late binding for FileSystemObject, Dictionary, ADO and Word, so no references are needed; procedures take the sheet or range as a parameter instead of using `ActiveSheet`; pickers return an empty result on Cancel instead of stopping the macro; error handlers restore settings and close connections before passing the error on.

## Getting started
1. Download `SnippetLibrary.xlsm` and open it in Excel for Windows (2010 or later).
2. Enable macros when Excel asks.
3. To add snippets from your own modules with `ImportSnippetsFromModules`, or to rebuild the workbook, turn on **File → Options → Trust Center → Trust Center Settings → Macro Settings → Trust access to the VBA project object model**. Using the form itself does not need this setting.

## Building the workbook from source
1. Save a new workbook as `.xlsm` in the repository folder (next to `build` and `src`).
2. In the VBA editor (Alt+F11) import the `.bas` files from `src/` and `build/Setup.bas`.
3. Run `BuildSnippetLibrary`. It creates the Home sheet, the hidden Snippets sheet and table, the form (controls and code from `build/frmSnippetLibrary_code.txt`) and the workbook events, then loads the `lib*` procedures into the table.
4. Remove the `Setup` module and save.

## Repository structure
```
SnippetLibrary.xlsm   ready-to-use workbook
src/                  all VBA components exported as text (updated on every save)
snippets/             all stored snippets, one file per category (updated on every save)
build/                Setup.bas and the form code used to build the workbook from scratch
docs/                 screenshot
```

## Requirements
- Excel for Windows 2010 or later (VBA7). The clipboard code uses the Windows API.
- `ReadClosedCell` and `ReadClosedSheet` need the Microsoft ACE OLEDB 12.0 provider, which is installed with Office. Its bitness must match Excel.
- `CountWordsWithWord` needs Microsoft Word.
