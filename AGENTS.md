# AGENTS.md — DartConnect Weekly Bests

## Project Overview

VBA macro that reads DartConnect weekly export spreadsheets (.xlsx) and generates
"Weekly Best Awards" (top-3 for Highest Average and Highest Checkout, by gender).
The macro runs inside an Excel macro-enabled workbook (.xlsm).

## Project Structure

```
WeeklyBests.bas          # VBA source (single file — the entire application)
Weekly-Bests.xlsm        # Excel workbook containing the compiled macro
data/                    # Sample/test data (DartConnect .xlsx exports)
output/                  # Generated output (currently unused)
src/                     # Reserved for future use (empty)
README.md                # End-user and admin documentation
```

### Key Files

| File | Purpose |
|------|---------|
| `WeeklyBests.bas` | All VBA source code. This is the ONLY code file. |
| `data/DC - Week 9.xlsx` | Sample DartConnect export for manual testing |
| `Weekly-Bests.xlsm` | The distributable Excel workbook with the macro embedded |

## Build / Deploy

There is no build system. The workflow is:

1. Edit `WeeklyBests.bas` in your editor
2. Open `Weekly-Bests.xlsm` in Excel
3. Press **Alt+F11** (Win) or **Option+F11** (Mac) to open the VBA Editor
4. Replace the contents of the `WeeklyBests` module with the updated `.bas` file
5. Save the workbook

**There is no automated build, lint, or test pipeline.**

### Important: No `Attribute` Lines

Do NOT include `Attribute VB_Name = "..."` or any other `Attribute` lines in
`WeeklyBests.bas`. These are metadata lines Excel generates when *exporting* a
module, but they cause a syntax error when pasting code back into the VBA Editor
manually. The `.bas` file should start directly with the comment header.

### Cross-Platform Compatibility

The macro must work on **both Mac and Windows** Excel. Key constraint:
- Do NOT use `Application.FileDialog` — it is not supported on Mac Excel.
- Use `Application.GetOpenFilename` instead (works on both platforms).

## Testing

Manual testing only. To verify changes:

1. Open `Weekly-Bests.xlsm` in Excel and enable macros
2. Run `GenerateWeeklyBests` (via button or Alt+F8)
3. Select `data/DC - Week 9.xlsx` when prompted
4. Verify the "Weekly Bests" sheet shows correct top-3 results for:
   - Men's Highest Average (1DA)
   - Men's Highest Checkout (HDO)
   - Women's Highest Average (1DA)
   - Women's Highest Checkout (HDO)
   - Junior awards (only if gender "U" rows exist in the data)

### Expected Data Format

The DartConnect export must have this column layout (row 1 = headers):

| Col | Header | Type | Notes |
|-----|--------|------|-------|
| A | Last | String | Player last name |
| B | First | String | Player first name |
| C | Gender | String | `M` = Male, `F` = Female, `U` = Junior |
| D | Team | String | Team name |
| E | Darts Thrown | Long | Total darts thrown |
| F | Points Scored | Long | Total points scored |
| G | 1DA | (ignored) | Formula column — macro computes 1DA directly |
| H | 3DA | (ignored) | 3-dart average, not used |
| I | HDO | Variant | Highest checkout — may be empty or numeric |

## Code Style Guidelines

### General

- **`Option Explicit`** is mandatory at the top of every module
- VBA dialect: Excel VBA (Microsoft Office)
- No external dependencies or references beyond the default Excel object library

### Naming Conventions

| Element | Convention | Examples |
|---------|-----------|----------|
| Sub/Function names | PascalCase | `GenerateWeeklyBests`, `UpdateTop3D`, `WriteHeading` |
| Local variables | camelCase | `lastName`, `dartsThrown`, `hasJunior` |
| Parameters | camelCase | `newVal`, `newName`, `ws` |
| Array variables | camelCase with `()` | `vals()`, `names()`, `teams()` |
| Constants | Not used yet — use UPPER_SNAKE_CASE if added |

### Comments and Documentation

- Every Sub/Function gets a comment block header using this format:
  ```vba
  ' -----------------------------------------------------------
  ' Brief description of what this does.
  ' Additional notes if needed.
  ' -----------------------------------------------------------
  Sub MySubName()
  ```
- The module starts with a file-level comment block explaining purpose and usage
- Inline comments use `'` with a space, placed on the line above (not inline)
- Section separators within long subs use `' ----- Section Name -----`

### Formatting

- **Indentation**: 4 spaces (no tabs)
- **Line continuation**: Use `_` for long lines, align continuation reasonably
- **Blank lines**: One blank line between Subs/Functions; blank lines to separate
  logical sections within a Sub
- **Variable declarations**: Group all `Dim` statements at the top of the Sub,
  organized by purpose with comment groups

### Type Declarations

- Every variable MUST have an explicit `As <Type>` declaration
- Use `Long` (not `Integer`) for row counters and numeric IDs
- Use `Double` for computed averages
- Use `Variant` only when the cell value may be empty or non-numeric (e.g., HDO)
- Arrays are fixed-size with 0-based indexing: `Dim arr(2) As String` for 3 elements

### Error Handling

- Use `On Error Resume Next` / `On Error GoTo 0` only for "check if exists" patterns
  (e.g., checking if a worksheet exists)
- Do NOT use `On Error Resume Next` as a general error suppression strategy
- Validate data before processing (e.g., check `dartsThrown > 0` before dividing)

### Sub/Function Patterns

- Use `Call` keyword when invoking Subs: `Call UpdateTop3D(...)`
- Use `ByRef` explicitly when a parameter must be modified by the callee
- Helper Subs are placed ABOVE the main entry-point Sub
- The main entry point (`GenerateWeeklyBests`) is the LAST Sub in the module

### Excel Interaction

- Wrap long operations with `Application.ScreenUpdating = False/True`
- Wrap operations that might trigger prompts with `Application.DisplayAlerts = False/True`
- Always restore both to `True` before exiting the main Sub
- Close source workbooks with `SaveChanges:=False` when opened read-only
- Use `MsgBox` for user-facing completion/error messages

### Data Processing Pattern

- Top-3 tracking uses parallel sorted arrays (vals, names, teams) with insertion sort
- Separate helper Subs exist for Double vs Long value types (`UpdateTop3D` / `UpdateTop3L`)
- Gender-based branching uses `Select Case` on the Gender column value
- Row iteration starts at 2 (skipping the header row)

## Architecture Notes

The macro follows a simple pipeline:

```
File Picker -> Open Source Workbook -> Iterate Rows -> Track Top-3 Per Category
-> Close Source -> Create/Clear Results Sheet -> Write Results -> Notify User
```

All logic lives in a single module. If the project grows, consider splitting into:
- A data-reading module
- A computation/ranking module
- A presentation/output module
