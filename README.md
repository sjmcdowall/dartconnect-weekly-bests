# DartConnect Weekly Best Awards Generator

Reads a DartConnect weekly export (.xlsx) and produces a summary of the six weekly best awards:

- Men's Highest Average (1DA)
- Men's Highest Checkout (HDO)
- Women's Highest Average (1DA)
- Women's Highest Checkout (HDO)
- Junior's Highest Average (1DA)  *(only shown if juniors are in the data)*
- Junior's Highest Checkout (HDO)

Results are written to a "Weekly Bests" sheet inside the generator workbook.

---

## One-Time Setup (done once by the administrator)

These steps are done **once** to create the `Weekly Bests Generator.xlsm` file,
which is then sent to the end user.

1. Open **Microsoft Excel** (Mac or Windows).
2. Create a new blank workbook.
3. Press **Alt + F11** (Windows) or **Option + F11** (Mac) to open the VBA editor.
4. In the menu, go to **Insert → Module**.
5. Open `WeeklyBests.bas` from this folder in a text editor, select all, and paste it into the module.
6. Close the VBA editor.
7. *(Optional)* On Sheet1, type "Click below to generate the weekly awards:" in cell A1,
   then insert a button: **Insert → Shapes → Rectangle**, draw it, right-click it,
   choose **Assign Macro**, and select `GenerateWeeklyBests`.
8. Save the file as **`Weekly Bests Generator.xlsm`** (Excel Macro-Enabled Workbook).
9. Send `Weekly Bests Generator.xlsm` to the end user.

---

## End User Instructions (Windows)

1. Save your DartConnect weekly export (e.g. `DC - Week 9.xlsx`) anywhere on your computer.
2. Open **`Weekly Bests Generator.xlsm`**.
   - If Excel shows a yellow security bar saying *"Macros have been disabled"*,
     click **Enable Content**.
3. Click the **"Generate Weekly Bests"** button.
4. A file browser will open — navigate to and select your DC weekly export file.
5. The **"Weekly Bests"** sheet will be created (or updated) with the results.
6. You can run this again each week — it will always overwrite the previous results.

---

## Data Format

The macro expects the DartConnect export to have the following columns
(in this order, with a header row):

| Col | Header         | Notes                          |
|-----|----------------|-------------------------------|
| A   | Last           | Player last name               |
| B   | First          | Player first name              |
| C   | Gender         | F = Female, M = Male, U = Junior |
| D   | Team           | Team name                      |
| E   | Darts Thrown   | Total darts thrown this week   |
| F   | Points Scored  | Total points scored            |
| G   | 1DA            | Formula column (ignored)       |
| H   | 3DA            | 3-dart average (not used)      |
| I   | HDO            | Highest dart out (checkout)    |

> The 1DA is computed directly from Points Scored ÷ Darts Thrown,
> so the formula in column G is ignored.

---

## Project Files

| File                  | Description                                      |
|-----------------------|--------------------------------------------------|
| `WeeklyBests.bas`     | VBA source code — paste into Excel VBA editor    |
| `data/`               | Sample/test data files                           |
| `README.md`           | This file                                        |
