# FormulaJump

**Double-click an Excel formula and choose which linked cell to go to.**

FormulaJump is a free add-in for Excel on Windows. It is an early version, so please [report anything that goes wrong](https://github.com/kmcodeprod/FormulaJump/issues).

![Double-clicking an XLOOKUP opens a list of its cells. Each one lights up in the formula. Jumping to the output cell and clicking Return goes back to the list.](docs/simple.gif)

## The problem

Take this formula:

```
=ROUND(G30*Mortgage!$B$13,2)-2.04
```

It uses two cells: `G30` and `B13` on the Mortgage sheet. Excel can be set to follow links when you double-click, but here it only takes you to `G30`. To check the other number, you have to find it by hand or copy each part of the formula into its own cell. That gets slow with long formulas and links to other workbooks.

## What FormulaJump does

Double-click a cell with a formula, or select it and press **Ctrl+Shift+J**:

- **One link:** you go straight there.
- **Several links:** a list shows each one with its current value. Move through it with the mouse or arrow keys, then click, press Enter or press its number.
- **What each link is for:** every function has its own box, and each link shows its argument name, such as `lookup_value` or `sum_range`. A function inside another one sits in a box inside a box, so you can see where each one ends.
- **Every part of the formula:** an argument that is typed into the formula, such as `0` or `"East"`, has its own row with what it gives, so nothing is left out. A cell with something typed next to it, such as `B4 + 1`, is shown whole with its result. Only rows with a cell can be chosen.
- **See what you're picking:** the matching part of the formula lights up in orange in Excel's formula bar, and so does the cell if it's on the same sheet.
- **What each cell holds:** a symbol shows whether the cell has a formula (ƒx), a typed value (#) or an error (!), so you can see which link causes an error and where the trail ends. Ranges and closed workbooks have no symbol.
- **The result of each function:** the top right of each box shows what the function gives.
- **How the parts add up:** the sign between two parts shows whether they are added, subtracted, multiplied or divided, with any number typed next to it, such as `× 2`. A line under the list shows the whole sum, such as `$3,200 - 10 x $180 = $1,400`. The part for the box you are on lights up.
- **Output:** for VLOOKUP, HLOOKUP, LOOKUP, XLOOKUP, INDEX, OFFSET and INDIRECT, an **Output** line gives the cell the function picked. That cell isn't written in the formula.
- **Rows added:** for SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVERAGEIF, AVERAGEIFS, MAXIFS and MINIFS, a line gives the cells that matched, and going to it selects just those cells.
- **Which branch was used:** for IF, IFS, CHOOSE, SWITCH, IFERROR and IFNA, the parts that weren't used are grey.
- **Going back:** click the **Return** button under the cell you landed on (under the last one, if there are several), or press **Ctrl+Shift+Backspace**. The list opens again, so you can go straight to the next link.
- **On and off:** the **FormulaJump** tab in Excel has a button to switch it off and on, plus two options.

### A longer formula

This is the list for a formula that subtracts one SUMIFS times a VLOOKUP from another SUMIFS:

![Three boxes with their results and the signs between them. The line at the bottom shows $3,200 - 10 x $180 = $1,400.](docs/sum.png)

This one has an XLOOKUP inside a SUMIFS inside an IF. The list shows which rows the SUMIFS added up, which cell the XLOOKUP picked, and which part of the IF wasn't used.

![A list with a box for each function. Rows added selects the three rows the SUMIFS used, and Return goes back to the list.](docs/advanced.gif)

### The FormulaJump tab

![The FormulaJump tab](docs/tab.png)

It works with:

- cells and ranges on the same sheet or other sheets
- other workbooks, including closed ones, which open at the right cell
- named ranges, tables and spill ranges

If a link is broken because its cells, sheet or table were deleted, the list says so. If a cell is in a hidden or filtered row, FormulaJump tells you.

## It never changes your workbook

FormulaJump only shows and jumps. It never edits values, formulas, formatting or sheets, and never saves a file. The orange highlights and the Return button are drawn on top of Excel, not in your sheet. If a link goes to a hidden sheet, it tells you and leaves the sheet hidden.

An automatic test checks this by comparing every part of a workbook file before and after using the add-in.

A linked workbook opens normally, as if you had opened it yourself, so you can edit and save it. FormulaJump never does either.

When you open a linked workbook, Excel itself may refresh the linked numbers to that file's current values, just as it does when you open the file yourself.

## Install

You need desktop Excel for Windows. It has been tested on 64-bit Microsoft 365.

1. Download [FormulaJump.xlam](https://github.com/kmcodeprod/FormulaJump/releases/latest/download/FormulaJump.xlam).
2. Move the file to Excel's startup folder. To open it, paste `%APPDATA%\Microsoft\Excel\XLSTART` into the File Explorer address bar.
3. Restart Excel. The **FormulaJump** tab appears.
4. **Recommended if you haven't already:** stop double-clicks from editing cells. Go to **File > Options > Advanced** and, under **Editing options**, untick **Allow editing directly in cells**. FormulaJump works either way, but with this unticked, double-clicking never opens a cell for editing by accident. It applies to every workbook. To edit a cell, press **F2** or use the formula bar.

Excel opens every file in its startup folder when it starts, and it trusts that folder, so there is nothing to unblock or tick. On a work computer, your IT team may need to allow add-ins.

**To check for updates:** click **Check for updates** on the FormulaJump tab. It opens the download page in your browser. If the latest version there is newer than the one shown on the tab, download it.

**To update:** close Excel, then replace the file with the new one.

**If you installed an earlier version through File > Options > Add-ins:** untick **FormulaJump** there, close Excel and delete `FormulaJump.xlam` from `%APPDATA%\Microsoft\AddIns` before you follow the steps above. Excel can't open two copies at once.

## Uninstall

1. Close Excel.
2. Delete `FormulaJump.xlam` from `%APPDATA%\Microsoft\Excel\XLSTART`. Double-clicking works as it did before.
   If you want to edit cells by double-clicking again, tick **Allow editing directly in cells** under **File > Options > Advanced**.

To switch it off without removing it, click **FormulaJump is on** on the FormulaJump tab.

## It doesn't slow Excel down

FormulaJump does nothing until you double-click a cell or press its shortcut. It has no background work and never recalculates your workbook. A test compares Excel with the add-in on and off, covering large recalculations and macros that change thousands of cells.

## Known limits

- If another add-in also uses Ctrl+Shift+J, only one of them gets it.
- Double-clicking a formula that has links no longer edits the cell. Press **F2** to edit.
- The exact cell of a lookup isn't listed when its source workbook is closed, or when the lookup uses a custom function or a name made by LET.
- In a formula with many slow functions, only the output cells and matching rows found in the first quarter of a second are listed.
- **Rows added** lists up to 50 separate groups of cells, and says so when there are more. It isn't shown for closed workbooks, for names made by LET, or when a condition is a list such as `{"a","b"}`.
- A function's result isn't shown when it gives a list, uses a custom function, a closed workbook or a name made by LET, or takes too long to work out.
- What a typed part gives isn't shown when it is a list, uses a custom function or a name made by LET, or when the workbook still has to be recalculated.
- The sum under the list is shown for formulas that calculate with numbers, up to three lines long. If the parts don't give the same answer as the cell, or the workbook still has to be recalculated, no results are shown.
- The branch an IF used isn't marked when its test is very large, or uses a custom function or a name made by LET.
- The Return button goes away when you select another cell, and doesn't follow the cell when you scroll. **Ctrl+Shift+Backspace** still works.
- Links between files in a personal OneDrive work. Links to files on SharePoint haven't been tested yet.
- Dark Excel themes and screen scaling other than 100% haven't been tested yet.
- Excel may clear its Undo history when a linked workbook is opened. Jumping within open workbooks keeps it.
- It doesn't work in Excel for the web, and hasn't been tested on a Mac.

## Planned

- Test links to SharePoint files
- Test on more versions of Excel

## Privacy

FormulaJump collects no data and has no online service. It opens another workbook only when you choose a link to it. **Check for updates** only opens a web page in your browser; FormulaJump itself never goes online.

## Suggest a change

Found a bug or have an idea? [Open an issue](https://github.com/kmcodeprod/FormulaJump/issues). Please don't attach confidential workbooks. A made-up formula that shows the problem is enough.

To change the code, fork this repository and open a pull request. The code is in `src`. `build.ps1` builds the add-in, `test/viewonly.ps1` proves nothing in a workbook changes, `test/test.ps1` and `test/explain.ps1` check how formulas are read, `test/sum.ps1` checks the results and sums, `test/ui.ps1` tests real double-clicks, `test/speed.ps1` checks that Excel stays fast, and `test/privacy.ps1` checks that no personal details are published. Changes that let the add-in edit a workbook won't be accepted. Building needs **Trust access to the VBA project object model** turned on in Excel's Trust Center. Turn it off again when you're done.

## Licence

[MIT](LICENSE)
