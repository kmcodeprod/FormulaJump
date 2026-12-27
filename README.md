# FormulaJump

**Double-click an Excel formula and choose which linked cell to go to.**

FormulaJump is a free add-in for Excel on Windows. It is an early version, so please [report anything that goes wrong](https://github.com/kmcodeprod/FormulaJump/issues).

![Menu listing G30, Mortgage!B13 and Back](docs/menu.png)

## The problem

Take this formula:

```
=ROUND(G30*Mortgage!$B$13,2)-2.04
```

It uses two cells: `G30` and `B13` on the Mortgage sheet. Excel can be set to follow links when you double-click, but here it only takes you to `G30`. To check the other number, you have to find it by hand or copy each part of the formula into its own cell. That gets slow with long formulas and links to other workbooks.

## What FormulaJump does

Double-click a cell with a formula:

- **One link:** you go straight there.
- **Several links:** a menu lists each one with its current value. Click one, or press its number.
- **Going back:** press **Ctrl+Shift+Backspace**, or choose **Back** in the menu.

It works with:

- cells and ranges on the same sheet or other sheets
- other workbooks, including closed ones, which open read-only at the right cell
- named ranges, tables and spill ranges

FormulaJump doesn't change your formulas, and your workbooks stay normal `.xlsx` files.

## Install

You need desktop Excel for Windows. It has been tested on 64-bit Microsoft 365.

1. Download [FormulaJump.xlam](https://github.com/kmcodeprod/FormulaJump/releases/latest/download/FormulaJump.xlam).
2. Right-click the downloaded file and choose **Properties**. If you see **Unblock**, tick it, then click **OK**. Without this, Excel blocks the add-in because it came from the internet.
3. Move the file to your add-ins folder. To open it, paste `%APPDATA%\Microsoft\AddIns` into the File Explorer address bar.
4. In Excel, go to **File > Options > Add-ins**. Next to **Manage: Excel Add-ins**, click **Go**.
5. Tick **FormulaJump** and click **OK**. If it isn't listed, restart Excel and try again.
6. **Recommended if you haven't already:** stop double-clicks from editing cells. Go to **File > Options > Advanced** and, under **Editing options**, untick **Allow editing directly in cells**. FormulaJump works either way, but with this unticked, double-clicking never opens a cell for editing by accident. It applies to every workbook. To edit a cell, press **F2** or use the formula bar.

On a work computer, your IT team may need to allow add-ins.

**To update:** close Excel, then replace the file with the new one.

## Uninstall

1. In Excel, go to **File > Options > Add-ins**. Next to **Manage: Excel Add-ins**, click **Go**.
2. Untick **FormulaJump** and click **OK**. Double-clicking works as it did before.
   If you want to edit cells by double-clicking again, tick **Allow editing directly in cells** under **File > Options > Advanced**.
3. To remove it completely, close Excel and delete `FormulaJump.xlam` from `%APPDATA%\Microsoft\AddIns`.

## Known limits

- Double-clicking a formula that has links no longer edits the cell. Press **F2** to edit.
- For VLOOKUP, INDEX, OFFSET and similar, the menu lists the cells written in the formula, not the cell the lookup returns.
- Links to files on SharePoint or OneDrive haven't been tested yet.
- Excel may clear its Undo history when FormulaJump opens a workbook or unhides a sheet. This hasn't been tested yet.
- Opening a source workbook can update linked numbers to that file's current values, as usual in Excel.
- It doesn't work in Excel for the web, and hasn't been tested on a Mac.

## Planned

- Go to the exact cell a lookup returns
- Test links to SharePoint and OneDrive files
- Test on more versions of Excel

## Privacy

FormulaJump collects no data and has no online service. It opens another workbook only when you choose a link to it.

## Suggest a change

Found a bug or have an idea? [Open an issue](https://github.com/kmcodeprod/FormulaJump/issues). Please don't attach confidential workbooks. A made-up formula that shows the problem is enough.

To change the code, fork this repository and open a pull request. The code is in `src`. `build.ps1` builds the add-in, `test/test.ps1` runs the checks and `test/ui.ps1` tests a real double-click. Building needs **Trust access to the VBA project object model** turned on in Excel's Trust Center. Turn it off again when you're done.

## Licence

[MIT](LICENSE)
