# FormulaJump: project rules

FormulaJump is an Excel add-in (VBA, `.xlam`). Double-click a formula cell, see each linked cell, and choose which one to go to.

## Rule 1: view-only, always

**FormulaJump must never change a workbook.** It is a viewer that helps the user find where numbers come from. This rule comes before any feature.

- Never write values, formulas, formats, names, comments, shapes, sheets or sheet visibility.
- Never save a workbook. Open other workbooks read-only, and only when the user chooses that link.
- Draw highlights, menus and buttons as windows on top of Excel. Never colour cells or add shapes or conditional formats.
- Don't put Excel into edit mode to highlight text in the formula bar.
- Don't evaluate functions that could have side effects. Only the known functions listed in `SAFE_FUNCTIONS` may be evaluated.
- If a feature can't be built within this rule, don't build it. Explain why instead.
- `test/viewonly.ps1` enforces this. It must pass before every release. Never weaken it to make a change pass.

Moving the selection, scrolling and switching sheets are allowed. When a source workbook is opened, Excel itself may refresh linked values, as it does when the user opens that file by hand.

## Working on it

- Code is in `src`. `build.ps1` creates `FormulaJump.xlam`. VBA needs Windows (CRLF) line endings.
- Tests: `test/viewonly.ps1` (nothing changes), `test/test.ps1` (reading formulas), `test/make-workbook.ps1` (creates the test workbook and checks every formula), `test/ui.ps1` (real double-clicks and screenshots).
- Run `test/ui.ps1` by itself: it needs the keyboard focus. The other tests can run at the same time.
- Run tests in their own Excel instance. Never touch an Excel window the user has open.
- Keep names, emails, employer details and real file paths out of the repository and the add-in file.
- The public project is https://github.com/kmcodeprod/FormulaJump. Ask before publishing a release.
