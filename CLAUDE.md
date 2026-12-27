# FormulaJump: project rules

FormulaJump is an Excel add-in (VBA, `.xlam`). Double-click a formula cell, see each linked cell, and choose which one to go to.

## Rule 1: view-only, always

**FormulaJump must never change a workbook.** It is a viewer that helps the user find where numbers come from. This rule comes before any feature.

- Never write values, formulas, formats, names, comments, shapes, sheets or sheet visibility.
- Never save a workbook. Open another workbook only when the user chooses that link. It opens normally, not read-only, so the user can work in it; FormulaJump itself still never changes or saves it.
- Draw highlights, menus and buttons as windows on top of Excel. Never colour cells or add shapes or conditional formats.
- Don't put Excel into edit mode to highlight text in the formula bar.
- Don't evaluate functions that could have side effects. Only the known functions listed in `SAFE_FUNCTIONS` may be evaluated.
- If a feature can't be built within this rule, don't build it. Explain why instead.
- `test/viewonly.ps1` enforces this. It must pass before every release. Never weaken it to make a change pass.

Moving the selection, scrolling and switching sheets are allowed. When a source workbook is opened, Excel itself may refresh linked values, as it does when the user opens that file by hand.

## Rule 2: nothing personal goes to GitHub

**No personal information and no information about the computer may be published**: not in the code, the add-in file, screenshots, test files, commit messages, releases, issues or pull requests.

- This covers names, emails, employer and client names, user names, computer names, file paths, network details, account ids and keys. Use made-up names and numbers in examples.
- `test/privacy.ps1` must pass before every push, and `test/privacy.ps1 -Public` must pass after every push or release. Never weaken it, and never write the private details it looks for into a file that gets uploaded.
- It can't read pictures. Look at every screenshot before adding it, and crop out title bars, account pictures and other windows.
- Build the add-in only with `build.ps1`, which removes the details Excel stores in the file. Never publish one saved by hand.
- Commit with the GitHub private address and in UTC (`TZ=UTC0 git commit`), so the time zone doesn't show.
- `.git/hooks/pre-push` runs the privacy test and blocks the push if it fails. A new copy of the project needs it again: copy `test/pre-push` there. Extra private words go in `.git/private-words.txt`, which is never uploaded.
- If something does leak, tell the user at once. Deleting it in a new commit isn't enough, because the old version stays in the history.

## Rule 3: Excel must stay fast

**Workbooks must not get slower because of FormulaJump.** Consider speed in every change, not afterwards.

- Do nothing while the user works normally: no timers, no background loops, no recalculation, no scanning of sheets or workbooks. Only a double-click, Ctrl+Shift+J, Return or the FormulaJump tab may start work.
- The only event that is always on is the double-click. Anything else is on only while the Return button shows.
- Read only the cells the formula links to. Never loop over cells, and never read a whole range to show a count or a symbol.
- Limit work that could be slow, such as `LOOKUP_SECONDS` for exact lookup cells.
- Release everything afterwards: windows, graphics and links to the user's cells.
- `test/speed.ps1` compares Excel with FormulaJump on and off. It must pass for every change to `src`. Never raise a limit to make a change pass. Tell the user the before and after numbers when they change noticeably.

## Working on it

- Code is in `src`. `build.ps1` creates `FormulaJump.xlam`. VBA needs Windows (CRLF) line endings.
- Tests: `test/viewonly.ps1` (nothing changes), `test/test.ps1` (reading formulas), `test/explain.ps1` (argument names, IF branches, SUMIF rows), `test/links.ps1` (broken links, hidden cells, closed files, files with the same name, the text in the formula bar), `test/marks.ps1` (the symbols in the list, and Ctrl+Shift+J), `test/sum.ps1` (the result of each function, the signs between boxes and the sum), `test/pictures.ps1` (pictures of the list), `test/animations.ps1` (the two GIFs on the project page), `test/make-workbook.ps1` (creates the test workbook and checks every formula), `test/ui.ps1` (real double-clicks and screenshots), `test/ui-return.ps1` (Return, Back, frozen rows, the options and the real Ctrl+Shift+J), `test/bar.ps1` (the formula bar keeps Excel's look), `test/tab.ps1` (the FormulaJump tab), `test/privacy.ps1` (rule 2), `test/speed.ps1` (rule 3).
- Run `test/ui.ps1`, `test/ui-return.ps1`, `test/tab.ps1` and `test/speed.ps1` one at a time: the first three take the keyboard, so the user's typing could land in them; the last needs a quiet PC.
- Never copy the screen in a test: it can show the user's private windows. `[N]::Screen` pictures only the test Excel. Prefer off-screen windows (`$xl.Left=-2500`).
- The highlight in the formula bar tints a picture of Excel's own bar. Don't redraw its text or cover more than its text box. The other tests can run at the same time.
- Run tests in their own Excel instance. Never touch an Excel window the user has open.
- The public project is https://github.com/kmcodeprod/FormulaJump. Ask before publishing a release.
