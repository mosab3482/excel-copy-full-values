# Copy full values from Excel

**Copy cells with the numbers they really hold, not the rounded figures Excel shows.**
One shortcut, **Ctrl+Shift+C**, next to the usual Ctrl+C. Free, open source, a single VBA module, nothing to install
system-wide.

![Ctrl+C copies 2.46, Ctrl+Shift+C copies 2.46044164037855](docs/images/how-it-works.svg)

---

## Contents

- [The problem](#the-problem)
- [What this macro does](#what-this-macro-does)
- [Install (once, about two minutes)](#install-once-about-two-minutes)
- [Use](#use)
- [What exactly is copied](#what-exactly-is-copied)
- [Troubleshooting](#troubleshooting)
- [How it works](#how-it-works)
- [Security](#security)
- [License](#license)

---

## The problem

When you copy cells with **Ctrl+C**, Excel puts the numbers on the clipboard **the way they are displayed**. A cell
formatted with two decimals that holds `2.46044164037855` is copied as `2.46`.

Excel does keep the full value on the clipboard, but only in its own private formats ("XML Spreadsheet", BIFF), which
only Excel and a few desktop programs can read. **Web pages cannot read those formats at all**, and no browser setting
or browser extension on its own changes that. So every web application, online form or database screen you
paste into receives the rounded text, and the precision is silently lost.

The usual workaround is to widen the number format before every copy, then put it back. This macro removes that step.

## What this macro does

**Ctrl+Shift+C** copies the selected block as plain tab-separated text (the same shape as Ctrl+C), but each number is
written with **every digit Excel can show** (15 significant digits, the same as in the formula bar). You paste with the
normal **Ctrl+V**, anywhere: a web page, Word, Notepad, another workbook, a database tool.

- The workbook is not changed: formats, values and formulas stay exactly as they are.
- Works on any workbook once installed in your **Personal Macro Workbook** (a hidden workbook Excel opens at start-up).
- Numbers always use a `.` decimal point and plain notation (`0.0000001`, never `1E-07`), whatever the Windows language,
  so the receiving side never has to guess.

## Install (once, about two minutes)

Download [`src/FullValueCopy.bas`](src/FullValueCopy.bas) (on that page: the **Download raw file** button), then:

> Prefer slides? Every click with its own picture, including the shortcut, is in an 18-slide PowerPoint guide:
> [`docs/Copy-Full-Values-Guide.pptx`](docs/Copy-Full-Values-Guide.pptx).

### 1. Create the Personal Macro Workbook

Skip this step if you already have one (it shows as **VBAProject (PERSONAL.XLSB)** in step 2).

In Excel: **View > Macros > Record Macro...**, set **Store macro in** to **Personal Macro Workbook**, click **OK**.
Then straight away **View > Macros > Stop Recording**. Nothing needs to be recorded: this only creates the workbook.

![View > Macros menu with Record Macro](docs/images/01-record-macro.png)

### 2. Open the VBA editor

Press **Alt+F11**. In the **Project** pane on the left you now see **VBAProject (PERSONAL.XLSB)** next to your open
workbooks.

![The Project pane with VBAProject (PERSONAL.XLSB) selected](docs/images/02-personal-workbook.png)

### 3. Import the module

Right-click **VBAProject (PERSONAL.XLSB)** and choose **Import File...**, then pick `FullValueCopy.bas`.

> Import it into **PERSONAL.XLSB**, not into your own workbook: a normal `.xlsx` file cannot keep macros, and a macro
> stored there would only work in that one file.

![Right-click menu of VBAProject (PERSONAL.XLSB) with Import File...](docs/images/03-import-file.png)

### 4. Check, close and save

A **Modules** folder appears under PERSONAL.XLSB with the module **FullValueCopy** in it. (The empty `Module1` left by
step 1 can be removed: right-click it > **Remove Module1** > **No**.)

![PERSONAL.XLSB now has a Modules folder](docs/images/04-module-imported.png)

Close the VBA editor. **When you close Excel, answer Save** to the question about the Personal Macro Workbook,
otherwise the import is lost.

The shortcut **Ctrl+Shift+C** is assigned by the import itself, and works on every keyboard language (Arabic, Russian,
Greek...) from the next time Excel starts. To check it or choose another key:
**View > Macros > View Macros**, select `PERSONAL.XLSB!CopyFullValues`, **Options...**.

## Use

1. Select the cells in Excel.
2. Press **Ctrl+Shift+C**. The status bar briefly confirms: *Copied 18 cells with full values.*
3. Paste where you need the figures with **Ctrl+V**.

That is all. Ctrl+C keeps working as before for everything else (formats, formulas, pasting inside Excel).

## What exactly is copied

| In the cell | Ctrl+C copies | Ctrl+Shift+C copies |
|---|---|---|
| `2.46044164037855` shown as `2.46` | `2.46` | `2.46044164037855` |
| `1234567.891` shown as `1,234,568` | `1,234,568` | `1234567.891` |
| `0.0000001` shown as `1.00E-07` | `1.00E-07` | `0.0000001` |
| `0.125` shown as `13%` | `13%` | `0.125` |
| a formula `=A1/3` | its shown result | its full result |
| text | the text | the text (quoted, as Excel does, if it holds a tab, line break or quote) |
| `#N/A`, `#DIV/0!` | as shown | as shown |
| empty | empty | empty |

Rules for the selection:

- **One block at a time.** A selection of several separate blocks (made with Ctrl+click) is refused with a message.
- **Hidden rows and columns are left out**, also rows hidden by a filter, so the paste matches what you see.
- **Whole columns or rows** (for example C:E) stop at the last used cell instead of a million empty lines.
- Percentages and dates are copied as their stored number (`0.125`, `45658`), which is what they really are in Excel.

## Troubleshooting

**Nothing happens on Ctrl+Shift+C.**
Check the shortcut under **View > Macros > View Macros > Options...**. Make sure Excel was saved and reopened after the
install, and that `PERSONAL.XLSB` still has the module (Alt+F11).

**On a non-Latin keyboard the shortcut selects other cells, or pastes old text.**
That is a version of the module from before 25 December 2026: its shortcut was tied to the letter C, which an Arabic
keyboard does not type. Remove the old `FullValueCopy` module, import the current file, save and restart Excel.

**"Macros in this workbook are disabled" / the Personal Macro Workbook does not open.**
Macros are blocked by a security setting or by your organisation's policy. The Personal Macro Workbook lives in Excel's
start-up folder (`XLSTART`), which Excel normally trusts; if your IT department blocks all macros, ask them to allow it,
or use the manual way below.

**Manual way, without the macro.**
Select the cells, press **Ctrl+1 > Number > Custom**, type `0.##############` and click **OK**. Excel now shows (and so
copies) every digit. Copy, **paste first**, and only then press **Ctrl+Z** in Excel to get the short display back:
changing the format while the copy is pending empties the clipboard.

**Excel for Mac or Excel on the web.**
Not supported: the macro uses the Windows clipboard directly. It needs Excel 2010 or newer for Windows, 32-bit or 64-bit.

## How it works

The module is about 200 lines of plain VBA, easy to read in [`src/FullValueCopy.bas`](src/FullValueCopy.bas):

1. It reads the selection's stored values (`Range.Value2`), the raw numbers Excel keeps, independent of the cell format.
2. Each number is turned into text with VBA's `Str$`, which always uses a `.` decimal point and keeps 15 significant
   digits, the same precision Excel shows in the formula bar. An exponent (`1E-07`) is written out in full (`0.0000001`).
3. The cells are joined with tabs and line breaks, exactly the layout Ctrl+C uses, so any program that accepts a paste
   from Excel accepts this one.
4. The text is placed on the Windows clipboard as Unicode text through the standard Win32 clipboard functions
   (`OpenClipboard`, `SetClipboardData`). No helper object, no reference to set, no add-in.

## Security

- The macro **reads only the cells you selected** and **writes only to the clipboard**.
- It opens no files, writes no files, makes no network connection and changes nothing in your workbook.
- It runs only when you press the shortcut.
- The whole source is in one readable file: review it before importing, as you should with any macro.

## License

[MIT](LICENSE): free to use, change and share, at work or at home.
