# Gil’s Excel Auditor

A free precedent and dependent tracer for Excel, with the keyboard formatting shortcuts financial modelers use all day. It runs on Windows and Mac as a single VBA add-in, `Auditor.xlam`.

Website, with install steps and the full shortcut list: **https://excelauditor.innerfield.com/**

## What it does

- **Ctrl+Shift+{** (or Ctrl+[) on any cell lists every cell the formula uses, in the order it appears in the formula. As you move through the list, it highlights each reference in the formula and takes you to the cell, even on another sheet or in another open workbook. It resolves and follows `INDIRECT` references.
- **Ctrl+Shift+}** (or Ctrl+]) does the same for dependents: every cell that uses this one.
- Formatting shortcuts: number, percent, multiple and year format cycles; blue or black; autocolor for inputs, formulas and links; fill, border and alignment cycles; border toggles on the arrow keys.
- A Settings dialog to turn any shortcut off, change its key, and edit the number formats and colors.

It is inspired by DealMaven FastTrack, the add-in a generation of bankers learned to model with in the 2000s. It isn’t affiliated with DealMaven or Microsoft.

## Install

Download [`Auditor.xlam`](Auditor.xlam), then:

**Windows:** move the file to a folder you’ll keep. Right-click it, choose **Properties**, tick **Unblock** and click **OK**. In Excel, go to **File > Options > Add-ins**, choose **Manage: Excel Add-ins**, click **Go**, then **Browse**, pick the file and make sure it’s ticked.

**Mac:** move the file to a folder you’ll keep. In Excel, choose **Tools > Excel Add-ins**, click **Browse**, pick the file and make sure it’s ticked. If Excel asks about macros, choose **Enable Macros**.

Works with Excel 2010 to 365 on Windows (32- and 64-bit) and Excel 2016 to 365 on Mac. It doesn’t run in Excel on the web, iPad or iPhone, which can’t run VBA.

## Check it before you enable it

Enabling macros from someone you don’t know is a fair thing to be wary of. Everything the add-in does is in [`src/`](src), and the code in `Auditor.xlam` isn’t locked: in Excel, press **Alt+F11** on Windows (or choose **Tools > Macro > Visual Basic Editor** on a Mac) to read it before you use it.

What the code does and doesn’t do:

- **No network access.** Nothing in it downloads, uploads or contacts any server.
- **No files or other programs.** It doesn’t read or write files, run shell commands, start other programs, or change other VBA projects.
- **Settings** are saved with VBA’s built-in `SaveSetting`, which uses a per-user registry key on Windows (`HKEY_CURRENT_USER\Software\VB and VBA Program Settings\Excel Auditor`) and a preferences file on Mac. **Reset everything** in Settings removes them.
- **Windows system calls:** three functions (`GetDC`, `ReleaseDC`, `GetDeviceCaps`) that read the screen’s scaling, so the tracer dialog can be placed beside the traced cell.
- **Workbook changes:** only what you ask for, such as a number format, a color, a border, collapsing groups, or inserting rows with the Insert macro. The tracer uses Excel’s own Trace Precedents and Trace Dependents arrows and clears them when it closes.

### Verify the download

SHA-256 of `Auditor.xlam`:

```
44f9da0f0312a280feece631eeab77563d3f1273d535cada92d612317aef7fd6
```

Check it with `certutil -hashfile Auditor.xlam SHA256` on Windows or `shasum -a 256 Auditor.xlam` on a Mac.

## What’s in this repository

| File | What it is |
|---|---|
| `Auditor.xlam` | The add-in. This is the file to install. |
| `src/modAudit.bas` | The tracer’s entry points, plus small helpers: collapse and expand groups, insert rows, show a formula’s result. |
| `src/modRefs.bas` | Parses a formula into its references, in order, and resolves `INDIRECT`. |
| `src/dlgAudit.frm` | The tracer dialog’s code: the list, highlighting, navigation and placement. |
| `src/modFormats.bas` | The formatting shortcuts and cycles. |
| `src/modKeys.bas` | Registers the keyboard shortcuts and stores the settings. |
| `src/frmSettings.frm` | The Settings dialog’s code. |
| `src/modRibbon.bas` | Callbacks for the Auditor ribbon tab. |
| `src/ThisWorkbook.cls` | Sets up the shortcuts when the add-in loads and removes them when it closes. |
| `src/customUI14.xml` | The ribbon definition: the Auditor tab and the group on the Formulas tab. |

The files in `src/` are the code extracted from `Auditor.xlam`, so they can be read and compared in a browser. The two `.frm` files hold the dialogs’ code; their layouts live inside the add-in. To change the add-in, edit it in the VBA editor and save from there, then update `src/` and the checksum to match.

## Feedback

Open an issue on this repository with bugs or ideas, especially any formula the tracer gets wrong.

## License

[MIT](LICENSE).
