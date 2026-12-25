<p align="center">
  <img src="docs/images/nightsheets.png" width="82" height="82" alt="">
</p>

<h1 align="center">NightSheets</h1>
<p align="center"><b>Dark pages for Word and dark cells for Excel 2016</b><br>
Windows x64 · Office x64 · Russian ribbon labels</p>

<p align="center">
  <a href="https://github.com/deniskolyakin77/NightSheets/releases/download/v2.0.5/NightSheets-Office-2.0.5-x64.msi"><b>Download MSI 2.0.5</b></a> ·
  <a href="https://github.com/deniskolyakin77/NightSheets/releases/tag/v2.0.5">Release and SHA-256</a> ·
  <a href="README.md">Русский</a>
</p>

NightSheets adds a dark view to the editing area in the desktop editions of Word and Excel. It runs inside Office. Your Windows theme, page colors, spreadsheet formatting and print settings stay as they are.

| Word 2016 | Excel 2016 |
| --- | --- |
| [![Word page with dark margins](docs/images/word.png)](docs/images/word.png) | [![Excel grid with a selected cell range](docs/images/excel.png)](docs/images/excel.png) |

### Install

1. Check **File → Account → About Word** or **About Excel** for **64-bit Office**. This build requires x64 Windows and x64 Office.
2. Save your work and close all Word and Excel windows.
3. Download the [MSI](https://github.com/deniskolyakin77/NightSheets/releases/download/v2.0.5/NightSheets-Office-2.0.5-x64.msi) and click **Установить** (Install). It installs for the current Windows user. The package is unsigned. You can compare the SHA-256 hash with [the published checksum](https://github.com/deniskolyakin77/NightSheets/releases/download/v2.0.5/SHA256SUMS.txt).
4. Open a document or workbook. The initial setting is Graphite. Updates preserve each application's preferences.

```powershell
Get-FileHash .\NightSheets-Office-2.0.5-x64.msi -Algorithm SHA256
```

### Use

| Action | Ribbon or keyboard |
| --- | --- |
| Toggle dark view | **Home → Тёмный лист** near Clipboard, or **Ctrl+Alt+F10** while editing |
| Select a palette | **View → Тёмные листы → Фон**. Choose Графит (Graphite), Ночь (Night) or Тёплый серый (Warm grey) |
| Shade the area outside a Word page | **View → Затемнять поля**. Clear it if the page edges look wrong at your zoom level |

A visible document keeps its dark background when you switch apps, use ribbon tabs, open a context menu or get a save prompt. The menus and dialogs retain their Office colors.

[Word context menu](docs/images/word-menu.png) · [Word save prompt](docs/images/word-save.png) · [Excel context menu](docs/images/excel-menu.png) · [Excel save prompt](docs/images/excel-save.png)

### Limitations and privacy

The filter also changes the on-screen colors of pictures, charts and fills. Toggle it off to check exact colors. A screen capture may include the filter. With Word margin shading enabled, the add-in samples narrow strips of screen pixels within the editor to locate page edges. It does not save these samples or send data over the network. Settings are stored under `HKCU\Software\NightSheets\Office`.

Tested on 64-bit Word and Excel 2016 with Windows 11 x64 and .NET Framework 4.8.1. Results on other versions, remote desktops and mixed-DPI displays may vary. Office x86, web apps and macOS are unsupported.

If the button is missing, restart Office and check **File → Options → Add-ins → Manage COM Add-ins → Go → Тёмные листы**. To uninstall, close Office and remove **Тёмные листы для Word и Excel** in Windows Settings.

[Build instructions in Russian](docs/BUILD.md) · [Test results in Russian](docs/TESTING.md) · [Report an issue](https://github.com/deniskolyakin77/NightSheets/issues)
