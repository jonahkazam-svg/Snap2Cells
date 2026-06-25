# Snap2Cells

Turn a **screenshot of a financial report into a live, editable Excel table — in place.**

Paste a picture of a financial statement onto a sheet, select it, and click **Picture to Table** on the **Snap2Cells** ribbon tab. The picture is replaced by real, formula-ready cells — parentheses-negatives, thousands separators, indented sub-items, bold totals, percentages. The original screenshot slides aside so you can verify; any low-confidence cell is highlighted.

No more re-typing numbers off a screenshot.

## Install (one line)

Open **Windows PowerShell** and paste:

```powershell
irm https://raw.githubusercontent.com/jonahkazam-svg/Snap2Cells/main/install.ps1 | iex
```

Close Excel first. It compiles a small Excel add-in and registers it (~30–60s; Excel may flash open/closed — that's the build driving Excel's VBA, and it's normal).

Prefer not to use the terminal? Download the repo, then double-click **`Install Snap2Cells.bat`**.

## First use

1. Open Excel → **Snap2Cells** tab → **API Key** → paste your OpenAI API key (stored only on your PC, in `%APPDATA%\Snap2Cells\key.txt`).
2. Paste a screenshot of a financial table onto a sheet (Ctrl+V an image).
3. Click the picture once to select it.
4. Click **Picture to Table**.

## How it works

1. The ribbon add-in (`.xlam`) exports the selected picture to a PNG.
2. A bundled PowerShell engine sends it to an OpenAI vision model and gets back a structured grid.
3. The add-in writes the numbers into the cells where the picture was, with finance formatting, and moves the original screenshot to the side for verification.

The engine is **embedded inside the add-in** and written to `%TEMP%` at runtime, so the installed add-in is fully self-contained.

> Accuracy note: vision extraction is excellent on clean tables but not infallible on dense or low-resolution screenshots. The original screenshot is kept beside the result and uncertain cells are highlighted — glance at those before relying on the numbers.

## Requirements

- Windows + Microsoft Excel desktop (2016 / 2019 / Microsoft 365).
- An [OpenAI API key](https://platform.openai.com/api-keys).

## Uninstall

Excel → File → Options → Add-ins → *Manage: Excel Add-ins* → **Go…** → untick **Snap2Cells**. Then delete `%APPDATA%\Microsoft\AddIns\Snap2Cells.xlam`.

## License

MIT — see [LICENSE](LICENSE).
