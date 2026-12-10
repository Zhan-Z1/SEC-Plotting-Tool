# SEC Plotting Tool

Plotting and quantification for ÄKTA/UNICORN size-exclusion chromatography (SEC) runs.
Drop in exported data files, get two figures and one data table.

Two ways to use it: **GUI** (recommended — just drag files in) and **command line**
(for batch runs or scripting).

Author: ZHAN · Version 1.1.0

---

## Just want to use it, not read code

Download `SEC_Plotting_Tool.exe` from [Releases](../../../Releases) and double-click it.
Windows 10 / 11 64-bit. **No Python installation, no internet connection needed.**

First launch takes 2–5 seconds (the single-file executable unpacks itself), then it's fast.
If Windows shows a SmartScreen warning, click "More info" → "Run anyway".

For how to use the interface, what the parameters mean, and what files it outputs, see
**[USER_GUIDE.md](USER_GUIDE.md)**.

---

## The one rule this tool is built around

> **The zero point is never guessed. If it's missing, the tool refuses to plot and asks you to confirm it.**

That's the whole premise. Everything below follows from it.

---

## GUI (recommended)

**Easiest path**: double-click `SEC_Plotting_Tool.exe`. It's a single-file program —
copy it anywhere on a Windows 10/11 (64-bit) machine and it runs,
**no Python, no internet**.

From source instead:

```bash
python sec_gui.py
```

The window has two columns:

**Left — controls**

1. Drag `.xlsx` / `.csv` / `.asc` files onto the top box (**the whole window accepts drops**;
   you can also click it to browse)
2. "Plot on drop" is checked by default: **files start processing as soon as you release them**,
   no button press needed
3. Files appear in the list. The **"Load position" column** shows one of:
   - `auto` — the data is already zeroed at injection, nothing to do
   - `12.00` — a value you entered yourself
   - `needs input` (in red) — the tool can't determine it; double-click and type it,
     then press Enter and plotting continues automatically
4. **"Legend label"** column: double-click to rename. Drag in several files at once and
   they're auto-named First / Second purification …
5. **"Legend colour"** column: double-click to open a colour palette, click a swatch to change
   (affects this figure only, never written back to the data file)
6. Pick a column model, toggle "Overlay multiple files", choose an output directory
7. To drive it manually, uncheck "Plot on drop" and press **Plot**

**Right — preview**

The thumbnail appears as soon as plotting finishes, and scales with the window.
In the "Generated files" list below, click an entry to switch previews,
double-click to open it in your system's default viewer.

Drag in two or more files with "Overlay multiple files" checked and you also get
an absolute-volume overlay plus a peak-aligned overlay.

Right-click the file list for shortcuts: clear all load positions (back to auto-detect),
reuse the last value, change legend colours, rename legends by index or by filename,
restore the default palette.

The bottom-right corner credits **Made by ZHAN**; the window title and the executable's
file properties carry the author information too.

---

## Building a standalone exe to share

**Always build in a clean venv.** In a shared environment that has cv2 / botocore /
panel / bokeh installed, PyInstaller pulls all of them in through the dependency chain
and the output can end up several times larger than it needs to be.

```bash
# one-time environment setup
python -m venv .venv-pack
.venv-pack\Scripts\python.exe -m pip install -r requirements.txt pyinstaller

# build
.venv-pack\Scripts\python.exe build_exe.py
```

Takes about a minute and produces **`dist/SEC_Plotting_Tool.exe` — one self-contained file**.
That exe:

- Needs **no** Python install and **no** internet on the target machine
- Opens with a double-click, no black console window, orange chromatogram icon
- Drag-and-drop works fully (`tkinterdnd2`'s `tkdnd` directory is bundled wholesale)
- Writes output to an `output/` folder **next to the exe**, never to a temp directory
- Shows author **ZHAN** and version 1.1.0 in its file properties

When sharing, **the exe alone is enough** — it is fully self-contained, and a clean
folder containing nothing but `SEC_Plotting_Tool.exe` plus a data file passes both
self-checks above. The build script also drops the Chinese user guide into `dist/`
next to it, which you can send along for the person's convenience.

The first launch unpacks to a temp directory; 2–5 seconds is normal. Subsequent launches
are faster because the system has cached it.

### Verifying a build actually works

The exe has two built-in self-checks, so you can confirm dependencies are intact
without touching the UI:

```bash
# full pipeline: read data -> render PDF -> write xlsx
SEC_Plotting_Tool.exe --selftest sample\demo_sec_trace.csv output-dir

# UI components only: drag-and-drop module, 4-column table, scrollbar, CJK font
SEC_Plotting_Tool.exe --uicheck
```

Both must print `OK` for the build to count as good. `--uicheck` matters most —
it catches things like `tkdnd` failing to bundle (drag-and-drop silently breaks),
which only shows up on someone else's machine.

---

## Running from source

```bash
python -m pip install -r requirements.txt
python sec_gui.py                                                    # GUI
python sec_plot.py sample\demo_sec_trace.csv --zero auto --out ./out  # command line
```

`sample/demo_sec_trace.csv` is **synthetic** demo data (two Gaussians summed into a peak),
there only to exercise the pipeline. It contains no real experimental results.

---

## Command line

```bash
# single run, data already zeroed at injection (starts near 0)
python sec_plot.py run1.csv --out ./plots

# single run, data in raw coordinates (load position must be given explicitly)
python sec_plot.py run2.xlsx --zero 12.00 --out ./plots

# multiple runs overlaid (order = legend order)
python sec_plot.py a.xlsx b.csv --zero 12.00,auto \
    --label "First run" "Second run" --out ./compare

# not sure where the load point is? produce a diagnostic plot first
python sec_plot.py a.xlsx --diag --out ./diag
```

Quote paths that contain spaces.

Dependencies: see `requirements.txt` (`numpy` `matplotlib` `openpyxl` `pillow` `tkinterdnd2`).
Neither `scipy` nor `pymupdf` is needed.

---

## Supported file formats

| Format | Delimiter | Columns | Notes |
|---|---|---|---|
| `.csv` | comma | 8–9 | UNICORN default export |
| `.asc` | tab | 11 | older export, includes a Cond channel |
| `.xlsx` | — | varies | may contain description rows and both raw/revised coordinate sets |

**Channels are located by header text, never by hard-coded column index.**
Headers `UV 1_280` / `UV 2_260` / `Fraction` / `Injection` / `Cond` are all recognised
automatically, and the preceding channel-name row and the `ml` unit row are skipped.

If an xlsx contains both "raw coordinates" and "revised coordinates" for
Fraction/Injection, the **second set** is used (the revised one), because it is already
in the same coordinate frame as the UV trace.

---

## How the zero point is decided

```
1. Injection channel has a non-empty label  -> use it (the instrument's recorded load position)
2. Trace starts near 0, first |A280| < 3, span < 30 mL  -> treat as already zeroed, no offset
3. Anything else  -> refuse to plot, emit a diagnostic figure, require an explicit --zero
```

**When case 3 happens**: the data still carries the "program start" coordinate frame
(starts at 0, but the run spanned 48 mL — more than two column volumes). The UV trace then
shows a step like `12.33 -> 0.00` — that's an Autozero, not an injection.

The diagnostic plot marks every single-step jump above 3 mAU and labels which one is the
Autozero.

In the GUI, case 3 turns that row's load position red and shows "needs input"; pressing
Plot is blocked and lists which files are unresolved.

---

## What it outputs

For each run:

```
output/
├── SEC_<name>_A280.pdf        single trace (coloured per run)
├── SEC_<name>_A280_peak.pdf   with apex line + numeric annotation
└── SEC_data.xlsx              one curve sheet per run + a Summary sheet
```

With two or more runs (and overlay enabled):

```
├── SEC_overlay_<a>_vs_<b>.pdf            absolute-volume overlay, annotated with Δ apex
└── SEC_overlay_<a>_vs_<b>_aligned.pdf    apex-aligned, for comparing peak shape
```

**PDF only, no PNG** — vector output scales cleanly in PowerPoint / Illustrator and the
fonts remain editable.

Legends are placed top-right: a short line segment plus same-colour text, left-aligned
when multiple rows.

The terminal (or the GUI log) also prints: apex position/height, baseline, FWHM,
half-width ratio, Kav, apparent MW, two-Gaussian decomposition, segment integrals,
and a run-comparison table.

---

## Reading the quantitative metrics

| Metric | Meaning | Caveat |
|---|---|---|
| **FWHM** | full width at half maximum | reflects band broadening and whether the load was too large |
| **Half-width ratio** (left/right) | >1.3 means strong left skew (leading shoulder) | when the shoulder collapses this approaches 1.0 while FWHM barely moves |
| **Kav** | (Ve−V0)/(Vt−V0) | strongly column-dependent; you must select the right column |
| **Apparent MW** | back-calculated from Kav | **globular-protein calibration**; extended conformations read significantly larger |
| **Segment areas** | integrated over 8 / 11.8 / 16 / 19 mL cuts | shows how much sits in leading shoulder, main peak, tail |
| **A260/A280** | ratio within a segment | 0.55–0.65 for pure protein; >1.0 indicates nucleic acid |

---

## Column parameters

| Option | Vt | V0 | Calibration `log10(MW) = k·Kav + b` |
|---|---|---|---|
| S75 10/300 GL (default) | 24.0 | 8.0 | k = −1.791, b = 5.242 |
| S200 10/300 GL | 24.0 | 8.0 | k = −1.630, b = 5.850 (rough — calibrate it yourself) |

The S200 values are approximate literature figures; **calibrate with your own standards
before publishing anything based on them**. The S75 values come from the manufacturer's
calibration curve.

Override on the command line: `--vt 24.0 --v0 8.0`

---

## FAQ

**Q: It says it can't determine the load position. Now what?**
Look at the diagnostic plot from `--diag` and find where the UV trace begins to rise
(the load point is usually 1–2 mL before the rising edge). If you still can't tell,
check the UNICORN run record or the sample-loading volume in the method.
**Do not use the Autozero step.**

**Q: The apex position doesn't match what I reported before?**
Check the zero point first. That is the entire reason this tool exists.

**Q: No A260 when reading an xlsx?**
The xlsx needs the `UV 2_260` column pair. Some newer exports keep only UV280.

**Q: How do I change the colours?**
Edit `C_ORANGE` / `C_GREEN` in `sec_plot.py`. Defaults are orange `#E8704D` and green
`#559033`. The pairing is deliberate: in greyscale the orange sits around level 143 and
the green around 152, so they remain distinguishable in black-and-white printing.

---

## Contact

- Email: zhaoyb21@qq.com
- Repository: https://github.com/Zhan-Z1/SEC-Plotting-Tool

If something breaks, or you want a feature, send an email or open an issue.
If the tool produces a number you didn't expect, **paste in the "Copy diagnostics" block** —
it contains your OS, dependency versions, the file list, and recent log lines,
which is far easier to debug from than a screenshot.

---

## License

MIT License, see [LICENSE](LICENSE).
Use it, modify it, redistribute it — just keep the copyright notice.
