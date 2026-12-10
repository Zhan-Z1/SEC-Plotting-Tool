# SEC Plotting Tool · User Guide

A small utility for turning ÄKTA / UNICORN size-exclusion chromatography (SEC) exports
into publication-ready figures.
**Double-click the exe and it runs — no Python, no internet connection.**

Author: ZHAN

---

## Getting started

1. Put `SEC_Plotting_Tool.exe` in any folder (e.g. `D:\tools\`)
2. Double-click it. The first launch takes 2–5 seconds (the system is unpacking it);
   later launches are much faster
3. **Drag your UNICORN export onto the window** (anywhere on the window accepts a drop)

Supported formats: `.csv` `.asc` `.xlsx` `.xlsm`

Release the file and the tool starts plotting on its own.

---

## Reading the interface

**Left — file list**

| Column | Meaning |
|---|---|
| File | data file name |
| Load position (mL) | `auto` = the data is already zeroed, nothing to do; `needs input` (in red) = the tool couldn't determine it, **double-click and type a value** |
| Legend label | the name shown on the figure; double-click to edit |
| Legend colour | double-click to open a palette, click a swatch to change |

Drop several files at once and they're auto-named First purification / Second purification …

**Right — preview**

A thumbnail of the result appears as soon as plotting finishes. Click entries in the
"Generated files" list to switch previews; double-click to open one in your system viewer.

---

## About "load position"

This is the part of the tool that's most particular, and the easiest place to go wrong.

**Load position = the volume coordinate at which the sample actually entered the column**,
not the point where the UV trace jumps back to zero.

A sudden drop to zero on the UV trace is an **Autozero** — that's just the detector being
re-zeroed, and it has nothing to do with when the sample entered the column.
Confuse the two and your apex positions shift by 1–2 mL, which invalidates everything
downstream.

The tool decides for itself:

- The data file has an Injection channel marker → use it
- The trace starts near 0, the first reading is close to 0, and the total span is under
  30 mL → treat as "already zeroed", no offset applied
- Neither condition holds → **it does not guess.** It flags the row in red as
  "needs input" and waits for you to supply the value

Type the value and press Enter; plotting continues automatically.

---

## What you get

Output goes to an `output/` folder **next to the exe** by default (you can change this).

For each data file:

```
SEC_<name>_A280.pdf         the curve
SEC_<name>_A280_peak.pdf    with apex line and numeric annotation
```

Drop in multiple files with "Overlay multiple files" checked and you also get:

```
SEC_overlay_<a>_vs_<b>.pdf            two runs overlaid, annotated with Δ apex
SEC_overlay_<a>_vs_<b>_aligned.pdf    apex-aligned, for comparing peak shape
```

Plus one `SEC_data.xlsx` containing the curve data and a summary of key metrics for
each run.

Figures are **vector PDF** — drop them into PowerPoint, Illustrator, or Inkscape and they
scale without blurring, and the fonts stay editable.
The `_preview\` folder inside the output directory is just a thumbnail cache for the
interface; delete it any time, it affects nothing.

---

## Handy details

- **Uncheck "Plot on drop"** to switch to manual mode: drop files, then press "Plot" yourself
- **Right-click the file list** to batch-clear load positions, reuse the last value,
  rename legends by index or filename, or restore the default palette
- **Change column**: pick S75 or S200 from the dropdown
- **Change output location**: click "Browse…" and pick a folder

---

## FAQ

**Double-click does nothing / the window flashes and disappears?**
First confirm it's Windows 10 or 11, 64-bit. On an older system, or if antivirus
intervened, try right-click → "Run as administrator".
It may also be the SmartScreen prompt — click "More info" → "Run anyway".

**Drag-and-drop doesn't work?**
Click the large box in the window and use the file dialog instead; the result is the same.

**The apex position doesn't match what I reported before?**
Check the load position first. That's the only place a systematic offset can come from;
nothing else will do it.

**Chinese characters render as boxes?**
Your system is missing the Microsoft YaHei font. Windows 10/11 normally has it;
very stripped-down installs may need it added.

**The apparent molecular weight comes out much larger than expected?**
That's normal and usually means nothing. The tool uses a **globular-protein** calibration
curve; proteins with extended or disordered regions have a larger hydrodynamic radius,
travel faster through the column, and therefore read high. **This alone does not mean
the protein is an oligomer.** To assess oligomerisation, look at whether the position
matches where an oligomer would elute, whether the peak broadened (sigma), and whether
the peak split.

---

## Data safety

The program runs **completely offline**. It does not connect to the network, does not
upload anything, and performs all computation locally. Output files go only to the
directory you choose.

---

## Contact

- Email: **zhaoyb21@qq.com**
- Repository: https://github.com/Zhan-Z1/SEC-Plotting-Tool

Click "About" at the bottom right of the window → "Copy diagnostics", and send me that
text along with your question. It contains your OS version, program version, which files
you loaded, and the recent operation log — far easier to diagnose from than a screenshot.

Both the email and the repository link in the About window are clickable; clicking opens
your mail client or browser.
