# Lab Tools

Browser-based tools for lab data. Each tool is a single self-contained HTML file that runs entirely in your browser, so no data is uploaded anywhere.

|Tool|What it does|
|-|-|
|[VSPD to Excel Converter](#vspd-to-excel-converter)|Converts Shimadzu UV-Vis `.vspd` spectra to Excel or CSV|
|[TLC Plate Analyzer](#tlc-plate-analyzer)|Measures Rf values and lane intensity profiles from photos of TLC plates|

\---

## VSPD to Excel Converter

Convert Shimadzu LabSolutions UV-Vis `.vspd` spectrum files to **Excel (.xlsx)** or **CSV**, keeping the full 64-bit precision of the absorbance data (the instrument's own CSV export rounds to 3 decimals), along with the file's metadata and history.

### Features

* Add files with a button or by drag-and-drop; each appears in a table with its title, start/end wavelength, data interval, number of points, acquisition date and an auto-scaled preview graph.
* Click a preview for a full-size chart that shows exact wavelength and absorbance values on hover.
* Save as `.xlsx` (one sheet per spectrum) or `.csv` (one file per spectrum). Each output has the metadata at the top, then two columns: Wavelength (nm) and Absorbance.
* In Chrome and Edge you can pick an output folder. Other browsers save to the Downloads folder.

### Format notes

A `.vspd` file is an OLE2 compound document. Spectra are stored under
`DataStorage1/DataSetGroup/DataSetN/DataSpectrumStorage/Data/` as `X Data.1` (wavelength, nm)
and `Y Data.1` (ordinate) little-endian float64 arrays. Metadata strings are MFC `CString`s, and
timestamps are OLE Automation dates. The format was reverse-engineered from files written by
LabSolutions UV-Vis 1.14 on a UV-2600i, so measurement settings other than the wavelength range
aren't exported because their meaning isn't confirmed.

The second column contains the stored ordinate values, which are absorbance for scans run in Abs mode.

\---

## TLC Plate Analyzer

Measure **Rf values** and **lane intensity profiles** from a photo or scan of one or more thin-layer chromatography plates. Select and straighten each plate, mark the baseline, solvent front, lanes and spots, then export the results as CSV and an annotated image.

### Workflow

1. **Open an image.** Click *Open image…*, drag a file onto the page, or paste with Ctrl+V. PNG, JPEG, WebP, GIF and BMP work. Images larger than 3200 px on their longest side are scaled down to keep the page responsive.
2. **Select the plates.** The *Plates* tool opens automatically and shows the whole photo, with pan and zoom.

   * Turn the whole photo with *Photo angle* (fine slider or 90° steps) so the plates stand roughly upright with the baseline at the bottom.
   * Drag from one corner of a plate to the opposite corner. For a tilted plate, use *Straighten* first: draw a line along its edge or baseline, and the next plate you draw follows that angle.
   * Or try *Auto-detect* (experimental) to find the plates automatically.
   * Drag a plate to move it, drag a corner to resize it, or set its angle with the slider and 90° buttons. The ▲ on each plate's label marks its top (solvent-front end).
   * With only one plate in the photo you can skip this step; the whole image is used.
3. **Press *Done*.** Each plate is cut out, straightened and shown side by side, with the rest of the photo left out. *Edit plates* takes you back at any time, and marks you've already made stay on their spots.
4. **Mark each plate.** Click with *Baseline* where the samples were applied and with *Solvent front* where the solvent stopped. Add lanes with Shift+click using the *Lane* tool (or *+ Add lane*), then click each spot with the *Spot* tool. All lines are dashed and can be dragged to fine-tune.
5. **Check the profile.** The intensity profile of the selected lane appears below the image. Spots in that lane show as markers you can drag to adjust, double-click to snap to the nearest peak, or add by double-clicking elsewhere on the plot.
6. **Export** the Rf table, the lane profile or an annotated image.

### Features

* **Multiple plates per photo**, each with its own angle, baseline, solvent front, lanes and spots.
* **Rf table** listing plate, lane, Rf and distance travelled for every spot. Click a row to select the spot; set a colour for a single spot or delete it.
* **Spot markers** drawn as open circles with an Rf label. You can change the colour, circle size, label size, number of decimals, label direction (horizontal or vertical) and label position (right, left, above or below the spot).
* **Intensity profile** of the selected lane, averaged across the lane width. Once a plate has both a baseline and a solvent front, the axis runs from Rf 0 to 1; until then it shows distance in pixels.
* **Profile settings:** choose whether spots are darker or lighter than the plate (for UV-quenching or fluorescent spots), add smoothing, and choose whether to measure the original or the adjusted image.
* **Brightness, contrast and invert** to make faint spots easier to see. By default these change only the display, not the measured profile.
* **Undo and redo** for every change, by button or keyboard.
* **Dark mode** that follows your system setting.

### Exports

|File|Contents|
|-|-|
|`<image>\_Rf.csv`|One row per spot: plate, lane, Rf, spot position, spot distance from baseline, solvent distance, baseline and front positions, and plate angle. Positions are in pixels of the cut-out plate. *Copy table* puts the same data on the clipboard for pasting into a spreadsheet.|
|`<image>\_plate<N>\_L<M>\_profile.csv`|The selected lane's intensity profile: Rf (or distance), plate row, and intensity.|
|`<image>\_annotated.png`|The cut-out plates side by side with baselines, solvent fronts and spot markers with their Rf labels. Lanes are not drawn.|

### How values are calculated

* **Rf** = (baseline − spot centre) ÷ (baseline − solvent front), measured along the plate's length after straightening.
* **Intensity** is the image luminance (0.299 R + 0.587 G + 0.114 B) averaged across the lane width for each row of the plate. In "darker than the plate" mode it is reported as 255 − luminance, so spots appear as peaks.
* **Snap to peak** finds the nearest local maximum of the lightly smoothed profile and refines it to sub-pixel precision with a parabolic fit.

### Automatic plate detection (experimental)

*Auto-detect* looks for rectangles that resemble TLC plates, including tilted ones, and adds them as ordinary plates you can move, resize, turn or delete. It works best with a uniform background and TLC plates that are not touching. Turn the photo first so the plates are roughly upright.

Known limits:

* Plates pressed together with no visible gap may come out as one box.
* A plate cut off by the photo edge is only found when complete plates elsewhere in the photo can be compared against it.
* Very small plates (under about 0.3% of the photo's area) are ignored.
* It was tuned on a limited set of photos, so check every box before pressing *Done*.

### Keyboard shortcuts

|Keys|Action|
|-|-|
|Ctrl+Z|Undo|
|Ctrl+Y or Ctrl+Shift+Z|Redo (⌘ on a Mac)|
|P / A|Plates: draw / straighten|
|Enter|Done with plates|
|V, B, F, L, S|Pan, Baseline, Solvent front, Lane, Spot|
|Delete|Remove the selected spot (or the selected plate, in the Plates tool)|
|Arrow keys|Nudge the selected spot (Shift: 10 px)|
|Space + drag, or right-drag|Pan with any tool|
|Scroll, + / −, 0|Zoom in and out, fit to window|



