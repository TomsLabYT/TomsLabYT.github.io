# VSPD to Excel Converter

Convert Shimadzu LabSolutions UV-Vis `.vspd` spectrum files to **Excel (.xlsx)** or **CSV**, keeping the full 64-bit precision of the absorbance data (the instrument's own CSV export rounds to 3 decimals), along with the file's metadata and history.

**Use it in your browser:** `https://<username>.github.io/` (or `https://<username>.github.io/<repo>/`)

## Features

- Add files with a button or by drag-and-drop; each appears in a table with its title, start/end wavelength, data interval, number of points, acquisition date and an auto-scaled preview graph.
- Click a preview for a full-size chart that shows exact wavelength and absorbance values on hover.
- Save as `.xlsx` (one sheet per spectrum) or `.csv` (one file per spectrum). Each output has the metadata at the top, then two columns: Wavelength (nm) and Absorbance.
- In Chrome and Edge you can pick an output folder. Other browsers save to the Downloads folder.

## Privacy

Everything runs client-side in your browser. The page has a Content-Security-Policy that blocks all network requests, so your data files are never uploaded anywhere. It also works offline: save `index.html` and open it directly.

## Files

| File | Purpose |
|---|---|
| `index.html` | The complete web app (single self-contained file, no external libraries) |
| `vspd_to_excel.py` | Equivalent command-line converter (Python 3.9+, `pip install olefile openpyxl`) |

### Command-line usage

```
python vspd_to_excel.py sample.vspd                  # -> sample.xlsx
python vspd_to_excel.py sample.vspd --format csv     # -> sample.csv
python vspd_to_excel.py path/to/folder -o out_dir    # convert every .vspd in a folder
python vspd_to_excel.py --help
```

## Format notes

A `.vspd` file is an OLE2 compound document. Spectra are stored under
`DataStorage1/DataSetGroup/DataSetN/DataSpectrumStorage/Data/` as `X Data.1` (wavelength, nm)
and `Y Data.1` (ordinate) little-endian float64 arrays. Metadata strings are MFC `CString`s, and
timestamps are OLE Automation dates. The format was reverse-engineered from files written by
LabSolutions UV-Vis 1.14 on a UV-2600i, so measurement settings other than the wavelength range
aren't exported because their meaning isn't confirmed.

The second column contains the stored ordinate values, which are absorbance for scans run in Abs mode.
