#!/usr/bin/env python3
"""
vspd_to_excel.py - Convert Shimadzu LabSolutions UV-Vis .vspd files to Excel (or CSV).

Extracts the full-precision (64-bit float) wavelength and absorbance data
stored inside a .vspd file, plus the metadata recorded with it, and writes
an .xlsx workbook: metadata block at the top, data in two columns below.

Works on Windows, macOS and Linux (pure Python, no Shimadzu software needed).

Requirements (one-time install):
    pip install olefile openpyxl

Usage:
    python vspd_to_excel.py sample.vspd                 -> sample.xlsx next to it
    python vspd_to_excel.py sample.vspd -o out.xlsx     -> chosen output name
    python vspd_to_excel.py sample.vspd --format csv    -> sample.csv instead
    python vspd_to_excel.py a.vspd b.vspd c.vspd        -> one .xlsx per file
    python vspd_to_excel.py "C:\\UVVis-Data\\Data"       -> every .vspd in folder
    python vspd_to_excel.py                             -> file picker (if Tk available)

Format notes (reverse-engineered from LabSolutions UV-Vis 1.14 / UV-2600i):
  * A .vspd is an OLE2 / Compound File (same container as old .doc/.xls).
  * Each spectrum lives in
        DataStorageN/DataSetGroup/DataSetM/DataSpectrumStorage/Data/
    with "X Data.K" (wavelength, nm) and "Y Data.K" (ordinate) as
    little-endian float64 arrays.
  * Strings are MFC CArchive CStrings (1-byte length prefix, escalating
    to 2/4 bytes when the length byte is 0xFF).
  * Timestamps are OLE Automation dates (days since 1899-12-30, float64).
"""

from __future__ import annotations

import argparse
import csv
import struct
import sys
from datetime import datetime, timedelta
from pathlib import Path

try:
    import olefile
except ImportError:  # pragma: no cover
    sys.exit("Missing package 'olefile'. Install it with:  pip install olefile openpyxl")
try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    sys.exit("Missing package 'openpyxl'. Install it with:  pip install olefile openpyxl")


# --------------------------------------------------------------------------
# Low-level binary helpers
# --------------------------------------------------------------------------
class Reader:
    """Sequential little-endian reader for MFC-serialised streams."""

    def __init__(self, data: bytes, encoding: str = "cp1252"):
        self.d = data
        self.p = 0
        self.enc = encoding

    def remaining(self) -> int:
        return len(self.d) - self.p

    def _take(self, n: int) -> bytes:
        if self.p + n > len(self.d):
            raise ValueError("unexpected end of stream")
        b = self.d[self.p:self.p + n]
        self.p += n
        return b

    def i32(self) -> int:
        return struct.unpack("<i", self._take(4))[0]

    def f64(self) -> float:
        return struct.unpack("<d", self._take(8))[0]

    def cstring(self) -> str:
        """MFC CArchive CString: length prefix of 1, 2 or 4 bytes.
        A 0xFF 0xFE 0xFF prefix marks a UTF-16 string."""
        unicode = False
        n = self._take(1)[0]
        if n == 0xFF:
            n = struct.unpack("<H", self._take(2))[0]
            if n == 0xFFFE:  # Unicode marker, then real length follows
                unicode = True
                n = self._take(1)[0]
                if n == 0xFF:
                    n = struct.unpack("<H", self._take(2))[0]
                    if n == 0xFFFF:
                        n = struct.unpack("<I", self._take(4))[0]
            elif n == 0xFFFF:
                n = struct.unpack("<I", self._take(4))[0]
        if unicode:
            return self._take(2 * n).decode("utf-16-le", errors="replace")
        return self._take(n).decode(self.enc, errors="replace")


def ole_date(value: float) -> datetime | None:
    """OLE Automation date -> datetime (None if implausible)."""
    if not (1.0 < value < 2958465.0):  # 1900 .. 9999
        return None
    return datetime(1899, 12, 30) + timedelta(days=value)


def read_stream(ole: olefile.OleFileIO, path: str) -> bytes | None:
    return ole.openstream(path).read() if ole.exists(path) else None


def doubles(raw: bytes) -> list[float]:
    n = len(raw) // 8
    return list(struct.unpack("<%dd" % n, raw[: n * 8]))


# --------------------------------------------------------------------------
# Metadata parsers (each is defensive: a failure only drops that block)
# --------------------------------------------------------------------------
def parse_dataset_header(raw: bytes, enc: str) -> dict:
    """DataSetHeaderInfo: data name, acquisition time, organisation,
    software, instrument, serial number, method file."""
    out: dict = {}
    r = Reader(raw, enc)
    try:
        out["Data Name"] = r.cstring()
        r.i32()
        dt = ole_date(r.f64())
        if dt:
            out["Acquired"] = dt
        r.i32(); r.i32()
        extra = r.cstring()
        if extra:
            out["Header Text"] = extra
        org = r.cstring()
        if org:
            out["Organization"] = org
        r.i32(); r.i32()
        out["Software"] = r.cstring()
        out["Software Version"] = r.cstring()
        out["Instrument Model"] = r.cstring()
        out["Instrument Series"] = r.cstring()
        r.i32()
        r.cstring()  # model repeated
        out["Instrument Serial No."] = r.cstring()
        r.i32()
        method = r.cstring()
        if method:
            out["Method File"] = method
    except (ValueError, struct.error):
        # Layout differs from the known one: fall back to a string scan
        out.setdefault("Header Strings", "; ".join(scan_strings(raw, enc)))
    return out


def scan_strings(raw: bytes, enc: str, min_len: int = 3) -> list[str]:
    """Fallback: find length-prefixed printable strings anywhere."""
    found, i = [], 0
    while i < len(raw):
        n = raw[i]
        if min_len <= n < 0xFF and i + 1 + n <= len(raw):
            chunk = raw[i + 1:i + 1 + n]
            if all(32 <= c < 127 or c >= 160 for c in chunk):
                found.append(chunk.decode(enc, errors="replace"))
                i += 1 + n
                continue
        i += 1
    return found


def parse_history(raw: bytes, enc: str) -> list[tuple[datetime | None, str]]:
    """DataSetHistory: repeated [int, int, OLE date, int, user, message]."""
    entries, r = [], Reader(raw, enc)
    try:
        while r.remaining() >= 21:
            r.i32(); r.i32()
            dt = ole_date(r.f64())
            r.i32()
            user = r.cstring()
            msg = r.cstring()
            entries.append((dt, f"{msg} [{user}]" if user else msg))
    except (ValueError, struct.error):
        pass
    return entries


def parse_spectrum_header(raw: bytes) -> dict:
    """DataHeader/Header Info: start, end, interval (nm) as float64."""
    if not raw or len(raw) < 24:
        return {}
    start, end, step = struct.unpack("<3d", raw[:24])
    return {"Start Wavelength (nm)": start, "End Wavelength (nm)": end,
            "Data Interval (nm)": abs(step)}


def parse_summary_comment(ole: olefile.OleFileIO) -> str | None:
    try:
        meta = ole.get_metadata()
    except Exception:
        return None
    c = meta.comments
    if isinstance(c, bytes):
        cp = meta.codepage or 1252
        try:
            c = c.decode("cp%d" % cp, errors="replace")
        except LookupError:
            c = c.decode("latin-1", errors="replace")
    return c.strip("\x00 ") or None if c else None


# --------------------------------------------------------------------------
# File reader
# --------------------------------------------------------------------------
def read_vspd(path: Path, encoding: str = "cp1252") -> dict:
    if not olefile.isOleFile(str(path)):
        raise ValueError(f"{path.name} is not a valid .vspd (OLE compound) file")

    with olefile.OleFileIO(str(path)) as ole:
        file_meta = {"Source File": path.name}
        comment = parse_summary_comment(ole)
        if comment:
            file_meta["Comment"] = comment
        name = read_stream(ole, "DataStorage1/DataStorageName")
        if name:
            try:
                file_meta["Storage Name"] = Reader(name, encoding).cstring()
            except ValueError:
                pass

        # Locate every DataSet storage holding spectra
        dataset_paths = sorted({
            "/".join(e[:e.index("DataSpectrumStorage")])
            for e in ole.listdir(streams=True, storages=False)
            if "DataSpectrumStorage" in e
        })

        datasets = []
        for ds in dataset_paths:
            meta = dict(file_meta)
            hdr = read_stream(ole, f"{ds}/DataSetHeaderInfo")
            if hdr:
                meta.update(parse_dataset_header(hdr, encoding))
            spec_hdr = read_stream(ole, f"{ds}/DataSpectrumStorage/DataHeader/Header Info")
            meta.update(parse_spectrum_header(spec_hdr))
            hist = read_stream(ole, f"{ds}/DataHistoryStorage/DataSetHistory")
            history = parse_history(hist, encoding) if hist else []

            # X/Y pairs: "X Data.1", "Y Data.1", possibly .2, .3 ...
            data_dir = f"{ds}/DataSpectrumStorage/Data"
            idx = sorted({
                e[-1].split(".", 1)[1]
                for e in ole.listdir(streams=True, storages=False)
                if "/".join(e[:-1]) == data_dir and e[-1].startswith("X Data.")
            }, key=lambda s: int(s) if s.isdigit() else s)
            for k in idx:
                xr = read_stream(ole, f"{data_dir}/X Data.{k}")
                yr = read_stream(ole, f"{data_dir}/Y Data.{k}")
                if xr is None or yr is None:
                    continue
                x, y = doubles(xr), doubles(yr)
                n = min(len(x), len(y))
                m = dict(meta)
                m["Number of Points"] = n
                label = ds.split("/")[-1] + (f".{k}" if len(idx) > 1 else "")
                datasets.append({"label": label, "meta": m, "history": history,
                                 "x": x[:n], "y": y[:n]})
    if not datasets:
        raise ValueError(f"No spectrum data found in {path.name}")
    return {"datasets": datasets}


# --------------------------------------------------------------------------
# Excel writer
# --------------------------------------------------------------------------
def _exact_float_writer() -> None:
    """openpyxl writes numbers with "%.16g", which can drop the last bit of a
    float64. Use repr() (shortest exact round-trip) so the workbook holds the
    instrument's values bit-for-bit."""
    from math import isinf, isnan
    import openpyxl.compat.strings as cs
    original = cs.safe_string

    def safe_string(value):
        if isinstance(value, float) and not (isnan(value) or isinf(value)):
            return repr(value)
        return original(value)

    cs.safe_string = safe_string
    for modname in ("openpyxl.cell._writer", "openpyxl.compat"):
        mod = sys.modules.get(modname)
        if mod is None:
            try:
                mod = __import__(modname, fromlist=["_"])
            except ImportError:
                continue
        if getattr(mod, "safe_string", None) is original:
            mod.safe_string = safe_string


try:
    _exact_float_writer()
except Exception:  # never fatal; worst case is 16-digit precision
    pass

BOLD = Font(bold=True)
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")


def write_sheet(ws, ds: dict, sort_ascending: bool) -> None:
    row = 1
    ws.cell(row, 1, "Metadata").font = Font(bold=True, size=12)
    row += 1
    for key, val in ds["meta"].items():
        ws.cell(row, 1, key).font = BOLD
        c = ws.cell(row, 2, val)
        if isinstance(val, datetime):
            c.number_format = "yyyy-mm-dd hh:mm:ss"
        c.alignment = Alignment(horizontal="left")
        row += 1

    if ds["history"]:
        row += 1
        ws.cell(row, 1, "History").font = Font(bold=True, size=12)
        row += 1
        for dt, msg in ds["history"]:
            c = ws.cell(row, 1, dt)
            if dt:
                c.number_format = "yyyy-mm-dd hh:mm:ss"
            c.alignment = Alignment(horizontal="left")
            ws.cell(row, 2, msg)
            row += 1

    row += 1
    for col, title in enumerate(("Wavelength (nm)", "Absorbance"), start=1):
        c = ws.cell(row, col, title)
        c.font = BOLD
        c.fill = HEAD_FILL
    header_row = row
    pairs = list(zip(ds["x"], ds["y"]))
    if sort_ascending:
        pairs.sort(key=lambda p: p[0])
    for x, y in pairs:
        row += 1
        ws.cell(row, 1, x).number_format = "0.0##"
        # Full float64 is stored; the format just shows plenty of digits.
        ws.cell(row, 2, y).number_format = "0.000000000000"

    ws.freeze_panes = ws.cell(header_row + 1, 1)
    ws.column_dimensions[get_column_letter(1)].width = 26
    ws.column_dimensions[get_column_letter(2)].width = 60


def to_excel(parsed: dict, out_path: Path, sort_ascending: bool = False) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    for ds in parsed["datasets"]:
        title = (ds["meta"].get("Data Name") or ds["label"])[:31]
        for bad in '[]:*?/\\':
            title = title.replace(bad, "_")
        base, i = title, 2
        while title in used:
            title = f"{base[:28]}_{i}"
            i += 1
        used.add(title)
        write_sheet(wb.create_sheet(title), ds, sort_ascending)
    wb.save(str(out_path))


def to_csv(parsed: dict, out_path: Path, sort_ascending: bool = False) -> list[Path]:
    """Write one CSV per spectrum: metadata, history, then the data columns.
    UTF-8 with BOM (Excel-friendly); floats written with repr(), which is the
    shortest form that reads back as the identical float64."""
    datasets = parsed["datasets"]
    written, used = [], set()
    for ds in datasets:
        path = out_path
        if len(datasets) > 1:
            tag = str(ds["meta"].get("Data Name") or ds["label"])
            for bad in '<>:"/\\|?*':
                tag = tag.replace(bad, "_")
            name, i = f"{out_path.stem}_{tag}", 2
            while name.lower() in used:
                name, i = f"{out_path.stem}_{tag}_{i}", i + 1
            used.add(name.lower())
            path = out_path.with_name(name + out_path.suffix)

        def num(v: float) -> str:
            r = repr(v)
            return r[:-2] if r.endswith(".0") else r  # 598.0 -> 598

        def fmt(v):
            if isinstance(v, datetime):
                return v.strftime("%Y-%m-%d %H:%M:%S")
            if isinstance(v, float):
                return num(v)
            return "" if v is None else v

        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh, lineterminator="\r\n")
            w.writerow(["Metadata"])
            for k, v in ds["meta"].items():
                w.writerow([k, fmt(v)])
            if ds["history"]:
                w.writerow([])
                w.writerow(["History"])
                for dt, msg in ds["history"]:
                    w.writerow([fmt(dt), msg])
            w.writerow([])
            w.writerow(["Wavelength (nm)", "Absorbance"])
            pairs = list(zip(ds["x"], ds["y"]))
            if sort_ascending:
                pairs.sort(key=lambda p: p[0])
            for x, y in pairs:
                w.writerow([num(x), num(y)])
        written.append(path)
    return written


# --------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------
def collect_inputs(items: list[str]) -> list[Path]:
    files: list[Path] = []
    for it in items:
        p = Path(it).expanduser()
        if p.is_dir():
            files += sorted(q for q in p.iterdir() if q.suffix.lower() == ".vspd")
        elif p.is_file():
            files.append(p)
        else:
            print(f"Not found: {p}", file=sys.stderr)
    return files


def pick_files_gui() -> list[str]:
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception:
        return []
    root = tk.Tk()
    root.withdraw()
    names = filedialog.askopenfilenames(
        title="Select .vspd file(s)",
        filetypes=[("Shimadzu UV-Vis spectrum", "*.vspd"), ("All files", "*.*")])
    root.destroy()
    return list(names)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Convert Shimadzu LabSolutions UV-Vis .vspd files to Excel "
                    "with full-precision absorbance data.")
    ap.add_argument("inputs", nargs="*", help=".vspd file(s) or folder(s)")
    ap.add_argument("-o", "--output",
                    help="output .xlsx path (single input) or output folder")
    ap.add_argument("--ascending", action="store_true",
                    help="sort rows by increasing wavelength "
                         "(default: instrument scan order)")
    ap.add_argument("-f", "--format", choices=("xlsx", "csv"), default="xlsx",
                    help="output format (default xlsx). CSV gives one file per "
                         "spectrum, metadata at the top")
    ap.add_argument("--encoding", default="cp1252",
                    help="text encoding of metadata strings (default cp1252; "
                         "e.g. cp932 for Japanese-language installs)")
    args = ap.parse_args(argv)

    inputs = args.inputs or pick_files_gui()
    if not inputs:
        ap.print_help()
        return 1
    files = collect_inputs(inputs)
    if not files:
        print("No .vspd files to convert.", file=sys.stderr)
        return 1

    out_opt = Path(args.output).expanduser() if args.output else None
    failures = 0
    for f in files:
        ext = "." + args.format
        if out_opt and len(files) == 1 and out_opt.suffix.lower() in (".xlsx", ".csv"):
            out = out_opt.with_suffix(ext)
        elif out_opt:
            out_opt.mkdir(parents=True, exist_ok=True)
            out = out_opt / (f.stem + ext)
        else:
            out = f.with_suffix(ext)
        try:
            parsed = read_vspd(f, args.encoding)
            if args.format == "csv":
                outs = to_csv(parsed, out, args.ascending)
            else:
                to_excel(parsed, out, args.ascending)
                outs = [out]
            n = sum(len(d["x"]) for d in parsed["datasets"])
            print(f"OK   {f.name} -> {', '.join(str(o) for o in outs)}  ({n} points)")
        except PermissionError:
            failures += 1
            print(f"FAIL {f.name}: cannot write {out} (is it open in Excel?)",
                  file=sys.stderr)
        except Exception as e:  # keep going with the other files
            failures += 1
            print(f"FAIL {f.name}: {e}", file=sys.stderr)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
