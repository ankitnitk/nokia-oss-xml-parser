# Nokia OSS XML Parser

A Windows desktop tool that converts Nokia OSS RAML XML configuration dumps into structured Excel workbooks (`.xlsx` / `.xlsb`), with optional 2G, 3G, 4G, and HW Inventory summary reports.

Built and maintained by **Ankit Jain**.

---

## Features

- **Multi-core parsing** — distributes work across all CPU cores via `ProcessPoolExecutor` (3–6× faster than single-threaded).
- **Shared String Table (SST)** — repeated string values stored once in `xl/sharedStrings.xml`; worksheet XML is 30–60% smaller for Nokia dumps with heavy enum/boolean repetition.
- **Sparse record flatten** — per-record work scales with filled params, not total columns; benefits wide sparse classes (e.g. WCEL, LNREL, ADJW).
- **Streaming write** — rows written to disk in batches; RAM stays flat regardless of output size.
- **Streaming ZIP assembly** — sheets copied into the xlsx zip in chunks; no full in-memory copy.
- **Nested ZIP support** — input can be `.xml`, `.xml.gz`, `.zip`, or ZIPs containing further ZIPs.
- **2G Summary report** — cell details (114 columns), BCF details, one-way ADCE neighbours, discrepant ADCE, co-site missing neighbours, frequency reuse, network statistics.
- **3G Summary report** — WCDMA cell details: RNC/WBTS/WCEL hierarchy, Admin State, LAC/RAC, PSC, UARFCN, Tilt, CPICH, PMAX.
- **4G Summary report** — LNBTS/LNCEL hierarchy, FDD/TDD split, EARFCNs, handover config, network statistics.
- **5G Summary report** — NRBTS/NRCELL hierarchy, NRARFCN bands, PCI/RSI, SSB & CSI-RS power, MIMO mode, beam set and edge angles.
- **HW Inventory report** — per-site unit counts (all states + working-only) and network-wide totals; columns grouped and colour-coded by hardware family (RMOD / BBMOD / SMOD / Others).
- **XLSB output** — optional Excel Binary format via hidden COM automation (smaller files, faster to open in Excel).
- **Config persistence** — MO class selection is saved between runs.

---

## Requirements

- Windows 10/11
- Python 3.10+ (to run from source)
- Dependencies: `python-calamine`, `openpyxl`, `xlsxwriter`
- For XLSB output: Microsoft Excel installed

---

## Usage

### Run from source

```
python oss_xml_to_xlsx_v7.py
```

A GUI dialog will open to select input files and MO classes. Output is saved as `.xlsx` (or `.xlsb` if selected).

### Run compiled exe

Download the latest `OSS_XML_Parser_vX.X.exe` from [Releases](../../releases) and run it directly — no Python installation needed.

**If the exe won't start on a managed/corporate machine**, download the `_folder.zip` build instead, unzip it anywhere and run the exe inside. The single-file exe unpacks itself into `%TEMP%\_MEIxxxxxx` on every launch and loads its DLLs from there; AppLocker / WDAC rules and Defender ASR ("Block executable content from running unless it meets a prevalence, age, or trusted list criterion") commonly block that, which makes the same exe work on one Windows 11 machine and fail on another. The folder build never extracts at runtime, so it isn't affected — and starts noticeably faster.

---

## Building the exe

Requires [PyInstaller](https://pyinstaller.org/):

```
pip install pyinstaller python-calamine openpyxl xlsxwriter

# single-file exe -> dist_v701/
pyinstaller spec/OSS_XML_Parser_V7.01.spec --distpath dist_v701 --workpath build_v701

# folder build (max compatibility, faster startup) -> dist_v701_folder/
pyinstaller spec/OSS_XML_Parser_V7.01_folder.spec --distpath dist_v701_folder --workpath build_v701_folder
```

Both specs share the same code and the same exclude list; they differ only in onefile vs onedir packaging.

> **Note:** The spec file references `../2g_tool`, `../3g_tool`, `../4g_tool`, and `../hw_tool` relative to its location in `spec/`. Run PyInstaller from the repo root as shown above.

> **Do not re-enable UPX.** Both specs pin `upx=False`. UPX-packed executables are a frequent antivirus false positive, and the setting was previously `True` but silently inert (no UPX on PATH) — a build on a machine that had UPX installed would have produced a very different, AV-prone binary.

---

## Benchmark

Compare any two versions side-by-side:

```
python benchmark_v5_v6.py your_dump.xml.gz --runs 2
# or compare specific versions:
python benchmark_v5_v6.py your_dump.xml.gz --v51 oss_xml_to_xlsx_v6.0.py --v60 oss_xml_to_xlsx_v6.1.py
```

Requires `psutil` for RAM/CPU metrics (`pip install psutil`).

---

## Repository Structure

```
nokia-oss-xml-parser/
├── oss_xml_to_xlsx_v7.py     ← current release (V7)
├── oss_xml_to_xlsx_v6.6.py   ← previous release (V6.6)
├── oss_xml_to_xlsx_v6.5.py   ← previous release (V6.5)
├── oss_xml_to_xlsx_v6.4.py   ← previous release (V6.4)
├── oss_xml_to_xlsx_v6.3.py   ← previous release (V6.3)
├── oss_xml_to_xlsx_v6.2.py   ← previous release (V6.2)
├── oss_xml_to_xlsx_v6.1.py
├── oss_xml_to_xlsx_v6.0.py
├── oss_xml_to_xlsx_v5.1.py   ← stable baseline (V5.1)
├── benchmark_v5_v6.py        ← side-by-side benchmark harness
├── 2g_tool/                  ← 2G summary report package
│   ├── main.py
│   ├── network.py
│   ├── xlsb_reader.py
│   ├── xlsx_reader.py
│   └── reports/
│       └── cell_summary.py
├── 3g_tool/                  ← 3G WCDMA summary report package
│   ├── main.py
│   ├── network.py
│   ├── xlsb_reader.py
│   ├── xlsx_reader.py
│   └── reports/
│       └── cell_summary.py
├── 4g_tool/                  ← 4G summary report package
│   ├── main.py
│   ├── network.py
│   ├── xlsx_reader.py
│   └── reports/
│       └── lnbts_summary.py
├── 5g_tool/                  ← 5G NR summary report package
│   ├── main.py
│   ├── network.py
│   ├── xlsx_reader.py
│   └── reports/
│       └── nrbts_summary.py
├── hw_tool/                  ← HW inventory report package
│   ├── main.py
│   └── report.py
├── spec/                     ← PyInstaller build specs
│   ├── OSS_XML_Parser_V7.01.spec
│   ├── OSS_XML_Parser_V7.01_folder.spec
│   ├── OSS_XML_Parser_V7.spec
│   ├── OSS_XML_Parser_V7_folder.spec
│   ├── OSS_XML_Parser_V6.6.spec
│   ├── OSS_XML_Parser_V6.6_folder.spec
│   ├── OSS_XML_Parser_V6.5.10.spec
│   ├── OSS_XML_Parser_V6.5.10_folder.spec
│   ├── OSS_XML_Parser_V6.5.9.spec
│   ├── OSS_XML_Parser_V6.5.9_folder.spec
│   ├── OSS_XML_Parser_V6.5.8.spec
│   ├── OSS_XML_Parser_V6.5.8_folder.spec
│   ├── OSS_XML_Parser_V6.5.7.spec
│   ├── OSS_XML_Parser_V6.5.6.spec
│   ├── OSS_XML_Parser_V6.5.5.spec
│   ├── OSS_XML_Parser_V6.5.4.spec
│   ├── OSS_XML_Parser_V6.5.3.spec
│   ├── OSS_XML_Parser_V6.5.2.spec
│   ├── OSS_XML_Parser_V6.5.1.spec
│   ├── OSS_XML_Parser_V6.5.spec
│   ├── OSS_XML_Parser_V6.4.spec
│   ├── OSS_XML_Parser_V6.3.spec
│   ├── OSS_XML_Parser_V6.2.spec
│   ├── OSS_XML_Parser_V6.1.2.spec
│   ├── OSS_XML_Parser_V6.0.spec
│   ├── OSS_XML_Parser_V5.1.spec
│   ├── version_info_v659.txt
│   ├── version_info_v658.txt
│   ├── version_info_v657.txt
│   ├── version_info_v701.txt
│   ├── version_info_v7.txt
│   ├── version_info_v66.txt
│   ├── version_info_v656.txt
│   ├── version_info_v655.txt
│   ├── version_info_v654.txt
│   ├── version_info_v653.txt
│   ├── version_info_v652.txt
│   ├── version_info_v651.txt
│   ├── version_info_v65.txt
│   ├── version_info_v64.txt
│   ├── version_info_v63.txt
│   ├── version_info_v62.txt
│   ├── version_info_v612.txt
│   ├── version_info_v61.txt
│   ├── version_info_v6.txt
│   └── version_info_v5.txt
├── archive/                  ← historical source versions (V1–V4)
├── CHANGELOG.md
└── README.md
```

---

## Version History (summary)

| Version | Key improvement |
|---------|----------------|
| **V7.01** | Exe rebuild: 4G LTE Summary gains a `File_Name` column (LNBTS Details + LNCEL Details, from the LNBTS sheet); also carries 5G `nrCellIdentity` |
| V7 | **5G NR Summary report** (`5g_tool`, from NRBTS + NRCELL): NRBTS Details, NRCELL Details (21 columns), Network Stats. Also fixes 4G CAREL Correction proposing no deletes on the post-conversion path |
| V6.6 | Zero-touch pipeline — the main process no longer handles records at all: 3–4× faster end to end (5 M-object LTE dump 193 s → 50 s), ~5× less RAM (13.4 → 2.6 GB), same cell values |
| V6.5.10 | Exe rebuild: 4G `CA Relation Audit` no longer requires a relation back from the peer cell (CAREL is per-cell) |
| V6.5.9 | 2G `Cell Details`: CDED/CDEF now round up instead of down — 997 cells had been reporting 0 GPRS channels despite having capacity configured |
| V6.5.8 | Packaging only (no code change): 40% smaller (23.6 -> 14.1 MB) by dropping unused Pillow / Pythonwin+MFC / OpenSSL, `upx=False` pinned, plus a new folder (onedir) build that avoids the `%TEMP%` extraction corporate policies block |
| V6.5.7 | Exe rebuild with a core-script fix: CAREL Correction now correctly proposes deletes (was always reading zero CAREL relations when built from an existing file) |
| V6.5.6 | Same `oss_xml_to_xlsx_v6.5.py` script; exe rebuilt to bundle the updated `4g_tool` ("IRFIM Correction" / "LNHOIF Correction" sheets) |
| V6.5.5 | Exe rebuild with a small core-script fix (Unicode arrow crash in HW report success log) plus the already-fixed `hw_tool/main.py` |
| V6.5.4 | Same `oss_xml_to_xlsx_v6.5.py` script; exe rebuilt to bundle the updated `hw_tool` ("Combined SMOD" column) — same pattern as V6.1.2 / V6.5.1 / V6.5.2 / V6.5.3 |
| V6.5.3 | Same `oss_xml_to_xlsx_v6.5.py` script; exe rebuilt to bundle the updated `4g_tool` ("Site Name" column in LNCEL Details) — same pattern as V6.1.2 / V6.5.1 / V6.5.2 |
| V6.5.2 | Same `oss_xml_to_xlsx_v6.5.py` script; exe rebuilt to bundle the updated `hw_tool` ("Combined RMOD" / "Combined BBMOD" columns) — same pattern as V6.1.2 / V6.5.1 |
| V6.5.1 | Same `oss_xml_to_xlsx_v6.5.py` script; exe rebuilt to bundle the updated `4g_tool` (Sector ID / CAREL Correction sheet) — same pattern as V6.1.2 |
| V6.5 | Fixes crash on numeric-looking text values (e.g. serial numbers) overflowing to infinity |
| V6.4 | Streaming parse — 2× faster parse phase, 3.6× lower peak RAM |
| V6.3 | Single-pass MO block slicing (~29% faster parse); bundles 4G InterFreq HO Check |
| V6.2 | 3G WCDMA summary report (`3g_tool`) integrated into main parser |
| V6.1.2 | Rotated column headers (`textRotation=90`, centred) in all parsed sheets |
| V6.1 | Sparse record flatten; plain `dict` parser; HW Inventory report (`hw_tool`) |
| V6.0 | Shared String Table (SST); column-order cache |
| V5.1 | Streaming worksheet XML; streaming ZIP assembly |
| V5.0 | Pre-read snapshot (zero re-read); parallel ZIP parsing; dialog overlap |
| V4.x | 2G/4G summary reports; nested ZIP support; multi-core parsing |

See [CHANGELOG.md](CHANGELOG.md) for the full version history.

---

## License

Personal project. Not affiliated with Nokia.
