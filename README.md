# SSCASN CLI

SSCASN CLI is a Rust command-line tool for downloading SSCASN formasi (vacancy) data from the BKN recruitment API. It saves the complete API response as JSON, generates a formatted Excel workbook, and provides terminal commands for filtering CPNS and PPPK Guru data, searching positions by education, and viewing dataset statistics.

## Features

- Downloads the latest formasi data from the official SSCASN/BKN API.
- Reuses and rebuilds the local dataset without an unnecessary network download.
- Stores the complete JSON API response in `formasi.json`.
- Exports deduplicated formasi records to `formasi.xlsx`.
- Filters records by procurement type and general formation.
- Lists unique positions for a partial or complete education name.
- Prints quick counts for procurement types, formations, agencies, positions, and education fields.
- Supports colored terminal output on compatible consoles.

## Requirements

- Rust and Cargo (2021 edition or newer)
- Internet access for `sscasn-cli fetch`
- A Windows, Linux, or macOS environment supported by Rust
- An Excel-compatible application for opening `.xlsx` files

The project uses Clap for CLI parsing, Tokio for async requests, Reqwest for HTTP, Serde for JSON, Anyhow for errors, Colored for terminal formatting, and Rust XLSX Writer for Excel export.

## Installation

Clone the repository and build the executable:

```bash
git clone <repository-url>
cd sscasn_data
cargo build --release
```

The release executable is created at:

```text
target/release/sscasn-cli.exe  # Windows
target/release/sscasn-cli      # Linux/macOS
```

You can also run commands directly with Cargo during development:

```bash
cargo run -- fetch
cargo run -- stats
```

## Quick Start

```bash
# Download formasi data and create formasi.xlsx
sscasn-cli fetch

# Show dataset statistics
sscasn-cli stats

# Filter CPNS + UMUM records and show 50 rows
sscasn-cli filter --jenis-pengadaan CPNS

# Filter PPPK Guru + UMUM records and export the result
sscasn-cli filter --jenis-pengadaan "PPPK Guru" --export

# Find positions related to industrial engineering
sscasn-cli jabatan --pendidikan "TEKNIK INDUSTRI"
```

If `formasi.json` does not exist, run `sscasn-cli fetch` before using `filter`, `jabatan`, or `stats`.

## CLI Commands

Run `sscasn-cli --help` for top-level help.

### `fetch`

Downloads data from:

```text
https://api-rekrutmen.bkn.go.id/portal/api/spf
```

```bash
sscasn-cli fetch [OPTIONS]
```

| Parameter | Short | Description |
|---|---|---|
| `--force` | `-f` | Forces a new API download even when `formasi.json` already exists |

Behavior:

- Without `--force`, an existing `formasi.json` is reused and `formasi.xlsx` is rebuilt from it.
- With `--force`, the API is contacted again.
- The API response is validated as JSON before it is written.
- The JSON output is pretty-printed.
- The Excel output is replaced completely on each run.

Example:

```bash
sscasn-cli fetch --force
```

### `filter`

Displays records matching a selected procurement type and `jenis_formasi=UMUM`.

```bash
sscasn-cli filter --jenis-pengadaan <JENIS_PENGADAAN> [OPTIONS]
```

| Parameter | Short | Required | Default | Description |
|---|---:|---:|---:|---|
| `--jenis-pengadaan` | `-j` | Yes | - | Procurement type; the supported categories are `CPNS` and `PPPK Guru` |
| `--export` | `-e` | No | `false` | Exports all matching, deduplicated records to an Excel file |
| `--limit` | `-l` | No | `50` | Maximum number of matching records printed to the terminal |

Matching is case-insensitive. Use quotes around values containing spaces:

```bash
sscasn-cli filter -j CPNS
sscasn-cli filter -j "PPPK Guru" --limit 100
sscasn-cli filter -j CPNS --export --limit 20
```

The terminal table shows:

- Instansi
- Nama jabatan
- Lokasi formasi
- Jumlah kebutuhan

If `--export` is used, the output filename follows the entered procurement value:

```text
formasi_CPNS.xlsx
formasi_PPPK Guru.xlsx
```

### `jabatan`

Searches `nama_pendidikan` using a case-insensitive partial match and lists unique `nama_jabatan` values.

```bash
sscasn-cli jabatan --pendidikan <PENDIDIKAN> [OPTIONS]
```

| Parameter | Short | Required | Default | Description |
|---|---|---|---|---|
| `--pendidikan` | `-p` | Yes | - | Partial or complete education name |
| `--cpns-umum` | - | No | `false` | Restricts results to CPNS records with `jenis_formasi=UMUM` |

Examples:

```bash
sscasn-cli jabatan -p "TEKNIK INDUSTRI"
sscasn-cli jabatan -p "S-1 TEKNIK INDUSTRI" --cpns-umum
sscasn-cli jabatan --pendidikan EKONOMI
```

Position results include:

- The number of matching formasi records
- Total `jumlah` requirements
- Up to five related agencies and locations
- A count of additional locations/agencies when more are available

### `stats`

Prints summary counts for the local dataset.

```bash
sscasn-cli stats
```

The output includes:

- Total records
- CPNS records
- PPPK records
- Records with formation type `UMUM`
- CPNS + `UMUM` records
- Unique agencies
- Unique positions
- Unique education fields

## Generated Files

All files are created in the directory where the CLI is run.

| File | Description |
|---|---|
| `formasi.json` | Pretty-formatted API response containing status, message, and the complete `data` array |
| `formasi.xlsx` | Full Excel export created by `fetch` |
| `formasi_<jenis_pengadaan>.xlsx` | Filtered Excel export, for example `formasi_CPNS.xlsx` or `formasi_PPPK Guru.xlsx` |

## Excel Columns

The generated workbook contains a single worksheet named `Formasi`. It has a bold, centered header row and frozen header panes.

| Column | Source |
|---|---|
| `id` | Formasi ID |
| `nama_event` | Recruitment event name |
| `instansi` | Agency or institution |
| `jenis_pengadaan` | Procurement type |
| `jenis_formasi` | Formation type |
| `nama_jabatan` | Position name |
| `group_pendidikan` | Education group |
| `nama_pendidikan` | Required education |
| `lokasi_formasi` | Placement location |
| `jumlah` | Number of available positions |
| `usia_min` | Minimum age |
| `usia_max` | Maximum age |
| `penghasilan_min` | Minimum salary |
| `penghasilan_max` | Maximum salary |
| `is_disabilitas` | Disability information |
| `jobdesc` | Job description, truncated to 500 characters for readability |
| `jumlah_persyaratan` | Number of requirement entries |

Excel exports deduplicate records by `id`, keeping the first occurrence.

## Data Filtering Details

- `filter` matches `jenis_pengadaan` with the value supplied through `--jenis-pengadaan`.
- `filter` always also requires `jenis_formasi=UMUM`.
- Matching for both fields is case-insensitive.
- `jabatan --cpns-umum` requires both `jenis_pengadaan=CPNS` and `jenis_formasi=UMUM`.
- Missing optional values are displayed as empty strings or zero counts in generated output.

The intended procurement scope for this tool is `CPNS` and `PPPK Guru`.

## Error Handling

The CLI returns descriptive errors for:

- Missing `formasi.json`
- Invalid JSON
- API or network failures
- Non-successful HTTP responses
- Excel file creation failures

Run `sscasn-cli fetch` to repair a missing local dataset.
