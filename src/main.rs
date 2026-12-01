use anyhow::{bail, Context, Result};
use clap::{Parser, Subcommand};
use colored::Colorize;
use rust_xlsxwriter::{Format, FormatAlign, Workbook};
use serde::{Deserialize, Serialize};
use std::collections::{BTreeSet, HashMap, HashSet};
use std::fs;
use std::path::Path;

const EVENT_URL: &str = "https://api-rekrutmen.bkn.go.id/portal/api/event";
const SPF_BASE_URL: &str = "https://api-rekrutmen.bkn.go.id/portal/api/spf";
const JSON_FILE: &str = "formasi.json";
const XLSX_FILE: &str = "formasi.xlsx";
const XSLX_JABATAN_FOLDER: &str = "/jurusan";

// ─── CLI ─────────────────────────────────────────────────────────────────────

#[derive(Parser)]
#[command(
    name = "sscasn-cli",
    about = "Fetch, filter, and export SSCASN formasi data",
    version
)]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    /// Fetch latest data from API → formasi.json + formasi.xlsx
    Fetch {
        /// Force re-download even if file is fresh
        #[arg(short, long)]
        force: bool,
    },

    /// Filter rows by jenis_pengadaan + jenis_formasi=UMUM
    Filter {
        #[arg(short, long)]
        jenis_pengadaan: String,

        /// Also write filtered result to formasi_<jenis>.xlsx
        #[arg(short, long)]
        export: bool,

        /// Limit number of rows printed to terminal
        #[arg(short, long, default_value = "50")]
        limit: usize,
    },

    /// List nama_jabatan for a given nama_pendidikan
    Jabatan {
        /// Also write filtered result to jabatan_<pendidikan>.xlsx
        #[arg(short, long)]
        export: bool,

        /// Education name (partial match, case-insensitive)
        /// Example: "TEKNIK INDUSTRI" or "S-1 TEKNIK INDUSTRI"
        #[arg(short, long)]
        pendidikan: String,

        /// Only show CPNS + UMUM
        #[arg(long)]
        cpns_umum: bool,
    },

    /// Export unique nama_pendidikan to a text file
    Pendidikan {
        /// Output text file path (default: pendidikan.txt)
        #[arg(short, long, default_value = "pendidikan.txt")]
        output: String,

        #[arg(long)]
        cpns_umum: bool,
    },

    /// Show quick statistics of the current dataset
    Stats,
}

// ─── Data models ─────────────────────────────────────────────────────────────

#[derive(Debug, Clone, Serialize, Deserialize)]
struct ApiResponse {
    status: Option<i32>,
    error: Option<bool>,
    message: Option<String>,
    data: Vec<Formasi>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct EventResponse {
    status: Option<i32>,
    error: Option<bool>,
    message: Option<String>,
    data: Vec<EventItem>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct EventItem {
    event_id: String,
    nama_event: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct Formasi {
    id: String,
    event_id: Option<String>,
    nama_event: Option<String>,
    rekrutmen_id: Option<String>,
    instansi: Option<String>,
    jenis_pengadaan: Option<String>,
    jenis_formasi: Option<String>,
    periode: Option<i32>,
    jabatan_kode: Option<String>,
    nama_jabatan: Option<String>,
    group_pendidikan: Option<String>,
    nama_pendidikan: Option<String>,
    lokasi_formasi: Option<String>,
    is_disabilitas: Option<String>,
    jumlah: Option<i32>,
    usia_min: Option<i32>,
    usia_max: Option<i32>,
    jobdesc: Option<String>,
    penghasilan_min: Option<i64>,
    penghasilan_max: Option<i64>,
    is_butuh_str: Option<serde_json::Value>,
    persyaratan: Option<Vec<Persyaratan>>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct Persyaratan {
    id: Option<String>,
    nama: Option<String>,
    mandatory: Option<i32>,
    jenis_formasi_id: Option<String>,
    jenis_formasi_nama: Option<String>,
    jabatan_id: Option<String>,
    lokasi_formasi_id: Option<String>,
}

// ─── Helpers ─────────────────────────────────────────────────────────────────

fn load_json() -> Result<Vec<Formasi>> {
    let path = Path::new(JSON_FILE);
    if !path.exists() {
        bail!(
            "File '{}' not found. Run `sscasn-cli fetch` first.",
            JSON_FILE
        );
    }
    let content = fs::read_to_string(path).context("Failed to read formasi.json")?;
    let resp: ApiResponse =
        serde_json::from_str(&content).context("Failed to parse formasi.json")?;
    Ok(resp.data)
}

fn opt_str(v: &Option<String>) -> &str {
    v.as_deref().unwrap_or("")
}

fn opt_i32(v: &Option<i32>) -> String {
    v.map(|n| n.to_string()).unwrap_or_default()
}

fn opt_i64(v: &Option<i64>) -> String {
    v.map(|n| n.to_string()).unwrap_or_default()
}

// ─── Fetch ───────────────────────────────────────────────────────────────────

async fn fetch_data(force: bool) -> Result<()> {
    if !force && Path::new(JSON_FILE).exists() {
        println!(
            "{} {} already exists. Use --force to re-download.",
            "ℹ".yellow(),
            JSON_FILE
        );
        // still rebuild xlsx from existing json
        let data = load_json()?;
        write_xlsx(&data, XLSX_FILE)?;
        println!("{} Updated {} from existing JSON.", "✓".green(), XLSX_FILE);
        return Ok(());
    }

    println!("{} Fetching event list...", "↓".cyan());

    let client = reqwest::Client::builder()
        .user_agent("sscasn-cli/0.1")
        .build()?;

    // 1. Get all events
    let event_resp = client
        .get(EVENT_URL)
        .header("Referer", "https://sscasn.bkn.go.id/")
        .header("Origin", "https://sscasn.bkn.go.id")
        .send()
        .await
        .context("Failed to fetch event list")?;

    if !event_resp.status().is_success() {
        bail!("Event API returned HTTP {}", event_resp.status());
    }

    let events: EventResponse = event_resp
        .json()
        .await
        .context("Failed to parse event list JSON")?;

    if events.data.is_empty() {
        bail!("Event list is empty – nothing to download");
    }

    println!(
        "{} Found {} event(s):",
        "✓".green(),
        events.data.len()
    );
    for e in &events.data {
        println!(
            "   • {}  ({})",
            e.nama_event.as_deref().unwrap_or("(no name)"),
            e.event_id
        );
    }
    println!();

    // 2. Fetch SPF for each event sequentially and merge
    let mut all_formasi: Vec<Formasi> = Vec::new();
    let mut total_bytes: u64 = 0;

    for (idx, event) in events.data.iter().enumerate() {
        let url = format!("{}/{}", SPF_BASE_URL, event.event_id);
        let nama = event.nama_event.as_deref().unwrap_or(&event.event_id);

        println!(
            "{} [{}/{}] Downloading: {} ...",
            "↓".cyan(),
            idx + 1,
            events.data.len(),
            nama
        );

        let resp = client
            .get(&url)
            .header("Referer", "https://sscasn.bkn.go.id/")
            .header("Origin", "https://sscasn.bkn.go.id")
            .send()
            .await
            .with_context(|| format!("Network request failed for event {}", event.event_id))?;

        if !resp.status().is_success() {
            println!(
                "{} Skipping event {} – HTTP {}",
                "⚠".yellow(),
                nama,
                resp.status()
            );
            continue;
        }

        let bytes = resp
            .bytes()
            .await
            .with_context(|| format!("Failed to read body for event {}", event.event_id))?;

        total_bytes += bytes.len() as u64;

        let api: ApiResponse = serde_json::from_slice(&bytes).with_context(|| {
            format!(
                "API response for event {} is not valid JSON",
                event.event_id
            )
        })?;

        let count = api.data.len();
        all_formasi.extend(api.data);

        println!(
            "{} {} → {} records ({:.1} MB so far)",
            "✓".green(),
            nama,
            count,
            total_bytes as f64 / 1_048_576.0
        );
    }

    if all_formasi.is_empty() {
        bail!("No formasi data downloaded from any event");
    }

    // Deduplicate by id (keep first)
    let mut seen = HashSet::new();
    all_formasi.retain(|f| seen.insert(f.id.clone()));

    let combined = ApiResponse {
        status: Some(200),
        error: Some(false),
        message: Some("success".to_string()),
        data: all_formasi,
    };

    // Write pretty JSON
    let pretty = serde_json::to_string_pretty(&combined)?;
    fs::write(JSON_FILE, &pretty).context("Failed to write formasi.json")?;
    println!(
        "\n{} Saved {} ({} unique records, {:.1} MB total downloaded)",
        "✓".green(),
        JSON_FILE,
        combined.data.len(),
        total_bytes as f64 / 1_048_576.0
    );

    // Write / overwrite XLSX
    write_xlsx(&combined.data, XLSX_FILE)?;
    println!("{} Wrote {}", "✓".green(), XLSX_FILE);

    Ok(())
}

// ─── XLSX writer ─────────────────────────────────────────────────────────────

fn write_xlsx(data: &[Formasi], path: &str) -> Result<()> {
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Formasi")?;

    // Formats
    let header_fmt = Format::new()
        .set_bold()
        .set_background_color(0x1F4E79)
        .set_font_color(0xFFFFFF)
        .set_align(FormatAlign::Center)
        .set_align(FormatAlign::VerticalCenter);

    let wrap_fmt = Format::new().set_text_wrap();

    let headers = [
        "id",
        "nama_event",
        "instansi",
        "jenis_pengadaan",
        "jenis_formasi",
        "nama_jabatan",
        "group_pendidikan",
        "nama_pendidikan",
        "lokasi_formasi",
        "jumlah",
        "usia_min",
        "usia_max",
        "penghasilan_min",
        "penghasilan_max",
        "is_disabilitas",
        "jobdesc",
        "jumlah_persyaratan",
    ];

    for (col, h) in headers.iter().enumerate() {
        sheet.write_string_with_format(0, col as u16, *h, &header_fmt)?;
    }

    // Column widths
    let widths: [(u16, f64); 17] = [
        (0, 38.0),
        (1, 32.0),
        (2, 28.0),
        (3, 16.0),
        (4, 14.0),
        (5, 36.0),
        (6, 16.0),
        (7, 28.0),
        (8, 22.0),
        (9, 10.0),
        (10, 10.0),
        (11, 10.0),
        (12, 14.0),
        (13, 14.0),
        (14, 12.0),
        (15, 50.0),
        (16, 12.0),
    ];
    for (col, w) in widths {
        sheet.set_column_width(col, w)?;
    }
    sheet.set_row_height(0, 22)?;

    // Deduplicate by id (keep first occurrence)
    let mut seen = HashSet::new();
    let mut row: u32 = 1;

    for item in data {
        if !seen.insert(item.id.clone()) {
            continue; // skip duplicate id
        }

        sheet.write_string(row, 0, &item.id)?;
        sheet.write_string(row, 1, opt_str(&item.nama_event))?;
        sheet.write_string(row, 2, opt_str(&item.instansi))?;
        sheet.write_string(row, 3, opt_str(&item.jenis_pengadaan))?;
        sheet.write_string(row, 4, opt_str(&item.jenis_formasi))?;
        sheet.write_string(row, 5, opt_str(&item.nama_jabatan))?;
        sheet.write_string(row, 6, opt_str(&item.group_pendidikan))?;
        sheet.write_string(row, 7, opt_str(&item.nama_pendidikan))?;
        sheet.write_string(row, 8, opt_str(&item.lokasi_formasi))?;
        sheet.write_string(row, 9, &opt_i32(&item.jumlah))?;
        sheet.write_string(row, 10, &opt_i32(&item.usia_min))?;
        sheet.write_string(row, 11, &opt_i32(&item.usia_max))?;
        sheet.write_string(row, 12, &opt_i64(&item.penghasilan_min))?;
        sheet.write_string(row, 13, &opt_i64(&item.penghasilan_max))?;
        sheet.write_string(row, 14, opt_str(&item.is_disabilitas))?;

        // Truncate long jobdesc for readability
        let job = item.jobdesc.as_deref().unwrap_or("");
        let job_short = if job.len() > 500 {
            format!("{}…", &job[..500])
        } else {
            job.to_string()
        };
        sheet.write_string_with_format(row, 15, &job_short, &wrap_fmt)?;

        let req_count = item
            .persyaratan
            .as_ref()
            .map(|p| p.len())
            .unwrap_or(0);
        sheet.write_number(row, 16, req_count as f64)?;

        row += 1;
    }

    // Freeze header
    sheet.set_freeze_panes(1, 0)?;

    workbook.save(path).context("Failed to save XLSX")?;
    println!(
        "{} XLSX written: {} rows (duplicates removed by id)",
        "✓".green(),
        row - 1
    );
    Ok(())
}

// ─── Filter CPNS + UMUM ──────────────────────────────────────────────────────

fn filter_cpns_umum(jenis: &str, export: bool, limit: usize) -> Result<()> {
    let data = load_json()?;

    let filtered: Vec<&Formasi> = data
        .iter()
        .filter(|f| {
            opt_str(&f.jenis_pengadaan).eq_ignore_ascii_case(jenis)
                && opt_str(&f.jenis_formasi).eq_ignore_ascii_case("UMUM")
        })
        .collect();

    println!(
        "{} Found {} records (jenis_pengadaan={}, jenis_formasi=UMUM)",
        "✓".green(),
        filtered.len(),
        jenis
    );

    println!();

    // Print table
    let show = filtered.iter().take(limit);
    println!(
        "{:<4} {:<28} {:<36} {:<22} {:<8}",
        "#", "Instansi", "Jabatan", "Lokasi", "Jumlah"
    );
    println!("{}", "-".repeat(110));

    for (i, f) in show.enumerate() {
        let instansi = truncate(opt_str(&f.instansi), 26);
        let jabatan = truncate(opt_str(&f.nama_jabatan), 34);
        let lokasi = truncate(opt_str(&f.lokasi_formasi), 20);
        let jumlah = opt_i32(&f.jumlah);
        println!(
            "{:<4} {:<28} {:<36} {:<22} {:<8}",
            i + 1,
            instansi,
            jabatan,
            lokasi,
            jumlah
        );
    }

    if filtered.len() > limit {
        println!(
            "\n... and {} more. Use --limit or --export for full list.",
            filtered.len() - limit
        );
    }

    if export {
        let owned: Vec<Formasi> = filtered.into_iter().cloned().collect();
        let out = format!("formasi_{}.xlsx", jenis);
        write_xlsx(&owned, &out)?;
        println!("\n{} Exported to {}", "✓".green(), out);
    }

    Ok(())
}

fn truncate(s: &str, max: usize) -> String {
    if s.chars().count() <= max {
        s.to_string()
    } else {
        let t: String = s.chars().take(max.saturating_sub(1)).collect();
        format!("{}…", t)
    }
}

// ─── Jabatan by pendidikan ───────────────────────────────────────────────────

fn list_jabatan(export: bool, pendidikan: &str, cpns_umum_only: bool) -> Result<()> {
    let data = load_json()?;
    let query = pendidikan.to_lowercase();

        // Helper closure: splits by common delimiters (/, ,, ;) and checks exact match
    let matches_pendidikan = |nama_pendidikan: &Option<String>| -> bool {
        opt_str(nama_pendidikan)
            .split(&['/', '|', ';'][..])
            .any(|part| part.trim().to_lowercase() == query)
    };

    let mut filtered: Vec<&Formasi> = Vec::new();

    let mut map: HashMap<String, Vec<&Formasi>> = HashMap::new();

    for f in &data {
        let pend = opt_str(&f.nama_pendidikan).to_lowercase();
        if !matches_pendidikan(&f.nama_pendidikan) {
            continue;
        }
        if cpns_umum_only {
            if !(opt_str(&f.jenis_pengadaan).eq_ignore_ascii_case("CPNS")
                && opt_str(&f.jenis_formasi).eq_ignore_ascii_case("UMUM"))
            {
                continue;
            }
        }

        filtered.push(f);

        let key = opt_str(&f.nama_jabatan).to_string();
        if key.is_empty() {
            continue;
        }
        map.entry(key).or_default().push(f);
    }

    if map.is_empty() {
        println!(
            "{} No jabatan found for pendidikan containing '{}'",
            "⚠".yellow(),
            pendidikan
        );
        return Ok(());
    }

    // Sort by jabatan name
    let mut keys: Vec<_> = map.keys().cloned().collect();
    keys.sort();

    println!(
        "{} Found {} unique nama_jabatan for pendidikan == '{}'\n",
        "✓".green(),
        keys.len(),
        pendidikan
    );

        for (i, jabatan) in keys.iter().enumerate() {
        let items = &map[jabatan];
        let total_jumlah: i32 = items.iter().filter_map(|f| f.jumlah).sum();

        println!(
            "{}. {}  ({} formasi, total kebutuhan: {})",
            i + 1,
            jabatan.bold(),
            items.len(),
            total_jumlah
        );



        // Show distinct instansi + lokasi briefly
        for f in items.iter().take(5) {
            println!(
                "     • {} | {} | jumlah={}",
                opt_str(&f.instansi),
                opt_str(&f.lokasi_formasi),
                opt_i32(&f.jumlah)
            );
        }
        if items.len() > 5 {
            println!("     … +{} more locations/instansi", items.len() - 5);
        }
        println!();
    }

    if export {
        let safe_pendidikan: String = pendidikan
            .chars()
            .map(|c| if c.is_alphanumeric() || c == '-' { c } else { '_' })
            .collect();
        let out = format!("./jurusan/jabatan_{}.xlsx", safe_pendidikan);
        let owned: Vec<Formasi> = filtered.into_iter().cloned().collect();
        write_xlsx(&owned, &out)?;
        println!("{} Exported to {}", "✓".green(), out);
    }

    Ok(())
}

fn export_pendidikan(output: &str, cpns_umum_only: bool) -> Result<()> {
    let data = load_json()?;
    let mut pendidikan_set = BTreeSet::new();

    for f in &data {
        if cpns_umum_only
            && !(opt_str(&f.jenis_pengadaan).eq_ignore_ascii_case("CPNS")
                && opt_str(&f.jenis_formasi).eq_ignore_ascii_case("UMUM"))
        {
            continue;
        }

        let raw_pend = opt_str(&f.nama_pendidikan);

        for item in raw_pend.split(['|', '\n', '\r']) {
            let normalized = item
                .split_whitespace()
                .collect::<Vec<_>>()
                .join(" ")
                .to_uppercase();

            if !normalized.is_empty() {
                pendidikan_set.insert(normalized);
            }
        }
    }

    let lines: Vec<String> = pendidikan_set.into_iter().collect();
    let total = lines.len();

    fs::write(output, lines.join("\n"))
        .with_context(|| format!("Failed to write {}", output))?;

    println!(
        "{} Berhasil menyimpan {} daftar pendidikan unik ke {}",
        "✓".green(),
        total,
        output
    );

    Ok(())
}

// ─── Stats ───────────────────────────────────────────────────────────────────

fn show_stats() -> Result<()> {
    let data = load_json()?;

    let total = data.len();
    let cpns = data
        .iter()
        .filter(|f| opt_str(&f.jenis_pengadaan).eq_ignore_ascii_case("CPNS"))
        .count();
    let pppk = data
        .iter()
        .filter(|f| opt_str(&f.jenis_pengadaan).to_uppercase().contains("PPPK"))
        .count();
    let umum = data
        .iter()
        .filter(|f| opt_str(&f.jenis_formasi).eq_ignore_ascii_case("UMUM"))
        .count();
    let cpns_umum = data
        .iter()
        .filter(|f| {
            opt_str(&f.jenis_pengadaan).eq_ignore_ascii_case("CPNS")
                && opt_str(&f.jenis_formasi).eq_ignore_ascii_case("UMUM")
        })
        .count();

    let mut instansi = HashSet::new();
    let mut jabatan = HashSet::new();
    let mut pendidikan = HashSet::new();
    for f in &data {
        if let Some(s) = &f.instansi {
            instansi.insert(s.clone());
        }
        if let Some(s) = &f.nama_jabatan {
            jabatan.insert(s.clone());
        }
        if let Some(s) = &f.nama_pendidikan {
            pendidikan.insert(s.clone());
        }
    }

    println!("{}", "=== SSCASN Formasi Stats ===".bold());
    println!("Total records      : {}", total);
    println!("CPNS               : {}", cpns);
    println!("PPPK*              : {}", pppk);
    println!("Jenis formasi UMUM : {}", umum);
    println!("CPNS + UMUM        : {}", cpns_umum);
    println!("Unique instansi    : {}", instansi.len());
    println!("Unique jabatan     : {}", jabatan.len());
    println!("Unique pendidikan  : {}", pendidikan.len());

    Ok(())
}

// ─── Main ────────────────────────────────────────────────────────────────────

#[tokio::main]
async fn main() -> Result<()> {
    let cli = Cli::parse();

    match cli.command {
        Commands::Fetch { force } => fetch_data(force).await?,
        Commands::Filter {
            export,
            limit,
            jenis_pengadaan,
        } => filter_cpns_umum(&jenis_pengadaan, export, limit)?,
        Commands::Jabatan {
            export,
            pendidikan,
            cpns_umum,
        } => list_jabatan(export, &pendidikan, cpns_umum)?,
        Commands::Pendidikan { output, cpns_umum } => export_pendidikan(&output, cpns_umum)?,
        Commands::Stats => show_stats()?,
    }

    Ok(())
}
