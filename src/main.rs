use anyhow::{Result, anyhow};
use axum::extract::multipart::MultipartRejection;
use axum::extract::{DefaultBodyLimit, Multipart, Query};
use axum::http::{HeaderValue, Method, StatusCode, header};
use axum::response::{IntoResponse, Response};
use axum::routing::{get, post};
use axum::{Json, Router};
use base64::Engine;
use base64::engine::general_purpose::STANDARD as BASE64_STANDARD;
use calamine::{Data, Reader, open_workbook_auto};
use clap::{Parser, Subcommand};
use csv::{ReaderBuilder, StringRecord};
use polars::prelude::*;
use serde::{Deserialize, Serialize};
use std::fs;
use std::fs::File;
use std::io::{BufWriter, Write};
use std::net::SocketAddr;
use std::path::{Path, PathBuf};
use tempfile::TempDir;
use tower_http::cors::{Any, CorsLayer};
use umya_spreadsheet::{reader::xlsx::read, writer::xlsx::write};

#[derive(Parser, Debug)]
#[command(name = "wedstrijdformulier")]
#[command(about = "Convert between Excel and CSV for wedstrijdformulieren")]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand, Debug)]
enum Commands {
    /// Start the HTTP microservice
    Serve {
        /// Host to bind the HTTP server to
        #[arg(long, default_value = "0.0.0.0")]
        host: String,
        /// Port to bind the HTTP server to
        #[arg(long, default_value_t = 8080)]
        port: u16,
    },
    /// Convert an Excel (.xlsx) wedstrijdformulier to CSV
    Excel2csv {
        /// Input Excel file
        #[arg(short, long)]
        input: String,
        /// Output CSV file path
        #[arg(short, long)]
        output: String,
        /// Optional sheet name
        #[arg(short, long)]
        sheet: Option<String>,
    },
    /// Convert a scores CSV back to a formatted Excel wedstrijdformulier
    Csv2excel {
        /// Input CSV file (with Team,Stamnr,Naam,... columns)
        #[arg(short, long)]
        input: String,
        /// Output Excel file path (.xlsx)
        #[arg(short, long)]
        output: String,
    },
}

#[derive(Deserialize)]
struct ConversionResponseQuery {
    response: Option<String>,
}

#[derive(Serialize)]
struct HealthResponse {
    status: &'static str,
}

#[derive(Serialize)]
struct ErrorResponse {
    error: String,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct ConvertedFilePayload {
    filename: String,
    content_type: String,
    size_bytes: usize,
    data_base64: String,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct ConversionApiResponse {
    file: ConvertedFilePayload,
}

const SCORE_HEADERS: [&str; 15] = [
    "Stamnr",
    "Naam",
    "S1_1e",
    "S1_2e",
    "S1_3e",
    "S1_4e",
    "S1_5e",
    "S1_Totaal",
    "S2_1e",
    "S2_2e",
    "S2_3e",
    "S2_4e",
    "S2_5e",
    "S2_Totaal",
    "Totaal",
];

const MAX_MULTIPART_BYTES: usize = 50 * 1024 * 1024;

enum ScoresCsvLayout {
    Structured,
    WorksheetExport,
}

#[tokio::main]
async fn main() -> Result<()> {
    let cli = Cli::parse();

    match cli.command {
        Commands::Serve { host, port } => {
            run_server(&host, port).await?;
        }
        Commands::Excel2csv {
            input,
            output,
            sheet,
        } => {
            excel_to_csv(&input, &output, sheet.as_deref())?;
        }
        Commands::Csv2excel { input, output } => {
            csv_to_excel(&input, &output)?;
        }
    }
    Ok(())
}

async fn run_server(host: &str, port: u16) -> Result<()> {
    let cors = CorsLayer::new()
        .allow_origin("http://localhost:5173".parse::<HeaderValue>().unwrap())
        .allow_methods([Method::GET, Method::POST, Method::OPTIONS])
        .allow_headers(Any)
        .expose_headers([header::CONTENT_DISPOSITION, header::CONTENT_TYPE]);

    let app = Router::new()
        .route("/health", get(health_handler))
        .route("/excel-to-csv", post(excel_to_csv_handler))
        .route("/csv-to-excel", post(csv_to_excel_handler))
        .route("/generated-xlsx", get(generated_xlsx_handler))
        .layer(DefaultBodyLimit::max(MAX_MULTIPART_BYTES))
        .layer(cors);

    let address: SocketAddr = format!("{}:{}", host, port)
        .parse()
        .map_err(|e| anyhow!("Invalid bind address {}:{}: {}", host, port, e))?;

    let listener = tokio::net::TcpListener::bind(address).await?;
    println!("Microservice listening on http://{}", address);
    axum::serve(listener, app).await?;
    Ok(())
}

async fn health_handler() -> Json<HealthResponse> {
    Json(HealthResponse { status: "ok" })
}

async fn excel_to_csv_handler(
    Query(params): Query<ConversionResponseQuery>,
    multipart: Result<Multipart, MultipartRejection>,
) -> Response {
    let multipart = match parse_multipart(multipart) {
        Ok(multipart) => multipart,
        Err(error) => return error_response(StatusCode::BAD_REQUEST, error),
    };

    match handle_excel_to_csv(multipart, wants_json_response(params.response.as_deref())).await {
        Ok(response) => response,
        Err(error) => error_response(StatusCode::BAD_REQUEST, error),
    }
}

async fn csv_to_excel_handler(
    Query(params): Query<ConversionResponseQuery>,
    multipart: Result<Multipart, MultipartRejection>,
) -> Response {
    let multipart = match parse_multipart(multipart) {
        Ok(multipart) => multipart,
        Err(error) => return error_response(StatusCode::BAD_REQUEST, error),
    };

    match handle_csv_to_excel(multipart, wants_json_response(params.response.as_deref())).await {
        Ok(response) => response,
        Err(error) => error_response(StatusCode::BAD_REQUEST, error),
    }
}

fn parse_multipart(multipart: Result<Multipart, MultipartRejection>) -> Result<Multipart> {
    multipart.map_err(|rejection| {
        anyhow!(
            "Error parsing multipart/form-data request: {}. Ensure the request is multipart/form-data with a valid boundary and keep file size <= 50MB.",
            rejection.body_text()
        )
    })
}

async fn handle_excel_to_csv(mut multipart: Multipart, as_json: bool) -> Result<Response> {
    let temp_dir = TempDir::new()?;
    let mut input_bytes: Option<Vec<u8>> = None;
    let mut input_filename: Option<String> = None;
    let mut sheet_name: Option<String> = None;

    while let Some(field) = multipart.next_field().await? {
        let field_name = field.name().unwrap_or_default().to_string();
        match field_name.as_str() {
            "file" => {
                input_filename = field.file_name().map(ToString::to_string);
                input_bytes = Some(field.bytes().await?.to_vec());
            }
            "sheet" => {
                sheet_name = Some(field.text().await?);
            }
            _ => {}
        }
    }

    let input_bytes = input_bytes.ok_or_else(|| anyhow!("Missing multipart field 'file'"))?;
    let input_extension = detect_extension(input_filename.as_deref(), "xlsx");
    let input_path = temp_dir.path().join(format!("upload.{}", input_extension));
    let output_path = temp_dir.path().join("output.csv");

    fs::write(&input_path, input_bytes)?;
    excel_to_csv(
        path_as_str(&input_path)?,
        path_as_str(&output_path)?,
        sheet_name.as_deref(),
    )?;

    let output_bytes = fs::read(&output_path)?;

    if as_json {
        return Ok(json_conversion_response(
            "generated.csv",
            "text/csv; charset=utf-8",
            output_bytes,
        ));
    }

    Ok(binary_file_response(
        "text/csv; charset=utf-8",
        "generated.csv",
        output_bytes,
    ))
}

async fn handle_csv_to_excel(mut multipart: Multipart, as_json: bool) -> Result<Response> {
    let temp_dir = TempDir::new()?;
    let mut csv_bytes: Option<Vec<u8>> = None;
    let mut template_bytes: Option<Vec<u8>> = None;
    let mut convex_file_id: Option<String> = None;

    while let Some(field) = multipart.next_field().await? {
        let field_name = field.name().unwrap_or_default().to_string();
        match field_name.as_str() {
            "file" => {
                let bytes = field.bytes().await?.to_vec();
                validate_payload_bytes("file", &bytes)?;
                csv_bytes = Some(bytes);
            }
            "template" => {
                let bytes = field.bytes().await?.to_vec();
                validate_payload_bytes("template", &bytes)?;
                template_bytes = Some(bytes);
            }
            "convex_file_id" => {
                let value = field.text().await?;
                let trimmed = value.trim();
                if !trimmed.is_empty() {
                    convex_file_id = Some(trimmed.to_string());
                }
            }
            _ => {}
        }
    }

    if csv_bytes.is_none() {
        if let Some(file_id) = convex_file_id {
            let site_url = std::env::var("CONVEX_SITE_URL")
                .unwrap_or_else(|_| dotenv::var("CONVEX_SITE_URL").unwrap_or_default());
            if site_url.is_empty() {
                return Err(anyhow!(
                    "CONVEX_SITE_URL is not set but convex_file_id was provided"
                ));
            }

            let mut url =
                reqwest::Url::parse(&format!("{}/csv-files", site_url.trim_end_matches('/')))
                    .map_err(|e| anyhow!("Invalid CONVEX_SITE_URL '{}': {}", site_url, e))?;
            url.query_pairs_mut().append_pair("fileId", &file_id);

            let resp = reqwest::get(url.clone())
                .await
                .map_err(|e| anyhow!("Reqwest error: {}", e))?;

            if resp.status().is_success() {
                let fetched = resp.bytes().await?.to_vec();
                validate_payload_bytes("convex_file_id", &fetched)?;
                csv_bytes = Some(fetched);
            } else {
                return Err(anyhow!(
                    "Failed to fetch CSV from Convex at {}: Status {}",
                    url.as_str(),
                    resp.status()
                ));
            }
        }
    }

    let csv_bytes =
        csv_bytes.ok_or_else(|| anyhow!("Missing multipart field 'file' or 'convex_file_id'"))?;
    let csv_path = temp_dir.path().join("input.csv");
    let output_path = temp_dir.path().join("generated.xlsx");
    fs::write(&csv_path, csv_bytes)?;

    if let Some(template_bytes) = template_bytes {
        let template_path = temp_dir
            .path()
            .join("Digtale Wedstrijdformulier Template.xlsx");
        fs::write(template_path, template_bytes)?;
    }

    csv_to_excel(path_as_str(&csv_path)?, path_as_str(&output_path)?)?;

    let output_bytes = fs::read(&output_path)?;
    if as_json {
        return Ok(json_conversion_response(
            "generated.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            output_bytes,
        ));
    }
    Ok(binary_file_response(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "generated.xlsx",
        output_bytes,
    ))
}

fn binary_file_response(content_type: &str, filename: &str, body: Vec<u8>) -> Response {
    let mut response = Response::new(body.into());
    response.headers_mut().insert(
        header::CONTENT_TYPE,
        HeaderValue::from_str(content_type)
            .unwrap_or(HeaderValue::from_static("application/octet-stream")),
    );
    response.headers_mut().insert(
        header::CONTENT_DISPOSITION,
        HeaderValue::from_str(&format!("attachment; filename=\"{}\"", filename))
            .unwrap_or(HeaderValue::from_static("attachment")),
    );
    response
}

fn error_response(status: StatusCode, error: anyhow::Error) -> Response {
    let payload = Json(ErrorResponse {
        error: error.to_string(),
    });
    (status, payload).into_response()
}

fn wants_json_response(value: Option<&str>) -> bool {
    value
        .map(|mode| mode.eq_ignore_ascii_case("json"))
        .unwrap_or(false)
}

async fn generated_xlsx_handler() -> Response {
    let path = Path::new("generated.xlsx");
    match fs::read(path) {
        Ok(bytes) => binary_file_response(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "generated.xlsx",
            bytes,
        ),
        Err(err) => error_response(
            StatusCode::NOT_FOUND,
            anyhow!(
                "Could not load generated.xlsx from container filesystem: {}",
                err
            ),
        ),
    }
}

fn json_conversion_response(filename: &str, content_type: &str, bytes: Vec<u8>) -> Response {
    let payload = ConversionApiResponse {
        file: ConvertedFilePayload {
            filename: filename.to_string(),
            content_type: content_type.to_string(),
            size_bytes: bytes.len(),
            data_base64: BASE64_STANDARD.encode(bytes),
        },
    };

    (StatusCode::OK, Json(payload)).into_response()
}

fn detect_extension(filename: Option<&str>, default_extension: &str) -> String {
    filename
        .and_then(|name| Path::new(name).extension().and_then(|ext| ext.to_str()))
        .unwrap_or(default_extension)
        .to_string()
}

fn path_as_str(path: &Path) -> Result<&str> {
    path.to_str()
        .ok_or_else(|| anyhow!("Path contains non-UTF-8 characters: {:?}", path))
}

fn validate_payload_bytes(field_name: &str, bytes: &[u8]) -> Result<()> {
    if bytes.is_empty() {
        return Err(anyhow!("Multipart field '{}' is empty", field_name));
    }

    if bytes.len() > MAX_MULTIPART_BYTES {
        return Err(anyhow!(
            "Multipart field '{}' exceeds max size of {} bytes",
            field_name,
            MAX_MULTIPART_BYTES
        ));
    }

    Ok(())
}

fn validate_scores_dataframe(df: &DataFrame) -> Result<()> {
    if df.height() == 0 {
        return Err(anyhow!(
            "CSV payload did not contain any valid score rows. Ensure the uploaded CSV is a supported wedstrijdformulier export or structured score CSV."
        ));
    }
    Ok(())
}

// ── Excel → CSV ──────────────────────────────────────────────────────────────

fn excel_to_csv(input: &str, output: &str, sheet: Option<&str>) -> Result<()> {
    let mut workbook = open_workbook_auto(input)?;
    let sheet_name = if let Some(name) = sheet {
        name.to_string()
    } else {
        workbook
            .sheet_names()
            .first()
            .cloned()
            .ok_or_else(|| anyhow!("No sheets found in workbook"))?
    };

    let range = workbook
        .worksheet_range(&sheet_name)
        .map_err(|e| anyhow!("Sheet not found: {}: {}", sheet_name, e))?;

    let file = File::create(output)?;
    let mut writer = BufWriter::new(file);

    for row in range.rows() {
        let mut first = true;
        for cell in row {
            if !first {
                writer.write_all(b",")?;
            }
            first = false;

            let value = cell_to_string(cell);
            write_csv_field(&mut writer, &value)?;
        }
        writer.write_all(b"\n")?;
    }

    writer.flush()?;
    println!("CSV written to {}\n", output);

    let df = build_scores_dataframe(output)?;
    println!("{}", df);
    Ok(())
}

fn build_scores_dataframe(csv_path: &str) -> Result<DataFrame> {
    match detect_scores_csv_layout(csv_path)? {
        ScoresCsvLayout::Structured => build_scores_dataframe_from_structured_csv(csv_path),
        ScoresCsvLayout::WorksheetExport => build_scores_dataframe_from_worksheet_export(csv_path),
    }
}

fn detect_delimiter(csv_path: &str) -> Result<u8> {
    let mut file = std::fs::File::open(csv_path)?;
    let mut buffer = [0; 1024];
    use std::io::Read;
    let bytes_read = file.read(&mut buffer).unwrap_or(0);

    let commas = buffer[..bytes_read].iter().filter(|&&b| b == b',').count();
    let semicolons = buffer[..bytes_read].iter().filter(|&&b| b == b';').count();

    if semicolons > commas {
        Ok(b';')
    } else {
        Ok(b',')
    }
}

fn detect_scores_csv_layout(csv_path: &str) -> Result<ScoresCsvLayout> {
    let delimiter = detect_delimiter(csv_path)?;
    let rows = read_csv_records(csv_path, delimiter)?;

    if find_structured_header_row(&rows).is_some() {
        Ok(ScoresCsvLayout::Structured)
    } else {
        Ok(ScoresCsvLayout::WorksheetExport)
    }
}

fn has_structured_scores_headers(headers: &StringRecord) -> bool {
    header_index(headers, "Team").is_some()
        && header_index(headers, "Stamnr").is_some()
        && header_index(headers, "Naam").is_some()
}

fn find_structured_header_row(rows: &[StringRecord]) -> Option<usize> {
    rows.iter()
        .position(|row| has_structured_scores_headers(row))
}

fn read_csv_records(csv_path: &str, delimiter: u8) -> Result<Vec<StringRecord>> {
    let mut reader = ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_path(csv_path)?;
    reader
        .records()
        .collect::<std::result::Result<Vec<_>, csv::Error>>()
        .map_err(Into::into)
}

fn build_scores_dataframe_from_structured_csv(csv_path: &str) -> Result<DataFrame> {
    let delimiter = detect_delimiter(csv_path)?;
    let rows = read_csv_records(csv_path, delimiter)?;
    let header_row_idx = find_structured_header_row(&rows).ok_or_else(|| {
        anyhow!("Structured scores CSV must contain Team, Stamnr, and Naam headers")
    })?;
    let headers = rows[header_row_idx].clone();

    let team_idx = header_index(&headers, "Team")
        .ok_or_else(|| anyhow!("Structured scores CSV is missing Team header"))?;
    let score_indices = SCORE_HEADERS
        .iter()
        .map(|header| header_index(&headers, header))
        .collect::<Vec<_>>();

    let mut team_values = Vec::new();
    let mut score_values = SCORE_HEADERS
        .iter()
        .map(|_| Vec::new())
        .collect::<Vec<Vec<String>>>();

    for record in rows.iter().skip(header_row_idx + 1) {
        if record_is_empty(record) {
            continue;
        }

        let team = normalize_team_name(csv_field(record, team_idx));
        if team.is_empty() {
            continue;
        }

        team_values.push(team);
        for (column_idx, source_idx) in score_indices.iter().enumerate() {
            let value = source_idx
                .map(|idx| csv_field(record, idx).trim().to_string())
                .unwrap_or_default();
            score_values[column_idx].push(value);
        }
    }

    build_normalized_scores_dataframe(team_values, score_values)
}

fn build_scores_dataframe_from_worksheet_export(csv_path: &str) -> Result<DataFrame> {
    let delimiter = detect_delimiter(csv_path)?;
    let mut reader = ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_path(csv_path)?;
    let rows = reader
        .records()
        .collect::<std::result::Result<Vec<_>, csv::Error>>()?;

    let mut current_team = "";
    let mut rows_in_team = 0usize;
    let mut team_values = Vec::new();
    let mut score_values = SCORE_HEADERS
        .iter()
        .map(|_| Vec::new())
        .collect::<Vec<Vec<String>>>();

    for record in &rows {
        // Scan all cells in the row for team header keywords (resilient to column shifts).
        let mut found_team = None;
        let mut first_data_cell = "";
        let mut first_data_cell_idx = None;
        for i in 0..record.len() {
            let cell = csv_field(record, i).trim();
            let cell_lower = cell.to_lowercase();
            if cell_lower.contains("ontvangend") {
                found_team = Some("Ontvangend");
                break;
            }
            if cell_lower.contains("bezoekend") {
                found_team = Some("Bezoekend");
                break;
            }
            // Track the first non-empty cell for data-row detection.
            if first_data_cell.is_empty() && !cell.is_empty() {
                first_data_cell = cell;
                first_data_cell_idx = Some(i);
            }
        }

        if let Some(team) = found_team {
            current_team = team;
            rows_in_team = 0;
            continue;
        }

        if current_team.is_empty()
            || rows_in_team >= 5
            || first_data_cell.is_empty()
            || is_worksheet_header_row(first_data_cell)
            || !is_worksheet_data_row(first_data_cell)
        {
            continue;
        }

        team_values.push(current_team.to_string());
        rows_in_team += 1;

        let start_idx = first_data_cell_idx.unwrap_or(0);

        for (column_idx, values) in score_values.iter_mut().enumerate() {
            values.push(
                csv_field(&record, start_idx + column_idx)
                    .trim()
                    .to_string(),
            );
        }
    }

    build_normalized_scores_dataframe(team_values, score_values)
}

fn build_normalized_scores_dataframe(
    team_values: Vec<String>,
    score_values: Vec<Vec<String>>,
) -> Result<DataFrame> {
    let row_count = team_values.len();
    let mut columns = Vec::with_capacity(SCORE_HEADERS.len() + 1);
    columns.push(Column::new("Team".into(), team_values));

    for (header, values) in SCORE_HEADERS.iter().zip(score_values.into_iter()) {
        if values.len() != row_count {
            return Err(anyhow!(
                "Column {} has {} rows but Team has {} rows",
                header,
                values.len(),
                row_count
            ));
        }
        columns.push(Column::new((*header).into(), values));
    }

    DataFrame::new_infer_height(columns).map_err(Into::into)
}

fn strip_bom(value: &str) -> &str {
    value.trim_start_matches('\u{FEFF}')
}

fn header_index(headers: &StringRecord, name: &str) -> Option<usize> {
    headers
        .iter()
        .position(|header| strip_bom(header).trim().eq_ignore_ascii_case(name))
}

fn csv_field<'a>(record: &'a StringRecord, index: usize) -> &'a str {
    strip_bom(record.get(index).unwrap_or_default())
}

fn record_is_empty(record: &StringRecord) -> bool {
    record.iter().all(|field| field.trim().is_empty())
}

fn is_worksheet_header_row(first_cell: &str) -> bool {
    let lower = first_cell.to_ascii_lowercase();
    lower == "stam" || lower == "nr" || lower.starts_with("totaal")
}

/// Returns true if the first non-empty cell looks like a valid data-row
/// start (i.e. a numeric Stamnr). Rejects footer/notes rows like
/// "Gezien en akkoord 1." or "2.".
fn is_worksheet_data_row(first_cell: &str) -> bool {
    !first_cell.is_empty() && first_cell.chars().all(|c| c.is_ascii_digit())
}

fn normalize_team_name(value: &str) -> String {
    let trimmed = strip_bom(value).trim();
    let normalized = trimmed.to_ascii_lowercase();

    match normalized.as_str() {
        "" => String::new(),
        "1" | "ontvangend" | "home" | "thuis" => "Ontvangend".to_string(),
        "2" | "bezoekend" | "away" | "uit" => "Bezoekend".to_string(),
        _ => trimmed.to_string(),
    }
}

// ── CSV → Excel (formatted wedstrijdformulier) ──────────────────────────────

fn csv_to_excel(csv_path: &str, xlsx_path: &str) -> Result<()> {
    let df = build_scores_dataframe(csv_path)?;
    validate_scores_dataframe(&df)?;
    println!("Read DataFrame:\n{}\n", df);

    // For an exact style match, copy the original template workbook as output.
    let template_path = find_template_path(Path::new(csv_path))?;

    fs::copy(template_path, xlsx_path)?;

    // Fill values in the copied template so style/layout stay exactly the same.
    let mut book =
        read(xlsx_path).map_err(|e| anyhow!("Failed to open generated xlsx for writing: {}", e))?;

    let first_sheet_idx = 0usize;
    let sheet = book
        .get_sheet_mut(&first_sheet_idx)
        .ok_or_else(|| anyhow!("No sheet found in template workbook"))?;

    // Template mapping (1-based rows): Ontvangend 11-15, Bezoekend 22-26.
    write_team_to_template(sheet, &df, "Ontvangend", 11)?;
    write_team_to_template(sheet, &df, "Bezoekend", 22)?;

    write(&book, xlsx_path)
        .map_err(|e| anyhow!("Failed to save generated xlsx with data: {}", e))?;

    println!(
        "Excel with exact template style and filled data written to {}.",
        xlsx_path
    );
    Ok(())
}

fn find_template_path(base_path: &Path) -> Result<PathBuf> {
    let local_template = base_path
        .parent()
        .unwrap_or_else(|| Path::new("."))
        .join("Digtale Wedstrijdformulier Template.xlsx");
    let local_original = base_path
        .parent()
        .unwrap_or_else(|| Path::new("."))
        .join("Digtale Wedstrijdformulier 2025-2026.xlsx");

    let candidates = [
        local_template,
        local_original,
        PathBuf::from("Digtale Wedstrijdformulier Template.xlsx"),
        PathBuf::from("Digtale Wedstrijdformulier 2025-2026.xlsx"),
    ];

    candidates
        .into_iter()
        .find(|path| path.exists())
        .ok_or_else(|| anyhow!(
            "Template file not found. Tried Digtale Wedstrijdformulier Template.xlsx and Digtale Wedstrijdformulier 2025-2026.xlsx in the working directory and CSV directory."
        ))
}

fn write_team_to_template(
    sheet: &mut umya_spreadsheet::Worksheet,
    df: &DataFrame,
    team: &str,
    start_row: u32,
) -> Result<()> {
    let team_df = filter_team_df(df, team)?;

    // Template formula columns (0-based indices into SCORE_HEADERS):
    //   7 = S1_Totaal (col I, SUM formula)
    //  13 = S2_Totaal (col O, SUM formula)
    //  14 = Totaal    (col P, SUM formula)
    const FORMULA_COL_INDICES: [usize; 3] = [7, 13, 14];

    let data_rows = usize::min(team_df.height(), 5);
    for row_idx in 0..5usize {
        let excel_row = start_row + row_idx as u32;
        for (col_idx, col_name) in SCORE_HEADERS.iter().enumerate() {
            // Template data starts at column B (col_idx + 2), not A.
            let excel_col = excel_col_name((col_idx + 2) as u16);
            let addr = format!("{}{}", excel_col, excel_row);

            if row_idx >= data_rows {
                // Clear unused template placeholder rows (including formulas).
                sheet.get_cell_mut(addr.as_str()).set_value("");
            } else if FORMULA_COL_INDICES.contains(&col_idx) {
                // Skip formula columns for filled rows — let SUM formulas auto-compute.
                continue;
            } else {
                let value = dataframe_cell_to_string(&team_df, col_name, row_idx)?;
                sheet.get_cell_mut(addr.as_str()).set_value(value);
            }
        }
    }

    Ok(())
}

fn get_team_row_indices(df: &DataFrame, team: &str) -> Result<Vec<usize>> {
    let mut team_rows = Vec::new();
    let requested_team = normalize_team_name(team);

    for row in 0..df.height() {
        let value = dataframe_cell_to_string(df, "Team", row)?;
        if normalize_team_name(&value).eq_ignore_ascii_case(&requested_team) {
            team_rows.push(row);
        }
    }
    Ok(team_rows)
}

fn filter_team_df(df: &DataFrame, team: &str) -> Result<DataFrame> {
    let row_indices = get_team_row_indices(df, team)?;
    let idx_values: Vec<u32> = row_indices.iter().map(|&idx| idx as u32).collect();
    let idx_chunked = UInt32Chunked::from_slice("idx".into(), &idx_values);

    df.take(&idx_chunked)
        .map_err(|e| anyhow!("Failed to build filtered DataFrame: {}", e))
}

fn dataframe_cell_to_string(df: &DataFrame, column: &str, row: usize) -> Result<String> {
    let series = df.column(column)?;
    match series.get(row) {
        Ok(value) => match value {
            AnyValue::Null => Ok(String::new()),
            AnyValue::String(value) => Ok(value.to_string()),
            AnyValue::StringOwned(value) => Ok(value.as_str().to_string()),
            _ => {
                // If it's a string type, to_string() adds quotes. So we explicitly match string types above.
                // However, wait... AnyValue::String(s) -> s is a &str, so value.to_string() gives the string without quotes!
                // Wait, no. value.to_string() on &str gives the string. But wait! The AnyValue itself implements Display which adds quotes.
                // Let's extract from AnyValue.
                Ok(value.to_string().trim_matches('"').to_string())
            }
        },
        Err(_) => Err(anyhow!(
            "Failed to retrieve value at row {} in column {}",
            row,
            column
        )),
    }
}

fn excel_col_name(mut col_1_based: u16) -> String {
    let mut result = String::new();
    while col_1_based > 0 {
        let rem = (col_1_based - 1) % 26;
        result.insert(0, (b'A' + rem as u8) as char);
        col_1_based = (col_1_based - 1) / 26;
    }
    result
}

fn cell_to_string(cell: &Data) -> String {
    match cell {
        Data::Empty => String::new(),
        Data::String(s) => s.clone(),
        Data::Float(f) => f.to_string(),
        Data::Int(i) => i.to_string(),
        Data::Bool(b) => b.to_string(),
        Data::DateTime(dt) => dt.to_string(),
        Data::Error(e) => format!("{:?}", e),
        Data::DurationIso(d) => d.to_string(),
        Data::DateTimeIso(d) => d.to_string(),
    }
}

fn write_csv_field<W: Write>(writer: &mut W, value: &str) -> Result<()> {
    // Quote field if it contains comma, quote, or newline
    let needs_quotes = value.contains(',') || value.contains('"') || value.contains('\n');
    if needs_quotes {
        let escaped = value.replace('"', "\"\"");
        write!(writer, "\"{}\"", escaped)?;
    } else {
        writer.write_all(value.as_bytes())?;
    }
    Ok(())
}
#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;
    use tempfile::NamedTempFile;

    fn write_temp_csv(contents: &str) -> NamedTempFile {
        let mut file = NamedTempFile::new().expect("Create temp CSV");
        file.write_all(contents.as_bytes()).expect("Write temp CSV");
        file.flush().expect("Flush temp CSV");
        file
    }

    #[test]
    fn filter_team_df_with_numeric_team_column() {
        let df = DataFrame::new_infer_height(vec![
            Column::new("Team".into(), vec![1_i64, 2, 1]),
            Column::new("Stamnr".into(), vec!["10", "20", "30"]),
            Column::new("Naam".into(), vec!["Alice", "Bob", "Carl"]),
            Column::new("S1_1e".into(), vec!["0", "0", "0"]),
            Column::new("S1_2e".into(), vec!["0", "0", "0"]),
            Column::new("S1_3e".into(), vec!["0", "0", "0"]),
            Column::new("S1_4e".into(), vec!["0", "0", "0"]),
            Column::new("S1_5e".into(), vec!["0", "0", "0"]),
            Column::new("S1_Totaal".into(), vec!["0", "0", "0"]),
            Column::new("S2_1e".into(), vec!["0", "0", "0"]),
            Column::new("S2_2e".into(), vec!["0", "0", "0"]),
            Column::new("S2_3e".into(), vec!["0", "0", "0"]),
            Column::new("S2_4e".into(), vec!["0", "0", "0"]),
            Column::new("S2_5e".into(), vec!["0", "0", "0"]),
            Column::new("S2_Totaal".into(), vec!["0", "0", "0"]),
            Column::new("Totaal".into(), vec!["0", "0", "0"]),
        ])
        .expect("Create DF");

        let filtered = filter_team_df(&df, "1").expect("Filter team rows");
        assert_eq!(filtered.height(), 2);

        let team_0 = filtered.column("Team").unwrap().get(0).unwrap().to_string();
        assert_eq!(team_0, "1");
    }

    #[test]
    fn dataframe_cell_to_string_int_series() {
        let df = DataFrame::new_infer_height(vec![Column::new(
            "Team".into(),
            vec![1_i64, 2_i64, 3_i64],
        )])
        .expect("Create DF");
        let result = dataframe_cell_to_string(&df, "Team", 0).expect("Convert cell to string");
        assert_eq!(result, "1");
    }

    #[test]
    fn get_team_row_indices_numeric_team_column() {
        let df = DataFrame::new_infer_height(vec![
            Column::new("Team".into(), vec![1_i64, 2_i64, 1_i64]),
            Column::new("Stamnr".into(), vec!["10", "20", "30"]),
        ])
        .expect("Create DF");

        let indices = get_team_row_indices(&df, "1").expect("Get team row indices");
        assert_eq!(indices, vec![0, 2]);
    }

    #[test]
    fn get_team_row_indices_named_team_matches_numeric_series() {
        let df = DataFrame::new_infer_height(vec![
            Column::new("Team".into(), vec![1_i64, 2_i64, 1_i64]),
            Column::new("Stamnr".into(), vec!["10", "20", "30"]),
        ])
        .expect("Create DF");

        let indices =
            get_team_row_indices(&df, "Ontvangend").expect("Get team row indices by name");
        assert_eq!(indices, vec![0, 2]);
    }

    #[test]
    fn build_scores_dataframe_from_structured_csv_normalizes_numeric_teams() {
        let csv = concat!(
            "Team,Stamnr,Naam,S1_1e,S1_2e,S1_3e,S1_4e,S1_5e,S1_Totaal,S2_1e,S2_2e,S2_3e,S2_4e,S2_5e,S2_Totaal,Totaal\n",
            "1,1001,Alice,10,10,10,10,10,50,10,10,10,10,10,50,100\n",
            "2,2002,Bob,9,9,9,9,9,45,9,9,9,9,9,45,90\n"
        );
        let file = write_temp_csv(csv);

        let df =
            build_scores_dataframe(file.path().to_str().unwrap()).expect("Build structured DF");

        assert_eq!(df.height(), 2);
        assert_eq!(
            dataframe_cell_to_string(&df, "Team", 0).unwrap(),
            "Ontvangend"
        );
        assert_eq!(dataframe_cell_to_string(&df, "Stamnr", 0).unwrap(), "1001");
    }

    #[test]
    fn build_scores_dataframe_from_structured_csv_with_bom_header() {
        let csv = concat!(
            "\u{FEFF}Team,Stamnr,Naam,S1_1e,S1_2e,S1_3e,S1_4e,S1_5e,S1_Totaal,S2_1e,S2_2e,S2_3e,S2_4e,S2_5e,S2_Totaal,Totaal\n",
            "Ontvangend,1001,Alice,10,10,10,10,10,50,10,10,10,10,10,50,100\n",
            "Bezoekend,2002,Bob,9,9,9,9,9,45,9,9,9,9,9,45,90\n"
        );
        let file = write_temp_csv(csv);

        let df = build_scores_dataframe(file.path().to_str().unwrap())
            .expect("Build structured DF with BOM");

        assert_eq!(df.height(), 2);
        assert_eq!(
            dataframe_cell_to_string(&df, "Team", 0).unwrap(),
            "Ontvangend"
        );
        assert_eq!(dataframe_cell_to_string(&df, "Stamnr", 0).unwrap(), "1001");
    }

    #[test]
    fn build_scores_dataframe_from_structured_csv_with_leading_preamble() {
        let csv = concat!(
            "Preamble line,ignored,ignored,ignored,ignored,ignored,ignored,ignored,ignored,ignored,ignored,ignored,ignored,ignored,ignored,ignored\n",
            "Team,Stamnr,Naam,S1_1e,S1_2e,S1_3e,S1_4e,S1_5e,S1_Totaal,S2_1e,S2_2e,S2_3e,S2_4e,S2_5e,S2_Totaal,Totaal\n",
            "1,1001,Alice,10,10,10,10,10,50,10,10,10,10,10,50,100\n",
            "2,2002,Bob,9,9,9,9,9,45,9,9,9,9,9,45,90\n"
        );
        let file = write_temp_csv(csv);

        let df = build_scores_dataframe(file.path().to_str().unwrap())
            .expect("Build structured DF with preamble");

        assert_eq!(df.height(), 2);
        assert_eq!(
            dataframe_cell_to_string(&df, "Team", 0).unwrap(),
            "Ontvangend"
        );
        assert_eq!(dataframe_cell_to_string(&df, "Stamnr", 0).unwrap(), "1001");
    }

    #[test]
    fn build_scores_dataframe_from_exact_user_payload() {
        let csv = concat!(
            " ,,,,,,,,,,,,,,Let op! Formulier nog niet compleet ingevuld.,Incompleet\n",
            ",,,,,,,,,,,,,,,Verzenden via Whatsapp aan: 06 384 600 14\n",
            ",,,,,,,,,,,,,,,of per mail aan: uitslagen@aaltenseschietbond.nl\n",
            ",Wedstrijd op,,,,,,,,,,,,,Wedstrijdnummer,\n",
            ",Ontvangend verenigingsvijftal,,,,,,,Nr,,,Klasse,,,,\n",
            ",Stam,Naam,Aantal punten eerste serie,,,,,,Aantal punten tweede serie,,,,,,Totaal\n",
            ",nr,,1e,2e,3e,4e,5e,Totaal,1e,2e,3e,4e,5e,Totaal,Series\n",
            ",1,,10,,,,,0,,,,,,0,0\n",
            ",2,,10,,,,,0,,,,,,0,0\n",
            ",3,,10,,,,,0,,,,,,0,0\n",
            ",4,,10,,,,,0,,,,,,0,0\n",
            ",5,,10,,,,,0,,,,,,0,0\n",
            ",,,Totaal 1e vijf series,,,,,0,Totaal 2e vijf series,,,,,0,0\n",
            ",Bezoekend verenigingsvijftal,,,,,,,Nr,,,Klasse,,,,\n",
            ",Stam,Naam,Aantal punten eerste serie,,,,,,Aantal punten tweede serie,,,,,,Totaal\n",
            ",nr,,1e,2e,3e,4e,5e,Totaal,1e,2e,3e,4e,5e,Totaal,Series\n",
            ",1,,,,,,,0,,,,,,0,0\n",
            ",2,,,,,,,0,,,,,,0,0\n",
            ",3,,,,,,,0,,,,,,0,0\n",
            ",4,,,,,,,0,,,,,,0,0\n",
            ",5,,,,,,,0,,,,,,0,0\n",
            ",,,Totaal 1e vijf series,,,,,0,Totaal 2e vijf series,,,,,0,0\n",
            ",,,,,,,,Gezien en akkoord 1.,,,,,,,\n",
            ",,,,,,,,2.,,,,,,,\n"
        );
        let file = write_temp_csv(csv);

        let df = build_scores_dataframe(file.path().to_str().unwrap())
            .expect("Build DF from exact user payload");

        assert_eq!(df.height(), 10);
        assert_eq!(filter_team_df(&df, "Ontvangend").unwrap().height(), 5);
        assert_eq!(filter_team_df(&df, "Bezoekend").unwrap().height(), 5);
        assert_eq!(dataframe_cell_to_string(&df, "Stamnr", 0).unwrap(), "1");
    }

    #[test]
    fn csv_to_excel_rejects_csv_with_no_score_rows() {
        let dir = tempfile::TempDir::new().expect("Create temp dir");
        let csv_path = dir.path().join("empty.csv");
        let xlsx_path = dir.path().join("output.xlsx");

        fs::write(&csv_path, "Team,Stamnr,Naam,S1_1e,S1_2e,S1_3e,S1_4e,S1_5e,S1_Totaal,S2_1e,S2_2e,S2_3e,S2_4e,S2_5e,S2_Totaal,Totaal\n").expect("Write empty CSV");

        let err = csv_to_excel(csv_path.to_str().unwrap(), xlsx_path.to_str().unwrap())
            .expect_err("Expected csv_to_excel to reject empty score CSV");
        assert!(
            err.to_string()
                .contains("CSV payload did not contain any valid score rows")
        );
    }

    #[test]
    fn build_scores_dataframe_from_worksheet_export_supports_multi_digit_stamnr() {
        let csv = concat!(
            "Ontvangend verenigingsvijftal,,,,,,,,,,,,,,,\n",
            "Stam,Naam,Aantal punten eerste serie,,,,,,Aantal punten tweede serie,,,,,,Totaal,\n",
            "nr,,1e,2e,3e,4e,5e,Totaal,1e,2e,3e,4e,5e,Totaal,Series,\n",
            "1001,Alice,10,10,10,10,10,50,10,10,10,10,10,50,100\n",
            "1002,Bob,9,9,9,9,9,45,9,9,9,9,9,45,90\n",
            "1003,Carl,8,8,8,8,8,40,8,8,8,8,8,40,80\n",
            "1004,Daan,7,7,7,7,7,35,7,7,7,7,7,35,70\n",
            "1005,Eva,6,6,6,6,6,30,6,6,6,6,6,30,60\n",
            "Bezoekend verenigingsvijftal,,,,,,,,,,,,,,,\n",
            "Stam,Naam,Aantal punten eerste serie,,,,,,Aantal punten tweede serie,,,,,,Totaal,\n",
            "nr,,1e,2e,3e,4e,5e,Totaal,1e,2e,3e,4e,5e,Totaal,Series,\n",
            "2001,Finn,10,10,10,10,10,50,10,10,10,10,10,50,100\n",
            "2002,Gwen,9,9,9,9,9,45,9,9,9,9,9,45,90\n",
            "2003,Hugo,8,8,8,8,8,40,8,8,8,8,8,40,80\n",
            "2004,Iris,7,7,7,7,7,35,7,7,7,7,7,35,70\n",
            "2005,Jens,6,6,6,6,6,30,6,6,6,6,6,30,60\n"
        );
        let file = write_temp_csv(csv);

        let df = build_scores_dataframe(file.path().to_str().unwrap()).expect("Build worksheet DF");

        assert_eq!(df.height(), 10);
        assert_eq!(dataframe_cell_to_string(&df, "Stamnr", 0).unwrap(), "1001");
        assert_eq!(filter_team_df(&df, "Bezoekend").unwrap().height(), 5);
    }

    #[test]
    fn csv_to_excel_roundtrip_preserves_scores() {
        // This test requires the template file to exist in the project root.
        let template = Path::new("Digtale Wedstrijdformulier Template.xlsx");
        if !template.exists() {
            eprintln!("Skipping roundtrip test: template file not found");
            return;
        }

        let csv = concat!(
            "Team,Stamnr,Naam,S1_1e,S1_2e,S1_3e,S1_4e,S1_5e,S1_Totaal,S2_1e,S2_2e,S2_3e,S2_4e,S2_5e,S2_Totaal,Totaal\n",
            "Ontvangend,1001,Alice,85,90,92,88,95,450,87,91,93,89,96,456,906\n",
            "Ontvangend,1002,Bob,80,82,78,84,81,405,79,83,77,85,80,404,809\n",
            "Bezoekend,2001,Carl,90,88,91,87,89,445,92,86,90,88,91,447,892\n",
            "Bezoekend,2002,Daan,75,77,73,79,76,380,74,78,72,80,75,379,759\n"
        );

        let dir = tempfile::TempDir::new().expect("Create temp dir");
        let csv_path = dir.path().join("input.csv");
        let xlsx_path = dir.path().join("output.xlsx");
        let roundtrip_csv = dir.path().join("roundtrip.csv");

        // Copy template next to CSV so find_template_path discovers it.
        let template_dest = dir.path().join("Digtale Wedstrijdformulier Template.xlsx");
        fs::copy(template, &template_dest).expect("Copy template");

        fs::write(&csv_path, csv).expect("Write input CSV");
        csv_to_excel(csv_path.to_str().unwrap(), xlsx_path.to_str().unwrap())
            .expect("csv_to_excel");

        // Read the generated xlsx back as CSV.
        excel_to_csv(
            xlsx_path.to_str().unwrap(),
            roundtrip_csv.to_str().unwrap(),
            None,
        )
        .expect("excel_to_csv roundtrip");

        let df =
            build_scores_dataframe(roundtrip_csv.to_str().unwrap()).expect("Build roundtrip DF");

        // Must have all 4 data rows.
        assert_eq!(df.height(), 4, "Expected 4 rows, got {}", df.height());

        // Verify team assignment.
        assert_eq!(
            filter_team_df(&df, "Ontvangend").unwrap().height(),
            2,
            "Expected 2 Ontvangend rows"
        );
        assert_eq!(
            filter_team_df(&df, "Bezoekend").unwrap().height(),
            2,
            "Expected 2 Bezoekend rows"
        );

        // Verify individual score values survived the roundtrip.
        assert_eq!(dataframe_cell_to_string(&df, "Stamnr", 0).unwrap(), "1001");
        assert_eq!(dataframe_cell_to_string(&df, "Naam", 0).unwrap(), "Alice");
        assert_eq!(dataframe_cell_to_string(&df, "S1_1e", 0).unwrap(), "85");
        assert_eq!(dataframe_cell_to_string(&df, "S2_5e", 0).unwrap(), "96");

        // Bezoekend first row.
        assert_eq!(dataframe_cell_to_string(&df, "Stamnr", 2).unwrap(), "2001");
        assert_eq!(dataframe_cell_to_string(&df, "Naam", 2).unwrap(), "Carl");
        assert_eq!(dataframe_cell_to_string(&df, "S1_1e", 2).unwrap(), "90");
    }

    #[test]
    fn worksheet_export_parser_handles_column_shifted_data() {
        // Simulate the column-shifted output that umya-spreadsheet produces (data in col B+).
        let csv = concat!(
            ",Ontvangend verenigingsvijftal,,,,,,,Nr,,,Klasse,,,,,\n",
            ",,,,,,,,,,,,,,,,\n",
            ",Stam,Naam,Aantal punten eerste serie,,,,,,Aantal punten tweede serie,,,,,,Totaal,\n",
            ",nr,,1e,2e,3e,4e,5e,Totaal,1e,2e,3e,4e,5e,Totaal,Series,\n",
            ",1001,Alice,85,90,92,88,95,450,87,91,93,89,96,456,906,0,\n",
            ",1002,Bob,80,82,78,84,81,405,79,83,77,85,80,404,809,0,\n",
            ",,,Totaal 1e vijf series,,,,,0,Totaal 2e vijf series,,,,,0,0,\n",
            ",,,,,,,,,,,,,,,,\n",
            ",Bezoekend verenigingsvijftal,,,,,,,Nr,,,Klasse,,,,,\n",
            ",,,,,,,,,,,,,,,,\n",
            ",Stam,Naam,Aantal punten eerste serie,,,,,,Aantal punten tweede serie,,,,,,Totaal,\n",
            ",nr,,1e,2e,3e,4e,5e,Totaal,1e,2e,3e,4e,5e,Totaal,Series,\n",
            ",2001,Carl,90,88,91,87,89,445,92,86,90,88,91,447,892,0,\n",
            ",2002,Daan,75,77,73,79,76,380,74,78,72,80,75,379,759,0,\n"
        );
        let file = write_temp_csv(csv);

        let df = build_scores_dataframe(file.path().to_str().unwrap())
            .expect("Build DF from column-shifted worksheet export");

        assert_eq!(df.height(), 4, "Expected 4 rows, got {}", df.height());
        assert_eq!(filter_team_df(&df, "Ontvangend").unwrap().height(), 2);
        assert_eq!(filter_team_df(&df, "Bezoekend").unwrap().height(), 2);
        assert_eq!(dataframe_cell_to_string(&df, "Stamnr", 0).unwrap(), "1001");
        assert_eq!(dataframe_cell_to_string(&df, "Naam", 0).unwrap(), "Alice");
        assert_eq!(dataframe_cell_to_string(&df, "S1_1e", 0).unwrap(), "85");
    }
}
