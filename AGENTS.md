# Project Guidelines

## Scope

- This repository is a single-binary Rust microservice for converting wedstrijdformulier Excel and CSV files.
- The primary implementation lives in `src/main.rs`; prefer focused edits in the existing flow before introducing new modules or abstractions.

## Architecture

- CLI entrypoints are `serve`, `excel2csv`, and `csv2excel`.
- HTTP routes are `/health`, `POST /excel-to-csv`, `POST /csv-to-excel`, and `GET /generated-xlsx`.
- `csv_to_excel` depends on `Digtale Wedstrijdformulier Template.xlsx`; preserve the template-driven workbook layout instead of re-creating formatting in code.
- CSV input is normalized into a Polars `DataFrame`, but request parsing is string-first via the `csv` crate and must continue to support both structured score CSVs and worksheet-export CSV blocks.

## Build And Test

- Run `cargo fmt` after Rust edits.
- Run `cargo check` for any code change.
- Run `cargo test` when changing CSV parsing, team normalization, template lookup, or worksheet writing logic.
- Run the service locally with `cargo run -- serve --host 0.0.0.0 --port 8080`.
- Use `docker compose up --build` for the containerized service and `docker compose --profile debug up --build` for the watch-based debug container.

## Conventions

- Keep error handling with `anyhow` and return clear user-facing messages from HTTP handlers.
- Preserve the current multipart API contract: `file`, `sheet`, `template`, `convex_file_id`, and optional `response=json`.
- Keep team alias normalization intact: `1` maps to `Ontvangend` and `2` maps to `Bezoekend`.
- Do not replace workbook formula cells with hardcoded totals; totals should keep coming from the Excel template.
- The template filename is intentionally spelled `Digtale Wedstrijdformulier Template.xlsx`; if that ever changes, update every lookup and packaging path together.
- `CONVEX_SITE_URL` is only required when handling `convex_file_id`; do not make normal file uploads depend on it.
