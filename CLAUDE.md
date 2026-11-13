# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Excel automation tool (Excel自动化处理工具) with a Spring Boot backend and Vue 3 frontend. Processes Excel files for e-commerce and data operations — merging order tables, filling tracking numbers back into original orders, template conversion, and splitting orders by pack quantity.

## Tech Stack

- **Backend**: Java 17, Spring Boot 3.2.0, EasyExcel 3.3.2, Lombok
- **Frontend**: Vue 3.3.4, Vite 5.0.8, Element Plus, Axios
- **Build**: Maven (backend), npm (frontend)

## Build & Run Commands

```bash
# Backend
mvn clean install                          # build JAR
mvn spring-boot:run                        # run dev server on :8080
./build.ps1 clean install                  # PowerShell wrapper (sets JAVA_HOME)
./build.ps1 spring-boot:run                # PowerShell run wrapper

# Frontend
cd frontend && npm install && npm run dev  # dev server on :3000
cd frontend && npm run build               # production build to frontend/dist/

# Combined build for deployment
./build-for-deploy.ps1                     # builds JAR + frontend dist
```

Tests exist under `src/test/java/com/dapeng/exceltools/` (JUnit 5 + MockMvc standalone setup, no Spring context boot). No linting is configured.

## Architecture

### Backend (`src/main/java/com/dapeng/exceltools/`)

Three-layer design, all in one package:

- **ExcelController** — REST endpoints under `/excel/`. Each feature is a POST endpoint accepting `MultipartFile` uploads and returning `byte[]` (Excel or ZIP). Order validation errors return UTF-8 text with HTTP 400; unexpected failures return HTTP 500.
- **ExcelService** — Coordinates POI workbook processing and EasyExcel PDD exports. Address matching lives here; `OrderSheetLayout`, `OrderIdentity`, and `ShipmentProducts` handle header recognition, identity/numeric boundaries, and product cross-checks.
- **dto/** — EasyExcel-annotated DTOs for reading/writing Excel rows (`PDDSourceRow`, `PDDTemplateDTO`, `AlarmSplitExportResult`). Features with no fixed column layout (product-detail merge, tracking fill, pack split, alarm split) work directly on POI `Row`/`Cell` instead of DTOs.
- **util/** — `StringCleaner` (strips non-alphanumeric for unique ID generation).

### Frontend (`frontend/src/`)

Single-page app. `ExcelProcessor.vue` is the main (and only) component — radio buttons for mode selection, file upload via Element Plus, API calls to backend.

### API Endpoints

All under `/api/excel/` (context-path from `application.yml`):

| Endpoint | Purpose |
|---|---|
| `POST /merge-product-details` | Merge multiple files, keep all original columns plus per-product quantity details |
| `POST /fill-merged-order-tracking` | Write tracking numbers back to pre-merge original orders |
| `POST /convert-pdd` | Convert to PDD (Pinduoduo) import template |
| `POST /split-order-packs` | Split orders by max quantity per pack and generate the PDD import template |
| `POST /split-alarm-by-day` | Split rows into per-day sheets by column E (backend only — no UI entry) |
| `GET /health` | Health check |

### Key Constraints

- All Excel processing reads Sheet1 only
- File upload limit: 50MB (configured in `application.yml`)
- Frontend base path: `/zpfexcel/` (Vite config) with proxy to backend at `:8080`
- Backend context path: `/api` — so full API prefix is `/api/excel/`
- Order tools read POI workbooks in memory; EasyExcel writes PDD templates. ZIP output also occupies memory.
- All four order tools recognize one header within the first 20 rows and start from the next row; column positions remain fixed.
- Preserve verified PDD address cleaning/fallback behavior. Numeric address segments and aggregated product quantities provide additional checks. Partial target uploads are reported as insufficient cross-check coverage, not automatically rejected.
