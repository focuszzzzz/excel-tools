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

- **ExcelController** — REST endpoints under `/excel/`. Each feature is a POST endpoint accepting `MultipartFile` uploads and returning `byte[]` (Excel or ZIP). Error handling returns status codes only (400/500).
- **ExcelService** — All business logic in one service class. Uses EasyExcel streaming API to read/write Excel. Fuzzy matching logic lives here, using utility classes for cleaning and comparison.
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
- Uses EasyExcel streaming (not Apache POI in-memory) to handle large files without OOM
