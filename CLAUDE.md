# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Google Apps Script project that automates monthly Pulse (employee engagement) reports for CondoConta. Reads survey responses from a Google Sheet, generates a per-area PowerPoint presentation with AI-generated HR insights, and sends an HTML email summary.

There are no build steps, tests, or package managers — code runs directly in the Apps Script editor or via time-based triggers.

## Running / Deploying

| Action | How |
|--------|-----|
| Run the email report | Execute `enviarRelatorioPulse()` in the Apps Script editor |
| Generate the PPTX only | Execute `gerarApresentacaoPulse()` |
| Debug logs | View → Logs (Cmd/Ctrl + Enter) in the Apps Script editor |
| Schedule execution | Add a time-based trigger via ScriptApp or Apps Script UI |

## Architecture

### Data flow

```
Google Sheet "Pulses 2.0"
  └─ carregarPlanilha()        → raw data + column index map (idx)
  └─ calcularPeriodosEAreas()  → last 3 months + unique areas

For each area:
  └─ calcularPulse()           → metrics object (averages, NPS, ranking)
  └─ buscarInsightsOpenRouter() → AI-generated HR insights (OpenRouter/GPT-4o-mini)
  └─ adicionarSlideArea()      → SlidesApp slide

gerarBlobApresentacao()  → exports as .pptx blob (deletes the Slides file)
enviarRelatorioPulse()   → calls gerarApresentacaoPulse() + GmailApp.sendEmail()
```

### File responsibilities

- **`Dados.js`** — shared data layer: `carregarPlanilha`, `calcularPeriodosEAreas`, `calcularPulse`, `converterEscala`, `normalizarArea`, `fmt`. All functions here are pure data — no UI, no API calls.
- **`Reporte_Geral.js`** — email output only: `enviarRelatorioPulse` (entry point), `montarEmailPulse`, `montarEmailVazioP`, HTML helpers (`barraScore`, `corNps`, `labelNps`).
- **`Reporte_Areas.js`** — slides output only: `gerarApresentacaoPulse` (entry point), `criarApresentacao`, `gerarBlobApresentacao`, `buscarInsightsOpenRouter`, all `adicionar*` slide builders, `gerarGraficoUnificado`, `inserirTexto`.

### Column index map (`idx`)

All functions receive an `idx` object built from the spreadsheet header row. Column names are in Portuguese (e.g. `"Qual sua area?"`, `"Mes"`, `"Ano"`). Never hardcode column positions — always use `idx.IDX_*` constants.

### Scale conversion

Survey answers are text (e.g. `"Bem"`, `"Muito bem"`) stored as `"id|label"` format. `converterEscala(valor, tipo)` splits on `"|"`, takes the last part, and maps it to 1–5. Supported types: `sentimento`, `lideranca`, `time`, `ai_tempo`, `ai_qual`.

### Scoring formulas

- **Area score**: `(lideranca × 5 + sentimento × 3 + time × 2) / 10`
- **eNPS**: `((promotores − detratores) / total) × 100`
- **AI score**: average of `mediaAiTempo` and `mediaAiQual`

### Area normalization

`normalizarArea()` maps legacy area names to canonical ones (e.g. `"Controlling"` → `"Finance"`). Add new mappings there when areas are renamed or merged.

### OpenRouter integration

`buscarInsightsOpenRouter()` in `Reporte_Areas.js` sends employee comments to `openai/gpt-4o-mini` via OpenRouter and expects a JSON response with three keys: `"O que estamos fazendo bem"`, `"Onde o sapato esta apertando"`, `"O que as pessoas desejam"`. The function strips markdown code fences before parsing.

> **Security**: A API key do OpenRouter é lida via `PropertiesService.getScriptProperties().getProperty("OPENROUTER_API_KEY")`. Configure pelo menu **Project Settings → Script Properties** no editor do Apps Script.

> **Convenção de mês**: todos os filtros usam `getMonth() + 1` (1-indexed: jan=1), consistente com os dados da planilha e com `calcularPeriodosEAreas`.

---

## Version Control

After each significant delivery (new feature, bug fix, or structural change), run the global `/git` skill to commit following project conventions — branch naming, commit messages, and PR flow.

---

## Google Apps Script Reference

Cloud-based JavaScript platform (V8 runtime) for automating Google Workspace. OAuth is handled automatically based on declared scopes.

### Core services used in this project

- **SpreadsheetApp** — read survey data from "Pulses 2.0"
- **SlidesApp** — create and populate the presentation
- **GmailApp** — send the HTML email with PPTX attachment
- **DriveApp** — trash the intermediate Slides file after export
- **UrlFetchApp** — export PPTX and call OpenRouter API
- **Charts** — generate grouped column charts as PNG blobs
- **ScriptApp** — obtain OAuth token for the export request

### Best practices

- **Batch operations** — read/write ranges in bulk, never cell-by-cell in loops
- **Error handling** — wrap operations in `try/catch`, log with `Logger.log()`
- **Persistent storage** — use `PropertiesService` for API keys and configuration
- **Execution limit** — 6-minute timeout; split large jobs across triggers if needed
- **Validate before access** — check objects exist before reading properties

### Troubleshooting

| Issue | Solution |
|-------|----------|
| Execution timeout | Split work into smaller batches or use multiple triggers |
| Authorisation error | Check OAuth scopes in `appsscript.json` manifest |
| Quota exceeded | Reduce API call frequency, use `CacheService` |
| Null reference | Validate objects exist before accessing properties |
| PPTX export 403 | Ensure `ScriptApp.getOAuthToken()` scope includes Drive |
