# Lector de CVs con servicios de Google / AI Resume Reader with Google Services

<p align="center">
  <a href="#español">🇪🇸 Español</a> •
  <a href="#english">🇬🇧 English</a>
</p>

---

<a id="español"></a>
## 🇪🇸 Español

Sistema automatizado de **análisis, estructuración y búsqueda semántica de Currículums Vitae** construido sobre **Google Apps Script**, **Google Sheets**, **Google Drive**, **Gemini API** y **AppSheet**.

Procesa CVs en distintos formatos (PDF, Word, Google Docs e imágenes), extrae datos estructurados mediante IA (con respaldo visual multimodal para CVs diseñados o escaneados), los organiza en una base de datos deduplicada en Sheets y permite buscar candidatos tanto por palabras clave como por similitud semántica usando embeddings.

### Funcionalidades principales

- **Extracción estructurada con Gemini (`gemini-3.1-flash-lite`)**: obtiene 18 campos estandarizados (datos personales, contacto, ubicación, formación, cursos, habilidades duras y blandas, idiomas, años de experiencia, último puesto y resumen técnico).
- **Pipeline híbrido texto + visión multimodal**: intenta primero extracción de texto/OCR con Google Drive y, si el texto es insuficiente o incompleto, convierte el documento (incluyendo `.docx`/`.doc` → PDF) y lo analiza visualmente con Gemini. Detecta archivos corruptos y documentos que no son CVs.
- **Deduplicación y actualización inteligente**: identifica candidatos existentes (por DNI o combinación Nombre + Apellido + Email) y actualiza solo campos modificables conservando datos inmutables y estados de gestión (`Contratado`, `Eliminado`).
- **Procesamiento por lotes y modo continuo**: procesa lotes de hasta 50 CVs con control de tiempo de ejecución y triggers automáticos cada 30 segundos hasta completar toda la cola.
- **Reintento selectivo de fallidos**: reprocesa automáticamente los CVs con error omitiendo los descartados como no-CV o corruptos.
- **Búsqueda híbrida (keywords + embeddings)**: usa búsqueda por coincidencia textual para consultas cortas (≤ 2 palabras) y similitud coseno con `gemini-embedding-2-preview` + caché local para descripciones de perfil, con filtros por localidad, educación, experiencia mínima e idioma.
- **Integración en tiempo real con AppSheet**: endpoints dedicados (`procesarCVPorId`, `ejecutarBusquedaDesdeApp`) para disparar desde Bots de AppSheet al subir un CV o ejecutar una búsqueda.

### Arquitectura

```mermaid
flowchart LR
    U["Usuario / AppSheet"] --> S["Google Sheets<br/>Conector (conector.gs)"]
    S -- "Biblioteca Motor.*" --> M["Google Apps Script<br/>Motor (main.gs)"]
    M <--> D["Google Drive<br/>Carpeta de CVs + Drive API v3"]
    M <--> G["Gemini API<br/>Extracción JSON + Embeddings"]
    M --> S
```

### Estructura del repositorio

```text
Lector-de-CVs-con-servicios-de-Google/
├── src/
│   ├── motor/
│   │   ├── main.gs             # Biblioteca standalone ("Motor"): análisis, búsqueda y endpoints AppSheet
│   │   └── appsscript.json     # Manifest con runtime V8 y servicio avanzado Drive API v3
│   └── conector/
│       ├── conector.gs         # Script vinculado a la planilla: menú personalizado y generador de IDs (onEdit)
│       └── appsscript.json     # Manifest de referencia con la dependencia de la biblioteca Motor
├── .gitattributes
├── .gitignore
├── LICENSE
└── README.md
```

### Estructura de Google Sheets

Creá una planilla de Google Sheets con las siguientes pestañas:

| Pestaña | Uso | Columnas principales |
|---|---|---|
| `Entrada` | Cola de CVs a procesar (links de Drive o archivos de AppSheet) | `ID`, `Link al CV`, `Archivo_Local`, `Estado`, `Fecha_Procesado`, `Resultado_Resumen` |
| `Base de Datos` | Candidatos procesados (las columnas se generan automáticamente) | `Embedding`, `ID_Candidato`, campos extraídos (`Nombre`, `Apellido`, `DNI`, …), `Link_Original` (+ opcionales `Contratado`, `Eliminado`) |
| `Buscador` *(opcional)* | Búsqueda directa desde Sheets | `B2`: Consulta · `B3`: Localidad · `B4`: Educación · `B5`: Exp. mínima · `B6`: Idioma · Resultados desde `A8:H` |
| `App_Busqueda` *(AppSheet)* | Consultas enviadas desde la app | `ID_Busqueda`, `Consulta`, `Filtro_Localidad`, `Filtro_Educacion`, `Filtro_Experiencia_Min`, `Filtro_Idioma`, `Estado_Busqueda`, `Resultados_Encontrados`, `Fecha_Busqueda` |
| `App_Resultados` *(AppSheet)* | Resultados devueltos a la app | `ID_Resultado`, `ID_Busqueda`, `Match`, `Nombre_Completo`, `Resumen`, `Ultimo_Puesto`, `Localidad`, `Experiencia_Anios`, `Idiomas`, `Link_CV` |

> Las pestañas ocultas `Cache_Busquedas` y `Log_Ejecuciones` se crean automáticamente en la primera ejecución.

### Instalación y configuración

1. **Crear la planilla de Google Sheets**
   - Creá una planilla nueva con las pestañas `Entrada`, `Base de Datos` y (según necesites) `Buscador`, `App_Busqueda` y `App_Resultados`.
   - Copiá el **ID de la planilla** desde su URL:
     `https://docs.google.com/spreadsheets/d/`**`<TU_ID_DE_PLANILLA>`**`/edit`

2. **Configurar el proyecto standalone `Motor`**
   - Entrá a [script.google.com](https://script.google.com/) y creá un proyecto nuevo.
   - Pegá el contenido de [`src/motor/main.gs`](src/motor/main.gs).
   - En **Servicios (+)** del panel izquierdo, agregá **Drive API** versión **v3** (identificador `Drive`).
   - En **Configuración del proyecto → Propiedades del script**, agregá:
     - `GEMINI_API_KEY`: tu clave de API de [Google AI Studio](https://aistudio.google.com/).
     - `ID_PLANILLA`: el ID de tu Google Sheet *(también podés reemplazar `REEMPLAZAR_CON_ID_DE_TU_PLANILLA` en `CONFIG.ID_PLANILLA`, aunque Propiedades del Script tiene prioridad)*.
   - Ejecutá `asegurarHeaders` una vez para otorgar los permisos iniciales.
   - Copiá el **ID de secuencia de comandos** del proyecto (en *Configuración del proyecto*).

3. **Configurar el script `Conector` en la planilla**
   - Desde tu Google Sheet, abrí **Extensiones → Apps Script**.
   - Pegá el contenido de [`src/conector/conector.gs`](src/conector/conector.gs).
   - En **Bibliotecas (+)**, pegá el Script ID del `Motor`, elegí la versión (o `HEAD` en desarrollo) y asignale exactamente el identificador **`Motor`**.
   - Recargá la planilla: aparecerá el menú **🤖 ANALIZADOR IA**.

4. **Integración con AppSheet *(opcional)***
   - Conectá las tablas `Entrada`, `Base de Datos`, `App_Busqueda` y `App_Resultados` en AppSheet.
   - Configurá un Bot al agregar una fila en `Entrada` que llame a `procesarCVPorId(ID)`.
   - Configurá un Bot al agregar una fila en `App_Busqueda` que llame a `ejecutarBusquedaDesdeApp(ID_Busqueda)`.

### Parámetros configurables (`CONFIG`)

| Clave | Valor por defecto | Descripción |
|---|---|---|
| `ID_PLANILLA` | `REEMPLAZAR_CON_ID_DE_TU_PLANILLA` | ID de la planilla (se prioriza la Script Property `ID_PLANILLA`) |
| `CARPETA_CVS` | `CVs_AppSheet` | Carpeta de Drive donde se organizan los CVs subidos por AppSheet |
| `LOTE_SIZE` | `50` | Cantidad máxima de CVs por ejecución |
| `MODELO` | `gemini-3.1-flash-lite` | Modelo de Gemini para extracción (texto y multimodal) |
| `MODELO_EMBEDDING` | `gemini-embedding-2-preview` | Modelo para generar embeddings de búsqueda semántica |
| `TIEMPO_MAX_MS` | `300000` | Límite de tiempo por lote (5 min, margen seguro frente al límite de 6 min de Apps Script) |
| `MAX_CACHE` | `500` | Máximo de consultas cacheadas en `Cache_Busquedas` |
| `MAX_RESULTADOS` | `50` | Cantidad máxima de candidatos devueltos por búsqueda |

### Uso diario

Desde el menú **🤖 ANALIZADOR IA** en Google Sheets:
- **▶️ Procesar Lote (50 CVs)**: procesa los enlaces/archivos pendientes de `Entrada`.
- **🔄 Reintentar CVs Fallidos**: reprocesa filas con error (omitirá archivos corruptos o que no sean CVs).
- **🔎 Buscar Candidatos**: ejecuta la búsqueda definida en la pestaña `Buscador`.
- **⏰ Activar / 🛑 Detener Procesamiento Continuo**: procesa toda la cola automáticamente en lotes encadenados mediante triggers.
- **🗑️ Limpiar Estados y Reiniciar**: limpia estados en `Entrada` y vacía `Base de Datos` (con confirmación previa).

### Privacidad y seguridad

- **Datos personales**: los CVs contienen datos sensibles (DNI, teléfono, correo, domicilio). Mantené tu Google Sheet y la carpeta de Drive con acceso **restringido** y revisá las políticas de uso de datos de Google Gemini API según tu caso de uso.
- **Credenciales**: guardá siempre `GEMINI_API_KEY` (y opcionalmente `ID_PLANILLA`) en **Propiedades del Script**; nunca los subas al repositorio. La clave se envía mediante el encabezado HTTP `x-goog-api-key`.

### Licencia

Distribuido bajo licencia [MIT](LICENSE).

---

<a id="english"></a>
## 🇬🇧 English

Automated **AI Resume (CV) Analyzer and Semantic Search Engine** built on **Google Apps Script**, **Google Sheets**, **Google Drive**, **Gemini API**, and **AppSheet**.

It ingests resumes in multiple formats (PDF, Word, Google Docs, and images), extracts structured candidate profiles using Gemini (with a multimodal vision fallback for designed or scanned resumes), stores deduplicated records in Google Sheets, and supports both keyword and vector-based semantic candidate search.

### Key Features

- **Structured Extraction with Gemini (`gemini-3.1-flash-lite`)**: extracts 18 standardized fields (personal details, contact info, location, education, certifications, hard/soft skills, languages, years of experience, latest role, and a concise technical summary).
- **Hybrid Text + Multimodal Vision Pipeline**: attempts text/OCR extraction via Google Drive first; if text is missing or incomplete, converts the file (including `.docx`/`.doc` → PDF) and sends it to Gemini for visual analysis. Automatically flags corrupted files and non-CV documents.
- **Smart Deduplication & Incremental Updates**: detects existing candidates (by national ID or Name + Surname + Email) and updates mutable fields while preserving immutable attributes and workflow flags (`Contratado`, `Eliminado`).
- **Batch & Continuous Processing**: processes batches of up to 50 resumes with execution-time safeguards and automatic 30-second continuation triggers until the queue is empty.
- **Selective Retry for Failed Items**: reprocesses failed rows while skipping confirmed non-CV or corrupted files.
- **Hybrid Search (Keyword + Semantic Embeddings)**: uses direct text matching for short queries (≤ 2 words) and cosine similarity with `gemini-embedding-2-preview` plus a sheet-backed embedding cache for profile descriptions, combined with structured filters (location, education, minimum experience, language).
- **Real-Time AppSheet Integration**: exposes dedicated entry points (`procesarCVPorId`, `ejecutarBusquedaDesdeApp`) designed to be triggered by AppSheet Bots.

### Architecture

```mermaid
flowchart LR
    U["User / AppSheet"] --> S["Google Sheets<br/>Connector (conector.gs)"]
    S -- "Library Motor.*" --> M["Google Apps Script<br/>Engine (main.gs)"]
    M <--> D["Google Drive<br/>CVs Folder + Drive API v3"]
    M <--> G["Gemini API<br/>JSON Extraction + Embeddings"]
    M --> S
```

### Repository Structure

```text
Lector-de-CVs-con-servicios-de-Google/
├── src/
│   ├── motor/
│   │   ├── main.gs             # Standalone library ("Motor"): extraction, search & AppSheet endpoints
│   │   └── appsscript.json     # Manifest with V8 runtime and Drive API v3 advanced service
│   └── conector/
│       ├── conector.gs         # Sheet-bound script: custom menu and automatic row ID generator (onEdit)
│       └── appsscript.json     # Reference manifest declaring the Motor library dependency
├── .gitattributes
├── .gitignore
├── LICENSE
└── README.md
```

### Google Sheets Schema

Create a Google Sheet containing the following tabs:

| Sheet | Purpose | Main Columns |
|---|---|---|
| `Entrada` | Queue of resumes to process (Drive links or AppSheet uploads) | `ID`, `Link al CV`, `Archivo_Local`, `Estado`, `Fecha_Procesado`, `Resultado_Resumen` |
| `Base de Datos` | Processed candidates (headers are auto-created dynamically) | `Embedding`, `ID_Candidato`, extracted fields (`Nombre`, `Apellido`, `DNI`, …), `Link_Original` (+ optional `Contratado`, `Eliminado`) |
| `Buscador` *(optional)* | Direct search interface in Sheets | `B2`: Query · `B3`: Location · `B4`: Education · `B5`: Min. experience · `B6`: Language · Results start at `A8:H` |
| `App_Busqueda` *(AppSheet)* | Search requests submitted from AppSheet | `ID_Busqueda`, `Consulta`, `Filtro_Localidad`, `Filtro_Educacion`, `Filtro_Experiencia_Min`, `Filtro_Idioma`, `Estado_Busqueda`, `Resultados_Encontrados`, `Fecha_Busqueda` |
| `App_Resultados` *(AppSheet)* | Search results displayed in AppSheet | `ID_Resultado`, `ID_Busqueda`, `Match`, `Nombre_Completo`, `Resumen`, `Ultimo_Puesto`, `Localidad`, `Experiencia_Anios`, `Idiomas`, `Link_CV` |

> Hidden utility tabs `Cache_Busquedas` and `Log_Ejecuciones` are created automatically on first run.

### Installation & Setup

1. **Create the Google Sheet**
   - Create a spreadsheet with tabs `Entrada`, `Base de Datos`, and optionally `Buscador`, `App_Busqueda`, and `App_Resultados`.
   - Copy the **Spreadsheet ID** from the URL:
     `https://docs.google.com/spreadsheets/d/`**`<YOUR_SPREADSHEET_ID>`**`/edit`

2. **Set up the standalone `Motor` Apps Script project**
   - Go to [script.google.com](https://script.google.com/) and create a new project.
   - Paste the contents of [`src/motor/main.gs`](src/motor/main.gs).
   - Under **Services (+)** in the left sidebar, add **Drive API** version **v3** (identifier `Drive`).
   - Under **Project Settings → Script Properties**, add:
     - `GEMINI_API_KEY`: your API key from [Google AI Studio](https://aistudio.google.com/).
     - `ID_PLANILLA`: your Google Sheet ID *(alternatively, replace `REEMPLAZAR_CON_ID_DE_TU_PLANILLA` in `CONFIG.ID_PLANILLA`; Script Properties take precedence)*.
   - Run `asegurarHeaders` once to complete OAuth authorization.
   - Copy the **Script ID** from *Project Settings*.

3. **Set up the sheet-bound `Conector` script**
   - From your Google Sheet, open **Extensions → Apps Script**.
   - Paste the contents of [`src/conector/conector.gs`](src/conector/conector.gs).
   - Under **Libraries (+)**, add the `Motor` Script ID, select a version (or `HEAD` during development), and set the identifier to **`Motor`**.
   - Reload the spreadsheet: the **🤖 ANALIZADOR IA** menu will appear.

4. **AppSheet Integration *(optional)***
   - Connect `Entrada`, `Base de Datos`, `App_Busqueda`, and `App_Resultados` as tables in AppSheet.
   - Add an AppSheet Bot on new `Entrada` rows calling `procesarCVPorId(ID)`.
   - Add an AppSheet Bot on new `App_Busqueda` rows calling `ejecutarBusquedaDesdeApp(ID_Busqueda)`.

### Configuration Reference (`CONFIG`)

| Key | Default | Description |
|---|---|---|
| `ID_PLANILLA` | `REEMPLAZAR_CON_ID_DE_TU_PLANILLA` | Spreadsheet ID (overridden by `ID_PLANILLA` Script Property if set) |
| `CARPETA_CVS` | `CVs_AppSheet` | Google Drive folder where AppSheet-uploaded CVs are organized |
| `LOTE_SIZE` | `50` | Maximum number of CVs processed per batch |
| `MODELO` | `gemini-3.1-flash-lite` | Gemini model used for text & multimodal extraction |
| `MODELO_EMBEDDING` | `gemini-embedding-2-preview` | Gemini embedding model used for semantic search |
| `TIEMPO_MAX_MS` | `300000` | Max execution window per run (5 min, safely below Apps Script's 6 min limit) |
| `MAX_CACHE` | `500` | Maximum cached search query embeddings in `Cache_Busquedas` |
| `MAX_RESULTADOS` | `50` | Maximum candidates returned per search |

### Usage

From the **🤖 ANALIZADOR IA** menu in Google Sheets:
- **▶️ Procesar Lote (50 CVs)**: processes pending links/files in `Entrada`.
- **🔄 Reintentar CVs Fallidos**: retries failed rows (skips corrupted or non-CV files).
- **🔎 Buscar Candidatos**: runs the query defined in the `Buscador` tab.
- **⏰ Activar / 🛑 Detener Procesamiento Continuo**: automatically chains batch runs via time-based triggers until all pending CVs are processed.
- **🗑️ Limpiar Estados y Reiniciar**: resets statuses in `Entrada` and clears `Base de Datos` (with confirmation prompt).

### Privacy & Security

- **Personal Data (PII)**: resumes contain sensitive personal information. Keep your Google Sheet and Drive folder strictly **private/restricted**, and review Google Gemini API data policies for your use case.
- **Secrets**: always store `GEMINI_API_KEY` (and optionally `ID_PLANILLA`) in **Script Properties** and never commit secrets to version control. API keys are sent via the `x-goog-api-key` HTTP header rather than query parameters.

### License

Distributed under the [MIT License](LICENSE).
