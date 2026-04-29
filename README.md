# KPI Validation — Automated Cloud-Based Metadata Extraction

> **HB01 Program Team · IAAC**
> An automated pipeline that transforms raw 3D model metadata into structured cloud spreadsheets. This makes complex geometric data easily accessible and adaptable for various end-uses, from simple data reading to feeding live web platforms.

---

![KPI Validation Overview](Assets/69.png)

---

## Problem Statement — Streamlining Complex Metadata Communication

Communication across large design teams presents a significant challenge due to the massive volume of geometric, textual, and numerical data involved.

The primary pain point lies in **data translation**: managing multiple file formats is highly inefficient and prone to miscommunication. The ideal scenario — and the current missing link — is a streamlined workflow that transmits complex information into a single, highly specific format that is universally legible and easily accessible for every team involved.

This tool is primarily designed for the **Studio's Data Team**, acting as a bridge to communicate geometric data and metadata. It enables them to seamlessly integrate raw data into their Key Performance Indicator (KPI) database. Additionally, it serves as a vital resource for other cross-functional teams who need to evaluate and monitor the performance metrics of specific geometries throughout the design process.

This **Speckle automation** extracts architectural KPIs — including areas, use ratios, and evacuation distances — directly from 3D models. It automatically processes this data into a structured Excel or Google Sheet report, providing summary matrices by tower, level, and program for immediate validation.

---

## How It Works

![Pipeline Overview](Assets/image-317-768x533.png)

The automation listens for new model versions pushed to a Speckle project. When triggered, it:

1. **Receives** the latest model version from Speckle
2. **Flattens** the hierarchical BIM object tree
3. **Extracts** KPI parameters from each capsule/program object
4. **Generates** a structured multi-sheet report (Excel or Google Sheets)
5. **Posts** the report as a comment attachment back into the Speckle viewer

---

## Output Reports

![Excel Report Structure](Assets/image-320-1024x362.png)

The generated report contains four sheets:

| Sheet | Contents |
|---|---|
| **Program_KPI Parameters** | Raw extracted data — one row per capsule with all KPI fields |
| **Summary** | Aggregated statistics: total area, area per tower, area per level, area per program, and a Tower × Level matrix |
| **Version Comparison** | Color-coded diff against the previous version (green = added, yellow = modified, red = removed) |
| **Data Validation** | Automated quality checks with Pass/Fail results for each KPI parameter |

![Data Validation Sheet](Assets/image-321.png)

---

## Extracted KPI Parameters

Each capsule object is scanned for the following properties:

| Parameter | Description |
|---|---|
| `PRG_PAR_Area` | Floor area of the capsule (m²) |
| `PRG_PAR_UseRatio` | Usage ratio (0–1) |
| `PRG_PAR_ResourceConsRatio` | Resource consumption ratio (0–1) |
| `PRG_PAR_GeometryWeight` | Geometric weighting factor |
| `PRG_PAR_MeanDistToExit` | Mean distance to nearest exit |
| `PRG_PAR_IdealDistToExit` | Ideal (target) distance to exit |

Metadata extracted alongside each object: **Tower**, **Level**, **Capsule Number**, **Program**, **Location**.

---

## Project Structure

```
KPI-Validation/
├── 01_inputs.py          # Pydantic input schema (output format, credentials)
├── 02_helpers.py         # Recursive Speckle object flattening
├── 03_extraction.py      # KPI extraction logic
├── 04_reporting.py       # Excel & Google Sheets report generation
├── 05_main.py            # Speckle Automate entry point
├── 06_debug.py           # Local testing without cloud infrastructure
├── Assets/               # Documentation images
├── pyproject.toml        # Dependencies & project metadata
├── Dockerfile            # Container image for Speckle Automate
└── .github/workflows/    # CI/CD — build & publish to Speckle Automate
```

---

## Architecture & Data Flow

```
Speckle Model (BIM)
        │
        ▼
  flatten_base()           ← 02_helpers.py
        │
        ▼
extract_capsule_areas()    ← 03_extraction.py
        │
        ▼
  Raw Data (list of dicts)
        │
        ├──▶ Sheet 1: Program_KPI Parameters  (raw data)
        ├──▶ Sheet 2: Summary                 (aggregated matrices)
        ├──▶ Sheet 3: Version Comparison      (diff vs. previous)
        └──▶ Sheet 4: Data Validation         (quality checks)
                │
                ▼
   generate_excel()  /  update_google_sheet()   ← 04_reporting.py
                │
                ▼
   Report uploaded to Speckle as comment attachment
```

---

## Output Formats

### Excel (`.xlsx`)
Generated locally and uploaded to the Speckle project as a comment attachment. All four sheets are included with color formatting and interactive legends.

### Google Sheets
Writes the same four-sheet structure directly to a target Google Sheet. Requires a Google Service Account JSON credential with editor access to the sheet.

---

## Setup & Installation

### Prerequisites

- Python 3.11+
- A Speckle account and token ([app.speckle.systems](https://app.speckle.systems))
- (Optional) Google Cloud Service Account for Google Sheets output

### Local Development

```bash
# Clone and enter the repository
git clone <repo-url>
cd KPI-Validation

# Create and activate virtual environment
python -m venv .venv

# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate

# Install dependencies
pip install .[dev]
```

### Environment Variables

Create a `.env` file at the root:

```env
SPECKLE_TOKEN=your_speckle_token
SPECKLE_SERVER=https://app.speckle.systems
```

### Local Debug Run

Edit the project/model IDs in `06_debug.py`, then:

```bash
python 06_debug.py
```

This runs the full pipeline locally and generates a `capsule_areas.xlsx` file without needing the Speckle Automate cloud infrastructure.

---

## Deploying to Speckle Automate

1. Push a new git tag to trigger the GitHub Actions workflow
2. The workflow builds the Docker image and publishes the function to Speckle Automate
3. In [Speckle Automate](https://automate.speckle.dev/), create a new Automation:
   - Select your **Project** and **Model**
   - Select the published **KPI Validation** function
   - Choose output format: `Excel` or `Google Sheet`
   - If Google Sheet: provide Sheet ID and Service Account JSON
4. Click **Create Automation** — reports will be generated automatically on every new model version

### Docker (manual testing)

```bash
# Build
docker build -f ./Dockerfile -t kpi-validation .

# Run
docker run --rm kpi-validation \
  python -u 05_main.py run \
  '{"projectId": "...", "modelId": "...", ...}' \
  '{}' \
  yourSpeckleToken
```

---

## Data Validation Checks

The validation sheet runs the following checks automatically:

| Check | Criteria |
|---|---|
| Data completeness | All required fields present |
| Programs with area data | Area field is not null |
| Area threshold | Area > 0 |
| Use Ratio range | 0 ≤ UseRatio ≤ 1 |
| Resource Ratio range | 0 ≤ ResourceConsRatio ≤ 1 |
| Geometry Weight | GeometryWeight ≥ 0 |
| Distance metrics | Mean/IdealDistToExit ≥ 0 |
| All KPI parameters | No missing PRG_PAR fields |

---

## Version Comparison

When previous data is available (from a prior automation run or a baseline Excel), the **Version Comparison** sheet highlights:

- **Added** programs — highlighted green
- **Modified** fields — highlighted yellow
- **Removed** programs — highlighted red

This allows the team to track design changes and validate that KPI shifts are intentional.

---

## Dependencies

| Package | Purpose |
|---|---|
| `specklepy==3.1.0` | Speckle Python SDK |
| `openpyxl` | Excel file generation |
| `gspread` | Google Sheets API |
| `google-auth` | Google Cloud authentication |
| `python-dotenv` | Environment variable management |

---

## Team

Developed by the **HB01 Program Team** at [IAAC](https://iaac.net) — Institute for Advanced Architecture of Catalonia.

For more context, see the full project write-up on the [IAAC Blog](https://blog.iaac.net/automated-cloud-based-metadata-extraction-hb01-program-team/).
