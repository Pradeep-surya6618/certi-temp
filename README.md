# Certificate Builder

Generate certificates in bulk from an Excel file and a certificate template image. All text is rendered using the **Great Vibes** font, embedded in the output PDFs so they display correctly on any device.

## Features

- Upload a certificate template image (PNG/JPG)
- Upload student data from an Excel file (.xlsx)
- Map Excel columns to text fields (Name, Department, or custom fields)
- Position text on the certificate with sliders and live preview
- Configure font size, text color, and alignment per field
- Generate PDF certificates for every row in the Excel file
- Download all certificates as a single ZIP file
- Progress bar during generation

## Quick Start

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Generate sample data (optional)

```bash
python create_sample.py
```

This creates `sample/sample_data.xlsx` and `sample/sample_template.png`.

### 3. Run the app

```bash
streamlit run app.py
```

The app opens in your browser at `http://localhost:8501`.

## Usage

1. **Upload** your certificate template image and Excel file
2. **Map** Excel columns to Name and Department
3. **Position** text fields using sliders — the live preview updates instantly
4. **Generate** certificates and download the ZIP

## Excel Format

Your Excel file should have at minimum these columns:

| Name            | Department              |
|-----------------|-------------------------|
| Alice Johnson   | Computer Science        |
| Bob Smith       | Electrical Engineering  |
| Charlie Brown   | Mechanical Engineering  |

Additional columns are fine — you can map any column to a text field.

## Font

The app uses **Great Vibes** (Google Fonts) for all certificate text. On first run, it attempts to download the font automatically. If that fails (e.g., no internet), you can upload `GreatVibes-Regular.ttf` manually through the app UI.

The font is embedded in every generated PDF, so certificates render correctly on any device.

## Output

- Format: PDF (one per student)
- Filename pattern: `Name_Department.pdf` (special characters sanitized)
- Delivery: Single ZIP download

## Tech Stack

- **Streamlit** — Web UI
- **Pillow** — Live preview rendering
- **ReportLab** — PDF generation with font embedding
- **openpyxl** — Excel parsing
- **pandas** — Data handling
