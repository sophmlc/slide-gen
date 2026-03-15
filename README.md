# slide-forge

Generate branded PowerPoint presentations from data files and a company website URL.

slide-forge analyses your data (CSV, Excel, or JSON), researches your company's visual identity from its public website, and produces a polished `.pptx` file — either through a web interface or the command line.

---

## Features

- **Automatic brand extraction** — colours, fonts, logo, and tagline scraped from any public website
- **Native PowerPoint charts** — bar and line charts embedded as editable objects, not images
- **Intelligent findings** — top statistical patterns framed as business insights
- **Flexible input** — CSV, Excel (`.xlsx` / `.xls`), and JSON
- **Two interfaces** — a guided Streamlit web app and a scriptable CLI

---

## Installation

```bash
git clone <repo-url>
cd slide-forge

# Create and activate a virtual environment (recommended)
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate

# Install dependencies
pip install -r requirements.txt
```

---

## Web interface (recommended)

Launch the Streamlit app for a guided, step-by-step experience:

```bash
streamlit run slide_forge/app.py
```

Or use the CLI shortcut:

```bash
python -m slide_forge --ui
```

### Workflow

1. **Upload** your data file (CSV, Excel, or JSON)
2. **Preview** the data — row count, column types, and key statistics are shown immediately
3. **Research brand** — enter a company URL and click the button to extract colours, font, and logo automatically
4. **Review and adjust** — colour pickers and text inputs let you override anything the scraper got wrong
5. **Generate and download** — click Generate, then download the `.pptx` directly from the browser

---

## Command-line interface

For automation, scripting, or CI pipelines:

```bash
python -m slide_forge \
  --data path/to/data.csv \
  --company "https://example.com" \
  --title "Q4 Sales Analysis" \
  --subtitle "Regional Performance Review" \
  --max-slides 12
```

### Arguments

| Argument | Required | Description |
|---|---|---|
| `--data` | Yes | Path to the data file (CSV, Excel, or JSON) |
| `--company` | Yes | Company website URL for brand research |
| `--title` | Yes | Presentation title |
| `--subtitle` | No | Optional subtitle shown on the title slide |
| `--output` | No | Output path for the `.pptx` file (default: `output/<title-slug>.pptx`) |
| `--max-slides` | No | Maximum number of slides (default: 10) |
| `--ui` | No | Launch the Streamlit web interface instead |

### Example

```bash
python -m slide_forge \
  --data tests/fixtures/sample_sales.csv \
  --company "https://acme.com" \
  --title "Q1 2024 Sales Report"
```

---

## Running the tests

```bash
# All tests (excluding live network calls)
pytest -m "not network"

# Including the real-website brand extraction test
pytest -m network
```

---

## Project structure

```
slide-forge/
├── slide_forge/
│   ├── __init__.py
│   ├── app.py               # Streamlit web interface + run_pipeline()
│   ├── main.py              # CLI entry point
│   ├── data_processor.py    # Data ingestion and validation
│   ├── brand_researcher.py  # Brand extraction from company website
│   ├── slide_generator.py   # PowerPoint generation
│   └── models.py            # BrandProfile, SlideConfig, DataSummary, Finding
├── tests/
│   ├── test_app.py
│   ├── test_brand_researcher.py
│   ├── test_data_processor.py
│   ├── test_slide_generator.py
│   └── fixtures/
│       └── sample_sales.csv
├── output/                  # Generated .pptx files (git-ignored)
├── temp/                    # Downloaded logos (git-ignored)
├── requirements.txt
└── README.md
```

---

## Notes

- The CLI is useful for automation; the web UI is better for one-off, interactive use
- Brand extraction works best on marketing sites with clear CSS custom properties or Google Fonts links
- If the scraper can't reach a site or misses a colour, all values are editable in the UI before generation
- Generated `.pptx` files use native PowerPoint charts — charts remain editable after download
