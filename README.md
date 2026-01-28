# NFIRS Data Converter

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

Converts NFIRS 5.0 export files into a searchable, formatted Excel workbook with summary statistics.

## What is NFIRS?

The **National Fire Incident Reporting System (NFIRS)** is a voluntary reporting standard used by U.S. fire departments to report fires and other incidents. NFIRS data includes incident details, response times, personnel, property information, and more.

This tool converts the pipe-delimited text files exported from NFIRS-compliant records management systems into user-friendly Excel reports.

## Quick Start

```bash
# Create virtual environment and install dependencies with uv
uv venv
source .venv/bin/activate
uv pip install -r requirements.txt

# Run converter
python nfirs_converter.py
```

The Excel report will be generated in the `output/` folder.

### Alternative (without uv)

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python nfirs_converter.py
```

## Getting NFIRS Export Files

NFIRS data files can be exported from your fire department's records management system (RMS). Common RMS platforms that support NFIRS exports include:

- ImageTrend
- FireHouse Software
- ESO (formerly Zoll Data Systems)
- Emergency Reporting

Contact your RMS vendor or administrator for instructions on exporting NFIRS 5.0 bulk data files. The export should produce caret-delimited (^) text files.

Place the exported `.txt` files in the `NFIRS_HISTORICAL_DATA_DUMP/` folder.

## Output

The generated Excel workbook includes these sheets:

| Sheet | Description |
|-------|-------------|
| **All Incidents** | Complete incident list with filters enabled |
| **Summary by Year** | Incident counts broken down by year and category |
| **Summary by Type** | Breakdown by specific incident type codes |
| **Summary by Officer** | Incidents per Officer in Charge |
| **Response Times** | Response time statistics by year |
| **Fire Details** | Fire-specific incidents with property loss data |
| **Monthly Trends** | Month-over-month incident patterns |

## Features

- Parses all NFIRS 5.0 record types (1000, 1005, 1010, 1030, 1035, 1040, 1100, 1200)
- Converts NFIRS codes to human-readable descriptions
- Calculates response times from timestamps
- Auto-formats columns and enables Excel filtering
- Handles multi-year historical data

## Project Structure

```
NFIRS_Converter/
├── nfirs_converter.py          # Main converter script
├── requirements.txt            # Python dependencies
├── README.md                   # This file
├── LICENSE                     # MIT License
├── CONTRIBUTING.md             # Contributor guidelines
├── NFIRS_HISTORICAL_DATA_DUMP/ # Source data files (not tracked)
└── output/                     # Generated reports (not tracked)
```

## Data Privacy

NFIRS data may contain sensitive information. The `NFIRS_HISTORICAL_DATA_DUMP/` and `output/` directories are excluded from version control via `.gitignore`. Never commit actual incident data to a public repository.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for guidelines.

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.
