# Faculty Research Info

A comprehensive toolkit for extracting, analyzing, and visualizing IIIT Delhi faculty research information from public databases.

[GitHub Repository Link](https://github.com/yashchoudhery/I-P_Arani_Sir)

---

## Table of Contents

- [Overview](#overview)
- [Features](#features)
- [Repository Structure](#repository-structure)
- [Getting Started](#getting-started)
- [Usage Workflow](#usage-workflow)
  - [1. Profile Data Extraction](#1-profile-data-extraction)
  - [2. Data Beautification & Reporting](#2-data-beautification--reporting)
- [Data Schema](#data-schema)
- [Outputs and Visualization](#outputs-and-visualization)
- [Extending & Contributions](#extending--contributions)
- [License](#license)
- [Acknowledgements](#acknowledgements)

---

## Overview

**Faculty Research Info** is an open-source project designed to automate the end-to-end process of gathering, cleaning, and visualizing faculty research data from [IIIT Delhi’s IRINS portal](https://iiitd.irins.org/). This toolkit enables streamlined academic profiling, publication tracking, and research impact analysis by transforming raw web data into structured, human- and machine-friendly formats. Through this repository, educational institutions and researchers can easily analyze publication output, citation metrics, and other key scholarly indicators for faculty.

---

## Features

- **Automated Web Scraping**: Recursively crawls IIIT Delhi faculty listings, retrieving all profile and publication data.
- **Robust Data Extraction**: Collects names, roles, affiliations, academic IDs (ORCID, Scopus, Vidwan, etc.), citation and altmetric data, publication listings (with DOI, type, year, journal, etc.), and more.
- **Structured Data Standardization**: Outputs raw and fitted data in JSONL (newline-delimited JSON), compact and pretty JSON, CSV summaries, and an interactive HTML dashboard.
- **Data Deduplication and Integrity**: Ensures each faculty profile and publication is captured once, handling web inconsistencies.
- **Reproducible & Modular Workflow**: Provided as notebooks and scripts for transparency, reproducibility, and quick customization.
- **Elegant Reporting**: Automatically generates browser-ready HTML reports and CSV tables for further analysis.

---

## Repository Structure

```
/
├── beautified_output/
│   ├── faculty_summary.csv          # Flat summary of all faculty and key stats
│   ├── iiitd_faculty_profiles_pretty.json # Full, pretty-printed structured profile data
│   ├── iiitd_faculty_report.html    # Rich HTML report—open in browser
│   └── publications_flat.csv        # All publication records, tabular format
├── iiitd_faculty_profiles.jsonl     # Raw newline-delimited scraped data
├── iiitd_faculty_profiles.json      # Combined raw data as a single JSON array
└── publicatiion_extraction.ipynb    # End-to-end main notebook (scraper, processor)
```

- **beautified_output/**: Refined and visual outputs for downstream users.
- **.jsonl / .json**: Intermediate scrape files.
- **publicatiion_extraction.ipynb**: Python notebook driving the scraping and cleaning process.

---

## Getting Started

### Prerequisites

- Python 3.7+
- [pip](https://pip.pypa.io/en/stable/) (usually included)
- Recommended: Jupyter for notebook workflow

### Quick Install

```bash
pip install requests beautifulsoup4
```

---

## Usage Workflow

### 1. Profile Data Extraction

Run the main notebook or script to scrape IIITD IRINS profiles:

```bash
# Using Jupyter notebook
jupyter notebook publicatiion_extraction.ipynb

# Or, if provided as a standalone script
python iiitd_irins_publication_scraper.py
```

This step fetches:
- `iiitd_faculty_profiles.jsonl` — Raw line-by-line faculty records
- `iiitd_faculty_profiles.json` — Consolidated JSON

**Note:** The extraction module follows ethical web scraping practices, including request throttling and avoiding server overload. Data is collected only from public academic sources.

### 2. Data Beautification & Reporting

Generate readable summaries, tabulated outputs, and HTML dashboards:

```bash
python beautify_iiitd_jsonl.py
```

This will output in `beautified_output/`:
- `faculty_summary.csv` — Flat faculty summary
- `publications_flat.csv` — Flat publication data
- `iiitd_faculty_report.html` — Visual report for browser
- `iiitd_faculty_profiles_pretty.json` — JSON prettified

Open the HTML file in your favorite browser for a point-and-click exploration of the results.

---

## Data Schema

**Each faculty record typically includes:**
- Personal details: name, designation, department, institution, faculty URL
- Academic IDs: Vidwan, ORCID, Scopus, Researcher ID, Google Scholar
- Metrics: Citations, H-index, coauthor count, altmetrics (news, Facebook, Twitter, Mendeley, Google+)
- Publication summary: Counts by type (journal, book, conference, etc.)
- Full publication listings: title, authors, year, journal, DOI, type, links, and related metadata

**Tabular outputs** summarize this info, ideal for further analysis or import into Google Sheets/Excel.

---

## Outputs and Visualization

- **CSV files** for advanced sorting, filtering, and statistics.
- **HTML report**: Interactive, visually-rich summary—use for presentations, reviews, or rapid exploration.
- **Prettified JSON**: For further scripting or integration with other tools.
- *All files are generated locally—no data is sent anywhere else.*

---

## Extending & Contributions

Contributions and suggestions for improvement are highly appreciated!

- Submit issues for bugs/suggestions
- Open pull requests to enhance features, add visualizations, or generalize for other institutes

For significant discussions or feature requests, please file an issue to start the conversation.

---

## License

*This repository currently does not have a public license. For significant or commercial use, kindly reach out to the repository owner.*

---

## Acknowledgements

- Faculty data sourced from [IIIT Delhi IRINS](https://iiitd.irins.org/).
- Many thanks to open-source contributors for core libraries: `requests`, `beautifulsoup4`, and the wider Python community.

---

*Developed as a research companion for IIIT Delhi’s academic insights. For queries, suggestions, or collaborations, please contact the repository maintainer via [GitHub](https://github.com/yashchoudhery).*
