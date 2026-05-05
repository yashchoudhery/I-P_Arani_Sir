"""
IIIT Delhi Faculty Research Exporter
====================================

This script pulls the top research/publication items from each IIITD IRINS
profile and exports them to:
1. An Excel workbook with a summary sheet and one sheet per professor
2. A JSON file with the raw data

Install dependencies:
    pip install requests beautifulsoup4 openpyxl

Run:
    python iiitd_publications_scraper.py
"""

import json
import re
import time
from pathlib import Path

import openpyxl
import requests
from bs4 import BeautifulSoup, NavigableString, Tag
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


# ===== CONFIGURATION =====
BASE_URL = "https://iiitd.irins.org/profile"
GET_PUBLICATION_URL = f"{BASE_URL}/get_publication"
OUTPUT_XLSX = "IIITD_Faculty_Top_Research.xlsx"
OUTPUT_JSON = "iiitd_top_research.json"
TOP_N = 5
REQUEST_TIMEOUT = 30

professors = {
    '185757': 'Angshu Das',
    '105074': 'Saket Anand',
    '105099': 'Rajiv Raman',
    '105091': 'Vijaya Raghava Mutharaju',
    '406743': 'Deepak Prince',
    '516461': 'Vinish Kathuria',
    '105092': 'Vivek Kumar',
    '186701': 'Pankaj Vajpayee',
    '105072': 'Rajiv Ratn Shah',
    '185932': 'Bijendra Nath Jain',
    '223129': 'Richa Gupta',
    '223128': 'Rinku Shah',
    '105051': 'Anuj Grover',
    '185799': 'Anupam Saronwala',
    '404465': 'Nabanita Ray',
    '105082': 'Shobha Sundar Ram',
    '105066': 'Monika Arora',
    '167753': 'Ranjitha Prasad',
    '167552': 'Praveen Priyadarshi',
    '105086': 'Sumit J. Darak',
    '331110': 'Subhajit Ghosechowdhury',
    '105089': 'Venkata Ratnadeep Suri',
    '185766': 'Anoop Ratn',
    '244608': 'Diptapriyo Majumdar',
    '637145': 'Neera Chandhoke',
    '105078': 'Sankha S. Basu',
    '566788': 'Nikhil Gupta',
    '105055': 'Debajyoti Bera',
    '105084': 'Sonia Baloni Ray',
    '167538': 'Mrinmoy Chakrabarty',
    '165875': 'Arani Bhattacharya',
    '48457': 'Ganesh B. Bagler',
    '105053': 'Arun Balaji Buduru',
    '105100': 'Sanjit Krishnan Kaul',
    '262044': 'Prasad Vilas Chanekar',
    '105104': 'Pankaj Jalote',
    '671618': 'Sukanta Nandi',
    '105058': 'Gaurav Ahuja',
    '105068': 'Ojaswa Sharma',
    '167754': 'Sayak Bhattacharya',
    '167294': 'Debika Banerjee',
    '641757': 'Anindita Das',
    '105070': 'Piyus Kedia',
    '62993': 'Sujay Deb',
    '105079': 'Sarthok Sircar',
    '105107': 'Anubha Gupta',
    '404473': 'Debidas Kundu',
    '167302': 'Gayatri Nair',
    '286822': 'Manuj Mukherjee',
    '105063': 'Kaushik Kalyanaraman',
    '105054': 'Ashish Kumar Pandey',
    '61463': 'Aasim Khan',
    '62995': 'Tavpritesh Sethi',
    '335514': 'Anmol Srivastava',
    '637147': 'Sachchidanand Prasad',
    '589856': 'Rahul Roy',
    '64271': 'Gajendra Pal Singh Raghava',
    '105065': 'Manohar Kumar',
    '193782': 'Vinayak Abrol',
    '105101': 'Sneha Chaubey',
    '105064': 'Kiriti Kanjilal',
    '424621': 'Shamik Sarkar',
    '465247': 'Pragya Kosta',
    '244363': 'N. Arul Murugan',
    '105080': 'Sayan Basu Roy',
    '105087': 'Syamantak Das',
    '105056': 'Debarka Sengupta',
    '163520': 'Mukesh Mohania',
    '105093': 'Anuradha Sharma',
    '194740': 'Jaspreet Kaur Dhanjal',
    '184439': 'Vikram Goyal',
    '64272': 'Vivek A Bohara',
    '404469': 'Prahllad Deb',
    '61462': 'A V Subramanyam',
    '105075': 'Sambuddho Chakravarty',
    '105052': 'Arjun Ray',
    '223130': 'Ram Krishna Ghosh',
    '223131': 'Bapi Chatterjee',
    '105069': 'Paro Mishra',
    '105090': 'Vibhor Kumar',
    '167812': 'Subhashree Mohapatra',
    '554589': 'Tanmoy Kundu',
    '105071': 'Pravesh Biyani',
    '284505': 'Tarini Shankar Ghosh',
    '404411': 'J. V. Meenakshi',
    '554054': 'Pragma Kar',
    '61155': 'Angshul Majumdar',
    '413830': 'Ruhi Sonal',
    '105059': 'Gaurav Arora',
    '105083': 'Sneh Saurabh',
    '167550': 'Nishad Patnaik',
    '404460': 'Sonal Keshwani',
    '105102': 'Sriram K.',
    '105077': 'Sanat K Biswas',
    '555347': 'Gautam Shroff',
    '185735': 'Abhijit Mitra',
    '404439': 'Supratim Shit',
    '672698': 'Anuj Kumar',
    '105067': 'Mukulika Maity',
    '167532': 'Md. Shad Akhtar',
    '404428': 'Soibam Haripriya',
    '105062': 'Jainendra Shukla',
    '280145': 'Aman Samuel',
    '167804': 'Smriti Singh',
    '167811': 'Souvik Dutta',
    '634756': 'Aheli Chowdhury',
    '105108': 'Pushpendra Singh',
    '523548': 'Ravi Anand',
    '223126': 'Satish Kumar Pandey',
    '304861': 'DK Sharma',
    '404457': 'Kalpana Shankhwar',
    '105106': 'Payel C Mukherjee'
}

SESSION_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0 Safari/537.36",
    "Referer": "https://iiitd.irins.org/",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}


def normalize_text(value):
    return re.sub(r"\s+", " ", value or "").strip()


def safe_sheet_name(name, used_names):
    candidate = re.sub(r"[:\\/?*\[\]]", " ", name)
    candidate = normalize_text(candidate)[:31] or "Sheet"
    base_name = candidate
    suffix = 1
    while candidate in used_names:
        suffix_text = f"_{suffix}"
        candidate = f"{base_name[:31 - len(suffix_text)]}{suffix_text}"
        suffix += 1
    used_names.add(candidate)
    return candidate


def build_session():
    session = requests.Session()
    session.headers.update(SESSION_HEADERS)
    return session


def extract_venue(card):
    label = card.find("span", class_="label")
    if not label:
        return ""

    parts = []
    for sibling in label.next_siblings:
        if isinstance(sibling, NavigableString):
            text = normalize_text(str(sibling))
            if text:
                parts.append(text)
            continue

        if not isinstance(sibling, Tag):
            continue

        sibling_text = normalize_text(sibling.get_text(" ", strip=True))
        if not sibling_text:
            continue

        if sibling.find(string=re.compile(r"DOI:", re.I)) or sibling.name == "div" and sibling.find("a", title="Doi Link"):
            break

        if sibling_text.lower().startswith("doi:"):
            break

        parts.append(sibling_text)

    venue = normalize_text(" ".join(parts))
    venue = re.sub(r"\s+,", ",", venue)
    return venue


def extract_doi(card):
    doi_link = card.find("a", title="Doi Link")
    if doi_link:
        href = doi_link.get("href", "")
        text = normalize_text(doi_link.get_text(" ", strip=True))
        if text:
            return text.replace(" ", "")
        if "dx.doi.org/" in href:
            return "DOI:" + href.split("dx.doi.org/", 1)[1]
        return href

    doi_text = card.find(string=re.compile(r"DOI:", re.I))
    return normalize_text(doi_text) if doi_text else ""


def extract_year(text):
    match = re.search(r"Year\s*(\d{4})", text)
    return match.group(1) if match else ""


def fetch_publications(session, expert_id, top_n=TOP_N):
    profile_url = f"{BASE_URL}/{expert_id}"
    session.get(profile_url, timeout=REQUEST_TIMEOUT)

    response = session.post(
        GET_PUBLICATION_URL,
        data={
            "current_page": "0",
            "expert_id": expert_id,
            "sort_by": "year",
            "direction": "desc",
        },
        timeout=REQUEST_TIMEOUT,
    )
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    cards = soup.select("div.funny-boxes.funny-boxes-left-blue")

    publications = []
    for rank, card in enumerate(cards[:top_n], start=1):
        title_tag = card.find(["h1", "h2", "h3", "h4"])
        author_tag = card.find("p", class_="author")
        type_tag = card.find("span", class_="label")

        title = normalize_text(title_tag.get_text(" ", strip=True)) if title_tag else ""
        authors = normalize_text(author_tag.get_text(" ", strip=True)) if author_tag else ""
        item_type = normalize_text(type_tag.get_text(" ", strip=True)) if type_tag else ""
        venue = extract_venue(card)
        doi = extract_doi(card)
        year = extract_year(venue)

        publications.append(
            {
                "rank": rank,
                "title": title,
                "authors": authors,
                "type": item_type,
                "year": year,
                "venue": venue,
                "doi": doi,
                "source_url": profile_url,
            }
        )

    return publications


def create_excel_with_sheets(data, output_file):
    """Create Excel workbook with one sheet per professor."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # Remove default sheet
    
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    summary_ws = wb.create_sheet("Summary", 0)
    summary_ws.column_dimensions["A"].width = 24
    summary_ws.column_dimensions["B"].width = 14
    summary_ws.column_dimensions["C"].width = 16
    summary_ws.column_dimensions["D"].width = 52
    
    summary_ws["A1"] = "Professor Name"
    summary_ws["B1"] = "Expert ID"
    summary_ws["C1"] = "Top Items"
    summary_ws["D1"] = "Profile URL"
    
    for cell in ["A1", "B1", "C1", "D1"]:
        summary_ws[cell].fill = header_fill
        summary_ws[cell].font = header_font
        summary_ws[cell].border = border
    
    row = 2
    used_sheet_names = {"Summary"}
    
    for prof_data in data:
        expert_id = prof_data['expert_id']
        name = prof_data['name']
        publications = prof_data['publications']
        
        # Add to summary
        summary_ws[f'A{row}'] = name
        summary_ws[f'B{row}'] = expert_id
        summary_ws[f'C{row}'] = len(publications)
        summary_ws[f'D{row}'] = f"{BASE_URL}/{expert_id}"
        summary_ws[f'D{row}'].font = Font(color="0563C1", underline="single")
        summary_ws[f'D{row}'].hyperlink = f"{BASE_URL}/{expert_id}"
        row += 1
        
        # Create individual sheet
        ws = wb.create_sheet(safe_sheet_name(name, used_sheet_names))
        
        # Add professor info
        ws.merge_cells("A1:H1")
        ws["A1"] = "Top 5 Research / Publications"
        ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
        ws["A1"].fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        ws["A1"].alignment = Alignment(horizontal="center")

        ws["A2"] = "Name"
        ws["B2"] = name
        ws["A3"] = "Expert ID"
        ws["B3"] = expert_id
        ws["A4"] = "Profile"
        ws["B4"] = f"{BASE_URL}/{expert_id}"
        ws["B4"].font = Font(color="0563C1", underline="single")
        ws["B4"].hyperlink = f"{BASE_URL}/{expert_id}"

        header_row = 6
        headers = ["Rank", "Title", "Type", "Year", "Venue", "Authors", "DOI", "Source URL"]
        for col, header in enumerate(headers, start=1):
            cell = ws.cell(row=header_row, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border

        column_widths = {
            "A": 7,
            "B": 48,
            "C": 16,
            "D": 10,
            "E": 42,
            "F": 40,
            "G": 24,
            "H": 52,
        }
        for column_letter, width in column_widths.items():
            ws.column_dimensions[column_letter].width = width

        for row_index, publication in enumerate(publications, start=header_row + 1):
            row_values = [
                publication["rank"],
                publication["title"],
                publication["type"],
                publication["year"],
                publication["venue"],
                publication["authors"],
                publication["doi"],
                publication["source_url"],
            ]
            for col_index, value in enumerate(row_values, start=1):
                cell = ws.cell(row=row_index, column=col_index, value=value)
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                cell.border = border
                if col_index in (2, 7, 8) and isinstance(value, str) and value.startswith("http"):
                    cell.font = Font(color="0563C1", underline="single")
                    cell.hyperlink = value

            ws.row_dimensions[row_index].height = 60

        ws.freeze_panes = "A7"
        ws.row_dimensions[1].height = 24
    
    wb.save(output_file)
    print(f"\n✓ Excel file saved: {output_file}")


def main():
    print("=" * 72)
    print("IIIT Delhi Faculty Research Exporter")
    print("=" * 72)
    print(f"\nTotal professors to scrape: {len(professors)}")
    print(f"Top items per professor: {TOP_N}")
    print("This will take a few minutes...\n")

    session = build_session()
    results = []
    successful = 0
    failed = 0

    for index, (expert_id, name) in enumerate(professors.items(), start=1):
        print(f"[{index:3d}/{len(professors)}] {name:30s}", end="", flush=True)

        try:
            publications = fetch_publications(session, expert_id, TOP_N)
            print(f" ✓ ({len(publications)} found)")
            successful += 1
        except Exception as exc:
            print(f" ✗ ({str(exc)[:70]})")
            publications = []
            failed += 1

        results.append(
            {
                "expert_id": expert_id,
                "name": name,
                "profile_url": f"{BASE_URL}/{expert_id}",
                "publications": publications,
            }
        )

        time.sleep(0.4)

    output_dir = Path.cwd()
    json_path = output_dir / OUTPUT_JSON
    xlsx_path = output_dir / OUTPUT_XLSX

    json_path.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    create_excel_with_sheets(results, str(xlsx_path))

    print("\n" + "=" * 72)
    print("✓ Scraping complete")
    print(f"  Successful profiles: {successful}/{len(professors)}")
    print(f"  Failed profiles: {failed}/{len(professors)}")
    print(f"  Output files:")
    print(f"    - {xlsx_path}")
    print(f"    - {json_path}")
    print("=" * 72)

if __name__ == "__main__":
    main()
