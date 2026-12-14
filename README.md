# EU Most Wanted Scraper

## 1. Project Description

A Python-based web scraper that extracts criminal names, profile URLs and individual profile details from the [EU Most Wanted website](https://eumostwanted.eu/).

The scraper uses **Requests, BeautifulSoup and lxml (XPath)** to collect information and stores the extracted records in an Excel file.

### Key Features
- Extracts criminal names and profile URLs.
- Fetches individual criminal profile details.
- Uses XPath for data extraction.
- Removes accents and cleans criminal names.
- Skips arrested entries.
- Normalizes URLs to prevent duplicate records.
- Supports incremental scraping (only new records are added).
- Exports data to Excel.
- Maintains execution logs automatically.

## 2. Technologies Used

- Python 3
- Requests
- BeautifulSoup4
- lxml
- Pandas
- OpenPyXL

## 3. Project Setup

### Step 1: Clone the Repository

```bash
git clone YOUR_GITHUB_REPOSITORY_URL
```

Navigate to the project directory:

```bash
cd EU-Most-Wanted-Scraper
```

### Step 2: Create a Virtual Environment

```bash
python -m venv venv
```

### Step 3: Activate the Virtual Environment

For Windows CMD:

```bash
venv\Scripts\activate
```

For PowerShell:

```powershell
.\venv\Scripts\Activate.ps1
```

### Step 4: Install Requirements

Upgrade pip:

```bash
python -m pip install --upgrade pip
```

Install all required packages:

```bash
pip install -r requirements.txt
```

## 4. Run the Python Script

Execute the scraper:

```bash
python eu_most_wanted_two.py
```

The scraper will:
1. Open the EU Most Wanted website.
2. Extract criminal names and profile URLs.
3. Visit individual criminal profiles.
4. Extract the available details.
5. Check existing Excel records.
6. Add only new criminal records.
7. Generate execution logs.

## 5. Generate Standalone EXE

To convert the Python script into a standalone Windows executable, install PyInstaller:

```bash
pip install pyinstaller
```

Run the following command:

```bash
pyinstaller --onefile --console --clean --name EU_Most_Wanted --collect-all lxml eu_most_wanted_two.py
```

### EXE Location

After successful compilation, the executable will be available at:

```text
dist/
└── EU_Most_Wanted.exe
```

The EXE can be shared with other compatible Windows computers without requiring a separate Python installation.

## 6. Output Files

When the scraper runs, it automatically generates:

```text
EU-Most-Wanted/
│
├── logs/
│   └── eu_most_wanted.log
│
└── Eu_Most_Wanted.xlsx
```

- **Excel File:** Stores criminal profile information.
- **Logs:** Records execution details, skipped records, errors and scraping status.

## 7. Important Notes

- An active internet connection is required.
- Keep the existing Excel file when performing incremental scraping.
- Existing criminal profile URLs are skipped.
- New profiles are appended to the existing Excel file.
- The EXE automatically creates the logs folder and Excel output when executed.

## Disclaimer

This project is intended for educational and research purposes. Please respect the website's terms of use and applicable laws when collecting publicly available information.