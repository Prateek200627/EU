
import requests
from bs4 import BeautifulSoup
from lxml import html
import pandas as pd

import unicodedata
import re
import textwrap
import logging
import sys
import os

from urllib.parse import urljoin, urlsplit, urlunsplit
from datetime import datetime


# =========================================================
# 1. APPLICATION AND LOGGING SETUP
# =========================================================

if getattr(sys, "frozen", False):

    app_name = os.path.splitext(
        os.path.basename(sys.executable)
    )[0]

    app_dir = os.path.dirname(sys.executable)

else:

    app_name = os.path.splitext(
        os.path.basename(sys.argv[0])
    )[0]

    app_dir = os.path.dirname(
        os.path.abspath(sys.argv[0])
    )


# Create logs folder automatically
logs_folder = os.path.join(app_dir, "logs")

os.makedirs(logs_folder, exist_ok=True)

LOG_FILE = os.path.join(
    logs_folder,
    "eu_most_wanted.log"
)

logging.basicConfig(
    filename=LOG_FILE,
    filemode="a",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    force=True
)

logger = logging.getLogger(__name__)

logger.info("=" * 75)
logger.info("EU MOST WANTED SCRAPER STARTED")
logger.info("=" * 75)


# =========================================================
# 2. CONSTANTS
# =========================================================

BASE_URL = "https://eumostwanted.eu/"

EXCEL_FILE = os.path.join(
    app_dir,
    "Eu_Most_Wanted.xlsx"
)

HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "text/html,application/xhtml+xml"
}

session = requests.Session()
session.headers.update(HEADERS)


# =========================================================
# 3. EXCEL HEADERS
# =========================================================

COLUMNS = [
    "FULL_NAME",
    "CATEGORY",
    "F_NAME",
    "M_NAME",
    "L_NAME",
    "GENDER",
    "DOB",
    "ADD_CITY",
    "ADD_COUNTRY",
    "State",
    "Nationalities",
    "Address",
    "Identity Number",
    "Identity Type",
    "REF_DATE",
    "DETAILS",
    "WEB_LINK",
    "SOURCE",
    "Alias",
    "Associates",
    "MainActivity",
    "Citizenship information",
    "Status",
    "Rem1",
    "Rem2",
    "Rem3",
    "Remarks"
]


# =========================================================
# 4. REMOVE ACCENTS
# =========================================================

def remove_accents(text):

    text = unicodedata.normalize(
        "NFKD",
        str(text)
    )

    return text.encode(
        "ascii",
        "ignore"
    ).decode("ascii")


# =========================================================
# 5. URL NORMALIZATION
# =========================================================

def normalize_url(url):

    if not url:
        return ""

    url = str(url).strip()

    parts = urlsplit(url)

    path = parts.path

    if not path and parts.fragment.startswith("/"):

        path = parts.fragment.split("?")[0]

    path = path.rstrip("/")

    netloc = parts.netloc.lower()

    if netloc.startswith("www."):
        netloc = netloc[4:]

    normalized_url = urlunsplit((
        "https",
        netloc,
        path,
        "",
        ""
    ))

    return normalized_url


# =========================================================
# 6. GET HOMEPAGE
# =========================================================

def get_homepage():

    print("\nOpening EU Most Wanted website...")

    logger.info("Opening homepage: %s", BASE_URL)

    response = session.get(
        BASE_URL,
        timeout=30
    )

    response.raise_for_status()

    soup = BeautifulSoup(
        response.text,
        "html.parser"
    )

    print("Website opened successfully")

    logger.info(
        "Homepage loaded successfully. HTTP Status: %s",
        response.status_code
    )

    return soup


# =========================================================
# 7. GET CRIMINAL NAMES AND PROFILE URLS
# =========================================================

def get_criminal_names(soup):

    name_elements = soup.select(
        "div.views-field-title span.field-content"
    )

    criminals = []

    arrested_count = 0

    for element in name_elements:

        name = element.get_text(
            " ",
            strip=True
        )

        if not name:
            continue

        name = remove_accents(name)

        name = name.replace(",", "")

        name = re.sub(
            r"\s+",
            " ",
            name
        ).strip()

        # Skip arrested entries
        if name.casefold() == "arrested":

            arrested_count += 1

            logger.info(
                "Arrested entry skipped"
            )

            continue

        parent = element.find_parent(
            class_="views-field-title"
        )

        if not parent:
            logger.warning(
                "Parent element not found for: %s",
                name
            )
            continue

        card = parent.parent

        path_element = card.select_one(
            ".views-field-view-node span.field-content"
        )

        if not path_element:

            logger.warning(
                "Profile path not found for: %s",
                name
            )

            continue

        profile_path = path_element.get_text(
            strip=True
        )

        profile_url = urljoin(
            BASE_URL,
            profile_path
        )

        profile_url = normalize_url(
            profile_url
        )

        criminals.append({
            "name": name,
            "url": profile_url
        })

        logger.info(
            "Criminal found: %s | URL: %s",
            name,
            profile_url
        )

    print(
        f"\nTotal Criminals Found: {len(criminals)}"
    )

    print(
        f"Arrested Entries Skipped: {arrested_count}"
    )

    logger.info(
        "Total criminal profiles found: %s",
        len(criminals)
    )

    logger.info(
        "Arrested entries skipped: %s",
        arrested_count
    )

    return criminals


# =========================================================
# 8. GET TEXT USING XPATH
# =========================================================

def get_xpath_text(tree, xpath):

    result = tree.xpath(xpath)

    if not result:
        return ""

    values = []

    for item in result:

        if isinstance(item, str):

            value = item.strip()

        else:

            value = " ".join(
                item.itertext()
            ).strip()

        if value:
            values.append(value)

    return "; ".join(values)


# =========================================================
# 9. FETCH CRIMINAL DETAILS
# =========================================================

def get_criminal_details(name, profile_url):

    print("\nFetching Criminal:", name)

    print("URL:", profile_url)

    logger.info("-" * 75)

    logger.info(
        "Fetching profile: %s",
        name
    )

    logger.info(
        "Profile URL: %s",
        profile_url
    )

    response = session.get(
        profile_url,
        timeout=30
    )

    response.raise_for_status()

    tree = html.fromstring(
        response.content
    )

    print(
        "HTTP Status:",
        response.status_code
    )

    logger.info(
        "Profile response received. HTTP Status: %s",
        response.status_code
    )

    # -----------------------------------------------------
    # NAME OF CRIMINAL
    # -----------------------------------------------------

    name_of_criminal = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-w-first-name "
        "field--name-field-w-first-name field--type-string "
        "field--label-hidden field__item']"
    )

    name_of_criminal = remove_accents(
        name_of_criminal
    )

    name_of_criminal = name_of_criminal.replace(
        ",",
        " "
    ).strip()

    name_of_criminal = re.sub(
        r"\s+",
        " ",
        name_of_criminal
    )

    print(
        "Name of the Criminal:",
        name_of_criminal
    )

    if not name_of_criminal:

        print("Profile details not found in HTML")

        logger.warning(
            "Profile name not found: %s",
            profile_url
        )

        debug_file = os.path.join(
            app_dir,
            "profile_debug.html"
        )

        with open(
            debug_file,
            "w",
            encoding="utf-8"
        ) as file:

            file.write(response.text)

        logger.info(
            "Debug HTML saved: %s",
            debug_file
        )

        return None

    # -----------------------------------------------------
    # WANTED BY
    # -----------------------------------------------------

    wanted_by = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-enfast-country "
        "field--name-field-enfast-country field--type-entity-reference "
        "field--label-hidden field__item']"
    )

    wanted_by = wanted_by.replace(
        "by ",
        ""
    ).strip()

    print("Wanted:", wanted_by)

    # -----------------------------------------------------
    # ALIAS
    # -----------------------------------------------------

    alias = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-alias "
        "field--name-field-alias field--type-string "
        "field--label-inline clearfix']//div[@class='field__item']"
    )

    if alias:

        logger.info(
            "Raw Alias: %s",
            alias
        )

        alias = remove_accents(alias)

        alias = alias.replace(
            ",",
            ";"
        )

        alias = re.sub(
            r"\s*;\s*",
            "; ",
            alias
        ).strip()

    print("Alias:", alias)

    # -----------------------------------------------------
    # CRIME
    # -----------------------------------------------------

    crime = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-crime "
        "field--name-field-crime field--type-entity-reference "
        "field--label-inline clearfix']//div[@class='field__items']"
    )

    print("Crime:", crime)

    # -----------------------------------------------------
    # SEX
    # -----------------------------------------------------

    sex = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-gender "
        "field--name-field-gender field--type-entity-reference "
        "field--label-inline clearfix']//div[@class='field__item']"
    )

    print("Sex:", sex)

    # -----------------------------------------------------
    # APPROXIMATE HEIGHT
    # -----------------------------------------------------

    approx_height = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-approximate-height "
        "field--name-field-approximate-height field--type-string "
        "field--label-inline clearfix']//div[@class='field__item']"
    )

    print("Approximate Height:", approx_height)

    # -----------------------------------------------------
    # EYE COLOUR
    # -----------------------------------------------------

    eye_colour = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-eye-colour "
        "field--name-field-eye-colour field--type-entity-reference "
        "field--label-inline clearfix']//div[@class='field__item']"
    )

    print("Eye Colour:", eye_colour)

    # -----------------------------------------------------
    # IDENTIFIERS
    # -----------------------------------------------------

    identifiers = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-characteristics "
        "field--name-field-characteristics field--type-entity-reference "
        "field--label-inline clearfix']//div[@class='field__items']"
    )

    print("Identifiers:", identifiers)

    # -----------------------------------------------------
    # DATE OF BIRTH
    # -----------------------------------------------------

    date_of_birth = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-date-of-birth "
        "field--name-field-date-of-birth field--type-datetime "
        "field--label-inline clearfix']//div[@class='field__item']"
    )

    dob = ""
    age = ""

    if date_of_birth:

        match = re.search(
            r"^(.*?)\s*\((\d+)\s*years?\)",
            date_of_birth,
            flags=re.IGNORECASE
        )

        if match:

            dob_text = match.group(1).strip()

            age = match.group(2).strip()

            try:

                dob = datetime.strptime(
                    dob_text,
                    "%B %d, %Y"
                ).strftime("%d/%m/%Y")

            except ValueError:

                dob = dob_text

        else:

            dob = date_of_birth.strip()

    print("DOB:", dob)

    print("Age:", age)

    print("Date of Birth:", date_of_birth)

    # -----------------------------------------------------
    # NATIONALITY
    # -----------------------------------------------------

    nationality = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-nationality "
        "field--name-field-nationality field--type-entity-reference "
        "field--label-inline clearfix']//div[@class='field__items']"
    )

    print("Nationality:", nationality)

    # -----------------------------------------------------
    # ETHNIC ORIGIN
    # -----------------------------------------------------

    ethnic_origin = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-ethnic-origin "
        "field--name-field-ethnic-origin field--type-entity-reference "
        "field--label-inline clearfix']//div[@class='field__item']"
    )

    print("Ethnic Origin:", ethnic_origin)

    # -----------------------------------------------------
    # LANGUAGE SPOKEN
    # -----------------------------------------------------

    language_spoken = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-languages "
        "field--name-field-languages field--type-entity-reference "
        "field--label-inline clearfix']//div[@class='field__items']"
    )

    print("Language Spoken:", language_spoken)

    # -----------------------------------------------------
    # STATE OF CASE
    # -----------------------------------------------------

    state_of_case = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-state-of-case "
        "field--name-field-state-of-case field--type-entity-reference "
        "field--label-inline clearfix']//div[@class='field__item']"
    )

    print("State of Case:", state_of_case)

    # -----------------------------------------------------
    # PUBLISHED
    # -----------------------------------------------------

    published = get_xpath_text(
        tree,
        "//div[@class='field field--node-field-w-last-name "
        "field--name-field-w-last-name field--type-string "
        "field--label-inline clearfix']//div[@class='field__item']"
    )

    print("Published:", published)

    # -----------------------------------------------------
    # DESCRIPTION
    # -----------------------------------------------------

    description = get_xpath_text(
        tree,
        "//div[@class='body field field--node-body "
        "field--name-body field--type-text-with-summary "
        "field--label-hidden field__item']"
    )

    if description:

        description = "\n".join(
            textwrap.wrap(
                description,
                width=100
            )
        )

    print("\nDescription:")
    print(description)

    print("+" * 75)

    # Log extracted information
    logger.info(
        "Profile extracted successfully: %s",
        name_of_criminal
    )

    logger.info(
        "Wanted By: %s | Sex: %s | DOB: %s",
        wanted_by,
        sex,
        dob
    )

    logger.info(
        "Nationality: %s | Crime: %s",
        nationality,
        crime
    )

    # -----------------------------------------------------
    # DETAILS FIELD
    # -----------------------------------------------------

    details = (

        f"Approximate Height - {approx_height}; "
        f"Eye Colour - {eye_colour}; "
        f"Identifiers - {identifiers}; "
        f"Date Of Birth - {dob}; "
        f"Nationality - {nationality}; "
        f"Ethnic Origin - {ethnic_origin}; "
        f"Language Spoken - {language_spoken}"

    )

    # -----------------------------------------------------
    # RETURN EXTRACTED DATA
    # -----------------------------------------------------

    return {

        "FULL_NAME": name_of_criminal,
        "CATEGORY": "P",
        "F_NAME": "",
        "M_NAME": "",
        "L_NAME": "",
        "GENDER": sex,
        "DOB": dob,
        "ADD_CITY": "",
        "ADD_COUNTRY": wanted_by,
        "State": "",
        "Nationalities": nationality,
        "Address": "",
        "Identity Number": "",
        "Identity Type": "",
        "REF_DATE": "",
        "DETAILS": details,
        "WEB_LINK": normalize_url(profile_url),
        "SOURCE": "EUMostWanted",
        "Alias": alias,
        "Associates": "",
        "MainActivity": crime,
        "Citizenship information": "",
        "Status": "",
        "Rem1": f"STATE OF CASE - {state_of_case}",
        "Rem2": f"PUBLISHED - {published}",
        "Rem3": "",
        "Remarks": ""

    }


# =========================================================
# 10. LOAD EXISTING EXCEL
# =========================================================

def load_existing_excel():

    try:

        old_df = pd.read_excel(
            EXCEL_FILE
        )

        print(
            "\nExisting Excel Records:",
            len(old_df)
        )

        logger.info(
            "Existing Excel records: %s",
            len(old_df)
        )

        for column in COLUMNS:

            if column not in old_df.columns:

                old_df[column] = ""

        old_df = old_df[COLUMNS]

        existing_links = set(

            old_df["WEB_LINK"]
            .dropna()
            .astype(str)
            .apply(normalize_url)

        )

        existing_links.discard("")

        logger.info(
            "Existing unique URLs: %s",
            len(existing_links)
        )

        return old_df, existing_links

    except FileNotFoundError:

        print("\nExcel file not found. Creating new file.")

        logger.info(
            "Excel file not found. A new file will be created."
        )

        old_df = pd.DataFrame(
            columns=COLUMNS
        )

        return old_df, set()

    except Exception:

        logger.exception(
            "Excel reading error"
        )

        raise


# =========================================================
# 11. SAVE ONE RECORD TO EXCEL
# =========================================================

def save_to_excel(record, old_df):

    new_df = pd.DataFrame(
        [record],
        columns=COLUMNS
    )

    final_df = pd.concat(
        [old_df, new_df],
        ignore_index=True
    )

    final_df = final_df[COLUMNS]

    final_df["WEB_LINK"] = (
        final_df["WEB_LINK"]
        .fillna("")
        .astype(str)
        .apply(normalize_url)
    )

    final_df.drop_duplicates(
        subset=["WEB_LINK"],
        keep="first",
        inplace=True
    )

    try:

        final_df.to_excel(
            EXCEL_FILE,
            index=False
        )

        print("\nExcel updated successfully!")

        print(
            "Total records in Excel:",
            len(final_df)
        )

        logger.info(
            "Excel updated successfully. Total records: %s",
            len(final_df)
        )

        return final_df

    except PermissionError:

        print(
            f"\nPlease close '{EXCEL_FILE}' and run again."
        )

        logger.error(
            "Excel file is open. Permission denied."
        )

        return None

    except Exception:

        logger.exception(
            "Excel saving error"
        )

        return None


# =========================================================
# 12. MAIN FUNCTION
# =========================================================

def eu_most_wanted_people():

    print("=" * 75)

    print("EU MOST WANTED SCRAPER STARTED")

    print("=" * 75)

    logger.info("Scraping process started")

    try:

        # GET HOMEPAGE
        soup = get_homepage()

        # GET CRIMINALS
        criminals = get_criminal_names(soup)

        # LOAD EXISTING EXCEL
        old_df, existing_links = load_existing_excel()

        # CONTINUOUS NUMBERING
        next_number = len(existing_links) + 1

        print(
            "\nExisting Unique Records:",
            len(existing_links)
        )

        print(
            "Next New Record Number:",
            next_number
        )

        logger.info(
            "Next record number: %s",
            next_number
        )

        # COUNTERS
        new_records = 0
        skipped_records = 0
        failed_records = 0

        # PROCESS CRIMINALS
        for index, criminal in enumerate(
            criminals,
            start=1
        ):

            name = criminal["name"]

            url = normalize_url(
                criminal["url"]
            )

            print("\n")
            print("#" * 75)

            print(
                f"Website Position: {index}/{len(criminals)}"
            )

            print("Criminal:", name)

            print("URL:", url)

            logger.info(
                "Website position %s/%s | Criminal: %s",
                index,
                len(criminals),
                name
            )

            # DUPLICATE CHECK
            if url in existing_links:

                print("Already present. Skipping...")

                logger.info(
                    "Duplicate skipped: %s | %s",
                    name,
                    url
                )

                skipped_records += 1

                continue

            print(
                f"New Record Number: {next_number}"
            )

            try:

                # FETCH PROFILE
                record = get_criminal_details(
                    name,
                    url
                )

                if not record:

                    print(
                        "Profile extraction failed. Skipping."
                    )

                    logger.warning(
                        "Profile extraction failed: %s",
                        url
                    )

                    failed_records += 1

                    continue

                # SAVE TO EXCEL
                updated_df = save_to_excel(
                    record,
                    old_df
                )

                if updated_df is None:

                    print(
                        "Record was not saved. Stopping scraper."
                    )

                    logger.error(
                        "Stopping scraper because Excel save failed."
                    )

                    return

                # Update after successful save
                old_df = updated_df

                existing_links.add(url)

                new_records += 1

                print(
                    f"Record {next_number} saved successfully!"
                )

                logger.info(
                    "Record %s saved successfully: %s",
                    next_number,
                    name
                )

                # Increment after successful save
                next_number += 1

            except requests.RequestException:

                print(
                    "Request error occurred."
                )

                logger.exception(
                    "Request error while processing: %s",
                    name
                )

                failed_records += 1

            except Exception:

                print(
                    "Unexpected error occurred."
                )

                logger.exception(
                    "Unexpected error while processing: %s",
                    name
                )

                failed_records += 1

        # FINAL SUMMARY
        print("\n")
        print("=" * 75)

        print("SCRAPING COMPLETED")

        print("=" * 75)

        print(
            "Total Criminals Found:",
            len(criminals)
        )

        print(
            "Existing Records Skipped:",
            skipped_records
        )

        print(
            "New Records Added:",
            new_records
        )

        print(
            "Failed Records:",
            failed_records
        )

        print(
            "Total Records in Excel:",
            len(old_df)
        )

        print(
            "Next Record Number:",
            next_number
        )

        print(
            "Excel File:",
            EXCEL_FILE
        )

        print(
            "Log File:",
            LOG_FILE
        )

        print("=" * 75)

        logger.info("=" * 75)

        logger.info("SCRAPING COMPLETED")

        logger.info(
            "Total criminals found: %s",
            len(criminals)
        )

        logger.info(
            "Existing records skipped: %s",
            skipped_records
        )

        logger.info(
            "New records added: %s",
            new_records
        )

        logger.info(
            "Failed records: %s",
            failed_records
        )

        logger.info(
            "Total Excel records: %s",
            len(old_df)
        )

        logger.info(
            "Next record number: %s",
            next_number
        )

        logger.info("=" * 75)

    except Exception:

        print("Scraper stopped due to an unexpected error.")

        logger.exception(
            "Fatal scraper error"
        )

    finally:

        logger.info(
            "Scraper execution finished."
        )

        logging.shutdown()


# =========================================================
# 13. ENTRY POINT
# =========================================================

if __name__ == "__main__":

    eu_most_wanted_people()
