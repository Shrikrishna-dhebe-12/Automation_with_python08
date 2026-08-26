import requests
import pandas as pd
import time
import re

from bs4 import BeautifulSoup

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service

from webdriver_manager.chrome import ChromeDriverManager

from openpyxl.styles import Font, PatternFill

# ------------------------------------------------------

COURSE_IDS = [33, 34, 38, 40, 47]

OUTPUT_FILE = f"DTE_ALL_COLLEGES_CLEAN_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"

HEADERS = {
    "User-Agent": "Mozilla/5.0"
}

# -----------------------------------------------------

def clean_text(value):

    try:

        if value is None:
            return "NA"

        value = str(value)

        value = value.replace("\n", " ")
        value = value.replace("\r", " ")

        value = re.sub(r'\s+', ' ', value)

        value = value.strip()

        if value == "":
            return "NA"

        return value

    except:
        return "NA"

# ---------------------------------------------------- #

def get_value(pattern, text):

    try:

        match = re.search(
            pattern,
            text,
            re.I | re.S
        )

        if match:

            value = clean_text(
                match.group(1)
            )

            return value

    except:
        pass

    return "NA"

# -------------------------------------------------------

def setup_driver():

    options = Options()

    options.add_argument("--headless=new")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-infobars")
    options.add_argument("--disable-popup-blocking")
    options.add_argument("--disable-notifications")
    options.add_argument("--window-size=1920,1080")

    driver = webdriver.Chrome(
        service=Service(
            ChromeDriverManager().install()
        ),
        options=options
    )

    driver.set_page_load_timeout(60)

    return driver

# -----------------------------------------------

def get_all_colleges():

    colleges = []

    for course_id in COURSE_IDS:

        print(f"\nFetching MainCourseID = {course_id}")

        api = f"https://project24api.4pindia.com/intake_api/admin/dashboard/quickSearch?RegionID=-1&MainCourseID={course_id}&InstituteStatusID=-1"

        try:

            response = requests.get(
                api,
                headers=HEADERS,
                timeout=30
            )

            data = response.json()

            if isinstance(data, list):
                items = data
            else:
                items = data.get("data", [])

            for item in items:

                colleges.append({

                    "Institute Code": clean_text(
                        item.get("InstituteCode")
                    ),

                    "Institute Name API": clean_text(
                        item.get("InstituteName")
                    ),

                    "Main Course ID": clean_text(
                        course_id
                    )
                })

        except Exception as e:

            print(f"API ERROR -> {e}")

    return colleges

# -----------------------------------------------------

def scrape(driver, college):

    code = college["Institute Code"]

    course_id = college["Main Course ID"]

    url = f"https://approval25.dtemaharashtra.gov.in/intake/quick-search-institute-data/{code}_{course_id}"

    print(f"Processing {code}")

    driver.get(url)

    time.sleep(2)

    soup = BeautifulSoup(
        driver.page_source,
        "html.parser"
    )

    text = soup.get_text(
        "\n",
        strip=True
    )

    # ---------------------------------------------------

    data = {}

    data["Institute Code"] = clean_text(code)

    # ----------------------------------------------------

    data["Institute Name"] = get_value(
        r'Institute Name:\s*(.*?)\s*Address:',
        text
    )

    if data["Institute Name"] == "NA":

        data["Institute Name"] = college["Institute Name API"]

    data["Address"] = get_value(
        r'Address:\s*(.*?)\s*Region:',
        text
    )

    data["Region"] = get_value(
        r'Region:\s*(.*?)\s*District:',
        text
    )

    data["District"] = get_value(
        r'District:\s*(.*?)\s*Taluka:',
        text
    )

    data["Taluka"] = get_value(
        r'Taluka:\s*(.*?)\s*Village:',
        text
    )

    data["Village"] = get_value(
        r'Village:\s*(.*?)\s*PIN:',
        text
    )

    data["PIN"] = get_value(
        r'PIN:\s*(\d+)',
        text
    )

    # --------------------------------------------------

    data["Website"] = get_value(
        r'Web Address\s*:\s*(.*?)\s*Email',
        text
    )

    # -----------------------------------------------------

    emails = re.findall(
        r'[\w\.-]+@[\w\.-]+\.\w+',
        text
    )

    emails = [
        clean_text(e)
        for e in emails
        if "desk10@" not in e.lower()
    ]

    emails = list(dict.fromkeys(emails))

    if emails:

        data["Email"] = ", ".join(emails)

    else:

        data["Email"] = "NA"

    # --------------------------------------------------

    data["Phone"] = get_value(
        r'Phone\s*:\s*(.*?)\s*Institute Status',
        text
    )

    # ------------------------------------------------------

    data["Institute Status"] = get_value(
        r'Institute Status:\s*(.*?)\s*Region Type',
        text
    )

    data["Region Type"] = get_value(
        r'Region Type:\s*(.*?)\s*Year of Establishment',
        text
    )

    data["Year of Establishment"] = get_value(
        r'Year of Establishment:\s*(.*?)\s*Education Type',
        text
    )

    data["Education Type"] = get_value(
        r'Education Type:\s*(.*?)\s*AISHE Code',
        text
    )

    data["AISHE Code"] = get_value(
        r'AISHE Code:\s*(.*?)\s*Contact Information',
        text
    )

    # ---------------------------------------------------------------

    data["Principal Name"] = get_value(
        r'Name\s*:\s*(.*?)\s*Contact Details',
        text
    )

    data["Principal Contact"] = get_value(
        r'Contact Details\s*:\s*(.*?)\s*How To Reach Details',
        text
    )

    # -------------------------------------------------------

    data["Railway Station"] = get_value(
        r'Railway Station\s*:\s*(.*?)\s*Bus Stand',
        text
    )

    data["Bus Stand"] = get_value(
        r'Bus Stand\s*:\s*(.*?)\s*Airport',
        text
    )

    data["Airport"] = get_value(
        r'Airport\s*:\s*(.*?)\s*Lat,\s*Long',
        text
    )

    data["Lat Long"] = get_value(
        r'Lat,\s*Long\s*:\s*(.*?)\s*DIGI PIN',
        text
    )

    data["DIGI PIN"] = get_value(
        r'DIGI PIN\s*:\s*(.*?)\s*Hostel Details',
        text
    )

    # ---------------------------------------------------

    data["Type of Hostel"] = "NA"
    data["Name of Hostel"] = "NA"
    data["Total Capacity"] = "NA"
    data["Total Occupancy"] = "NA"
    data["1st Year Capacity"] = "NA"

    # -----------------------------------------------------

    data["Choice Code"] = "NA"
    data["Course Code (TFWS)"] = "NA"
    data["Course Name"] = "NA"
    data["Start Year"] = "NA"
    data["Intake 2024"] = "NA"
    data["Intake 2025 (AICTE)"] = "NA"
    data["Intake 2025 (GR)"] = "NA"
    data["Intake 2025 (Board Affiliated)"] = "NA"
    data["Intake 2025 (Final for Admission)"] = "NA"

    # -------------------------------------------------------------

    data["AICTE Details"] = "NA"

    # --------------------------------------------------------------

    tables = soup.find_all("table")

    for table in tables:

        rows = table.find_all("tr")

        for row in rows:

            cols = [

                clean_text(
                    td.get_text(" ", strip=True)
                )

                for td in row.find_all(["td", "th"])
            ]

            # ----------------------------------------------------------------

            if len(cols) >= 6:

                try:

                    if cols[0].replace(".", "").isdigit():

                        if "hostel" in cols[1].lower():

                            data["Type of Hostel"] = cols[1]
                            data["Name of Hostel"] = cols[2]
                            data["Total Capacity"] = cols[3]
                            data["Total Occupancy"] = cols[4]
                            data["1st Year Capacity"] = cols[5]

                except:
                    pass

            # ---------------------------------------------------------

            if len(cols) >= 9:

                try:

                    if re.match(r'^\d{6,}$', cols[0]):

                        data["Choice Code"] = cols[0]
                        data["Course Code (TFWS)"] = cols[1]
                        data["Course Name"] = cols[2]
                        data["Start Year"] = cols[3]
                        data["Intake 2024"] = cols[4]
                        data["Intake 2025 (AICTE)"] = cols[5]
                        data["Intake 2025 (GR)"] = cols[6]
                        data["Intake 2025 (Board Affiliated)"] = cols[7]
                        data["Intake 2025 (Final for Admission)"] = cols[8]

                except:
                    pass

    # -------------------------------------------------------------

    aicte = get_value(
        r'(PCI.*?Pattern\])',
        text
    )

    if aicte == "NA":

        aicte = get_value(
            r'(AICTE.*?Pattern\])',
            text
        )

    data["AICTE Details"] = clean_text(aicte)

    return data

# ------------------------------------------------------------

def main():

    colleges = get_all_colleges()

    print(f"\nTOTAL COLLEGES = {len(colleges)}")

    driver = setup_driver()

    all_rows = []

    for idx, college in enumerate(colleges, start=1):

        try:

            print(f"\n{idx}/{len(colleges)}")

            row = scrape(
                driver,
                college
            )

            all_rows.append(row)

        except Exception as e:

            print(f"ERROR {college['Institute Code']} -> {e}")

            try:
                driver.quit()
            except:
                pass

            print("Restarting Driver...")

            driver = setup_driver()

            continue

    try:
        driver.quit()
    except:
        pass

    # ---------------------------------------------------------

    columns = [

        "Institute Code",
        "Institute Name",
        "Address",
        "Region",
        "District",
        "Taluka",
        "Village",
        "PIN",
        "Website",
        "Email",
        "Phone",
        "Institute Status",
        "Region Type",
        "Year of Establishment",
        "Education Type",
        "AISHE Code",
        "Principal Name",
        "Principal Contact",
        "Railway Station",
        "Bus Stand",
        "Airport",
        "Lat Long",
        "DIGI PIN",

        "Type of Hostel",
        "Name of Hostel",
        "Total Capacity",
        "Total Occupancy",
        "1st Year Capacity",

        "Choice Code",
        "Course Code (TFWS)",
        "Course Name",
        "Start Year",
        "Intake 2024",
        "Intake 2025 (AICTE)",
        "Intake 2025 (GR)",
        "Intake 2025 (Board Affiliated)",
        "Intake 2025 (Final for Admission)",

        "AICTE Details"
    ]

    df = pd.DataFrame(all_rows)

    df = df[columns]

    df = df.drop_duplicates()

    df = df.sort_values(
        by="Institute Code"
    )

    # ---------------------------------------------------------------------

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            sheet_name="DTE Colleges",
            index=False
        )

        worksheet = writer.sheets["DTE Colleges"]

        # -----------------------------------------------------------------

        header_fill = PatternFill(
            start_color="1F4E78",
            end_color="1F4E78",
            fill_type="solid"
        )

        header_font = Font(
            bold=True,
            color="FFFFFF"
        )

        for cell in worksheet[1]:

            cell.fill = header_fill
            cell.font = header_font

        #------------------------------------------------------------------

        for column in worksheet.columns:

            max_length = 0

            column_letter = column[0].column_letter

            for cell in column:

                try:

                    value = str(cell.value)

                    if len(value) > max_length:
                        max_length = len(value)

                except:
                    pass

            adjusted_width = min(max_length + 4, 60)

            worksheet.column_dimensions[
                column_letter
            ].width = adjusted_width

    print("\nDONE")
    print(f"\nExcel File Saved -> {OUTPUT_FILE}")



if __name__ == "__main__":

    main()
