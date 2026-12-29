
import requests
from bs4 import BeautifulSoup
from pathlib import Path

BASE_URL = "https://www.satp.org"

PAGES = {
    "Fatalities":
        BASE_URL + "/datasheet-terrorist-attack/fatalities/Pakistan",

    "Other Data":
        BASE_URL + "/datasheet-terrorist-attack/other-data/pakistan"
}

headers = {
    "User-Agent": "Mozilla/5.0 (compatible; SATPResearchDownloader/1.0)"
}

report = []

def add(message):
    print(message)
    report.append(message)


def inspect_page(name, url):

    add("\n" + "=" * 65)
    add("DATASET: " + name)
    add("URL: " + url)
    add("=" * 65)

    try:
        response = requests.get(
            url,
            headers=headers,
            timeout=45
        )

        add("HTTP STATUS: " + str(response.status_code))
        response.raise_for_status()

        soup = BeautifulSoup(response.text, "html.parser")

        title = soup.title.get_text(" ", strip=True) if soup.title else "Not found"
        add("PAGE TITLE: " + title)

        tables = soup.find_all("table")
        add("NUMBER OF TABLES: " + str(len(tables)))

        for number, table in enumerate(tables, 1):

            add("\nTABLE " + str(number))

            rows = table.find_all("tr")

            add("ROWS: " + str(len(rows)))

            for row in rows[:4]:

                cells = row.find_all(["th", "td"])

                values = [
                    cell.get_text(" ", strip=True)
                    for cell in cells
                ]

                add(" | ".join(values))

        add("\nRELEVANT DATASET LINKS:")

        seen = set()

        for link in soup.find_all("a", href=True):

            href = link["href"]

            if "datasheet-terrorist-attack" in href:

                full_url = requests.compat.urljoin(BASE_URL, href)

                if full_url not in seen:
                    seen.add(full_url)

                    label = link.get_text(" ", strip=True)

                    add(f"{label}: {full_url}")

        add("\nFORM AND INPUT INFORMATION:")

        for form in soup.find_all("form"):

            add("FORM ACTION: " + str(form.get("action")))

            for element in form.find_all(["input", "select"]):

                add(
                    str(element.name)
                    + " | name=" + str(element.get("name"))
                    + " | type=" + str(element.get("type"))
                )

    except requests.RequestException as error:
        add("CONNECTION ERROR: " + str(error))


for name, url in PAGES.items():
    inspect_page(name, url)

    # Be polite to the website
    import time
    time.sleep(2)


output_file = Path(__file__).resolve().parent / "satp_inspection.txt"

output_file.write_text(
    "\n".join(report),
    encoding="utf-8"
)

print("\nInspection completed.")
print("Report saved to:", output_file)
