import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from datetime import date
from urllib.parse import urljoin, urlparse
import re

print("THOTH EYES - Company Researcher v1.3")

url = input("Enter company website: ").strip()

if not url.startswith(("http://", "https://")):
    url = "https://" + url

session = requests.Session()
session.headers.update({"User-Agent": "Mozilla/5.0"})

pages = [url]
records = {}

def normalize_phone(value):
    digits = re.sub(r"\D", "", value)

    if not 8 <= len(digits) <= 15:
        return None, None

    display = "+" + digits if value.strip().startswith("+") else digits

    if digits.startswith("971"):
        country = "UAE (+971)"
    elif digits.startswith("1"):
        country = "USA/Canada (+1)"
    elif digits.startswith("92"):
        country = "Pakistan (+92)"
    else:
        country = "Unknown"

    return display, country

def add_record(kind, value, source, evidence):
    value = value.strip()

    if not value:
        return

    if kind == "Email":
        value = value.lower()
        key = (kind, value)
        country = "N/A"
        category = "Published email"

    elif kind == "Phone":
        value, country = normalize_phone(value)

        if not value:
            return

        key = (kind, re.sub(r"\D", "", value))

        if country == "UAE (+971)":
            category = "UAE phone candidate"
        else:
            category = "International phone - review"

    else:
        return

    if key not in records:
        records[key] = {
            "value": value,
            "country": country,
            "category": category,
            "sources": set(),
            "evidence": set()
        }

    records[key]["sources"].add(source)
    records[key]["evidence"].add(evidence)


try:
    response = session.get(url, timeout=20)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")

    site_name = soup.find("meta", property="og:site_name")
    title = soup.title.get_text(" ", strip=True) if soup.title else "Unknown"

    company_name = (
        site_name.get("content", "").strip()
        if site_name and site_name.get("content")
        else title
    )

    domain = urlparse(url).netloc.lower()

    for link in soup.find_all("a", href=True):
        href = link["href"].strip()
        text = link.get_text(" ", strip=True).lower()

        if "contact" in href.lower() or "contact" in text:
            contact_url = urljoin(url, href)

            if urlparse(contact_url).netloc.lower() == domain:
                if contact_url not in pages:
                    pages.append(contact_url)

    for page in pages[:3]:
        try:
            r = session.get(page, timeout=20)
            r.raise_for_status()

            html = r.text
            page_soup = BeautifulSoup(html, "html.parser")

            emails = re.findall(
                r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}",
                html
            )

            for email in emails:
                add_record(
                    "Email", email, page,
                    "Email pattern found in page HTML"
                )

            for link in page_soup.select('a[href^="mailto:"]'):
                email = link["href"][7:].split("?")[0]
                add_record(
                    "Email", email, page,
                    "mailto link"
                )

            for link in page_soup.select('a[href^="tel:"]'):
                phone = link["href"][4:]
                add_record(
                    "Phone", phone, page,
                    "tel link"
                )

        except requests.RequestException:
            print("Could not access:", page)

    wb = Workbook()
    ws = wb.active
    ws.title = "Company Research"

    ws.append([
        "Company Name",
        "Website",
        "Contact Detail",
        "Contact Type",
        "Country Code",
        "Contact Category",
        "Source URL",
        "Evidence",
        "Research Date",
        "Verification Status"
    ])

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")

    for (kind, key), item in records.items():
        ws.append([
            company_name,
            url,
            item["value"],
            kind,
            item["country"],
            item["category"],
            " | ".join(sorted(item["sources"])),
            " | ".join(sorted(item["evidence"])),
            str(date.today()),
            "Not Independently Verified"
        ])

    if not records:
        ws.append([
            company_name, url, "Not found", "N/A",
            "N/A", "No contact data found", url,
            "No evidence collected", str(date.today()),
            "Manual review required"
        ])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for column in ws.columns:
        letter = column[0].column_letter
        ws.column_dimensions[letter].width = min(
            max(len(str(cell.value or "")) for cell in column) + 3,
            55
        )

    wb.save("Reports/Company_Research.xlsx")

    print("--------------------------------")
    print("Company:", company_name)
    print("Unique contact details:", len(records))
    print("Pages inspected:", len(pages[:3]))
    print("Excel report saved successfully!")
    print("Verification: Manual review required")

except requests.RequestException as e:
    print("Website access error:", e)
