from openpyxl import Workbook
from datetime import date

wb = Workbook()
ws = wb.active
ws.title = "Company Research"

ws.append([
    "Company Name",
    "Website",
    "Public Email",
    "Industry",
    "Country",
    "Source",
    "Research Date"
])

ws.append([
    "Example Company",
    "https://example.com",
    "info@example.com",
    "Digital Marketing",
    "UAE",
    "https://example.com/contact",
    str(date.today())
])

wb.save("Reports/THOTH_EYES_Test.xlsx")

print("THOTH EYES: Excel file created successfully!")
