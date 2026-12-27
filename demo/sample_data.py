"""Made-up employers, postings and Excel sheets for the offline demo. Nothing here is real."""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

EXCEL_DIR = Path(__file__).resolve().parents[1] / "library" / "excels"

FUNCTIONS = [
    "Accounting", "Administrative Services", "Artificial Intelligence & Machine Learning",
    "Business Operations/Logistics/Procurement/Supply Chain", "Consulting/Corporate Strategy",
    "Data Analytics", "Finance", "General Management", "Human Resources", "IT",
    "Law/Legal Service", "Marketing", "Other", "Product Management", "Sales/Business Development",
]
INDUSTRIES = ["Consulting", "Consumer Goods", "Financial Services", "Healthcare", "Real Estate", "Technology"]
GROUPS = [
    "BBA 2025", "BBA 2026", "MSc 2025", "MSc 2026", "MBA 2025", "MBA 2026",
    "Past BBA Data", "Past MSc Data", "Past MBA Data",
]


def job(title, closed, age, function, groups, industry=(), date=""):
    return {"title": title, "closed": closed, "age": age, "functions": [function] if function else [],
            "groups": list(groups), "industries": list(industry), "date": date}


def _filler(company_word, count):
    """Extra open postings, so the scripts have to use Load More."""
    return [job(f"{company_word} Associate {n}", False, "3 weeks ago", "Other", ["BBA 2026"]) for n in range(1, count + 1)]


COMPANIES = [
    {"name": "Sample Bank", "industries": ["Financial Services"], "secondary": [], "jobs": [
        job("Investment Analyst", True, "5 months ago", "Other", ["BBA 2026"]),
        job("Risk Analyst", True, "4 months ago", "Finance", ["MBA 2026"]),
        job("Branch Associate", False, "1 week ago", "Other", ["BBA 2026"]),
    ]},
    {"name": "Example Consulting", "industries": ["Consulting"], "secondary": ["Real Estate"], "jobs": [
        job("Strategy Intern", False, "2 weeks ago", "Other", ["BBA 2026"]),
        job("Strategy Consultant", True, "8 months ago", "General Management", ["MBA 2025"]),
        job("Strategy Consultant", True, "3 weeks ago", "General Management", ["MBA 2026"]),
    ]},
    {"name": "Demo Foods", "industries": ["Consumer Goods"], "secondary": [], "jobs":
        _filler("Demo", 7) + [job("Brand Manager", True, "6 months ago", "Other", ["BBA 2025", "MSc 2025"])]},
    {"name": "Placeholder Properties", "industries": [], "secondary": [], "jobs": [
        job("Leasing Analyst", True, "7 months ago", "Finance", ["BBA 2025"], (), "02/01/2024"),
        job("Asset Manager", True, "3 months ago", "", ["MBA 2026"], ("Real Estate",), "03/15/2024"),
    ]},
    {"name": "Test Towers Development", "industries": ["Real Estate"], "secondary": [], "jobs": [
        job("Development Coordinator", True, "9 months ago", "Other", ["BBA 2025"], ("Consulting",), "01/10/2024"),
    ]},
]
for _c, _company in enumerate(COMPANIES, start=1):
    _company["id"] = 100 + _c
    for _j, _job in enumerate(_company["jobs"], start=1):
        _job["id"] = _company["id"] * 100 + _j

TODO = "Not Completed"
SHEETS = {
    "Sample - Job Functions.xlsx": (["Company Name", "Job Title", "Final Function", "Status"], [
        ["Sample Bank", "Investment Analyst", "Finance", TODO],
        ["Sample Bank", "Risk Analyst", "Finance", TODO],
        ["Example Consulting", "Strategy Consultant", "Consulting/Corporate Strategy", TODO],
        ["Demo Foods", "Brand Manager", "Marketing", TODO],
        ["Example Consulting", "Strategy Intern", "Consulting/Corporate Strategy", TODO],
        ["Missing Company", "Analyst", "Finance", TODO],
        ["Placeholder Properties", "Leasing Analyst", "Finance", TODO],
        ["Placeholder Properties", "Leasing Analyst", "Accounting", TODO],
    ]),
    "Sample - Past Data Tags.xlsx": (["Company Name", "Job Title", "Student Groups", "Status"], [
        ["Sample Bank", "Investment Analyst", "BBA 2026", TODO],
        ["Sample Bank", "Risk Analyst", "MBA 2026", TODO],
        ["Example Consulting", "Strategy Consultant", "MBA 2025", TODO],
        ["Demo Foods", "Brand Manager", "BBA 2025, MSc 2025", TODO],
        ["Missing Company", "Analyst", "BBA 2026", TODO],
    ]),
    "Sample - Real Estate Employers.xlsx": (["Employer Name", "Industry", "Status"], [
        ["Placeholder Properties", "Real Estate", TODO],
        ["Test Towers Development", "Real Estate", TODO],
        ["Example Consulting", "Real Estate", TODO],
        ["Missing Company", "Real Estate", TODO],
    ]),
    "Sample - Real Estate Postings.xlsx": (
        ["Employer", "Job Title", "Application Begins On", "Application Deadline", "Status"], [
            ["Placeholder Properties", "Leasing Analyst", "02/01/2024, 9:00AM EST", "", TODO],
            ["Placeholder Properties", "Asset Manager", "03/15/2024, 9:00AM EST", "", TODO],
            ["Test Towers Development", "Development Coordinator", "01/10/2024, 9:00AM EST", "", TODO],
        ]),
}


def write_sheets(folder: Path = EXCEL_DIR):
    folder.mkdir(parents=True, exist_ok=True)
    for name, (headers, rows) in SHEETS.items():
        book = Workbook()
        sheet = book.active
        sheet.title = "Sample data"
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="5B2BBF")
            sheet.column_dimensions[cell.column_letter].width = 30
        sheet.freeze_panes = "A2"
        book.save(folder / name)


if __name__ == "__main__":
    write_sheets()
    print(f"Sample workbooks written to {EXCEL_DIR}")
