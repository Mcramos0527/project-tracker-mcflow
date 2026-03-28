import pandas as pd
from pathlib import Path

data = {
    "Project": [
        "Website Redesign",
        "CRM Integration",
        "Mobile App Phase 1",
        "Data Migration",
        "Security Audit",
        "ERP Upgrade",
        "Marketing Dashboard",
    ],
    "Specialist": [
        "John Smith",
        "Sarah O'Brien",
        "Mike Connelly",
        "Sarah O'Brien",
        "Tom Murphy",
        "John Smith",
        "Mike Connelly",
    ],
    "Budget (EUR)": [5000, 8000, 12000, 3000, 4500, 15000, 6000],
    "Spent (EUR)":  [3800, 7200, 14500, 2100, 4600, 9000, 5100],
}

df = pd.DataFrame(data)
out = Path.home() / "sample_projects.xlsx"
df.to_excel(out, index=False)
print(f"Sample file created: {out}")
