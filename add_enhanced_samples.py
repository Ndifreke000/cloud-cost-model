#!/usr/bin/env python3
"""Fill the empty workbook with made-up sample figures in naira."""

from pathlib import Path

from openpyxl import load_workbook

from create_enhanced_hybrid_model import (
    BENEFIT_ROWS, BENEFIT_SHEET, COST_ROWS, COST_SHEET, TEMPLATE_NAME)

SAMPLE_NAME = "Enhanced_Cost_Benefit_Analysis_Naira_WITH_SAMPLES.xlsx"

# Illustrative figures, not taken from any company.
# cost line: (legacy per year, digital per year, one-time setup)
SAMPLE_COSTS = {
    "Software as a Service (SaaS)": (45_000_000, 60_000_000, 5_000_000),
    "Software Licenses (On-premise)": (30_000_000, 10_000_000, 3_000_000),
    "Hosting Services": (15_000_000, 8_000_000, 2_000_000),
    "Cloud Spend (Azure/AWS/GCP)": (20_000_000, 35_000_000, 8_000_000),
    "Support & Maintenance": (25_000_000, 15_000_000, 3_000_000),
    "Data Centre Costs": (40_000_000, 5_000_000, 5_000_000),
    "Hardware (Servers, Storage)": (50_000_000, 10_000_000, 8_000_000),
    "Network Infrastructure": (30_000_000, 20_000_000, 4_000_000),
    "Contractors/Consultants": (35_000_000, 25_000_000, 15_000_000),
    "Managed Services": (20_000_000, 30_000_000, 5_000_000),
    "Implementation Partners": (15_000_000, 20_000_000, 25_000_000),
    "Training & Certification": (10_000_000, 15_000_000, 8_000_000),
    "IT Staff Salaries": (120_000_000, 90_000_000, 20_000_000),
    "Business Staff Time": (40_000_000, 25_000_000, 5_000_000),
    "Help Desk Support Staff": (30_000_000, 20_000_000, 8_000_000),
    "Development Team": (45_000_000, 35_000_000, 10_000_000),
    "Power/Electricity (Servers)": (35_000_000, 5_000_000, 2_000_000),
    "Generator & Diesel": (45_000_000, 0, 0),
    "Cooling/AC for Server Rooms": (25_000_000, 2_000_000, 1_000_000),
    "Internet Connectivity": (15_000_000, 20_000_000, 3_000_000),
    "Physical Security": (20_000_000, 5_000_000, 2_000_000),
    "Backup & Recovery Systems": (18_000_000, 10_000_000, 4_000_000),
    "Manual Workarounds": (60_000_000, 10_000_000, 5_000_000),
    "Duplicate Tools/Licenses": (25_000_000, 5_000_000, 2_000_000),
    "Failed Change/Rework": (40_000_000, 8_000_000, 3_000_000),
    "System Downtime Losses": (50_000_000, 10_000_000, 0),
    "Data Quality Issues": (30_000_000, 8_000_000, 2_000_000),
}

# benefit: value per year
SAMPLE_BENEFITS = {
    "Reduced System Downtime": 40_000_000,
    "Increased Staff Productivity": 80_000_000,
    "Lower Maintenance Costs": 35_000_000,
    "Energy Savings (Power)": 30_000_000,
    "Eliminated Generator/Diesel Costs": 45_000_000,
    "Reduced Cooling/AC Costs": 23_000_000,
    "Scalability Benefits": 25_000_000,
    "Faster Deployment/Time-to-Market": 30_000_000,
    "Improved Security & Compliance": 20_000_000,
    "Remote Work Enablement": 35_000_000,
    "Reduced Manual Workarounds": 50_000_000,
    "Better Data Quality": 25_000_000,
    "Disaster Recovery Improvements": 15_000_000,
    "Reduced Physical Security Costs": 15_000_000,
}


def add_samples(folder="."):
    """Copy the template in `folder`, add the sample figures and return the new path."""
    folder = Path(folder)
    wb = load_workbook(folder / TEMPLATE_NAME)
    costs, benefits = wb[COST_SHEET], wb[BENEFIT_SHEET]
    for line, values in SAMPLE_COSTS.items():
        for col, value in zip("CDE", values):
            costs[f"{col}{COST_ROWS[line]}"] = value
    for name, value in SAMPLE_BENEFITS.items():
        benefits[f"B{BENEFIT_ROWS[name]}"] = value
    path = folder / SAMPLE_NAME
    wb.save(path)
    return path


if __name__ == "__main__":
    print(f"Saved {add_samples()}")
