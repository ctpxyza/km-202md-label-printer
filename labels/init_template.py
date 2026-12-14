#!/usr/bin/env python3
"""Create label.xlsx and label.csv templates."""

from generate_label import create_template_csv, create_template_xlsx
from pathlib import Path

base = Path(__file__).resolve().parent
create_template_xlsx(base / "label.xlsx")
create_template_csv(base / "label.csv")
print("Templates ready.")
