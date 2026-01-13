# Demo
https://github.com/user-attachments/assets/5ba60de7-401d-47fa-a0e2-2c251ae370d1

# 🧩 Excel Automation Engine

#### The Excel Automation Engine is a portfolio-ready Python tool for automating Excel data cleaning, validation, and reporting. It is config-driven, meaning no code changes are needed to adapt to different client datasets.

## 🚀 Features

🔹 Config-driven: Define columns, mappings, types, and validations via YAML — no code changes required

🔹 Row-level validation: Catch invalid data like negative amounts or unexpected statuses

🔹 Summary sheet: Quickly see total rows, errors, and columns

🔹 Batch/folder processing: Process multiple Excel files in one go

🔹 Error reporting: Detailed errors sheet for auditing

🔹 Excel-friendly formatting: Auto-width columns, bold headers, frozen top row



## 📂 Folder Structure
Excel-Automation-Engine/
├─ main.py             
├─ rules.yaml          
├─ batch_test_files/   
      ├─ sales_file_1.xlsx
      ├─ sales_file_2.xlsx
      ├─ sales_file_3.xlsx
      ├─ output/             
├─ README.md
└─ LICENSE

## ⚡ Quick Start
1️⃣ Install dependencies
pip install pandas openpyxl pyyaml tqdm

2️⃣ Run on a single file
python main.py --input batch_test_files/sales_file_1.xlsx --rules rules.yaml

3️⃣ Run on a folder (batch mode)
python main.py --input batch_test_files/ --rules rules.yaml


✅ Output: output_<filename>.xlsx containing Cleaned Data, Errors, and Summary sheets



## 📊 Sample Output
Sheet	Description
Cleaned Data	All rows, cleaned and formatted
Errors	Row-level issues with details (row, column, issue, value)
Summary	Total rows, error count, number of columns



## 💡Highlights

Fully configurable automation engine

Handles large-scale Excel files

Generates audit-friendly outputs

Demonstrates professional Python scripting

Shows data quality control and reporting skills
