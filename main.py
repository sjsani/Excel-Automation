import pandas as pd
import argparse
import yaml
from pathlib import Path


def load_rules(path: str) -> dict:
    with open(path, "r") as f:
        return yaml.safe_load(f)


def load_excel(path: str) -> pd.DataFrame:
    return pd.read_excel(path)


def standardize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = df.columns.str.strip().str.lower().str.replace(" ", "_")
    return df


def enforce_required_columns(df: pd.DataFrame, rules: dict, errors: list):
    required = rules.get("columns", {}).get("required", [])
    for col in required:
        if col not in df.columns:
            errors.append(
                {
                    "row": None,
                    "column": col,
                    "issue": "Missing required column",
                    "value": None,
                }
            )


def drop_columns(df: pd.DataFrame, rules: dict) -> pd.DataFrame:
    drop_cols = rules.get("columns", {}).get("drop", [])
    return df.drop(columns=[c for c in drop_cols if c in df.columns])


def fill_missing_values(df: pd.DataFrame, rules: dict):
    fill_rules = rules.get("fill_missing", {})
    for col, value in fill_rules.items():
        if col in df.columns:
            df[col] = df[col].fillna(value)


def apply_mappings(df: pd.DataFrame, rules: dict):
    mappings = rules.get("mappings", {})
    for col, mapping in mappings.items():
        if col in df.columns:
            # Map input values to standardized ones
            df[col] = df[col].map(lambda x: mapping.get(str(x).strip(), str(x).strip()))
            # Ensure proper capitalization for row-level validation
            df[col] = df[col].astype(str).str.capitalize()


def apply_types(df: pd.DataFrame, rules: dict, errors: list):
    types = rules.get("types", {})

    for col, type_rule in types.items():
        if col not in df.columns:
            continue

        for idx, val in df[col].items():
            try:
                if type_rule == "int":
                    df.at[idx, col] = int(val)
                elif type_rule == "float":
                    df.at[idx, col] = float(val)
                elif isinstance(type_rule, dict) and "date" in type_rule:
                    fmt = type_rule["date"]["format"]
                    df.at[idx, col] = pd.to_datetime(val, format=fmt)
            except Exception:
                errors.append(
                    {
                        "row": idx + 2,
                        "column": col,
                        "issue": f"Type conversion failed ({type_rule})",
                        "value": val,
                    }
                )
                df.at[idx, col] = None


def apply_row_validations(df: pd.DataFrame, rules: dict, errors: list):
    validations = rules.get("row_validations", {})
    for col, checks in validations.items():
        if col not in df.columns:
            continue
        for idx, val in df[col].items():

            if checks.get("required") and pd.isna(val):
                errors.append(
                    {
                        "row": idx + 2,
                        "column": col,
                        "issue": "Value is required",
                        "value": val,
                    }
                )
            if "min" in checks and pd.notna(val):
                if val < checks["min"]:
                    errors.append(
                        {
                            "row": idx + 2,
                            "column": col,
                            "issue": f"Value below minimum ({checks['min']})",
                            "value": val,
                        }
                    )

            if "allowed" in checks and pd.notna(val):
                if val not in checks["allowed"]:
                    errors.append(
                        {
                            "row": idx + 2,
                            "column": col,
                            "issue": "Value not in allowed list",
                            "value": val,
                        }
                    )


def process(df: pd.DataFrame, rules: dict):
    errors = []

    df = standardize_columns(df)
    enforce_required_columns(df, rules, errors)
    df = drop_columns(df, rules)
    fill_missing_values(df, rules)
    apply_mappings(df, rules)
    apply_types(df, rules, errors)
    apply_row_validations(df, rules, errors)

    return df, errors


def auto_format_worksheet(ws):
    """Auto-adjust column widths and add basic formatting"""
    from openpyxl.styles import Font

    # Header styling
    for cell in ws[1]:
        cell.font = Font(bold=True)

    # Auto column width
    for column_cells in ws.columns:
        max_length = 0
        column_letter = column_cells[0].column_letter
        for cell in column_cells:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[column_letter].width = max_length + 3

    ws.freeze_panes = "A2"


def save_outputs(df: pd.DataFrame, errors: list, summary: dict, output_path: str):

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:

        df.to_excel(writer, index=False, sheet_name="Cleaned Data")
        ws_clean = writer.sheets["Cleaned Data"]
        auto_format_worksheet(ws_clean)

        summary_df = pd.DataFrame(
            [{"Metric": k, "Value": v} for k, v in summary.items()]
        )
        summary_df.to_excel(writer, index=False, sheet_name="Summary")
        ws_summary = writer.sheets["Summary"]
        auto_format_worksheet(ws_summary)

        if errors:
            err_df = pd.DataFrame(errors)
            err_df.to_excel(writer, index=False, sheet_name="Errors")
            ws_err = writer.sheets["Errors"]
            auto_format_worksheet(ws_err)


def main():
    parser = argparse.ArgumentParser(description="Excel Automation Engine")
    parser.add_argument("--input", required=True, help="Input Excel file or folder")
    parser.add_argument("--rules", required=True, help="Rules YAML file")
    args = parser.parse_args()

    rules = load_rules(args.rules)
    input_path = Path(args.input)

    excel_files = []
    if input_path.is_file() and input_path.suffix in [".xlsx", ".xls"]:
        excel_files = [input_path]
    elif input_path.is_dir():
        excel_files = list(input_path.glob("*.xlsx"))
        if not excel_files:
            print(f"⚠️ No Excel files found in folder: {input_path}")
            return
    else:
        print("❌ Input path must be a valid Excel file or folder")
        return

    for file_path in excel_files:
        print(f"Processing {file_path.name} ...")
        df = load_excel(file_path)
        cleaned_df, errors = process(df, rules)
        summary = {
            "Total Rows": len(cleaned_df),
            "Error Count": len(errors),
            "Columns": len(cleaned_df.columns),
        }
        output_file = file_path.parent / f"output_{file_path.stem}.xlsx"
        save_outputs(cleaned_df, errors, summary, output_path=output_file)
        print(f"✅ {output_file.name} generated with {len(errors)} errors\n")


if __name__ == "__main__":
    main()
