
import pandas as pd
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Border,
    Side,
    Alignment
)
from openpyxl.utils import get_column_letter


# ==========================================
# FUNCTION 1: FORMAT CLEANED CUSTOMER FILE
# ==========================================

def format_excel_file(file_path):

    # 1. Open the Excel workbook
    workbook = load_workbook(file_path)

    # 2. Select the active worksheet
    sheet = workbook.active

    # Freeze the header row
    sheet.freeze_panes = "A2"

    # Enable filters for all columns
    sheet.auto_filter.ref = sheet.dimensions

    # 3. Create header styling
    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    header_font = Font(
        bold=True,
        color="FFFFFF",
        size=11
    )

    # 4. Create border styling
    thin_border = Border(
        left=Side(style="thin", color="D9E2F3"),
        right=Side(style="thin", color="D9E2F3"),
        top=Side(style="thin", color="D9E2F3"),
        bottom=Side(style="thin", color="D9E2F3")
    )

    # 5. Format every cell
    for row in sheet.iter_rows():

        for cell in row:

            cell.border = thin_border

            if cell.row == 1:

                cell.fill = header_fill
                cell.font = header_font

                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

            else:

                # Alternate row colours
                if cell.row % 2 == 0:

                    cell.fill = PatternFill(
                        fill_type="solid",
                        fgColor="DDEBF7"
                    )

                else:

                    cell.fill = PatternFill(
                        fill_type="solid",
                        fgColor="FFFFFF"
                    )

                cell.alignment = Alignment(
                    vertical="center"
                )

    # 6. Adjust column widths
    for column_cells in sheet.columns:

        max_length = 0

        column_letter = get_column_letter(
            column_cells[0].column
        )

        for cell in column_cells:

            if cell.value is not None:

                max_length = max(
                    max_length,
                    len(str(cell.value))
                )

        sheet.column_dimensions[column_letter].width = (
            max_length + 4
        )

    # 7. Save the formatted workbook
    workbook.save(file_path)


# ==========================================
# FUNCTION 2: FORMAT CUSTOMER SUMMARY REPORT
# ==========================================

def format_report_file(file_path):

    # 1. Open the report workbook
    workbook = load_workbook(file_path)

    sheet = workbook.active

    # Freeze title and column headers
    sheet.freeze_panes = "A3"

    # Enable filters for report columns
    sheet.auto_filter.ref = "A2:B8"

    # 2. Insert a new row for the report title
    sheet.insert_rows(1)

    # Merge title cells
    sheet.merge_cells("A1:B1")

    # Add report title
    title_cell = sheet["A1"]

    title_cell.value = "CUSTOMER CLEANING SUMMARY"

    title_cell.font = Font(
        bold=True,
        color="FFFFFF",
        size=14
    )

    title_cell.fill = PatternFill(
        fill_type="solid",
        fgColor="17365D"
    )

    title_cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    sheet.row_dimensions[1].height = 30

    # 3. Format column headers
    for cell in sheet[2]:

        cell.font = Font(
            bold=True,
            color="FFFFFF",
            size=11
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="4472C4"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # 4. Create border styling
    thin_border = Border(
        left=Side(style="thin", color="D9E2F3"),
        right=Side(style="thin", color="D9E2F3"),
        top=Side(style="thin", color="D9E2F3"),
        bottom=Side(style="thin", color="D9E2F3")
    )

    # 5. Format report data rows
    for row in sheet.iter_rows(min_row=3):

        # Get the metric name from column A
        metric_name = sheet.cell(
            row=row[0].row,
            column=1
        ).value

        for cell in row:

            cell.border = thin_border

            cell.alignment = Alignment(
                vertical="center"
            )

            # Highlight Cleaned Records
            if metric_name == "Cleaned Records":

                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="C6E0B4"
                )

                cell.font = Font(
                    bold=True,
                    color="375623"
                )

            # Alternate colours for other rows
            elif cell.row % 2 == 1:

                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="DDEBF7"
                )

            else:

                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="FFFFFF"
                )


    # 6. Adjust column widths
    sheet.column_dimensions["A"].width = 32
    sheet.column_dimensions["B"].width = 20

    # 7. Save formatted report
    workbook.save(file_path)


# ==========================================
# MAIN PROGRAM
# ==========================================

# 1. Ask for the input file
file_path = input("Enter the file path: ").strip().strip('"')

# 2. Create a Path object
input_file = Path(file_path)

# 3. Validate the file
if not input_file.is_file():

    print("\nERROR: File not found.")
    print("Please check the file path and try again.")

elif input_file.suffix.lower() not in [".csv", ".xlsx"]:

    print("\nERROR: Unsupported file format.")
    print("Supported formats: CSV and XLSX.")

else:

    try:

        # 4. Read CSV or Excel file
        if input_file.suffix.lower() == ".csv":

            df = pd.read_csv(input_file)

        else:

            df = pd.read_excel(input_file)

        print("\nORIGINAL DATA:")
        print(df.head())

        # 5. Validate required columns
        required_columns = ["email", "city"]

        missing_columns = [
            column for column in required_columns
            if column not in df.columns
        ]

        if missing_columns:

            print("\nERROR: Required columns are missing:")
            print(missing_columns)

        elif df.empty:

            print("\nERROR: The input file contains no records.")

        else:

            # 6. Count original records
            original_records = len(df)

            # 7. Standardise email values
            df["email"] = (
                df["email"]
                .astype("string")
                .str.strip()
                .str.lower()
            )

            # 8. Identify duplicate non-empty emails
            duplicate_mask = (
                df["email"].notna()
                & df["email"].duplicated()
            )

            duplicate_count = duplicate_mask.sum()

            # 9. Remove duplicate emails
            cleaned_df = df.loc[~duplicate_mask].copy()

            # 10. Standardise city names
            cleaned_df["city"] = (
                cleaned_df["city"]
                .astype("string")
                .str.strip()
                .str.title()
            )

            # 11. Calculate missing values
            missing_emails = cleaned_df["email"].isna().sum()

            missing_cities = cleaned_df["city"].isna().sum()

            cleaned_records = len(cleaned_df)

            # 12. Create output folder
            output_folder = Path("output")

            output_folder.mkdir(exist_ok=True)

            # 13. Generate unique filenames
            file_name = input_file.stem

            cleaned_file = (
                output_folder / f"{file_name}_cleaned.xlsx"
            )

            report_file = (
                output_folder / f"{file_name}_report.xlsx"
            )

            # 14. Export cleaned customer data
            cleaned_df.to_excel(
                cleaned_file,
                index=False
            )

            # 15. Format cleaned Excel file
            format_excel_file(cleaned_file)

            # Get current report generation date
            report_date = datetime.now().strftime("%d %B %Y")

            # Create summary report
            report_df = pd.DataFrame({

    "Metric": [
        "Report Generated",
        "Original Records",
        "Duplicate Emails Removed",
        "Cleaned Records",
        "Missing Email Values",
        "Missing City Values"
    ],

    "Results": [
        report_date,
        original_records,
        duplicate_count,
        cleaned_records,
        missing_emails,
        missing_cities
    ]
})

            # 17. Export summary report
            report_df.to_excel(
                report_file,
                index=False
            )

            # 18. Format summary report
            format_report_file(report_file)

            # 19. Display results
            print("\nCUSTOMER CLEANING COMPLETED")
            print("---------------------------")

            print(report_df.to_string(index=False))

            print("\nOUTPUT FILES CREATED:")

            print(cleaned_file)
            print(report_file)

    except PermissionError:

        print("\nERROR: Unable to access or save a file.")
        print("Close any open output Excel files and try again.")

    except Exception as error:

        print("\nERROR: Something went wrong.")
        print("Details:", error)
