"""
Script to clear validation results (Status and Remark columns F & G) from all language sheets
"""
import openpyxl
import os

def clear_validation_columns(excel_file):
    """Clear columns F (Status) and G (Remark) from all language sheets"""

    if not os.path.exists(excel_file):
        print(f"ERROR: File not found: {excel_file}")
        return

    print("=" * 80)
    print("CLEARING VALIDATION RESULTS FROM EXCEL FILE")
    print("=" * 80)
    print(f"\nFile: {excel_file}")

    try:
        # Load Excel workbook
        print("\nLoading Excel workbook...")
        wb = openpyxl.load_workbook(excel_file)
        print(f"Loaded successfully! Found {len(wb.sheetnames)} sheets.")

        # Process each sheet (skip MasterSheet)
        cleared_sheets = 0
        total_rows_cleared = 0

        for sheet_name in wb.sheetnames:
            if sheet_name == 'MasterSheet':
                print(f"\n[SKIP] {sheet_name} - MasterSheet not processed")
                continue

            ws = wb[sheet_name]
            max_row = ws.max_row

            print(f"\n[PROCESSING] {sheet_name}")
            print(f"  Rows to process: {max_row}")

            # Clear columns F (6) and G (7) for all rows (including header)
            rows_cleared = 0
            for row in range(1, max_row + 1):
                # Get current values
                status_val = ws.cell(row, 6).value
                remark_val = ws.cell(row, 7).value

                # Clear the cells
                ws.cell(row, 6).value = None
                ws.cell(row, 7).value = None

                if status_val or remark_val:
                    rows_cleared += 1

            print(f"  Cleared {rows_cleared} rows with data")
            cleared_sheets += 1
            total_rows_cleared += rows_cleared

        # Save the workbook
        print("\n" + "=" * 80)
        print("SAVING CHANGES...")
        print("=" * 80)
        wb.save(excel_file)
        print("Excel file saved successfully!")

        # Summary
        print("\n" + "=" * 80)
        print("SUMMARY")
        print("=" * 80)
        print(f"Sheets processed: {cleared_sheets}")
        print(f"Total rows cleared: {total_rows_cleared}")
        print(f"Columns cleared: F (Status(NG/OK)) and G (Remark)")
        print("\nAll validation results have been cleared!")
        print("=" * 80)

    except PermissionError:
        print("\n" + "!" * 80)
        print("ERROR: Excel file is OPEN!")
        print("!" * 80)
        print("\nPlease CLOSE the Excel file and run this script again.")

    except Exception as e:
        print(f"\nERROR: {str(e)}")


if __name__ == "__main__":
    # Default Excel file name
    excel_file = "Tractor_Display_TestData_02112025.xlsx"

    print("\nClearing validation results from:")
    print(f"  {excel_file}")
    print("")

    clear_validation_columns(excel_file)
