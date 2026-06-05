from openpyxl import load_workbook
from openpyxl.styles import PatternFill


def count_missing(sheet):
    missing = 0

    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                missing += 1

    return missing


def highlight_missing(sheet):
    yellow_fill = PatternFill(
        fill_type="solid",
        fgColor="FFFF00"
    )

    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                cell.fill = yellow_fill


def remove_duplicate_rows(sheet):
    seen = set()
    rows_to_delete = []

    for row_num in range(2, sheet.max_row + 1):
        values = []

        for cell in sheet[row_num]:
            values.append(cell.value)

        row_tuple = tuple(values)

        if row_tuple in seen:
            rows_to_delete.append(row_num)
        else:
            seen.add(row_tuple)

    for row_num in reversed(rows_to_delete):
        sheet.delete_rows(row_num)

    return len(rows_to_delete)


def auto_width(sheet):
    for column in sheet.columns:
        max_length = 0

        for cell in column:
            if cell.value:
                length = len(str(cell.value))

                if length > max_length:
                    max_length = length

        sheet.column_dimensions[
            column[0].column_letter
        ].width = max_length + 2


def create_summary_sheet(
    workbook,
    rows_before,
    rows_after,
    duplicates_removed,
    missing_values
):
    if "Summary" in workbook.sheetnames:
        del workbook["Summary"]

    summary = workbook.create_sheet("Summary")

    summary["A1"] = "Excel Cleaning Report"

    summary["A3"] = "Rows Before"
    summary["B3"] = rows_before

    summary["A4"] = "Rows After"
    summary["B4"] = rows_after

    summary["A5"] = "Duplicates Removed"
    summary["B5"] = duplicates_removed

    summary["A6"] = "Missing Values Found"
    summary["B6"] = missing_values

    auto_width(summary)


def main():
    file_name = input("Enter Excel file name (.xlsx): ")

    try:
        workbook = load_workbook(file_name)

    except FileNotFoundError:
        print("File not found.")
        return

    except PermissionError:
        print("Close the Excel file and try again.")
        return

    except Exception as e:
        print(f"Error: {e}")
        return

    sheet = workbook.active

    rows_before = sheet.max_row

    missing_values = count_missing(sheet)

    duplicates_removed = remove_duplicate_rows(sheet)

    highlight_missing(sheet)

    auto_width(sheet)

    rows_after = sheet.max_row

    create_summary_sheet(
        workbook,
        rows_before,
        rows_after,
        duplicates_removed,
        missing_values
    )

    output_file = "cleaned_" + file_name

    workbook.save(output_file)

    print("\nDone!")
    print("Saved as:", output_file)


if __name__ == "__main__":
    main()
