# Excel Cleaner Tool

A Python automation tool built with OpenPyXL that cleans Excel workbooks by removing duplicate rows, highlighting missing values, adjusting column widths, and generating a summary report.

## Features

* Remove duplicate rows
* Highlight missing or empty cells
* Automatically adjust column widths
* Generate a summary sheet with cleaning statistics
* Save the cleaned workbook as a new file

## Technologies Used

* Python
* OpenPyXL

## Installation

Install the required package:

```bash
pip install openpyxl
```

## Usage

Run the program:


python main.py
```
When prompted, enter the name of an Excel workbook with the .xlsx extension.

Enter the Excel file name when prompted:

Enter Excel file name: customers.xlsx
```

The program will generate:

```text
cleaned_customers.xlsx


## Example

### Input Workbook

| Name | Email                                   | Phone      |
| ---- | --------------------------------------- | ---------- |
| John | [john@gmail.com](mail to:john@gmail.com) |            |
| John | [john@gmail.com](mail to:john@gmail.com) |            |
| Mary |                                         | 9876543210 |

### Output Workbook

* Duplicate rows removed
* Empty cells highlighted in yellow
* Column widths adjusted automatically
* Summary sheet generated

## Summary Sheet Example

| Metric               | Value |
| -------------------- | ----- |
| Rows Before          | 100   |
| Rows After           | 92    |
| Duplicates Removed   | 8     |
| Missing Values Found | 15    |

## Project Structured


excel-cleaner-tool/
│
├── main.py
├── README.md



## Future Improvements

* Process all worksheets automatically
* Add command-line argument support using argparse
* Export reports as PDF
* Allow custom duplicate detection rules
* Improve workbook formatting
