# Student Record Management System

A desktop Student Record Management System built with Python, Tkinter, and OpenPyXL. Student information is stored in an Excel workbook named `Student.xlsx`.

## Features

- Add, update, delete, and search student records
- Automatic record ID generation starting from 1001
- Separate `Student_INFO` and `RECORD_INFO` worksheets
- Duplicate roll-number prevention
- Input validation for required fields, email, and phone number
- Search across all student fields
- Export records to CSV
- Create timestamped Excel backups
- Excel formatting, filters, and frozen headers
- Graphical interface built with Tkinter

## Requirements

- Python 3.10 or newer
- OpenPyXL

## Important

Keep `main.py` in this project folder. The original uploaded file was named `openpyxl.py`; that filename can shadow the actual OpenPyXL package when Python imports it. This project uses `main.py` to avoid that conflict.

The uploaded `SCP.xls` file contains a single tab-separated text row rather than a valid Excel workbook, so it is not imported into the student database.
