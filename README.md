# Restaurant Management System

A Python command-line ordering demo with several built-in menus. Select a restaurant, add quantities, and calculate an order total. The script writes order records to an Excel workbook using openpyxl.

## Run a demo order

From the repository folder, with Python 3 installed:

```sh
python -m pip install openpyxl
python project.py
```

Enter a **fictional customer name**, a date in `DD.MM.YYYY` format, and a restaurant. Select a menu item and quantity, then enter `0` to finish the order. Answer `n` at the last prompt to stop.

## Where data goes

[project.py](project.py) opens or creates `sales_record.xlsx` in the current working directory and appends rows with customer, date, restaurant, order, and total. To avoid changing the included workbook, run the script from a separate working directory using the full path to `project.py`. Never enter real customer information in a public repository or commit a workbook containing live records.

The closing summary is based on order totals, not expenses or accounting profit. The current summary can count a previous summary row if you close orders multiple times on the same date. This is a learning demo, not a point-of-sale or accounting system.
