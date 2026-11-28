# KFMC Invoice Generator

A small desktop tool that reads the Kingsbury Family Medical Centre billing workbook and writes one PDF invoice per doctor. Doctor names, abbreviations, and which lines appear on each invoice come from the text files in `templates/`.

## Run it

On a Mac, put the workbook in this folder and double-click `Invoice Generator.command`. It installs the Python packages the first time, asks for a billing date, and leaves the PDFs in a folder such as `Jan 31 26 OH`.

From a terminal, in this folder:

```bash
python3 -m pip install --user -r requirements.txt
python3 .source/invoice_generator.py --date 2026-01-31
```

The workbook must be named `Kingsbury Family Medical Centre Master Template.xlsx`, or start with `Kingsbury Family Medical Centre` and end in `.xlsx`. If several files match, the tool stops and lists them. You can also pass `--master "/path/to/the workbook.xlsx"`.

Press Enter at the end of a run to keep the workbook. Type `y` to delete it. The tool will not delete a workbook that sits outside this folder, and it will not delete it when any doctor failed. `--no-prompt` never deletes unless you also pass `--delete-master`.

A synthetic workbook (no patient data) is included:

```bash
python3 examples/build_sample_workbook.py
python3 .source/invoice_generator.py --date 2026-01-31 \
  --master "examples/Kingsbury Family Medical Centre Master Template.xlsx" \
  --no-prompt
```

## What you type for the date

Use `YYYY-MM-DD`, for example `2026-01-31`. That date has to be a date already in the workbook. It is both the invoice date and the end of the billing period.

## When an invoice is created

Periods under the minimum in `templates/clinic.txt` (currently $150) are held. They are added to the next invoice: the date that is already at least $150, or the date that brings the held total up to $150. Each period is billed once. If you ask for a date that belongs to an invoice closing on a later date, the tool tells you which invoice includes it and does not write a second PDF.

## What the Excel file must look like

The tool recognizes three layouts. Sheet names and headers are matched ignoring case and extra spaces. Dates can be real Excel dates, `YYYY-MM-DD` text, or month names such as `31 Jan 2026`. Dollar cells can be numbers or text such as `$1,234.56` or `($50.00)`. A blank date column is skipped. A date that appears twice is an error.

**Owners OH.** A sheet whose name contains `Owners OH`. Each doctor is a block: the doctor's last name in column A (for example `BUCHEL` or `Dr. J. Law`), a row of dates, then rows labelled along these lines:

| Column A | Column B | Values under each date |
| --- | --- | --- |
| Mid month | MB Health | dollars |
|  | WCB | dollars |
| Month end | MB Health | dollars |
|  | WCB | dollars |
|  | Private billings | dollars |
|  | Total earnings | dollars |
|  | Flat overhead | dollars |
|  | OH minus private | dollars |

`OH minus private` is the amount due. Doctors who use this sheet do not need a sheet of their own. The template file is still named with the last name, such as `templates/BUCHEL.txt`.

**Salter / Collister.** A sheet named for the doctor (`SALTER`, `COLLISTER`) with a header row containing Date, MB Health, and ICS. WCB, Private, Age, and Disease clusters are read when those columns exist. Overhead is calculated from the percents written in the doctor's template (25%, 15%, and 75% in the current files) unless the sheet already has those dollar columns.

**Classic.** A sheet named for the doctor (`SAWA`, `RAMNAUTH`) with a header row containing Date and MB Health. The usual columns are WCB, TOTAL, `x 20%` (or `x 25%`), Private, `x 80%` (or `x 75%`), and Amount due. `x 20%` is the overhead fee in dollars, not the number 0.20.

Formulas only count if Excel has saved the calculated value. If a formula cell is empty, the tool says which cell and, where it can, calculates the amount from the other columns and the rate in the template.

## Templates

`templates/BUCHEL.txt` (and the other doctor files) looks like this:

```
[Doctor]
name = Dr. T. Buchel
abb = TB

[Fields]
mid_month_mb = MB Health (Mid month)
flat_overhead = Flat Overhead
oh_minus_private = Private Billings Collected by KFMC
total_overhead = Amount Due
```

`name` is printed as "Bill to". `abb` is used in the file name (`TB Jan 31 26.pdf`) and the invoice number (`TB-20260131`). The lines under `[Fields]` are the lines on that doctor's invoice, in that order. A percent in a label, such as `(25%)`, is the rate used when the workbook does not already contain that amount.

`templates/clinic.txt` holds the address, phone, and fax, the $150 minimum, and optional payment terms and tax registration. Leave those last two blank and the invoice shows "Not specified". `templates/header.png` is the letterhead.

## Output

Invoices are written to a folder named like `Jan 31 26 OH` in the current directory (or `--output-dir`). File names stay in the form `TB Jan 31 26.pdf`. Running the same date again replaces that PDF and says so. Amounts are rounded half-up to the cent. Credits are shown in parentheses. If the workbook total does not match the lines, the workbook total is billed and an adjustment line is printed, with a warning on screen.

If a doctor fails, the others are still written. The exit code is 2, and the details are appended to `invoice_errors.log`.

## Tests

```bash
python3 -m unittest discover -s tests -v
```
