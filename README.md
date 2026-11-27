# Technician Payroll Management

An Excel and VBA application that turns technician timesheet CSVs into weekly payroll reports. Managers can review hours and gross pay, export a combined PDF, and create separate PDF and Excel reports for each technician.

[Download the workbook and sample data](./Payroll%20Management%20System.zip?raw=true)

## Run the demo

1. Extract the download and keep `Payroll Management.xlsm` beside the `timesheets` folder.
2. Open the workbook in desktop Excel for Windows. The **Run Payroll** sheet opens with the first example week already calculated.
3. Choose one or two complete Monday–Sunday weeks and select **Run payroll**. The default source is the bundled `timesheets` folder.
4. Review **Final Summary** for hours by technician and day, or **Weekly Payroll** for totals and rates.
5. Select **Export manager PDF** for the combined report. Enter a technician ID such as `T0002` and select **Export technician PDF + Excel** for that technician, or leave the ID blank for everyone. Excel creates an `exports` folder next to the workbook.

## Sample data and source

The bundle includes 52 weeks, 320 fictional technicians and 150,438 time entries. The dates, rates and holiday calendar are for demonstration. For the first week, the expected result is 2,787 entries, 290 technicians, 11,185 hours and EGP 1,787,109.00 in gross pay.

The CSV header is `entry_id,technician_id,work_date,location,hours,pay_type`. Dates use `YYYY-MM-DD`, and hours use decimal notation. Each CSV supplies its pay type as `ST`, `OT` or `DT`. The **Rates** sheet supplies the matching technician's hourly rates. The importer skips identical repeated entries and reports conflicting records that have the same entry ID.

The workbook contains the macros it runs. [PayrollEngine.bas](./PayrollEngine.bas) is the VBA source for reviewing the importer, payroll calculations and exports.
