# extensions.libreoffice.org listing

- **Title:** Combine & Unpivot for Calc
- **Short description:** Combine many sheets or files into one sheet, matching columns by heading, or turn a wide table into a long one. Your existing sheets are not changed.
- **Tags:** Calc, Extensions, Python
- **Homepage:** https://c-millionaire.github.io/
- **Release:** 1.0.0, MIT, all operating systems (pure Python), minimum LibreOffice 26.8 (the only version tested)

## Description
Three tools for Calc, under Tools > Add-Ons > Combine & Unpivot:

- **Combine sheets:** put the rows from many sheets into one new sheet. Columns are matched by heading, even when they are in a different order, and a Source column shows where each row came from.
- **Combine files:** the same for several .ods, .xlsx, .xls or .csv files at once.
- **Unpivot table:** turn a wide table (one column per month or year) into a long one, ready for pivot tables and charts.

Good to know:

- Results always go to a new sheet. Your existing sheets and files are not changed, and one Undo removes the result.
- Formulas are copied as their results. Dates and number formats are kept; colours, borders and merged cells are not.
- The result is a copy. It does not update when the original sheets change, so run it again if they do.
- In CSV files, a column becomes numbers only when every value is a plain number such as 12 or 12.5. Codes such as 00123, dates and decimal commas stay as text.
- The menus and dialogs are in English.
- Works offline. Nothing is sent anywhere.

Made with AI assistance and tested in LibreOffice 26.8 on Linux. Other versions and systems have not been tested. Free, MIT licence. Published by Plain Sheets.

## Release notes
First release. Tested in LibreOffice 26.8 on Linux only.
