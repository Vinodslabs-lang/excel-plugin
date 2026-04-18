# XLAM Build Notes

This repository includes the source assets needed for the Excel automation layer, but `.xlam` files must be built on a Windows machine with Microsoft Excel installed.

1. Create a new macro-enabled workbook in Excel.
2. Import [`addin/vba/BulkSmsHelpers.bas`](../addin/vba/BulkSmsHelpers.bas).
3. Add any additional workbook glue code required by your deployment standards.
4. Save the workbook as `BulkSms.xlam`.
5. Place the compiled file in `dist/BulkSms.xlam` before building the installer.

The task pane UI is delivered separately through [`addin/manifest.xml`](../addin/manifest.xml).
