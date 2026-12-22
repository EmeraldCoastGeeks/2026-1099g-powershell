# 2026 Form 1099-G CSV exporter

PowerShell script for exporting the six fields below from 2026 IRS Form 1099-G Copy B PDFs.

| CSV column | Form field |
| --- | --- |
| Customer_ID | Account number |
| Amount | Box 10 dollar amount |
| SSN | Recipient TIN as shown |
| Name | Recipient name |
| Address | Recipient street address and apartment number |
| CityStateZip | Recipient city, state or province, and postal code |

Use PowerShell 7.4 or later. Keep the included lib folder beside Export-1099G.ps1.

Set the Directory and OutputDirectory defaults at the top of Export-1099G.ps1.
OutputDirectory defaults to the input folder. You can set it to another path,
such as 'C:\Tax Exports'.

~~~powershell
param(
    [Parameter(Position = 0)][string] $Directory = 'C:\Tax Forms',
    [string] $OutputDirectory = $Directory
)
~~~

Run the script with the configured folders.

~~~powershell
pwsh -File .\Export-1099G.ps1
~~~

You can override both folders for one run.

~~~powershell
pwsh -File .\Export-1099G.ps1 -Directory "C:\Tax Forms" -OutputDirectory "C:\Tax Exports"
~~~

The script reads PDFs directly in the input folder. It exports one row per completed 2026 Copy B page and saves 2026-1099g.csv in the output folder. The output folder is created when needed. A successful export replaces an existing CSV.

Address components are joined with a space. CityStateZip uses the format City, State ZIP. Blank fields stay empty. TINs and account numbers are exported as text with the original masking and leading zeros.

The reader supports interactive form fields and flattened PDFs using the IRS December 2026 Copy B layout with selectable text. Image-only scans require OCR.

The script has been verified against fillable and flattened examples, including a ten-page PDF with one form per page.

PDF reading uses the included PdfPig 0.1.16 libraries. Their license and attribution text are in PdfPig-LICENSE.txt.