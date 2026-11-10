# Xp.DvtReportWorkbookToolkit

A VB.NET toolkit for automating Excel workbook operations used in Design Verification Testing (DVT) report generation.

## Features

- Create new DVT report workbooks.
- Merge worksheets from multiple Excel workbooks.
- Sort worksheets according to the predefined DVT test sequence.
- Merge and sort workbooks in a single operation.
- Add Cover Page and Summary Page worksheets from the embedded DVT report template.
- Merge Cover Page, Summary Page, and report worksheets.
- Export the embedded DVT report template.

## Requirements

- Windows
- .NET Framework 4.8
- Microsoft Excel desktop application
- Microsoft Office Excel Interop

## Projects

| Project | Description |
|---|---|
| `Xp.DvtReportWorkbookToolkit` | VB.NET class library containing the Excel workbook operations and embedded template. |
| `Xp.DvtReportWorkbookToolkit.Tests` | Console application for manually testing toolkit operations. |

## Usage

Add a reference to `Xp.DvtReportWorkbookToolkit` in your .NET Framework 4.8 application.

The embedded DVT report template can be exported using:

```vb
ExcelTemplate.ExportTemplate(destinationPath)
```

Other workbook operations are exposed through their respective classes in the toolkit.

## Package Information

- **Package:** `Xp.DvtReportWorkbookToolkit`
- **Version:** `0.0.1`
- **Author:** Abdul Wafiy Bin Abdul Rahim
- **Company:** XP Power
- **Target Framework:** .NET Framework 4.8

## Notes

- Excel Interop operations must run on an STA thread.
- Microsoft Excel must be installed on the machine executing workbook operations.
- The toolkit is intended for Windows desktop environments.