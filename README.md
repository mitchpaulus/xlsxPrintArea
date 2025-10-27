# `xlsxPrintArea`

`xlsxPrintArea` is a small .NET command-line tool that batch-updates Excel workbooks so their print settings are correct before sharing or printing.
It can:

- Apply a print area to one or more worksheets
- Configure fit-to-width / fit-to-height behavior
- Switch the page orientation to landscape or portrait
- Adjust page margins
- Insert simple footer content (page number, page of total, or file name)

The tool edits the workbooks in place.
Keep a backup if you need to preserve the original layout.

## Prerequisites

- .NET 9.0 SDK or later
- Excel `.xlsx` files to process

## Build

Clone the repository and publish a self-contained binary (replace `win-x64` with another RID if needed):

```bash
dotnet publish -c Release -r win-x64 --self-contained false
```

The published executable is written to `bin/Release/net9.0/win-x64/publish/`.

During development you can run the tool without publishing:

```bash
dotnet run -- --help
```

## Usage

```
Usage: xlsxPrintArea [options] <file1> [file2 ...]
Options:
  -s, --sheet <name>        Apply to a specific sheet (repeatable).
      --all                 Apply to all sheets (default).
  -a, --area <address>      Excel address for the print area (optional).
      --fit-height          Fit to page height (disabled by default).
      --no-fit-width        Disable Fit to width (enabled by default).
      --landscape           Set orientation to landscape.
      --portrait            Set orientation to portrait (default).
  -m, --margins <values>    Set margins as top,right,bottom,left (in inches).
      --footer <kind>       Apply footer content (page-number | page-of-total | filename).
  -h, --help                Show this help message.
```

Arguments after a double dash (`--`) are treated as workbook paths, so you can safely process files whose names start with dashes.
When no specific sheet is provided the configuration is applied to every worksheet.

## Examples

Set a print area on a single worksheet:

```bash
xlsxPrintArea -s "January" -a A1:F50 report.xlsx
```

Force landscape orientation and fit the width on every worksheet across multiple files:

```bash
xlsxPrintArea --landscape --all WorkbookA.xlsx WorkbookB.xlsx
```

Adjust margins and add a "page of total" footer:

```bash
xlsxPrintArea --margins 0.5,0.5,0.75,0.75 --footer page-of-total Budget.xlsx
```

## Notes

- Workbooks are overwritten in place; create backups if you need to keep the originals.
- The progress bar is only shown when more than one file is processed.
- Invalid sheet names, ranges, or margin values stop processing and preserve the remaining files.
