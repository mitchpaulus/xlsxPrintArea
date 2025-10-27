using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq;
using System.Text;
using OfficeOpenXml;

ExcelPackage.License.SetNonCommercialOrganization("xlsxPrintArea CLI");

ProgressDisplay? progressTracker = null;
bool cursorHidden = false;

try
{
    var parseResult = CliOptions.TryParse(args, out var options, out var errorMessage);
    if (!parseResult)
    {
        if (!string.IsNullOrWhiteSpace(errorMessage))
        {
            Console.Error.WriteLine(errorMessage);
        }

        CliOptions.PrintUsage();
        return string.IsNullOrWhiteSpace(errorMessage) ? 0 : 1;
    }

    if (options is null)
    {
        Console.Error.WriteLine("Unexpected error parsing arguments.");
        return 1;
    }

    var totalFiles = options.FilePaths.Count;
    progressTracker = new ProgressDisplay(totalFiles > 1, totalFiles);
    if (progressTracker?.IsEnabled == true)
    {
        Console.Error.Write("\u001b[?25l");
        cursorHidden = true;
    }

    int Fail(string message)
    {
        progressTracker?.ClearForError();
        Console.Error.WriteLine(message);
        return 1;
    }

    for (var fileIndex = 0; fileIndex < totalFiles; fileIndex++)
    {
        var filePath = options.FilePaths[fileIndex];
        var fileInfo = new FileInfo(filePath);
        if (!fileInfo.Exists)
        {
            return Fail($"File not found: {fileInfo.FullName}");
        }

        using var package = new ExcelPackage(fileInfo);

        IEnumerable<ExcelWorksheet> targetSheets;
        if (options.ApplyToAllSheets)
        {
            targetSheets = package.Workbook.Worksheets.Cast<ExcelWorksheet>();
        }
        else
        {
            var selected = new List<ExcelWorksheet>();
            foreach (var sheetName in options.SheetNames)
            {
                var sheet = package.Workbook.Worksheets
                    .FirstOrDefault(ws => string.Equals(ws.Name, sheetName, StringComparison.OrdinalIgnoreCase));

                if (sheet is null)
                {
                    return Fail($"Sheet not found: {sheetName} in {fileInfo.FullName}");
                }

                selected.Add(sheet);
            }

            targetSheets = selected;
        }

        foreach (var sheet in targetSheets)
        {
            if (!string.IsNullOrWhiteSpace(options.PrintArea))
            {
                ExcelRange range;
                try
                {
                    range = sheet.Cells[options.PrintArea];
                }
                catch (Exception)
                {
                    return Fail($"Invalid print area '{options.PrintArea}' for sheet '{sheet.Name}' in {fileInfo.FullName}.");
                }

                sheet.PrinterSettings.PrintArea = range;
            }

            sheet.PrinterSettings.FitToPage = true;
            sheet.PrinterSettings.FitToWidth = options.FitToWidth ? 1 : 0;
            sheet.PrinterSettings.FitToHeight = options.FitToHeight ? 1 : 0;
            sheet.PrinterSettings.Orientation = options.Landscape
                ? OfficeOpenXml.eOrientation.Landscape
                : OfficeOpenXml.eOrientation.Portrait;

            if (options.Margins is PageMargins margins)
            {
                sheet.PrinterSettings.TopMargin = margins.Top;
                sheet.PrinterSettings.RightMargin = margins.Right;
                sheet.PrinterSettings.BottomMargin = margins.Bottom;
                sheet.PrinterSettings.LeftMargin = margins.Left;
            }

            if (options.Footer is FooterContent footer)
            {
                sheet.HeaderFooter.OddFooter.CenteredText = footer.Text;
                sheet.HeaderFooter.EvenFooter.CenteredText = footer.Text;
                sheet.HeaderFooter.FirstFooter.CenteredText = footer.Text;
            }
        }

        package.Save();

        progressTracker?.Update(fileIndex + 1, filePath, fileIndex == totalFiles - 1);
    }

    return 0;
}
catch (Exception ex)
{
    progressTracker?.ClearForError();
    Console.Error.WriteLine($"Error: {ex.Message}");
    return 1;
}
finally
{
    if (cursorHidden)
    {
        Console.Error.Write("\u001b[?25h");
    }
}

internal sealed class CliOptions
{
    private CliOptions(List<string> filePaths, string? printArea)
    {
        FilePaths = filePaths;
        PrintArea = printArea;
    }

    public IReadOnlyList<string> FilePaths { get; }
    public string? PrintArea { get; }
    public List<string> SheetNames { get; } = new();
    public bool ApplyToAllSheets => SheetNames.Count == 0;
    public bool FitToWidth { get; set; } = true;
    public bool FitToHeight { get; set; }
    public bool Landscape { get; set; }
    public PageMargins? Margins { get; set; }
    public FooterContent? Footer { get; set; }

    public static bool TryParse(string[] args, [NotNullWhen(true)] out CliOptions? options, out string? error)
    {
        options = null;
        error = null;

        string? area = null;
        var sheetNames = new List<string>();
        var fitToWidth = true;
        var fitToHeight = false;
        var landscape = false;
        PageMargins? margins = null;
        FooterContent? footer = null;
        var filePaths = new List<string>();

        var index = 0;
        for (; index < args.Length; index++)
        {
            var arg = args[index];

            if (string.Equals(arg, "--", StringComparison.Ordinal))
            {
                index++;
                break;
            }

            if (!arg.StartsWith("-", StringComparison.Ordinal) || arg.Length == 1)
            {
                break;
            }

            switch (arg)
            {
                case "--area":
                case "-a":
                    if (!TryReadNext(args, ref index, out area, out error))
                    {
                        return false;
                    }
                    break;

                case "--sheet":
                case "-s":
                    if (!TryReadNext(args, ref index, out var sheetName, out error))
                    {
                        return false;
                    }

                    if (!string.IsNullOrWhiteSpace(sheetName))
                    {
                        sheetNames.Add(sheetName);
                    }
                    break;

                case "--all":
                    sheetNames.Clear();
                    break;

                case "--fit-height":
                    fitToHeight = true;
                    break;

                case "--no-fit-width":
                    fitToWidth = false;
                    break;

                case "--landscape":
                    landscape = true;
                    break;

                case "--portrait":
                    landscape = false;
                    break;

                case "--margins":
                case "-m":
                    if (!TryReadNext(args, ref index, out var marginValue, out error))
                    {
                        return false;
                    }

                    if (!TryParseMargins(marginValue, out var parsedMargins, out error))
                    {
                        return false;
                    }

                    margins = parsedMargins;
                    break;

                case "--footer":
                    if (!TryReadNext(args, ref index, out var footerValue, out error))
                    {
                        return false;
                    }

                    if (!TryParseFooter(footerValue, out var parsedFooter, out error))
                    {
                        return false;
                    }

                    footer = parsedFooter;
                    break;

                case "--help":
                case "-h":
                    return false;

                default:
                    error = $"Unknown option: {arg}";
                    return false;
            }
        }

        for (; index < args.Length; index++)
        {
            var path = args[index];
            if (path == "--")
            {
                continue;
            }

            if (path.StartsWith("-", StringComparison.Ordinal) && path.Length > 1)
            {
                error = $"Options must appear before file paths. Unexpected option '{path}'.";
                return false;
            }

            filePaths.Add(path);
        }

        if (filePaths.Count == 0)
        {
            error = "Specify at least one workbook path.";
            return false;
        }

        options = new CliOptions(filePaths, area)
        {
            FitToWidth = fitToWidth,
            FitToHeight = fitToHeight,
            Landscape = landscape,
            Margins = margins,
            Footer = footer
        };

        foreach (var sheetName in sheetNames)
        {
            options.SheetNames.Add(sheetName);
        }

        return true;
    }

    public static void PrintUsage()
    {
        Console.WriteLine(@"Usage: xlsxPrintArea [options] <file1> [file2 ...]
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
  -h, --help                Show this help message.");
    }

    private static bool TryParseMargins(string value, out PageMargins margins, out string? error)
    {
        var parts = value.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length != 4)
        {
            error = "Margins must include exactly four values: top,right,bottom,left.";
            margins = default;
            return false;
        }

        if (!TryParseDouble(parts[0], out var top, out error) ||
            !TryParseDouble(parts[1], out var right, out error) ||
            !TryParseDouble(parts[2], out var bottom, out error) ||
            !TryParseDouble(parts[3], out var left, out error))
        {
            margins = default;
            return false;
        }

        margins = new PageMargins(top, right, bottom, left);
        error = null;
        return true;
    }

    private static bool TryParseFooter(string value, out FooterContent footer, out string? error)
    {
        var normalized = value.Trim().ToLowerInvariant();
        footer = default;

        switch (normalized)
        {
            case "page-number":
                footer = new FooterContent("&P");
                error = null;
                return true;
            case "page-of-total":
                footer = new FooterContent("&P of &N");
                error = null;
                return true;
            case "filename":
                footer = new FooterContent("&F");
                error = null;
                return true;
            default:
                error = "Invalid footer kind. Use page-number, page-of-total, or filename.";
                return false;
        }
    }

    private static bool TryParseDouble(string value, out double result, out string? error)
    {
        if (!double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out result))
        {
            error = $"Could not parse margin value '{value}'. Use invariant culture format (e.g. 0.5).";
            return false;
        }

        if (result < 0)
        {
            error = "Margin values cannot be negative.";
            return false;
        }

        error = null;
        return true;
    }

    private static bool TryReadNext(string[] args, ref int index, [NotNullWhen(true)] out string? value, out string? error)
    {
        index++;
        if (index >= args.Length)
        {
            error = $"Missing value for {args[index - 1]}";
            value = null;
            return false;
        }

        value = args[index];
        error = null;
        return true;
    }
}

internal readonly record struct PageMargins(double Top, double Right, double Bottom, double Left);
internal readonly record struct FooterContent(string Text);

internal sealed class ProgressDisplay
{
    private const int BarWidth = 10;
    private static readonly char FilledGlyph = '█';
    private static readonly char EmptyGlyph = '░';

    private readonly bool _enabled;
    private readonly int _total;
    private bool _hasActiveLine;

    public bool IsEnabled => _enabled;

    public ProgressDisplay(bool enabled, int total)
    {
        _enabled = enabled && total > 1;
        _total = total;
    }

    public void Update(int completed, string filePath, bool isFinal)
    {
        if (!_enabled)
        {
            return;
        }

        _ = filePath;

        var filled = completed >= _total
            ? BarWidth
            : (int)Math.Floor((double)completed / _total * BarWidth);
        filled = Math.Clamp(filled, 0, BarWidth);
        var empty = BarWidth - filled;

        var barBuilder = new StringBuilder(BarWidth);
        if (filled > 0)
        {
            barBuilder.Append(FilledGlyph, filled);
        }
        if (empty > 0)
        {
            barBuilder.Append(EmptyGlyph, empty);
        }

        var progressLine = $"║{barBuilder}║";
        Console.Error.Write($"\u001b[2K\r{progressLine}");

        if (isFinal)
        {
            Console.Error.Write("\u001b[2K\r");
            _hasActiveLine = false;
        }
        else
        {
            _hasActiveLine = true;
        }
    }

    public void ClearForError()
    {
        if (!_enabled)
        {
            return;
        }

        if (_hasActiveLine)
        {
            Console.Error.Write("\u001b[2K\r");
            _hasActiveLine = false;
        }
    }
}
