using System.CommandLine;
using System.Diagnostics;
using OfficeForge;
using OfficeForge.Cli;
using OfficeForge.Export;
using OfficeForge.Models;
using OfficeForge.Templates;

return await CliCommands.Build().InvokeAsync(args);

internal static class CliCommands
{
    internal static RootCommand Build()
    {
        var root = new RootCommand("Create, edit and convert Word/Excel/PowerPoint documents without Microsoft Office.");
        var verboseOption = new Option<bool>("--verbose", "Emit structured diagnostic information to stderr");
        root.AddGlobalOption(verboseOption);

        var fileArg = new Argument<string>("file", "Path to the document");
        var cellArg = new Argument<string>("cell", "Cell reference in A1 notation");
        var sheetOption = new Option<string?>("--sheet", "Worksheet name (defaults to the first sheet)");

        var readCell = new Command("read-cell", "Read a single cell from an .xlsx workbook");
        readCell.AddArgument(fileArg);
        readCell.AddArgument(cellArg);
        readCell.AddOption(sheetOption);
        readCell.SetHandler((string filePath, string cell, string? sheetName, bool verbose) =>
        {
            ValidatePath(filePath);
            var file = new FileInfo(filePath);
            var stopwatch = Stopwatch.StartNew();
            var resolvedSheetName = sheetName ?? "<first>";
            try
            {
                var workbook = OfficeDocument.OpenWorkbook(file.FullName);
                var sheet = ResolveSheet(workbook, sheetName);
                resolvedSheetName = sheet.Name;
                Console.WriteLine(sheet[cell].ToString());
            }
            finally
            {
                Log(verbose, "read-cell", ("file", file.FullName), ("sheet", resolvedSheetName),
                    ("cell", cell), ("elapsed_ms", stopwatch.ElapsedMilliseconds));
            }
        }, fileArg, cellArg, sheetOption, verboseOption);
        root.AddCommand(readCell);

        var listSheets = new Command("list-sheets", "List worksheets and their used ranges in an .xlsx workbook");
        listSheets.AddArgument(fileArg);
        listSheets.SetHandler((string filePath, bool verbose) =>
        {
            ValidatePath(filePath);
            var file = new FileInfo(filePath);
            var stopwatch = Stopwatch.StartNew();
            try
            {
                var workbook = OfficeDocument.OpenWorkbook(file.FullName);
                foreach (var sheet in workbook.Sheets)
                {
                    var usedRange = sheet.Cells.Count == 0
                        ? "(empty)"
                        : $"A1:{new CellRef(sheet.RowCount, sheet.ColumnCount).ToA1()}";
                    Console.WriteLine($"{sheet.Name}\t{usedRange}");
                }
            }
            finally
            {
                Log(verbose, "list-sheets", ("file", file.FullName),
                    ("elapsed_ms", stopwatch.ElapsedMilliseconds));
            }
        }, fileArg, verboseOption);
        root.AddCommand(listSheets);

        var valueArg = new Argument<string>("value", "Value to write");
        var writeCell = new Command("write-cell", "Write a single cell in an .xlsx workbook");
        writeCell.AddArgument(fileArg);
        writeCell.AddArgument(cellArg);
        writeCell.AddArgument(valueArg);
        writeCell.AddOption(sheetOption);
        writeCell.SetHandler((string filePath, string cell, string value, string? sheetName, bool verbose) =>
        {
            ValidatePath(filePath);
            var file = new FileInfo(filePath);
            var stopwatch = Stopwatch.StartNew();
            var resolvedSheetName = sheetName ?? "<first>";
            try
            {
                var workbook = file.Exists ? OfficeDocument.OpenWorkbook(file.FullName) : new WorkbookModel();
                var sheet = workbook.Sheets.Count == 0
                    ? workbook.AddSheet(sheetName ?? "Sheet1")
                    : ResolveSheet(workbook, sheetName);
                resolvedSheetName = sheet.Name;
                sheet[cell] = CellValueParser.Parse(value);
                OfficeDocument.SaveWorkbook(workbook, file.FullName);
            }
            finally
            {
                Log(verbose, "write-cell", ("file", file.FullName), ("sheet", resolvedSheetName),
                    ("cell", cell), ("value", value), ("elapsed_ms", stopwatch.ElapsedMilliseconds));
            }
        }, fileArg, cellArg, valueArg, sheetOption, verboseOption);
        root.AddCommand(writeCell);

        var formatOption = new Option<ExportFormat>("--format", () => ExportFormat.Text, "Output format");
        var outputOption = new Option<string?>("--output", "Output file (stdout when omitted)");
        var convert = new Command("convert", "Convert a document to text, markdown or json");
        convert.AddArgument(fileArg);
        convert.AddOption(formatOption);
        convert.AddOption(outputOption);
        convert.SetHandler((string filePath, ExportFormat format, string? outputPath, bool verbose) =>
        {
            ValidatePath(filePath);
            var file = new FileInfo(filePath);
            if (outputPath != null)
            {
                ValidatePath(outputPath);
            }
            var stopwatch = Stopwatch.StartNew();
            try
            {
                var result = OfficeDocument.Export(file.FullName, format);
                if (outputPath == null) Console.Write(result);
                else File.WriteAllText(outputPath, result);
            }
            finally
            {
                Log(verbose, "convert", ("file", file.FullName), ("format", format),
                    ("output", outputPath ?? "stdout"), ("elapsed_ms", stopwatch.ElapsedMilliseconds));
            }
        }, fileArg, formatOption, outputOption, verboseOption);
        root.AddCommand(convert);

        var extractText = new Command("extract-text", "Extract plain text from a document");
        extractText.AddArgument(fileArg);
        extractText.SetHandler((string filePath, bool verbose) =>
        {
            ValidatePath(filePath);
            var file = new FileInfo(filePath);
            var stopwatch = Stopwatch.StartNew();
            try
            {
                Console.Write(OfficeDocument.Export(file.FullName, ExportFormat.Text));
            }
            finally
            {
                Log(verbose, "extract-text", ("file", file.FullName),
                    ("format", ExportFormat.Text), ("output", "stdout"),
                    ("elapsed_ms", stopwatch.ElapsedMilliseconds));
            }
        }, fileArg, verboseOption);
        root.AddCommand(extractText);

        var templateOutputArg = new Argument<string>("output", "Path for the filled copy");
        var setOption = new Option<string[]>("--set", "Placeholder values as key=value") { AllowMultipleArgumentsPerToken = true };
        var fillTemplate = new Command("fill-template", "Fill {{placeholders}} in a .docx or .xlsx template");
        fillTemplate.AddArgument(fileArg);
        fillTemplate.AddArgument(templateOutputArg);
        fillTemplate.AddOption(setOption);
        fillTemplate.SetHandler((string templatePath, string outputPath, string[] pairs, bool verbose) =>
        {
            ValidatePath(templatePath);
            ValidatePath(outputPath);
            var stopwatch = Stopwatch.StartNew();
            try
            {
                var filler = new TemplateFiller(TemplateFiller.ParsePairs(pairs));
                switch (OfficeDocument.DetectKind(templatePath))
                {
                    case DocumentKind.Workbook:
                        var workbook = OfficeDocument.OpenWorkbook(templatePath);
                        filler.Fill(workbook);
                        OfficeDocument.SaveWorkbook(workbook, outputPath);
                        break;
                    case DocumentKind.Document:
                        var document = OfficeDocument.OpenDocument(templatePath);
                        filler.Fill(document);
                        OfficeDocument.SaveDocument(document, outputPath);
                        break;
                    default:
                        throw new NotSupportedException("Template filling supports .docx and .xlsx files.");
                }
            }
            finally
            {
                Log(verbose, "fill-template", ("file", templatePath), ("output", outputPath),
                    ("set_count", pairs.Length), ("elapsed_ms", stopwatch.ElapsedMilliseconds));
            }
        }, fileArg, templateOutputArg, setOption, verboseOption);
        root.AddCommand(fillTemplate);

        return root;
    }

    static SheetModel ResolveSheet(WorkbookModel workbook, string? name)
    {
        if (name is null)
            return workbook.Sheets.FirstOrDefault() ?? throw new InvalidOperationException("Workbook has no sheets.");
        return workbook.FindSheet(name) ?? throw new InvalidOperationException($"Sheet '{name}' not found.");
    }


    static void Log(bool verbose, string evt, params (string key, object? value)[] fields)
    {
        if (!verbose) return;

        Console.Error.Write("officeforge ");
        Console.Error.Write(evt);
        foreach (var (key, value) in fields)
        {
            Console.Error.Write(' ');
            Console.Error.Write(key);
            Console.Error.Write('=');
            Console.Error.Write(value);
        }
        Console.Error.WriteLine();
    }

    static void ValidatePath(string path)
    {
        if (path.IndexOfAny(Path.GetInvalidPathChars()) >= 0)
        {
            throw new ArgumentException("The path contains invalid characters.", nameof(path));
        }
    }
}
