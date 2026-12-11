using System.CommandLine;
using Xunit;
using OfficeForge.Models;

[assembly: CollectionBehavior(DisableTestParallelization = true)]

namespace OfficeForge.Cli.Tests;

internal sealed record CliResult(int ExitCode, string StdOut, string StdErr);

/// <summary>
/// Runs the real command tree in-process. Console output is redirected for the duration of each call; the
/// assembly disables test parallelisation because <see cref="Console"/> is process-wide.
/// </summary>
internal static class CliTestHarness
{
    internal static async Task<CliResult> RunAsync(params string[] args)
    {
        var stdout = new StringWriter();
        var stderr = new StringWriter();
        var originalOut = Console.Out;
        var originalErr = Console.Error;
        Console.SetOut(stdout);
        Console.SetError(stderr);
        try
        {
            var exitCode = await CliCommands.Build().InvokeAsync(args);
            return new CliResult(exitCode, stdout.ToString(), stderr.ToString());
        }
        finally
        {
            Console.SetOut(originalOut);
            Console.SetError(originalErr);
        }
    }

    internal static void SaveWorkbook(string path, Action<WorkbookModel> build)
    {
        var workbook = new WorkbookModel();
        build(workbook);
        OfficeDocument.SaveWorkbook(workbook, path);
    }

    internal static void SaveDocument(string path, params string[] paragraphs)
    {
        var document = new DocumentModel();
        foreach (var paragraph in paragraphs)
        {
            document.AddParagraph(paragraph);
        }
        OfficeDocument.SaveDocument(document, path);
    }
}

/// <summary>Creates a unique temporary directory and deletes it on <see cref="Dispose"/>.</summary>
internal sealed class TempDirectory : IDisposable
{
    public TempDirectory()
    {
        Root = Path.Combine(Path.GetTempPath(), "officeforge-cli-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Root);
    }

    public string Root { get; }

    public string File(string name) => Path.Combine(Root, name);

    public void Dispose()
    {
        if (Directory.Exists(Root))
        {
            Directory.Delete(Root, recursive: true);
        }
    }
}
