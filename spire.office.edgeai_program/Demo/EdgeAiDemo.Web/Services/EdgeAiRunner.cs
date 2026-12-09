using System.Diagnostics;
using System.Text;
using System.Text.Json;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Doc;
using Spire.Office.EdgeAI.Pdf;
using Spire.Office.EdgeAI.Presentation;
using Spire.Office.EdgeAI.Xls;
using DocDocument = Spire.Doc.Document;
using DocFileFormat = Spire.Doc.FileFormat;
using PdfDocument = Spire.Pdf.PdfDocument;
using PptFileFormat = Spire.Presentation.FileFormat;
using PptPresentation = Spire.Presentation.Presentation;
using XlsExcelVersion = Spire.Xls.ExcelVersion;
using XlsWorkbook = Spire.Xls.Workbook;

namespace EdgeAiDemo.Web.Services;

/// <summary>
/// Every EdgeAI call goes through this class. Upgrading the EdgeAI package only means
/// touching the enums and option types used here; the rest of the app is unaffected.
/// </summary>
public sealed class EdgeAiRunner
{
    private readonly ILogger<EdgeAiRunner> _log;
    private readonly SemaphoreSlim _gate = new(1, 1);
    private static readonly JsonSerializerOptions JsonOpts = new() { PropertyNameCaseInsensitive = true };

    public EdgeAiRunner(ILogger<EdgeAiRunner> log) => _log = log;

    public async Task RunAsync(Job job)
    {
        var sw = Stopwatch.StartNew();
        lock (job.Sync) { job.State = JobState.Running; job.Message = "Processing… the first call starts the local inference server and takes 30–120 s"; }

        await _gate.WaitAsync();
        try
        {
            var outcome = await DispatchAsync(job);
            sw.Stop();
            lock (job.Sync)
            {
                job.ElapsedMs = sw.ElapsedMilliseconds;
                job.Usage = FormatUsage(outcome.Result);
                job.Extra = outcome.Extra ?? "";
                if (outcome.Result != null)
                {
                    foreach (var w in outcome.Result.Warnings)
                        job.Warnings.Add($"{w.Code}: {w.Message}");
                }

                if (outcome.TextLines.Count > 0)
                {
                    var body = BuildTextReport(job, outcome.TextLines);
                    var txtPath = Path.Combine(job.OutputDir, $"{Path.GetFileNameWithoutExtension(job.OriginalName)}_{ActionLabel(job.Action)}.txt");
                    File.WriteAllText(txtPath, body, new UTF8Encoding(true));
                    job.OutputPath = txtPath;
                    job.FileName = Path.GetFileName(txtPath);
                    job.Preview = string.Join(Environment.NewLine, outcome.TextLines);
                }
                else
                {
                    job.OutputPath = outcome.OutputPath;
                    job.FileName = Path.GetFileName(outcome.OutputPath!);
                    if (outcome.PreviewLines.Count > 0)
                        job.Preview = string.Join(Environment.NewLine, outcome.PreviewLines);
                }

                job.State = JobState.Done;
                job.Message = "Done";
            }
        }
        catch (Exception ex)
        {
            sw.Stop();
            _log.LogError(ex, "job {Id} failed", job.Id);
            lock (job.Sync)
            {
                job.ElapsedMs = sw.ElapsedMilliseconds;
                job.State = JobState.Failed;
                job.Message = "Failed";
                job.Error = ex.ToString();
            }
        }
        finally
        {
            _gate.Release();
        }
    }

    private sealed class Outcome
    {
        public string? OutputPath;
        public AiResult? Result;
        public string? Extra;
        public List<string> TextLines = new();
        // Shown in the result dialog without producing a .txt file (e.g. the recognised table
        // preview while the processed workbook itself is the download).
        public List<string> PreviewLines = new();
    }

    private async Task<Outcome> DispatchAsync(Job job)
    {
        var ext = Path.GetExtension(job.OriginalName).ToLowerInvariant();
        var stem = Path.GetFileNameWithoutExtension(job.OriginalName);
        var label = ActionLabel(job.Action);
        // Extract and compliance only produce a text report; everything else writes the
        // processed file in its original format.
        var outExt = job.Action is "extract" or "compliance"
            ? ".txt"
            : ext;
        var outPath = Path.Combine(job.OutputDir, $"{stem}_{label}{outExt}");

        return job.Product switch
        {
            "doc" => await RunDocAsync(job, outPath),
            "pdf" => await RunPdfAsync(job, outPath),
            "xls" => await RunXlsAsync(job, outPath),
            "ppt" => await RunPptAsync(job, outPath),
            _ => throw new InvalidOperationException($"Unknown product: {job.Product}")
        };
    }

    // ---------------- Spire.Doc ----------------

    private async Task<Outcome> RunDocAsync(Job job, string outPath)
    {
        var doc = new DocDocument();
        doc.LoadFromFile(job.InputPath);

        switch (job.Action)
        {
            case "translate":
            {
                var result = await doc.TranslateAsync(ParseLanguage(job.Language));
                doc.SaveToFile(outPath, DocFileFormat.Docx2016);
                return new Outcome { OutputPath = outPath, Result = result };
            }
            case "desensitize":
            {
                var result = await doc.DesensitizeAsync(new DesensitizeOptions
                {
                    Target = DesensitizeTarget.InPlace,
                    RulesOnly = job.RulesOnly
                });
                doc.SaveToFile(outPath, DocFileFormat.Docx2016);
                return new Outcome { OutputPath = outPath, Result = result };
            }
            case "extract":
            {
                var result = await doc.ExtractFieldsAsync(BuildSpec(job.QuestionsJson));
                // Spire.Doc reports extraction results in Fields, not Findings
                var lines = result.Fields
                    .Select(f => $"{f.Key} = {f.Value}" + (f.State.ToString() == "Supported" ? "" : $"    [state={f.State}]"))
                    .ToList();
                return new Outcome { Result = result, TextLines = lines };
            }
            case "compliance":
            {
                var rulesPath = WriteRulesFile(job);
                var result = await doc.ReviewComplianceAsync(new ComplianceOptions
                {
                    RulesPath = rulesPath,
                    IncludeConforming = true
                });
                var lines = result.Findings.Select(f => $"{f.Key} = {f.Value}").ToList();
                return new Outcome { Result = result, TextLines = lines };
            }
            default:
                throw new InvalidOperationException($"Unsupported action for Spire.Doc: {job.Action}");
        }
    }

    // ---------------- Spire.PDF ----------------

    private async Task<Outcome> RunPdfAsync(Job job, string outPath)
    {
        var pdf = new PdfDocument();
        pdf.LoadFromFile(job.InputPath);

        switch (job.Action)
        {
            case "translate":
            {
                var result = await pdf.TranslateAsync(ParseLanguage(job.Language));
                pdf.SaveToFile(outPath);
                return new Outcome { OutputPath = outPath, Result = result, Extra = "PDF translation is bilingual: the original text stays and the translation is drawn beneath it" };
            }
            case "desensitize":
            {
                var result = await pdf.DesensitizeAsync(new DesensitizeOptions
                {
                    Target = DesensitizeTarget.InPlace,
                    RulesOnly = job.RulesOnly
                });
                pdf.SaveToFile(outPath);
                return new Outcome { OutputPath = outPath, Result = result };
            }
            case "extract":
            {
                var result = await pdf.ExtractFieldsAsync(BuildSpec(job.QuestionsJson));
                var lines = result.Findings.Select(f => $"{f.Key} = {f.Value}").ToList();
                return new Outcome { Result = result, TextLines = lines };
            }
            case "compliance":
            {
                var rulesPath = WriteRulesFile(job);
                var result = await pdf.ReviewComplianceAsync(new ComplianceOptions
                {
                    RulesPath = rulesPath,
                    IncludeConforming = true
                });
                var lines = result.Findings.Select(f => $"{f.Key} = {f.Value}").ToList();
                return new Outcome { Result = result, TextLines = lines };
            }
            default:
                throw new InvalidOperationException($"Unsupported action for Spire.PDF: {job.Action}");
        }
    }

    // ---------------- Spire.XLS ----------------

    private async Task<Outcome> RunXlsAsync(Job job, string outPath)
    {
        var workbook = new XlsWorkbook();
        workbook.LoadFromFile(job.InputPath);
        RemoveEvaluationSheets(workbook);

        switch (job.Action)
        {
            case "translate":
            {
                var result = await workbook.TranslateAsync(ParseLanguage(job.Language));
                workbook.SaveToFile(outPath, XlsExcelVersion.Version2016);
                return new Outcome { OutputPath = outPath, Result = result };
            }
            case "desensitize":
            {
                // XLS defaults to Target.Copy which adds a "_redacted" sheet; the demo edits the original table in place
                var result = await workbook.DesensitizeAsync(new DesensitizeOptions
                {
                    Target = DesensitizeTarget.InPlace,
                    RulesOnly = job.RulesOnly
                });
                workbook.SaveToFile(outPath, XlsExcelVersion.Version2016);
                return new Outcome { OutputPath = outPath, Result = result };
            }
            case "clean":
            {
                var mode = string.Equals(job.Mode, "Deep", StringComparison.OrdinalIgnoreCase) ? AiCleanMode.Deep : AiCleanMode.Fast;
                var result = await workbook.CleanAsync(new AiCleanOptions
                {
                    Mode = mode,
                    OutputPath = outPath
                });
                return new Outcome
                {
                    OutputPath = result.OutputPath ?? outPath,
                    Extra = $"Corrected {result.Counters.CorrectionsApplied} cells; {result.Counters.FallbackColumns} columns fell back to raw values"
                };
            }
            case "extract":
            {
                var result = await workbook.ExtractFieldsAsync(BuildSpec(job.QuestionsJson));
                var lines = result.Findings.Select(f => $"{f.Key} = {f.Value}").ToList();
                return new Outcome { Result = result, TextLines = lines };
            }
            case "ocrfill":
            {
                // 11.10.8: OCR a picture of a table and write the cells into a new worksheet,
                // so whatever the sample workbook already contains is left untouched.
                if (string.IsNullOrWhiteSpace(job.ImagePath) || !File.Exists(job.ImagePath))
                    throw new InvalidOperationException("This action needs the bundled table image Data\\sample.png, and it is missing.");

                var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (var i = 0; i < workbook.Worksheets.Count; i++)
                    taken.Add(workbook.Worksheets[i].Name);
                // The recognised table goes into a brand-new worksheet. "addSheet 2", "addSheet 3"…
                // only if the uploaded workbook already has a sheet with that name.
                var sheetName = "addSheet";
                for (var n = 2; taken.Contains(sheetName); n++)
                    sheetName = $"addSheet {n}";
                var sheet = workbook.Worksheets.Add(sheetName);

                // LastRow / LastColumn report the sheet limit (1048576 / 16384) on an empty sheet,
                // so the block follows the sheet: nothing to count by hand.
                var block = sheet.Range[1, 1, sheet.LastRow, sheet.LastColumn];
                var targets = new[]
                {
                    new XlsOcrTarget(new PageImage(job.ImagePath, 0), block)
                };
                AiResult result;
                try
                {
                    // Recognition runs in the separate Spire.Office.EdgeAI.OcrHost.exe; the
                    // EdgeAI package does not ship it yet, so turn the raw path dump into a hint.
                    result = await workbook.OcrFillAsync(targets, new OcrFillOptions
                    {
                        OverwriteExistingCells = false
                    });
                }
                catch (Exception ex) when (ex.Message.Contains("OcrHost", StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        ex.Message + Environment.NewLine + Environment.NewLine +
                        "OCR fill needs Spire.Office.EdgeAI.OcrHost.exe, which is not part of the " +
                        "spire.office.aiedge package. Drop it next to EdgeAiDemo.Web.dll, or set " +
                        "EdgeAi:OcrHostPath (and EdgeAi:OcrModelDir) in appsettings.json.", ex);
                }

                workbook.SaveToFile(outPath, XlsExcelVersion.Version2016);

                // Show the filled block so the result dialog proves what came out of the photo.
                var preview = new List<string>();
                for (var r = 1; r <= 20 && preview.Count < 10; r++)
                {
                    var row = new List<string>();
                    for (var c = 1; c <= 10; c++)
                        row.Add(sheet.GetText(r, c) ?? "");
                    if (row.TrueForAll(string.IsNullOrWhiteSpace))
                        continue;
                    while (row.Count > 0 && string.IsNullOrWhiteSpace(row[^1]))
                        row.RemoveAt(row.Count - 1);
                    preview.Add(string.Join(" | ", row));
                }

                return new Outcome
                {
                    OutputPath = outPath,
                    Result = result,
                    PreviewLines = preview,
                    Extra = $"The table was recognised from the image and written to the new sheet '{sheet.Name}' starting at A1. The original sheets are unchanged."
                };
            }
            default:
                throw new InvalidOperationException($"Unsupported action for Spire.XLS: {job.Action}");
        }
    }

    // ---------------- Spire.Presentation ----------------

    private async Task<Outcome> RunPptAsync(Job job, string outPath)
    {
        var ppt = new PptPresentation();
        ppt.LoadFromFile(job.InputPath);
        RemoveEvaluationShapes(ppt);

        switch (job.Action)
        {
            case "translate":
            {
                var result = await ppt.TranslateAsync(ParseLanguage(job.Language), new PptTranslateOptions { AutoFitText = true });
                ppt.SaveToFile(outPath, PptFileFormat.Pptx2016);
                return new Outcome { OutputPath = outPath, Result = result.Result, Extra = PptExtra(result.Diagnostics) };
            }
            case "notes":
            {
                var result = await ppt.GenerateNotesAsync(new PptNotesOptions
                {
                    Apply = true,
                    // Chinese counts fewer characters than English for the same amount of text,
                    // so the upper bound is raised to keep the built-in deck inside the target.
                    NoteTargetMinimum = 40,
                    NoteTargetMaximum = 300
                });
                ppt.SaveToFile(outPath, PptFileFormat.Pptx2016);
                return new Outcome { OutputPath = outPath, Result = result.Result, Extra = PptExtra(result.Diagnostics) };
            }
            case "desensitize":
            {
                var result = await ppt.DesensitizeAsync(new PptDesensitizeOptions
                {
                    Apply = true,
                    RulesOnly = job.RulesOnly
                });
                ppt.SaveToFile(outPath, PptFileFormat.Pptx2016);
                return new Outcome { OutputPath = outPath, Result = result.Result, Extra = PptExtra(result.Diagnostics) };
            }
            case "expand":
            case "condense":
            {
                var shape = FirstTextShape(ppt) ?? throw new InvalidOperationException("No body paragraph was found in this presentation.");
                var source = (shape.TextFrame?.Text ?? "").Trim();
                if (source.Length < 12)
                    throw new InvalidOperationException($"The longest body paragraph is only {source.Length} characters; try a deck with more text.");

                var options = new PptRewriteOptions { Strength = ParseStrength(job.Strength) };
                var result = job.Action == "expand"
                    ? await ppt.ExpandAsync(new[] { shape }, options)
                    : await ppt.CondenseAsync(new[] { shape }, options);
                ppt.SaveToFile(outPath, PptFileFormat.Pptx2016);
                var after = (shape.TextFrame?.Text ?? "").Trim();
                return new Outcome
                {
                    OutputPath = outPath,
                    Result = result.Result,
                    Extra = $"Rewritten: {source.Length} → {after.Length} characters. " + PptExtra(result.Diagnostics)
                };
            }
            case "extract":
            {
                // PPT extraction runs per shape and reports to Result.Findings; questions should use MultiValued
                var result = await ppt.ExtractFieldsAsync(BuildSpec(job.QuestionsJson));
                var lines = result.Result.Findings.Select(f => $"{f.Key} = {f.Value}").ToList();
                return new Outcome { Result = result.Result, TextLines = lines, Extra = PptExtra(result.Diagnostics) };
            }
            default:
                throw new InvalidOperationException($"Unsupported action for Spire.Presentation: {job.Action}");
        }
    }

    // ---------------- helpers ----------------

    private static TranslateLanguage ParseLanguage(string? name)
        => Enum.TryParse<TranslateLanguage>(name, ignoreCase: true, out var lang) ? lang : TranslateLanguage.English;

    private static PptRewriteStrength ParseStrength(string? name)
        => Enum.TryParse<PptRewriteStrength>(name, ignoreCase: true, out var s) ? s : PptRewriteStrength.Standard;

    private sealed class QuestionDto
    {
        public string key { get; set; } = "";
        public string text { get; set; } = "";
        public bool multi { get; set; }
    }

    private static InspectionSpec BuildSpec(string json)
    {
        List<QuestionDto> items;
        try { items = JsonSerializer.Deserialize<List<QuestionDto>>(string.IsNullOrWhiteSpace(json) ? "[]" : json, JsonOpts) ?? new(); }
        catch (JsonException ex) { throw new InvalidOperationException("The extraction questions are not valid JSON: " + ex.Message); }

        var questions = items
            .Where(i => !string.IsNullOrWhiteSpace(i.key) && !string.IsNullOrWhiteSpace(i.text))
            .Select(i => new InspectionQuestion(i.key.Trim(), i.text.Trim(), MultiValued: i.multi))
            .ToArray();

        if (questions.Length == 0)
            throw new InvalidOperationException("Provide at least one question with both a key and a text.");

        return InspectionSpec.From(questions);
    }

    private static string WriteRulesFile(Job job)
    {
        var json = string.IsNullOrWhiteSpace(job.RulesJson)
            ? "{ \"rules\": [ { \"key\": \"confidential\", \"text\": \"Does the document contain a confidentiality clause?\", \"conforming\": [\"Yes\"] } ] }"
            : job.RulesJson;

        try { using var _ = JsonDocument.Parse(json); }
        catch (JsonException ex) { throw new InvalidOperationException("The compliance rules are not valid JSON: " + ex.Message); }

        var path = Path.Combine(job.OutputDir, "rules.json");
        File.WriteAllText(path, json, new UTF8Encoding(false));
        return path;
    }

    private static string BuildTextReport(Job job, List<string> lines)
    {
        var sb = new StringBuilder();
        sb.AppendLine("Spire.Office.EdgeAI 11.11.0 sample output");
        sb.AppendLine($"Product: {ProductName(job.Product)}");
        sb.AppendLine($"Action: {ActionLabel(job.Action)}");
        sb.AppendLine($"Input: {job.OriginalName}");
        sb.AppendLine($"Time: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
        sb.AppendLine($"Elapsed: {job.ElapsedMs / 1000.0:F1} s");
        // Token usage stays in the .txt report only; the result dialog does not show it.
        sb.AppendLine($"Usage: {job.Usage}");
        sb.AppendLine(new string('-', 60));
        foreach (var line in lines)
            sb.AppendLine(line);
        return sb.ToString();
    }

    private static string FormatUsage(AiResult? result)
        => result?.Usage is { } u
            ? $"prompt={u.PromptTokens}, completion={u.CompletionTokens}, shards={u.Shards}, retries={u.Retries}"
            : "(this action does not report token usage)";

    private static string PptExtra(PptDiagnostics d)
        => $"Diagnostics: {d.RewriteParagraphs} rewrites, {d.LengthOutliersDropped} translation outliers dropped, {d.ExtractUnanswered} extraction misses";

    private static string ProductName(string product) => product switch
    {
        "doc" => "Spire.Doc",
        "pdf" => "Spire.PDF",
        "xls" => "Spire.XLS",
        "ppt" => "Spire.Presentation",
        _ => product
    };

    public static string ActionLabel(string action) => action switch
    {
        "translate" => "translated",
        "desensitize" => "redacted",
        "extract" => "extracted",
        "compliance" => "compliance",
        "clean" => "cleaned",
        "ocrfill" => "ocrfilled",
        "notes" => "notes",
        "expand" => "expanded",
        "condense" => "condensed",
        _ => action
    };

    /// <summary>Picks the text-heavy body shape: expand/condense act on it so titles and page numbers are skipped.</summary>
    private static Spire.Presentation.IAutoShape? FirstTextShape(PptPresentation ppt)
    {
        Spire.Presentation.IAutoShape? best = null;
        var bestLength = 0;
        for (var i = 0; i < ppt.Slides.Count; i++)
        {
            var shapes = ppt.Slides[i].Shapes;
            for (var j = 0; j < shapes.Count; j++)
            {
                if (shapes[j] is not Spire.Presentation.IAutoShape auto)
                    continue;
                var text = auto.TextFrame?.Text;
                if (string.IsNullOrWhiteSpace(text))
                    continue;
                // page numbers, bare digits and symbols do not count as body text
                if (text.Trim().Length < 12 && !text.Any(char.IsLetter))
                    continue;
                if (text.Length > bestLength)
                {
                    bestLength = text.Length;
                    best = auto;
                }
            }
        }
        return best;
    }

    /// <summary>Drops the "Evaluation Warning" worksheet that the evaluation build attaches to Excel files.</summary>
    private static void RemoveEvaluationSheets(XlsWorkbook workbook)
    {
        if (workbook.Worksheets.Count <= 1)
            return;
        for (var i = workbook.Worksheets.Count - 1; i >= 0; i--)
        {
            if (workbook.Worksheets[i].Name.Contains("Evaluation Warning"))
                workbook.Worksheets.RemoveAt(i);
        }
    }

    /// <summary>Drops the "Evaluation Warning" shapes the evaluation build adds to every slide.</summary>
    private static void RemoveEvaluationShapes(PptPresentation ppt)
    {
        for (var i = 0; i < ppt.Slides.Count; i++)
        {
            var shapes = ppt.Slides[i].Shapes;
            for (var j = shapes.Count - 1; j >= 0; j--)
            {
                if (shapes[j] is Spire.Presentation.IAutoShape shape
                    && (shape.TextFrame?.Text ?? "").Contains("Evaluation Warning"))
                {
                    shapes.RemoveAt(j);
                }
            }
        }
    }
}
