using System.Text;
using System.Text.Json;
using EdgeAiDemo.Web;
using EdgeAiDemo.Web.Services;
using Microsoft.AspNetCore.Http.Features;

var builder = WebApplication.CreateBuilder(args);

// No appsettings.json: the demo always listens on 5080 and logs that address. Set the SiteUrl
// environment variable to move it. This key is used instead of the built-in "Urls"/
// ASPNETCORE_URLS because the EdgeAI client hands the environment and working directory down to
// Spire.Office.EdgeAI.Server.exe, and a leaked "Urls" makes that server bind this site's port
// instead of its own 8090.
var siteUrl = builder.Configuration["SiteUrl"] is { Length: > 0 } configuredSite
    ? configuredSite
    : "http://0.0.0.0:5080";
builder.WebHost.UseUrls(siteUrl.Split(';', StringSplitOptions.RemoveEmptyEntries));

// Keep the console as quiet as the old appsettings.json did.
builder.Logging.AddFilter("Microsoft.AspNetCore", LogLevel.Warning);

builder.Services.Configure<FormOptions>(o =>
{
    o.MultipartBodyLengthLimit = 100L * 1024 * 1024;
    o.ValueLengthLimit = int.MaxValue;
});

builder.Services.AddSingleton<JobStore>();
builder.Services.AddSingleton<LicenseStore>();
builder.Services.AddSingleton<EdgeAiRunner>();

var app = builder.Build();

BootstrapOfficeSettings(app.Configuration, app.Environment.ContentRootPath, app.Logger);

app.UseDefaultFiles();
app.UseStaticFiles();

// ---- license ----------------------------------------------------------------

app.MapGet("/api/license", (LicenseStore licenses) => Results.Ok(new
{
    licensed = licenses.Snapshot()
}));

app.MapPost("/api/license", async (HttpRequest request, LicenseStore licenses, ILogger<Program> log) =>
{
    JsonElement body;
    try
    {
        body = await JsonSerializer.DeserializeAsync<JsonElement>(request.Body, cancellationToken: request.HttpContext.RequestAborted);
    }
    catch (JsonException)
    {
        return Results.BadRequest(new { ok = false, message = "Request body must be JSON." });
    }

    var product = body.TryGetProperty("product", out var p) ? p.GetString() : null;
    var key = body.TryGetProperty("key", out var k) ? k.GetString() : null;

    var (ok, message) = licenses.Apply(product ?? "", key ?? "");
    // Only the product names and the outcome are logged, never the key itself.
    log.LogInformation("license update for {Product}: {Result}", product, ok ? "accepted" : "rejected");

    return ok
        ? Results.Ok(new { ok, message, licensed = licenses.Snapshot() })
        : Results.BadRequest(new { ok, message, licensed = licenses.Snapshot() });
});

// ---- jobs -------------------------------------------------------------------

// The built-in sample each product runs on, so a visitor can open it and see what is processed.
app.MapGet("/api/sample/{product}", (string product, IWebHostEnvironment env) =>
{
    var path = SampleFilePath(product.Trim().ToLowerInvariant(), env.ContentRootPath);
    return path is null
        ? Results.NotFound(new { error = "The built-in sample is missing from the Data folder." })
        : Results.File(path, ContentTypeOf(path), Path.GetFileName(path));
});

app.MapPost("/api/run", async (HttpRequest request, JobStore store, EdgeAiRunner runner, IWebHostEnvironment env) =>
{
    if (!request.HasFormContentType)
        return Results.BadRequest(new { error = "Please submit the form as multipart/form-data." });

    var form = await request.ReadFormAsync();

    var product = (form["product"].ToString() ?? "").Trim().ToLowerInvariant();
    var action = (form["action"].ToString() ?? "").Trim().ToLowerInvariant();

    if (!Products.Contains(product))
        return Results.BadRequest(new { error = $"Unknown product \"{product}\"." });

    if (!IsActionAllowed(product, action))
        return Results.BadRequest(new { error = $"{product} does not support the action \"{action}\"." });

    // No visitor file is ever processed: every run uses the built-in samples under Data\,
    // picked here from the product alone. An uploaded "file" part, if any, is ignored.
    var inputPath = SampleFilePath(product, env.ContentRootPath);
    if (inputPath is null)
        return Results.BadRequest(new { error = $"The built-in {product} sample is missing from the Data folder." });

    // OCR fill also needs a picture of the table; it uses the bundled sample.png.
    string? imagePath = null;
    if (action == "ocrfill")
    {
        imagePath = SampleFilePath("ocr", env.ContentRootPath);
        if (imagePath is null)
            return Results.BadRequest(new { error = "The built-in table image Data\\sample.png is missing." });
    }

    var job = new Job
    {
        Product = product,
        Action = action,
        OriginalName = Path.GetFileName(inputPath),
        InputPath = inputPath,
        OutputDir = "",
        ImagePath = imagePath,
        Language = form["language"].ToString() is { Length: > 0 } lang ? lang : "English",
        // An empty question list falls back to the built-in sample questions for that product.
        QuestionsJson = form["questions"].ToString() is { Length: > 0 } q ? q : DefaultQuestions.GetValueOrDefault(product, "[]"),
        RulesJson = form["rules"].ToString(),
        Mode = form["mode"].ToString() is { Length: > 0 } mode ? mode : "Deep",
        Strength = form["strength"].ToString() is { Length: > 0 } strength ? strength : "Standard",
        RulesOnly = !string.Equals(form["rulesOnly"].ToString(), "false", StringComparison.OrdinalIgnoreCase)
    };

    job.OutputDir = store.OutputDir(job.Id);
    Directory.CreateDirectory(job.OutputDir);

    store.Add(job);
    _ = Task.Run(() => runner.RunAsync(job));

    return Results.Ok(new { jobId = job.Id });
});

app.MapGet("/api/job/{id}", (string id, JobStore store, LicenseStore licenses) =>
    store.Get(id) is { } job
        ? Results.Ok(job.Snapshot(licenses.Has(job.Product)))
        : Results.NotFound(new { error = "Job not found or already expired." }));

app.MapGet("/api/download/{id}", (string id, JobStore store) =>
{
    var job = store.Get(id);
    if (job?.OutputPath is null || !File.Exists(job.OutputPath))
        return Results.NotFound(new { error = "The result file is missing or has expired." });

    return Results.File(job.OutputPath, ContentTypeOf(job.OutputPath), job.FileName);
});

// Report the address the app actually binds, so a misconfigured port is visible here.
app.Logger.LogInformation("Spire.Office.EdgeAI demo is running at {Url}", siteUrl);
foreach (var product in new[] { "doc", "pdf", "xls", "ppt", "ocr" })
{
    var sample = SampleFilePath(product, app.Environment.ContentRootPath);
    app.Logger.LogInformation("Built-in {Product} sample: {Path}", product,
        sample ?? "MISSING (expected under Data\\)");
}
app.Run();

static string ContentTypeOf(string path) => Path.GetExtension(path).ToLowerInvariant() switch
{
    ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".doc" => "application/msword",
    ".pdf" => "application/pdf",
    ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xls" => "application/vnd.ms-excel",
    ".pptx" => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".ppt" => "application/vnd.ms-powerpoint",
    _ => "text/plain; charset=utf-8"
};

static bool IsActionAllowed(string product, string action) => product switch
{
    "doc" => action is "translate" or "desensitize" or "extract" or "compliance",
    "pdf" => action is "translate" or "desensitize" or "extract" or "compliance",
    "xls" => action is "translate" or "desensitize" or "clean" or "extract" or "ocrfill",
    "ppt" => action is "translate" or "notes" or "desensitize" or "expand" or "condense" or "extract",
    _ => false
};

/// <summary>Writes the office.settings.json the EdgeAI client expects, based on appsettings.json.</summary>
static void BootstrapOfficeSettings(IConfiguration cfg, string contentRoot, ILogger logger)
{
    int Int(string key, int fallback) => int.TryParse(cfg[key], out var v) ? v : fallback;

    var path = Path.Combine(AppContext.BaseDirectory, "office.settings.json");
    Environment.SetEnvironmentVariable("SPIRE_AI_OFFICE_SETTINGS", path);

    // start.bat deploys the package's office.settings.json next to the app. It is the single source
    // of truth: use it untouched so its relative ServerWorker\... and model paths stay valid.
    if (File.Exists(path))
    {
        logger.LogInformation("office.settings.json -> {Path} (deployed, used as-is)", path);
        return;
    }

    // The demo ships no appsettings.json, so there is nothing to fall back on unless the EdgeAi
    // settings were supplied through the environment. Say so instead of writing an empty file.
    if (string.IsNullOrWhiteSpace(cfg["EdgeAi:ServerPath"]))
    {
        logger.LogError("office.settings.json is missing. Start the demo with start.bat so it gets " +
                        "deployed, or point SPIRE_AI_OFFICE_SETTINGS at an existing settings file.");
        return;
    }

    logger.LogWarning("office.settings.json is missing; generating one from the EdgeAi:* settings.");

    var server = ResolvePath(cfg["EdgeAi:ServerPath"], contentRoot);
    var model = ResolvePath(cfg["EdgeAi:ModelPath"], contentRoot);
    // Optional: the OCR host used by OcrFillAsync (XlsOcrWorkbookExtensions).
    var ocrHost = ResolvePath(cfg["EdgeAi:OcrHostPath"], contentRoot);
    var ocrModels = ResolvePath(cfg["EdgeAi:OcrModelDir"], contentRoot);

    var office = new Dictionary<string, object?>
    {
        ["ServerPath"] = server,
        ["ModelPath"] = model,
        ["Port"] = Int("EdgeAi:Port", 8090),
        ["IdleTimeoutMinutes"] = Int("EdgeAi:IdleTimeoutMinutes", 15),
        ["StartupTimeoutSeconds"] = Int("EdgeAi:StartupTimeoutSeconds", 300)
    };
    if (!string.IsNullOrWhiteSpace(ocrHost)) office["OcrHostPath"] = ocrHost;
    if (!string.IsNullOrWhiteSpace(ocrModels)) office["OcrModelDir"] = ocrModels;

    var settings = new Dictionary<string, object?>
    {
        ["Office"] = office,
        ["Spire.Office.EdgeAI"] = new Dictionary<string, object?>
        {
            ["Engine"] = "gguf",
            ["Threads"] = Int("EdgeAi:Threads", 4),
            ["MaxConcurrency"] = 4,
            ["Batching"] = true,
            ["ContextLength"] = 32768,
            ["DefaultMaxTokens"] = 512,
            ["DefaultTemperature"] = 0.7,
            ["DefaultTopP"] = 0.9,
            ["EnableThinking"] = false,
            ["Warmup"] = false
        }
    };

    var json = JsonSerializer.Serialize(settings, new JsonSerializerOptions { WriteIndented = true });
    File.WriteAllText(path, json, new UTF8Encoding(false));

    logger.LogInformation("office.settings.json -> {Path}", path);
    logger.LogInformation("Inference server: {Server} ({State})", server, File.Exists(server) ? "found" : "MISSING");
    logger.LogInformation("Model file: {Model} ({State})", model, File.Exists(model) ? "found" : "MISSING");
}

/// <summary>
/// Turns a path from appsettings.json into an absolute one. Absolute paths are used unchanged;
/// relative paths are resolved against the demo root — the folder that holds start.bat — so the
/// whole releaseDemo folder can be copied to any drive. Tries the content root and every
/// ancestor of the build output in turn, which covers both "dotnet run" and a published folder.
/// </summary>
static string ResolvePath(string? configured, string contentRoot)
{
    if (string.IsNullOrWhiteSpace(configured))
        return "";

    if (Path.IsPathRooted(configured))
        return Path.GetFullPath(configured);

    foreach (var dir in new[] { contentRoot }.Concat(Ancestors(AppContext.BaseDirectory)).Append(Directory.GetCurrentDirectory()))
    {
        var full = Path.GetFullPath(Path.Combine(dir, configured));
        // ServerPath / ModelPath are files, OcrModelDir is a directory.
        if (File.Exists(full) || Directory.Exists(full))
            return full;
    }

    // Missing: report where the app expects it instead of a path relative to the working directory.
    return Path.GetFullPath(Path.Combine(DemoRoot(contentRoot), configured));
}

static IEnumerable<string> Ancestors(string start)
{
    for (var dir = new DirectoryInfo(start); dir is not null; dir = dir.Parent)
        yield return dir.FullName;
}

static string DemoRoot(string contentRoot) =>
    Ancestors(AppContext.BaseDirectory).FirstOrDefault(d => File.Exists(Path.Combine(d, "start.bat")))
    ?? contentRoot;

/// <summary>
/// The built-in documents under Data\ that every run uses: one file per product plus the
/// table image for the XLS OCR action. Visitors never choose the input, so there is nothing
/// to upload and nothing of theirs to clean up. Probes the content root, then every ancestor
/// of the build output.
/// </summary>
static string? SampleFilePath(string product, string contentRoot)
{
    var name = product switch
    {
        "doc" => "sample.docx",
        "pdf" => "sample.pdf",
        "xls" => "sample.xlsx",
        "ppt" => "sample.pptx",
        "ocr" => "sample.png",
        _ => null
    };
    if (name is null)
        return null;

    foreach (var dir in new[] { contentRoot }.Concat(Ancestors(AppContext.BaseDirectory)).Append(Directory.GetCurrentDirectory()))
    {
        var full = Path.GetFullPath(Path.Combine(dir, "Data", name));
        if (File.Exists(full))
            return full;
    }
    return null;
}

partial class Program
{
    /// <summary>The four products the demo knows; each always runs on its built-in sample.</summary>
    private static readonly HashSet<string> Products = new() { "doc", "pdf", "xls", "ppt" };

    /// <summary>Mirrors QUESTIONS in wwwroot/js/app.js; used when the form omits the questions field.</summary>
    private static readonly Dictionary<string, string> DefaultQuestions = new()
    {
        ["doc"] = """
[
  { "key": "party",  "text": "Who are the two parties of the contract?", "multi": true },
  { "key": "amount", "text": "What is the total contract amount?", "multi": false }
]
""",
        ["pdf"] = """
[
  { "key": "party",  "text": "Who are the two parties of the contract?", "multi": true },
  { "key": "amount", "text": "What is the total contract amount?", "multi": false }
]
""",
        ["xls"] = """
[
  { "key": "customer", "text": "Which customer companies are listed?", "multi": true },
  { "key": "contact",  "text": "Who are the contacts?", "multi": true },
  { "key": "phone",    "text": "What are the phone numbers?", "multi": true }
]
""",
        ["ppt"] = """
[
  { "key": "topic", "text": "What is the title of this presentation? Answer with the title only.", "multi": true },
  { "key": "phone", "text": "What is the contact phone number? Answer with the number only.", "multi": true }
]
"""
    };
}
