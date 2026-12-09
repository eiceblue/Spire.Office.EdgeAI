using System.Collections.Concurrent;

namespace EdgeAiDemo.Web.Services;

public enum JobState { Queued, Running, Done, Failed }

public sealed class Job
{
    public string Id { get; } = Guid.NewGuid().ToString("N")[..12];
    public required string Product { get; init; }
    public required string Action { get; init; }
    public required string OriginalName { get; init; }
    public required string InputPath { get; set; }
    public string? ImagePath { get; set; }
    public required string OutputDir { get; set; }
    public string Language { get; init; } = "English";
    public string QuestionsJson { get; init; } = "[]";
    public string RulesJson { get; init; } = "";
    public string Mode { get; init; } = "Deep";
    public string Strength { get; init; } = "Standard";
    public bool RulesOnly { get; init; } = true;

    public DateTime CreatedAt { get; } = DateTime.Now;
    public object Sync { get; } = new();

    public JobState State { get; set; } = JobState.Queued;
    public string Message { get; set; } = "Queued";
    public string? OutputPath { get; set; }
    public string? FileName { get; set; }
    public string? Preview { get; set; }
    public string? Error { get; set; }
    public string Usage { get; set; } = "";
    public string Extra { get; set; } = "";
    public List<string> Warnings { get; } = new();
    public long ElapsedMs { get; set; }

    public object Snapshot(bool licensed)
    {
        lock (Sync)
        {
            return new
            {
                state = State switch
                {
                    JobState.Queued => "queued",
                    JobState.Running => "running",
                    JobState.Done => "done",
                    _ => "failed"
                },
                message = Message,
                elapsedMs = ElapsedMs,
                usage = Usage,
                extra = Extra,
                warnings = Warnings.ToArray(),
                preview = Preview,
                fileName = FileName,
                downloadUrl = State == JobState.Done ? $"/api/download/{Id}" : null,
                licensed,
                error = Error
            };
        }
    }
} // end of Job class

/// <summary>In-memory job table; jobs older than two hours are removed together with their temp files.</summary>
public sealed class JobStore : IDisposable
{
    private readonly ConcurrentDictionary<string, Job> _jobs = new();
    private readonly string _root;
    private readonly Timer _timer;

    public JobStore(IConfiguration cfg)
    {
        var baseDir = cfg["EdgeAi:WorkDir"];
        _root = string.IsNullOrWhiteSpace(baseDir)
            ? Path.Combine(AppContext.BaseDirectory, "App_Data")
            : Path.GetFullPath(baseDir);
        Directory.CreateDirectory(Path.Combine(_root, "uploads"));
        Directory.CreateDirectory(Path.Combine(_root, "outputs"));
        _timer = new Timer(_ => Cleanup(), null, TimeSpan.FromMinutes(10), TimeSpan.FromMinutes(10));
    }

    public string UploadDir(string id) => Path.Combine(_root, "uploads", id);
    public string OutputDir(string id) => Path.Combine(_root, "outputs", id);

    public void Add(Job job) => _jobs[job.Id] = job;
    public Job? Get(string id) => _jobs.TryGetValue(id, out var job) ? job : null;

    private void Cleanup()
    {
        var cutoff = DateTime.Now.AddHours(-2);
        foreach (var (id, job) in _jobs)
        {
            if (job.CreatedAt > cutoff)
                continue;
            _jobs.TryRemove(id, out _);
            TryDelete(Path.Combine(_root, "uploads", id));
            TryDelete(Path.Combine(_root, "outputs", id));
        }
    }

    private static void TryDelete(string dir)
    {
        try { if (Directory.Exists(dir)) Directory.Delete(dir, true); }
        catch { /* best effort in a demo */ }
    }

    public void Dispose() => _timer.Dispose();
}
