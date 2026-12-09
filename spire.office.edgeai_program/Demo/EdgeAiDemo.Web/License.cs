namespace EdgeAiDemo.Web;

/// <summary>
/// Runtime license handling.
/// <para>
/// The demo ships WITHOUT a license key. Users paste a key into the license bar at the top of
/// the page and it is applied to the matching Spire product immediately; from then on, files
/// produced for that product no longer carry the evaluation watermark. An unlicensed product
/// keeps the watermark and the UI shows a red warning on its result.
/// </para>
/// Keys live in memory only — never written to disk, never logged, never echoed back.
/// </summary>
public sealed class LicenseStore
{
    private static readonly string[] AllProducts = { "doc", "xls", "pdf", "ppt" };

    private readonly object _sync = new();
    private readonly HashSet<string> _applied = new();

    public bool Has(string product)
    {
        lock (_sync) return _applied.Contains(product);
    }

    public Dictionary<string, bool> Snapshot()
    {
        lock (_sync) return AllProducts.ToDictionary(p => p, p => _applied.Contains(p));
    }

    /// <summary>Applies <paramref name="key"/> to one product, or to all four when product is "office".</summary>
    public (bool Ok, string Message) Apply(string product, string key)
    {
        product = (product ?? "").Trim().ToLowerInvariant();
        key = (key ?? "").Trim();

        var targets = product switch
        {
            "office" => AllProducts,
            "doc" or "xls" or "pdf" or "ppt" => new[] { product },
            _ => Array.Empty<string>()
        };

        if (targets.Length == 0)
            return (false, $"Unknown product \"{product}\". Expected doc, xls, pdf, ppt or office.");

        // Spire keeps a key for the lifetime of the process: SetLicenseKey("") does not revoke it.
        if (key.Length == 0)
        {
            return (true, "No key entered. A license, once applied, stays active until the demo is restarted.");
        }

        foreach (var t in targets)
        {
            try
            {
                SetKey(t, key);
            }
            catch (Exception ex)
            {
                return (false, $"{DisplayName(t)} rejected the key ({ex.Message}).");
            }
        }

        // Some products accept any string without complaining, so prove the key works by
        // producing a tiny file and checking for the evaluation watermark.
        var notApplied = targets.Where(t => !ProducesCleanOutput(t)).ToArray();
        if (notApplied.Length > 0)
        {
            var names = string.Join(", ", notApplied.Select(DisplayName));
            lock (_sync)
            {
                foreach (var t in targets) _applied.Remove(t);
            }
            return (false, $"The key was rejected by {names} — it is probably not valid for that product.");
        }

        lock (_sync)
        {
            foreach (var t in targets) _applied.Add(t);
        }

        return (true, targets.Length == AllProducts.Length
            ? "License applied to Doc, XLS, PDF and Presentation."
            : $"License applied to {DisplayName(product)}.");
    }

    /// <summary>Writes a one-line file with the current key and checks it came out without a watermark.</summary>
    private static bool ProducesCleanOutput(string product)
    {
        var dir = Path.Combine(Path.GetTempPath(), "spire-license-probe-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(dir);
        try
        {
            return product switch
            {
                "doc" => DocIsClean(dir),
                "xls" => XlsIsClean(dir),
                "pdf" => PdfIsClean(dir),
                "ppt" => PptIsClean(dir),
                _ => false
            };
        }
        catch
        {
            return false;
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { /* best effort */ }
        }
    }

    private static bool DocIsClean(string dir)
    {
        var path = Path.Combine(dir, "probe.docx");
        var doc = new Spire.Doc.Document();
        doc.AddSection().AddParagraph().AppendText("probe");
        doc.SaveToFile(path, Spire.Doc.FileFormat.Docx2016);

        var back = new Spire.Doc.Document();
        back.LoadFromFile(path);
        return !back.GetText().Contains("Evaluation Warning");
    }

    private static bool XlsIsClean(string dir)
    {
        var path = Path.Combine(dir, "probe.xlsx");
        var book = new Spire.Xls.Workbook();
        book.Worksheets[0].Range["A1"].Text = "probe";
        book.SaveToFile(path, Spire.Xls.ExcelVersion.Version2016);

        var back = new Spire.Xls.Workbook();
        back.LoadFromFile(path);
        return !back.Worksheets.Any(s => s.Name.Contains("Evaluation Warning"));
    }

    private static bool PdfIsClean(string dir)
    {
        var path = Path.Combine(dir, "probe.pdf");
        var pdf = new Spire.Pdf.PdfDocument();
        pdf.Pages.Add();
        pdf.SaveToFile(path);

        var back = new Spire.Pdf.PdfDocument();
        back.LoadFromFile(path);
        for (var i = 0; i < back.Pages.Count; i++)
        {
            var text = new Spire.Pdf.Texts.PdfTextExtractor(back.Pages[i])
                .ExtractText(new Spire.Pdf.Texts.PdfTextExtractOptions());
            if (text.Contains("Evaluation Warning"))
                return false;
        }
        return true;
    }

    private static bool PptIsClean(string dir)
    {
        var path = Path.Combine(dir, "probe.pptx");
        var deck = new Spire.Presentation.Presentation();
        deck.Slides.Append();
        deck.SaveToFile(path, Spire.Presentation.FileFormat.Pptx2016);

        var back = new Spire.Presentation.Presentation();
        back.LoadFromFile(path);
        for (var i = 0; i < back.Slides.Count; i++)
        {
            var shapes = back.Slides[i].Shapes;
            for (var j = 0; j < shapes.Count; j++)
            {
                if (shapes[j] is Spire.Presentation.IAutoShape shape
                    && (shape.TextFrame?.Text ?? "").Contains("Evaluation Warning"))
                    return false;
            }
        }
        return true;
    }

    private static void SetKey(string product, string key)
    {
        switch (product)
        {
            case "doc": Spire.Doc.License.LicenseProvider.SetLicenseKey(key); break;
            case "xls": Spire.Xls.License.LicenseProvider.SetLicenseKey(key); break;
            case "pdf": Spire.Pdf.License.LicenseProvider.SetLicenseKey(key); break;
            case "ppt": Spire.Presentation.License.LicenseProvider.SetLicenseKey(key); break;
        }
    }

    public static string DisplayName(string product) => product switch
    {
        "doc" => "Spire.Doc",
        "xls" => "Spire.XLS",
        "pdf" => "Spire.PDF",
        "ppt" => "Spire.Presentation",
        "office" => "Spire.Office",
        _ => product
    };
}
