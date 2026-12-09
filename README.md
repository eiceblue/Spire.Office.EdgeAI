# Spire.Office.EdgeAI — Free On-Device AI for Word, Excel, PowerPoint and PDF

[Product Page](https://www.e-iceblue.com/introduce/Spire.Office.EdgeAI.html) | [What's New](https://www.e-iceblue.com/news/Other/spire-office-edgeai.html) | [Download](https://www.e-iceblue.com/Download/spire-office-edgeai.html) | [Temporary License](https://www.e-iceblue.com/TemLicense.html) | [Contact Sales](mailto:sales@e-iceblue.com)

Spire.Office.EdgeAI is a **free** plugin that brings local AI document processing to [Spire.Office for .NET](https://www.e-iceblue.com/Introduce/spire-office-for-net.html). Keep using the `Document`, `Workbook`, `Presentation` and `PdfDocument` objects you already know, and add AI steps — translation, redaction, extraction, compliance review, summarization, data cleaning and more — with a single API call.

The models ship with the plugin and run on an ordinary CPU. Documents are processed entirely on the local machine: nothing is uploaded to a third-party AI service, so contracts, financial statements and internal materials stay inside your network.

- **Local by design** — inference and document handling happen on the device; no cloud account, no API key, no per-call billing.
- **No GPU required** — the bundled model runs on a standard CPU. Throughput depends on the machine and the size of the task.
- **Structure-aware** — results are written back into the document object, preserving paragraph styles, tables, images and page layout wherever the scenario supports it.
- **Works with both editions** — the plugin pairs with the free and commercial editions of Spire.Office for .NET. The document engines keep their own licenses.

## Supported AI Features

| Product | Namespace | Capabilities |
| --- | --- | --- |
| Word (Spire.Doc) | `Spire.Office.EdgeAI.Doc` | Translate, Redact, Extract, Compliance review |
| Excel (Spire.XLS) | `Spire.Office.EdgeAI.Xls` | Translate, Redact, Clean, Extract, OCR fill |
| PowerPoint (Spire.Presentation) | `Spire.Office.EdgeAI.Presentation` | Translate, Redact, Extract, Generate notes, Expand, Condense |
| PDF (Spire.PDF) | `Spire.Office.EdgeAI.Pdf` | Translate, Redact, Extract, Compliance review, Summary |

- **Translation** — translate Word, Excel, PowerPoint and PDF content into any of 20 target languages while keeping the original headings, tables and images in place where supported.
- **Redaction** — detect names, phone numbers and other sensitive values, then mask or replace them according to your rules before a file is shared.
- **Information extraction** — pull contract parties, amounts, product lists or any custom fields out of long documents and return them as structured results.
- **Compliance review** — check Word formatting rules (heading styles, spacing, alignment) or contract clauses against a rule set and get a list of findings to review.
- **Data cleaning** — normalize inconsistent values and formats in Excel worksheets so the data can be analyzed or imported.
- **PDF summary** — summarize PDF content or answer preset questions over it and return structured output.
- **Speaker notes** — draft editable speaker notes from the slides of a presentation.
- **Rewrite** — expand or condense selected PowerPoint text boxes by a given strength.

## Requirements

- .NET 6.0 or .NET 9.0 (pick the `NET6.0` or `NET9.0` folder that matches your target framework)
- Windows x64 or Linux x64 (the bundled `ServerWorker` runtime is provided for both)
- Spire.Office for .NET components:

## Getting Started

1. **Reference the plugin** — add Spire.Office.EdgeAI and the Spire.Office for .NET components you need to your project.
2. **Load a document** — create a `Document`, `Workbook`, `Presentation` or `PdfDocument` and load the file as usual.
3. **Call an API and save** — run the AI operation, then save the document or read the structured result it returns.

```csharp
using Spire.Doc;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Doc;

var document = new Document();
document.LoadFromFile("Service Agreement.docx");

// One of 20 supported target languages
await document.TranslateAsync(TranslateLanguage.English);

document.SaveToFile("Service Agreement_en.docx", FileFormat.Docx2016);
```

## Examples

### Word — translate, redact, extract, compliance review

```csharp
using Spire.Doc;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Doc;

using var document = new Document();
document.LoadFromFile(input);

// Translate
var result = await document.TranslateAsync(TranslateLanguage.SimplifiedChinese);

// Redact sensitive information in place
var result = await document.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = true
});

// Extract custom fields as structured data
var spec = InspectionSpec.From(new[]
{
    { "key": "party",  "text": "Who are the two parties of the contract?", "multi": true },
    { "key": "amount", "text": "What is the total contract amount?", "multi": false }
});
var result = await document.ExtractFieldsAsync(spec);

// Compliance review, with findings attached as document annotations
var result = await document.ReviewComplianceAsync(new ComplianceOptions
{
    RulesPath = "compliance.rules.json",
    Annotate = new ComplianceAnnotationOptions
    {
        Author = "user01",
        Initials = "AI",
        IncludeUnevaluated = false,
        CommentUnlocated = true
    }
});

document.SaveToFile(output, FileFormat.Docx);
```

### Excel — translate, redact, clean, extract, OCR fill

```csharp
using Spire.Xls;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Xls;

using var workbook = new Workbook();
workbook.LoadFromFile(input);

// Translate
var result = await workbook.TranslateAsync(TranslateLanguage.SimplifiedChinese);

// Redact
var result = await workbook.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = true
});

// Clean inconsistent data
var result = await workbook.CleanAsync(new AiCleanOptions
{
    Mode = AiCleanMode.Deep,
    OutputPath = "sample_cleaned.xlsx"
});

// Extract
var spec = InspectionSpec.From(new[]
{
    { "key": "customer", "text": "Which customer companies are listed?", "multi": true },
    { "key": "contact",  "text": "Who are the contacts?", "multi": true },
    { "key": "phone",    "text": "What are the phone numbers?", "multi": true }
});
var result = await workbook.ExtractFieldsAsync(spec);

// Fill cells from a scanned image via OCR
var targets = new[]
{
    new XlsOcrTarget(new PageImage("sample.png", 0), block)
};
await target.OcrFillAsync(targets, new OcrFillOptions
{
    OverwriteExistingCells = false
});

workbook.SaveToFile(output, ExcelVersion.Version2016);
```

### PowerPoint — translate, notes, redact, expand, condense

```csharp
using Spire.Presentation;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Presentation;

using var deck = new Presentation();
deck.LoadFromFile(input);

// Translate with auto-fit
var result = await deck.TranslateAsync(TranslateLanguage.SimplifiedChinese,
    new PptTranslateOptions { AutoFitText = true });

// Extract fields
var spec = InspectionSpec.From(new[]
{
    { "key": "topic", "text": "What is the title of this presentation? Answer with the title only.", "multi": true },
    { "key": "phone", "text": "What is the contact phone number? Answer with the number only.", "multi": true }
});
var result = await deck.ExtractFieldsAsync(spec);

// Generate speaker notes
var result = await deck.GenerateNotesAsync(new PptNotesOptions
{
    Apply = true,
    NoteTargetMinimum = 40,
    NoteTargetMaximum = 200
});

// Redact
var result = await deck.DesensitizeAsync(new PptDesensitizeOptions
{
    Apply = true,
    RulesOnly = true
});

// Expand or condense a text box
var body = (IAutoShape)deck.Slides[1].Shapes[1];
var result = await deck.ExpandAsync(new[] { body }, new PptRewriteOptions
{
    Strength = PptRewriteStrength.Standard
});

deck.SaveToFile(output, FileFormat.Pptx2016);
```

### PDF — translate, redact, extract, compliance review, summary

```csharp
using Spire.Pdf;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Pdf;

using var pdf = new PdfDocument();
pdf.LoadFromFile(input);

// Translate
var result = await pdf.TranslateAsync(TranslateLanguage.SimplifiedChinese);

// Redact
var result = await pdf.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = true
});

// Extract
var spec = InspectionSpec.From(new[]
{
    { "key": "party",  "text": "Who are the two parties of the contract?", "multi": true },
    { "key": "amount", "text": "What is the total contract amount?", "multi": false }
});
var result = await pdf.ExtractFieldsAsync(spec);

// Compliance review and summary
var result = await pdf.ReviewComplianceAsync(new ComplianceOptions
{
    RulesPath = "compliance.rules.json",
    IncludeConforming = true
});
var result = await pdf.SummarizeAsync();

pdf.SaveToFile(output, FileFormat.PDF);
```

## Licensing

Spire.Office.EdgeAI itself is free. The document engines it drives (Spire.Doc, Spire.XLS, Spire.PDF and Spire.Presentation) keep their own licenses. Apply your keys at startup:

```csharp
Spire.Doc.License.LicenseProvider.SetLicenseKey("your license key");
Spire.XLS.License.LicenseProvider.SetLicenseKey("your license key");
Spire.Pdf.License.LicenseProvider.SetLicenseKey("your license key");
Spire.Presentation.License.LicenseProvider.SetLicenseKey("your license key");
```

## Outputs reference:

Word translation, original layout, styles, tables and images are kept wherever the scenario supports it.

**English into Chinese**

![English into Chinese](spire.office.edgeai_program/effect/word-translate-cn.png)

**English into Japanese**

![English into Japanese](spire.office.edgeai_program/effect/word-translate-ja.png)

PDF redaction, redact private information while maintaining the original format and layout.
![PDF redaction](spire.office.edgeai_program/effect/pdf-redaction.png)
