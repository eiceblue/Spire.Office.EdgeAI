# Spire.Office.EdgeAI Local AI Demo

Translate, redact, extract and review Word, Excel,PowerPoint and PDF files with a local AI model that runs inside Spire.Office for .NET. One API call, and your documents never leave your environment.

---

## 1. Layout

```
─ Demo/
    ├─ EdgeAiDemo.Web/             # the web app (source only, no bin/ or obj/)
    │  ├─ EdgeAiDemo.Web.csproj    # references ../../BIN/NET6.0, copies Data/** to the output
    │  ├─ EdgeAiDemo.Web.sln       # solution file, for opening the project in Visual Studio
    │  ├─ Program.cs               # sample / run / job / download / license endpoints
    │  ├─ License.cs               # runtime license store (ships with no key)
    │  ├─ Compat/CSharp11Polyfills.cs     # `required` support for C# 11 on net6.0
    │  ├─ Properties/launchSettings.json  # F5 profile; deliberately has no applicationUrl
    │  ├─ Services/EdgeAiRunner.cs # every EdgeAI call, per product and action
    │  ├─ Services/JobStore.cs     # in-memory jobs, temp files cleaned after 2 hours
    │  ├─ Data/                    # the built-in inputs: sample.docx / .pdf / .xlsx / .pptx
    │  │                           #   plus sample.png for XLS *Fill from image*
    │  └─ wwwroot/                 # index.html, css/site.css, js/app.js (API snippets)
    ├─ README.md
    ├─ start.bat                   # launcher (Windows)
    └─ start.sh                    # the same steps on Linux (deploys linux-x64)
```

## 2. Requirements

- Windows x64 or Linux x64 with the **.NET 6 SDK** (`start.bat` on Windows, `start.sh` on Linux)
- NuGet access for the first build 
- The local models:
  - `Edge-2B-Q4_K_M.gguf` — the language model
  - `layout_v2.onnx`, `vlm_encoder.onnx`, `vlm_decoder.onnx`, `vlm_tokenizer_mapping.json` — OcrFillAsync function use

### Offline Environment Model Configuration

In a networked environment the first run downloads above models automatically, which may take some
time. The downloaded model paths："\bin\Debug\net6.0\models\llm\Edge-2B-Q4_K_M.gguf" & "\bin\Debug\net6.0\models\ocr"

In an offline environment：

Create a folder “\bin\Debug\net6.0\models\llm”, download Edge-2B-Q4_K_M.gguf from https://www.e-iceblue.com/downloads/files/models/EdgeAiNet/Edge-2B-Q4_K_M.zip and place it in the llm folder

Create a folder"\bin\Debug\net6.0\models\ocr", download the Ocr dependency .onnx models from https://www.e-iceblue.com/downloads/files/models/EdgeAiNet/SpireEdgeAIOcrModle.zip and place it in the OCR folder


## 3. Run

On Windows, double-click `Demo\start.bat`; 

The site listens on **http://localhost:5080**. Visit it and follow the prompts on the page to use.

## 4. Trial License: 
If you'd like to remove the evaluation message from the generated documents and get rid of the function limitations, please request a 30-day trial license for yourself, or contact sales@e-iceblue.com. If you have any technical issues, you can also contact us through this email.


## 5. API Feature Examples: 

### 5.1 Excel (Spire.XLS) examples

```csharp
using Spire.Xls;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Xls;

using var workbook = new Workbook();
workbook.LoadFromFile(input);
//Translate
AiResult result = await workbook.TranslateAsync(TranslateLanguage.SimplifiedChinese);

//Redact
AiResult result = await workbook.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = true
});

//Clean
var result = await workbook.CleanAsync(new AiCleanOptions
{
    Mode = AiCleanMode.Deep,
    OutputPath = "sample_cleaned.xlsx"
});

//Extract
var spec = InspectionSpec.From(new[]
{
    { "key": "customer", "text": "Which customer companies are listed?", "multi": true },
    { "key": "contact",  "text": "Who are the contacts?", "multi": true },
    { "key": "phone",    "text": "What are the phone numbers?", "multi": true }
});

var result = await workbook.ExtractFieldsAsync(spec);

//OCR fill
var targets = new[]
{
    new XlsOcrTarget(new PageImage(@"sample.png", 0), block)
};
await target.OcrFillAsync(targets, new OcrFillOptions
{
    OverwriteExistingCells = false
});

workbook.SaveToFile(output, ExcelVersion.Version2016);
```

### 5.2 PDF (Spire.PDF) examples

```csharp
using Spire.Pdf;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Pdf;

using var pdf = new PdfDocument();
pdf.LoadFromFile(input);

//Translate
var result = await pdf.TranslateAsync(TranslateLanguage.SimplifiedChinese);

//Redact
var result = await pdf.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = true
});
//Extract
var spec = InspectionSpec.From(new[]
{
    { "key": "party",  "text": "Who are the two parties of the contract?", "multi": true },
    { "key": "amount", "text": "What is the total contract amount?", "multi": false }
});

var result = await pdf.ExtractFieldsAsync(spec);
//Compliance review
var result = await pdf.ReviewComplianceAsync(new ComplianceOptions
{
    RulesPath = "compliance.rules.json",
    IncludeConforming = true
});

pdf.SaveToFile(output, FileFormat.PDF);
```

### 5.3 Word (Spire.Doc) examples

```csharp
using Spire.Doc;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Doc;

using var document = new Document();
document.LoadFromFile(input);

//Translate
var result = await document.TranslateAsync(TranslateLanguage.SimplifiedChinese);
//Redact
var result = await document.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = true
});
//Extract
var spec = InspectionSpec.From(new[]
{
    { "key": "party",  "text": "Who are the two parties of the contract?", "multi": true },
    { "key": "amount", "text": "What is the total contract amount?", "multi": false }
});

var result = await document.ExtractFieldsAsync(spec);
//Compliance review
var result = await document.ReviewComplianceAsync(new ComplianceOptions
{
    RulesPath = "compliance.rules.json",
    IncludeConforming = true
});

document.SaveToFile(output, FileFormat.Docx);
```

### 5.4 PowerPoint (Spire.Presentation) examples

```csharp
using Spire.Presentation;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Presentation;

using var deck = new Presentation();
deck.LoadFromFile(input);

//Translate 
var result = await deck.TranslateAsync(TranslateLanguage.SimplifiedChinese,
    new PptTranslateOptions { AutoFitText = true });

//Extract
var spec = InspectionSpec.From(new[]
{
    { "key": "customer", "text": "Which customer companies are listed?", "multi": true },
    { "key": "phone",    "text": "What are the phone numbers?", "multi": true }
});

var result = await deck.ExtractFieldsAsync(spec);
//Generate notes
var result = await deck.GenerateNotesAsync(new PptNotesOptions
{
    Apply = true,
    NoteTargetMinimum = 40,
    NoteTargetMaximum = 200
});
//Redact
var result = await deck.DesensitizeAsync(new PptDesensitizeOptions
{
    Apply = true,
    IncludeNotes = true,
    RulesOnly = true
});
//Expand
var body = (IAutoShape)deck.Slides[1].Shapes[1];

var result = await deck.ExpandAsync(new[] { body }, new PptRewriteOptions
{
    Strength = PptRewriteStrength.Standard
});
//Condense
var body = (IAutoShape)deck.Slides[1].Shapes[1];

var result = await deck.CondenseAsync(new[] { body }, new PptRewriteOptions
{
    Strength = PptRewriteStrength.Standard
});

deck.SaveToFile(output, FileFormat.Pptx2016);
```
