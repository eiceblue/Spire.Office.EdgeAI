Thank you for downloading our product.

## 1. Licensing

Spire.Office.EdgeAI runs on a local model. The document engines it drives (Spire.Doc, Spire.PDF, Spire.XLS, Spire.Presentation) keep their own licenses. Use the following method to apply the corresponding products license key:

```csharp
Spire.Doc.License.LicenseProvider.SetLicenseKey("your license key");
Spire.XLS.License.LicenseProvider.SetLicenseKey("your license key");
Spire.Pdf.License.LicenseProvider.SetLicenseKey("your license key");
Spire.Presentation.License.LicenseProvider.SetLicenseKey("your license key");
```

Please contact our sales team (sales@e-iceblue.com) to obtain a trial/commercial license. You can also request it from:

    https://www.e-iceblue.com/TemLicense.html

If you are interested in buying our product, please check Purchase Policies to choose the appropriate license type:

    https://www.e-iceblue.com/Misc/purchase-policies.html

## 2. What is in this package

Spire.Office.EdgeAI adds local AI processing to the four Spire document engines:

| Product | Namespace | Features |
| --- | --- | --- |
| Excel (Spire.XLS) | `Spire.Office.EdgeAI.Xls` | Translate, Redact, Clean, Extract,OCR fill |
| PDF (Spire.PDF) | `Spire.Office.EdgeAI.Pdf` | Translate, Redact, Extract, Compliance review, Summary |
| Word (Spire.Doc) | `Spire.Office.EdgeAI.Doc` | Translate, Redact, Extract, Compliance review |
| PowerPoint (Spire.Presentation) | `Spire.Office.EdgeAI.Presentation` | Translate ,Generate notes , Redact,Expand, Condense, Extract |

## 3. Folder structure

| Folder | Description |
| --- | --- |
| `NET6.0` | Managed assemblies for applications targeting .NET 6.0. |
| `NET9.0` | The same assemblies built for .NET 9.0. Pick the folder that matches your TFM. |
| `ServerWorker\win-x64` | Local AI server and OCR host for Windows x64 (self-contained executables), plus the ONNX Runtime DLLs and appsettings.json. |
| `ServerWorker\linux-x64` | The same payload for Linux x64. |

## 4. External reference to：

```xml
<ItemGroup>
  <PackageReference Include="Microsoft.Bcl.AsyncInterfaces" Version="8.0.0" />
  <PackageReference Include="Microsoft.Extensions.AI.Abstractions" Version="9.1.0-preview.1.25064.3" />
  <PackageReference Include="Spire.Doc" Version="14.11.5" />
  <PackageReference Include="Spire.PDF" Version="12.12.7" />
  <PackageReference Include="Spire.Presentation" Version="11.11.1" />
  <PackageReference Include="Spire.XLS" Version="16.11.2" />
</ItemGroup>
```

## 5. The local models used：

    Edge-2B-Q4_K_M.gguf
    layout_v2.onnx
    vlm_decoder_int8_kv_xq.onnx
    vlm_encoder.onnx
    vlm_tokenizer_mapping.json

In a networked environment the first run downloads above models automatically, which may take some
time. The downloaded model paths："\bin\Debug\net6.0\models\llm\Edge-2B-Q4_K_M.gguf" & "\bin\Debug\net6.0\models\ocr"

In an offline environment：

Create a folder "\bin\Debug\net6.0\models\llm", download Edge-2B-Q4_K_M.gguf from https://www.e-iceblue.com/downloads/files/models/EdgeAiNet/Edge-2B-Q4_K_M.zip and place it in the llm folder

Create a folder"\bin\Debug\net6.0\models\ocr", download the Ocr dependency .onnx models from https://www.e-iceblue.com/downloads/files/models/EdgeAiNet/SpireEdgeAIOcrModle.zip and place it in the OCR folder

## 6. API Feature Examples:

### 6.1 Excel (Spire.XLS) examples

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

### 6.2 PDF (Spire.PDF) examples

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
//Summary
var result = await pdf.SummarizeAsync();

pdf.SaveToFile(output, FileFormat.PDF);
```

### 6.3 Word (Spire.Doc) examples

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

### 6.4 PowerPoint (Spire.Presentation) examples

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
    { "key": "topic", "text": "What is the title of this presentation? Answer with the title only.", "multi": true },
    { "key": "phone", "text": "What is the contact phone number? Answer with the number only.", "multi": true }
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
