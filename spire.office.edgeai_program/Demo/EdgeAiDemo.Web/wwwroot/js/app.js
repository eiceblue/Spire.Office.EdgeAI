/* Spire.Office.EdgeAI demo — front-end logic. No build step, no external dependencies. */

// Target languages offered for every product. Only Chinese, English and Japanese are exposed here;
// the EdgeAI API supports more, but this demo keeps the list short.
const LANGUAGES = [
  ['English', 'English'], ['SimplifiedChinese', 'Chinese (Simplified)'],
  ['Japanese', 'Japanese']
];

const DEFAULT_RULES = `{
  "rules": [
    { "key": "confidential", "text": "Does the document contain a confidentiality clause?", "conforming": ["Yes"] }
  ]
}`;

const QUESTIONS = {
  doc: `[
  { "key": "party",  "text": "Who are the two parties of the contract?", "multi": true },
  { "key": "amount", "text": "What is the total contract amount?", "multi": false }
]`,
  pdf: `[
  { "key": "party",  "text": "Who are the two parties of the contract?", "multi": true },
  { "key": "amount", "text": "What is the total contract amount?", "multi": false }
]`,
  xls: `[
  { "key": "customer", "text": "Which customer companies are listed?", "multi": true },
  { "key": "contact",  "text": "Who are the contacts?", "multi": true },
  { "key": "phone",    "text": "What are the phone numbers?", "multi": true }
]`,
  ppt: `[
  { "key": "customer", "text": "Which customer companies are listed?", "multi": true },
  { "key": "phone",    "text": "What are the phone numbers?", "multi": true }
]`
};

/* Minimal inline icons (24x24 viewBox, filled paths). */
const ICONS = {
  translate: '<path d="M12.9 15.1 11 10.2l-1.9 4.9h3.8Zm7.6 4.9h-2l-1-2.6h-5.2l-1 2.6h-2l4.6-11h2l4.6 11ZM4 4h7v2H8.4c.2 1.6.8 3 1.7 4.2.7-.9 1.2-1.9 1.5-3h2c-.4 1.6-1.1 3-2.1 4.3l2.1 2.4-1.5 1.4-2.1-2.4-2.1 2.4-1.5-1.4 2.1-2.4C4.9 12.2 4.2 10.2 4 8H2V6h2V4Z"/>',
  notes: '<path d="M6 2h9l5 5v13a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2Zm8 1.5V8h4.5L14 3.5ZM8 11h8v2H8v-2Zm0 4h8v2H8v-2Z"/>',
  desensitize: '<path d="M12 2 4 5v6c0 5 3.4 9.4 8 11 4.6-1.6 8-6 8-11V5l-8-3Zm0 5.6a2.6 2.6 0 0 1 2.6 2.6c0 .9-.5 1.7-1.2 2.2V15H10v-2.6c-.7-.5-1.2-1.3-1.2-2.2A2.6 2.6 0 0 1 12 7.6Z"/>',
  expand: '<path d="M4 4h7v2H7.4l3.6 3.6-1.4 1.4L6 7.4V11H4V4Zm16 16h-7v-2h3.6l-3.6-3.6 1.4-1.4 3.6 3.6V13h2v7ZM20 4v7h-2V7.4l-3.6 3.6-1.4-1.4L16.6 6H13V4h7ZM4 20v-7h2v3.6l3.6-3.6 1.4 1.4L7.4 18H11v2H4Z"/>',
  condense: '<path d="M9.6 10.6 4 5h2.2l4.2 4.2 1.4-1.4v4.6H7.2l1.4-1.4-.2-.2-4.2-4.2H6.4l4.6 4.6-1.4 1.4ZM14.4 13.4 20 19h-2.2l-4.2-4.2-1.4 1.4v-4.6h4.6l-1.4 1.4.2.2 4.2 4.2h-2.2l-4.6-4.6 1.4-1.4Z"/>',
  extract: '<path d="M3 4h18v2H3V4Zm0 5h12v2H3V9Zm0 5h18v2H3v-2Zm0 5h12v2H3v-2Z"/>',
  clean: '<path d="m15.5 3 5.5 5.5-3 3-5.5-5.5 3-3ZM9.8 8.7 19 17.9 17.9 19 8.7 9.8l1.1-1.1ZM3 21l2.5-5.5L8 18 3 21Z"/>',
  ocr: '<path d="M4 4h6v2H6v4H4V4Zm10 0h6v6h-2V6h-4V4ZM4 14h2v4h4v2H4v-6Zm14 0h2v6h-6v-2h4v-4Z"/><path d="M8 10h8v2H8v-2Zm0 3h6v2H8v-2Z"/>',
  compliance: '<path d="M12 2 4 5v6c0 5 3.4 9.4 8 11 4.6-1.6 8-6 8-11V5l-8-3Zm-1.4 13.6-3.1-3.1 1.4-1.4 1.7 1.7 4-4 1.4 1.4-5.4 5.4Z"/>'
};

const PRODUCTS = {
  doc: {
    name: 'Spire.Doc',
    sample: { file: 'sample.docx', kind: '· Word document (.docx)' },
    actions: [
      // The built-in Doc sample is in English, so Chinese is the useful default target.
      { key: 'translate',   label: 'Translate',  sub: 'Translate the whole document', icon: 'translate',   params: ['language'], lang: 'SimplifiedChinese' },
      { key: 'desensitize', label: 'Redact',     sub: 'Mask phones, emails and IDs',  icon: 'desensitize', params: ['rulesOnly'] },
      { key: 'extract',     label: 'Extract',    sub: 'Pull fields by question',      icon: 'extract',     params: ['questions'], text: true },
      { key: 'compliance',  label: 'Compliance', sub: 'Contract review',       icon: 'compliance',  params: ['rules'], text: true }
    ]
  },
  pdf: {
    name: 'Spire.PDF',
    sample: { file: 'sample.pdf', kind: '· PDF document (.pdf)' },
    actions: [
      { key: 'translate',   label: 'Translate',  sub: 'Bilingual, original kept',     icon: 'translate',   params: ['language'], lang: 'SimplifiedChinese' },
      { key: 'desensitize', label: 'Redact',     sub: 'Mask phones, emails and IDs',  icon: 'desensitize', params: ['rulesOnly'] },
      { key: 'extract',     label: 'Extract',    sub: 'Pull fields by question',      icon: 'extract',     params: ['questions'], text: true },
      { key: 'compliance',  label: 'Compliance', sub: 'Contract review',       icon: 'compliance',  params: ['rules'], text: true }
    ]
  },
  xls: {
    name: 'Spire.XLS',
    sample: { file: 'sample.xlsx', kind: '· Excel workbook (.xlsx)' },
    actions: [
      { key: 'translate',   label: 'Translate',  sub: 'Translate cell text',          icon: 'translate',   params: ['language'], lang: 'SimplifiedChinese' },
      { key: 'desensitize', label: 'Redact',     sub: 'Mask in place, no copy sheet', icon: 'desensitize', params: ['rulesOnly'] },
      { key: 'clean',       label: 'Clean data', sub: 'Fix typos and formats',        icon: 'clean',       params: ['mode'] },
      { key: 'ocrfill',     label: 'Fill from image', sub: 'OCR a table photo into a new sheet', icon: 'ocr',  params: ['image'] },
      { key: 'extract',     label: 'Extract',    sub: 'Pull fields by question',      icon: 'extract',     params: ['questions'], text: true }
    ]
  },
  ppt: {
    name: 'Spire.Presentation',
    sample: { file: 'sample.pptx', kind: '· PowerPoint deck (.pptx)' },
    actions: [
      { key: 'translate',   label: 'Translate',  sub: 'Translate the whole deck',     icon: 'translate',   params: ['language'], lang: 'SimplifiedChinese' },
      { key: 'desensitize', label: 'Redact',     sub: 'Mask body text and notes',     icon: 'desensitize', params: ['rulesOnly'] },
      { key: 'extract',     label: 'Extract',    sub: 'Pull fields by question',      icon: 'extract',     params: ['questions'], text: true },
      { key: 'expand',      label: 'Expand',     sub: 'Lengthen the main body text',  icon: 'expand',      params: ['strength'] },
      { key: 'condense',    label: 'Condense',   sub: 'Tighten the main body text',   icon: 'condense',    params: ['strength'] },
      { key: 'notes',       label: 'Notes',      sub: 'Write speaker notes per slide', icon: 'notes',      params: [] }
    ]
  }
};

const LICENSE_TARGETS = [
  ['doc', 'Doc'],
  ['xls', 'XLS'],
  ['pdf', 'PDF'],
  ['ppt', 'Presentation'],
  ['office', 'Office']
];

const state = {
  product: 'doc',
  action: null,
  jobId: null,
  timer: null,
  startedAt: 0,
  licenseTarget: 'doc',
  licensed: { doc: false, xls: false, pdf: false, ppt: false }
};

const $ = (sel) => document.querySelector(sel);

function svg(paths) {
  return `<svg viewBox="0 0 24 24" aria-hidden="true">${paths}</svg>`;
}

/* ------------------------------------------------------------- rendering */

function renderTabs() {
  const tabs = $('#tabs');
  tabs.innerHTML = '';
  for (const [key, meta] of Object.entries(PRODUCTS)) {
    const btn = document.createElement('button');
    btn.className = 'tab' + (key === state.product ? ' active' : '');
    btn.type = 'button';
    btn.role = 'tab';
    btn.setAttribute('aria-selected', key === state.product ? 'true' : 'false');
    btn.textContent = meta.name;
    btn.onclick = () => switchProduct(key);
    tabs.appendChild(btn);
  }
}

function renderActions() {
  const box = $('#actions');
  box.innerHTML = '';
  const actions = PRODUCTS[state.product].actions;
  box.classList.toggle('cols-2', actions.length <= 4);
  for (const action of actions) {
    const btn = document.createElement('button');
    btn.className = 'action-btn';
    btn.type = 'button';
    btn.innerHTML =
      `<span class="action-icon">${svg(ICONS[action.icon] || ICONS.extract)}</span>` +
      `<span class="action-text"><span class="action-title">${action.label}</span>` +
      `<span class="action-sub">${action.sub}</span></span>`;
    btn.onclick = () => openModal(action);
    box.appendChild(btn);
  }
}

function switchProduct(key) {
  state.product = key;
  if (state.licenseTarget !== 'office') state.licenseTarget = key;
  renderTabs();
  renderActions();
  renderLicense();
  renderSample();
}

/* Every product runs on its own built-in sample from the Data folder; the filename links to
   its download so a visitor can open the document and see what is processed. */
function renderSample() {
  const sample = PRODUCTS[state.product].sample;
  const link = $('#sampleName');
  link.textContent = sample.file;
  link.href = `/api/sample/${state.product}`;
  link.setAttribute('download', sample.file);
  $('#sampleKind').textContent = sample.kind;
}

/* ------------------------------------------------------------- license UI */

function renderLicense() {
  const box = $('#licenseProducts');
  box.innerHTML = '';
  for (const [key, label] of LICENSE_TARGETS) {
    const btn = document.createElement('button');
    btn.type = 'button';
    const licensed = key === 'office'
      ? Object.values(state.licensed).every(Boolean)
      : !!state.licensed[key];
    btn.className = 'seg-btn' +
      (key === state.licenseTarget ? ' active' : '') +
      (licensed ? ' licensed' : '');
    btn.textContent = label;
    btn.title = licensed ? `${label}: license applied` : `${label}: no license key`;
    btn.onclick = () => {
      state.licenseTarget = key;
      renderLicense();
    };
    box.appendChild(btn);
  }
}

async function loadLicense() {
  try {
    const resp = await fetch('/api/license');
    if (!resp.ok) return;
    const data = await resp.json();
    state.licensed = Object.assign(state.licensed, data.licensed || {});
    renderLicense();
  } catch {
    /* the license bar is optional; ignore network hiccups here */
  }
}

async function applyLicense() {
  const keyInput = $('#licenseKey');
  const key = keyInput.value.trim();
  const status = $('#licenseStatus');

  if (!key) {
    status.className = 'license-status err';
    status.textContent = 'Paste a license key first.';
    return;
  }

  const btn = $('#licenseApply');
  btn.disabled = true;
  try {
    const resp = await fetch('/api/license', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ product: state.licenseTarget, key })
    });
    const data = await resp.json().catch(() => ({}));
    state.licensed = Object.assign(state.licensed, data.licensed || {});
    renderLicense();

    status.className = 'license-status ' + (data.ok ? 'ok' : 'err');
    status.textContent = data.message || (data.ok ? 'License applied.' : 'The key was rejected.');
    if (data.ok) keyInput.value = '';
  } catch (err) {
    status.className = 'license-status err';
    status.textContent = 'Could not reach the server: ' + err.message;
  } finally {
    btn.disabled = false;
  }
}

function bindLicense() {
  $('#licenseApply').onclick = () => applyLicense();
  $('#licenseKey').onkeydown = (e) => { if (e.key === 'Enter') applyLicense(); };
  $('#licenseToggle').onclick = () => {
    const input = $('#licenseKey');
    const hidden = input.type === 'password';
    input.type = hidden ? 'text' : 'password';
    $('#licenseToggle').textContent = hidden ? 'Hide' : 'Show';
  };
}

/* ----------------------------------------------------------- code snippets */

function fileNameForSnippet() {
  return PRODUCTS[state.product].sample.file;
}

function outNameForSnippet(label, ext) {
  const name = fileNameForSnippet();
  const stem = name.replace(/\.[^.]+$/, '');
  return `${stem}_${label}${ext}`;
}

/* The textarea holds a JSON array, but the snippet is C#: drop the surrounding brackets and
   any trailing comma so `new[] { ... }` stays valid C#. */
function questionLines(product, p) {
  const lines = (p.questions || QUESTIONS[product]).trim().split('\n')
    .map((line) => line.trim())
    .filter((line) => line && line !== '[' && line !== ']');
  if (lines.length)
    lines[lines.length - 1] = lines[lines.length - 1].replace(/,\s*$/, '');
  return lines.map((line) => '    ' + line).join('\n');
}

function buildSnippet(product, action, p) {
  const input = fileNameForSnippet();
  const lang = p.language || action.lang || 'English';
  const rulesOnly = p.rulesOnly === undefined ? true : p.rulesOnly;

  if (product === 'doc') {
    const head = `using Spire.Doc;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Doc;

var document = new Document();
document.LoadFromFile("${input}");
`;
    if (action.key === 'translate') return head + `
var result = await document.TranslateAsync(TranslateLanguage.${lang});

document.SaveToFile("${outNameForSnippet('translated', '.docx')}", FileFormat.Docx2016);`;
    if (action.key === 'desensitize') return head + `
var result = await document.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = ${rulesOnly}
});

document.SaveToFile("${outNameForSnippet('redacted', '.docx')}", FileFormat.Docx2016);`;
    if (action.key === 'extract') return head + `
var spec = InspectionSpec.From(new[]
{
${questionLines('doc', p)}
});

var result = await document.ExtractFieldsAsync(spec);

foreach (var field in result.Fields)
    Console.WriteLine($"{field.Key} = {field.Value}");`;
    if (action.key === 'compliance') return head + `
// compliance.rules.json
${(p.rules || DEFAULT_RULES).split('\n').map((l) => '// ' + l).join('\n')}

var result = await document.ReviewComplianceAsync(new ComplianceOptions
{
    RulesPath = "compliance.rules.json",
    IncludeConforming = true
});

foreach (var f in result.Findings)
    Console.WriteLine($"{f.Key} = {f.Value}");`;
  }

  if (product === 'pdf') {
    const head = `using Spire.Pdf;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Pdf;

var pdf = new PdfDocument();
pdf.LoadFromFile("${input}");
`;
    if (action.key === 'translate') return head + `
var result = await pdf.TranslateAsync(TranslateLanguage.${lang});

// Bilingual layout: the original text stays, the translation is drawn beneath it.
pdf.SaveToFile("${outNameForSnippet('translated', '.pdf')}");`;
    if (action.key === 'desensitize') return head + `
var result = await pdf.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = ${rulesOnly}
});

pdf.SaveToFile("${outNameForSnippet('redacted', '.pdf')}");`;
    if (action.key === 'extract') return head + `
var spec = InspectionSpec.From(new[]
{
${questionLines('pdf', p)}
});

var result = await pdf.ExtractFieldsAsync(spec);

foreach (var finding in result.Findings)
    Console.WriteLine($"{finding.Key} = {finding.Value}");`;
    if (action.key === 'compliance') return head + `
${(p.rules || DEFAULT_RULES).split('\n').map((l) => '// ' + l).join('\n')}

var result = await pdf.ReviewComplianceAsync(new ComplianceOptions
{
    RulesPath = "compliance.rules.json",
    IncludeConforming = true
});

foreach (var finding in result.Findings)
    Console.WriteLine($"{finding.Key} = {finding.Value}");`;
  }

  if (product === 'xls') {
    const head = `using Spire.Xls;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Xls;

var workbook = new Workbook();
workbook.LoadFromFile("${input}");
`;
    if (action.key === 'translate') return head + `
var result = await workbook.TranslateAsync(TranslateLanguage.${lang});

workbook.SaveToFile("${outNameForSnippet('translated', '.xlsx')}", ExcelVersion.Version2016);`;
    if (action.key === 'desensitize') return head + `
// The default Target.Copy adds a "_redacted" sheet; edit the original table in place.
var result = await workbook.DesensitizeAsync(new DesensitizeOptions
{
    Target = DesensitizeTarget.InPlace,
    RulesOnly = ${rulesOnly}
});

workbook.SaveToFile("${outNameForSnippet('redacted', '.xlsx')}", ExcelVersion.Version2016);`;
    if (action.key === 'clean') return head + `
var result = await workbook.CleanAsync(new AiCleanOptions
{
    Mode = AiCleanMode.${p.mode || 'Deep'},
    OutputPath = "${outNameForSnippet('cleaned', '.xlsx')}"
});

Console.WriteLine($"Corrected {result.Counters.CorrectionsApplied} cells");`;
    if (action.key === 'ocrfill') return head + `
// The recognised table goes into a brand-new worksheet, so the data already in
// the workbook is left untouched.
var sheet = workbook.Worksheets.Add("addSheet");

// LastRow / LastColumn report the sheet limit (1048576 / 16384) on an empty sheet.
// The range is only an upper bound: recognised cells outside it are dropped
// ("Ocr.Fill.CroppedCells"), everything inside it is written — no counting by hand.
var block = sheet.Range[1, 1, sheet.LastRow, sheet.LastColumn];

var targets = new[]
{
    new XlsOcrTarget(new PageImage("sample.png", 0), block)
};

var result = await workbook.OcrFillAsync(targets, new OcrFillOptions
{
    OverwriteExistingCells = false   // keep anything already sitting in the target cells
});

workbook.SaveToFile("${outNameForSnippet('ocrfilled', '.xlsx')}", ExcelVersion.Version2016);`;
    if (action.key === 'extract') return head + `
var spec = InspectionSpec.From(new[]
{
${questionLines('xls', p)}
});

var result = await workbook.ExtractFieldsAsync(spec);

foreach (var finding in result.Findings)
    Console.WriteLine($"{finding.Key} = {finding.Value}");`;
  }

  if (product === 'ppt') {
    const head = `using Spire.Presentation;
using Spire.Office.EdgeAI;
using Spire.Office.EdgeAI.Presentation;

var deck = new Presentation();
deck.LoadFromFile("${input}");
`;
    if (action.key === 'translate') return head + `
var result = await deck.TranslateAsync(TranslateLanguage.${lang},
    new PptTranslateOptions { AutoFitText = true });

deck.SaveToFile("${outNameForSnippet('translated', '.pptx')}", FileFormat.Pptx2016);`;
    if (action.key === 'notes') return head + `
var result = await deck.GenerateNotesAsync(new PptNotesOptions
{
    Apply = true,
    NoteTargetMinimum = 40,
    NoteTargetMaximum = 300
});

deck.SaveToFile("${outNameForSnippet('notes', '.pptx')}", FileFormat.Pptx2016);`;
    if (action.key === 'desensitize') return head + `
var result = await deck.DesensitizeAsync(new PptDesensitizeOptions
{
    Apply = true,
    IncludeNotes = true,
    RulesOnly = ${rulesOnly}
});

deck.SaveToFile("${outNameForSnippet('redacted', '.pptx')}", FileFormat.Pptx2016);`;
    if (action.key === 'expand' || action.key === 'condense') {
      const method = action.key === 'expand' ? 'ExpandAsync' : 'CondenseAsync';
      return head + `
// The shape to rewrite: the first shape of the first slide.
var body = (IAutoShape)deck.Slides[0].Shapes[0];

var result = await deck.${method}(new[] { body }, new PptRewriteOptions
{
    Strength = PptRewriteStrength.${p.strength || 'Standard'}
});

deck.SaveToFile("${outNameForSnippet(action.key === 'expand' ? 'expanded' : 'condensed', '.pptx')}", FileFormat.Pptx2016);`;
    }
    if (action.key === 'extract') return head + `
var spec = InspectionSpec.From(new[]
{
${questionLines('ppt', p)}
});

// PPT extraction runs per shape and reports to Result.Findings.
var result = await deck.ExtractFieldsAsync(spec);

foreach (var finding in result.Result.Findings)
    Console.WriteLine($"{finding.Key} = {finding.Value}");`;
  }

  return '// No sample available for this combination.';
}

/* ------------------------------------------------------------ highlighting */

function escapeHtml(text) {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/* Single pass over the source so the markup we insert can never match a later rule
   (chained .replace() calls used to mangle `class="cm"` into a highlighted string). */
const CODE_TOKEN = /(\/\/[^\n]*)|("(?:[^"\\]|\\.)*")|\b(var|new|await|async|return|foreach|in|using|public|static|void|string|int|bool|true|false|null)\b|\b([A-Z][A-Za-z0-9_]*)\b/g;

function highlight(code) {
  let out = '';
  let last = 0;
  let m;
  CODE_TOKEN.lastIndex = 0;
  while ((m = CODE_TOKEN.exec(code)) !== null) {
    out += escapeHtml(code.slice(last, m.index));
    const [all, comment, str, kw, ty] = m;
    if (comment) out += `<span class="cm">${escapeHtml(comment)}</span>`;
    else if (str) out += `<span class="str">${escapeHtml(str)}</span>`;
    else if (kw) out += `<span class="kw">${kw}</span>`;
    else out += `<span class="ty">${ty}</span>`;
    last = m.index + all.length;
  }
  return out + escapeHtml(code.slice(last));
}

/* -------------------------------------------------------------------- modal */

function openModal(action) {
  state.action = action;
  state.jobId = null;
  clearInterval(state.timer);

  $('#modalTitle').textContent = `${PRODUCTS[state.product].name} · ${action.label}`;
  $('#statusDot').className = 'dot';
  $('#statusText').textContent = 'Ready';
  $('#statusElapsed').textContent = '';
  $('#runBtn').disabled = false;
  $('#runBtn').textContent = 'Run';
  $('#resultBlock').classList.add('hidden');
  $('#errorBlock').classList.add('hidden');
  $('#resultPreview').classList.add('hidden');
  $('#licenseWarn').classList.add('hidden');

  renderParams(action);
  updateCode();
  $('#modalMask').classList.remove('hidden');
}

function closeModal() {
  clearInterval(state.timer);
  $('#modalMask').classList.add('hidden');
}

function renderParams(action) {
  const box = $('#params');
  box.innerHTML = '';

  if (!action.params || action.params.length === 0) {
    $('#paramsBlock').classList.add('hidden');
    return;
  }
  $('#paramsBlock').classList.remove('hidden');

  for (const name of action.params) {
    if (name === 'language') {
      box.appendChild(buildSelect('language', 'Target language', LANGUAGES, action.lang || 'English'));
    } else if (name === 'mode') {
      box.appendChild(buildSelect('mode', 'Clean mode',
        [['Deep', 'Deep — column by column, slower but accurate'], ['Fast', 'Fast — quicker, better for large sheets']], 'Deep'));
    } else if (name === 'strength') {
      box.appendChild(buildSelect('strength', 'Strength',
        [['Light', 'Light'], ['Standard', 'Standard'], ['Strong', 'Strong']], 'Standard'));
    } else if (name === 'rulesOnly') {
      const wrap = document.createElement('label');
      wrap.className = 'checkbox';
      wrap.innerHTML = '<input type="checkbox" id="rulesOnly" checked /> Local rules only (fast, no model call)';
      wrap.onchange = updateCode;
      box.appendChild(wrap);
    } else if (name === 'questions') {
      box.appendChild(buildTextarea('questions',
        'Extraction questions (JSON; multi = true allows several values per key)',
        QUESTIONS[state.product] || QUESTIONS.doc));
    } else if (name === 'rules') {
      box.appendChild(buildTextarea('rules', 'Compliance rules (JSON, root key "rules")', DEFAULT_RULES));
    } else if (name === 'image') {
      // Read-only: the table image is bundled with the demo, so nothing is uploaded.
      const wrap = document.createElement('div');
      wrap.className = 'field';
      wrap.innerHTML = '<label>Table image</label>';

      const row = document.createElement('div');
      row.className = 'file-picker';

      const chosen = document.createElement('span');
      chosen.className = 'file-name';
      chosen.textContent = 'sample.png (built-in)';

      row.appendChild(chosen);
      wrap.appendChild(row);
      const hint = document.createElement('p');
      hint.className = 'field-hint';
      hint.textContent = 'The bundled table image from the Data folder. The recognised cells are written starting at A1.';
      wrap.appendChild(hint);
      box.appendChild(wrap);
    }
  }
}

function buildSelect(id, label, items, value) {
  const wrap = document.createElement('div');
  wrap.className = 'field';
  wrap.innerHTML = `<label for="${id}">${label}</label>`;
  const select = document.createElement('select');
  select.id = id;
  for (const [v, text] of items) {
    const opt = document.createElement('option');
    opt.value = v;
    opt.textContent = text;
    if (v === value) opt.selected = true;
    select.appendChild(opt);
  }
  select.onchange = updateCode;
  wrap.appendChild(select);
  return wrap;
}

function buildTextarea(id, label, value) {
  const wrap = document.createElement('div');
  wrap.className = 'field';
  wrap.innerHTML = `<label for="${id}">${label}</label>`;
  const area = document.createElement('textarea');
  area.id = id;
  area.value = value;
  area.oninput = updateCode;
  wrap.appendChild(area);
  return wrap;
}

function readParams() {
  const p = {};
  const language = $('#language');
  const mode = $('#mode');
  const strength = $('#strength');
  const rulesOnly = $('#rulesOnly');
  const questions = $('#questions');
  const rules = $('#rules');

  if (language) p.language = language.value;
  if (mode) p.mode = mode.value;
  if (strength) p.strength = strength.value;
  if (rulesOnly) p.rulesOnly = rulesOnly.checked;
  if (questions) p.questions = questions.value;
  if (rules) p.rules = rules.value;
  return p;
}

function updateCode() {
  if (!state.action) return;
  const code = buildSnippet(state.product, state.action, readParams());
  $('#codeBlock').innerHTML = highlight(code);
}

/* -------------------------------------------------------------- execution */

async function startJob() {
  const btn = $('#runBtn');
  btn.disabled = true;
  btn.textContent = 'Running…';

  $('#resultBlock').classList.add('hidden');
  $('#errorBlock').classList.add('hidden');
  setStatus('running', 'Processing… the first call starts the local inference server (30–120 s)');

  // The server picks the built-in sample from the product; nothing is uploaded from here.
  const fd = new FormData();
  fd.append('product', state.product);
  fd.append('action', state.action.key);

  const p = readParams();
  for (const key of ['language', 'questions', 'rules', 'mode', 'strength']) {
    if (p[key] !== undefined) fd.append(key, p[key]);
  }
  if (p.rulesOnly !== undefined) fd.append('rulesOnly', p.rulesOnly ? 'true' : 'false');

  try {
    const resp = await fetch('/api/run', { method: 'POST', body: fd });
    if (!resp.ok) {
      const body = await resp.json().catch(() => ({}));
      throw new Error(body.error || `Request failed (${resp.status})`);
    }
    const { jobId } = await resp.json();
    state.jobId = jobId;
    state.startedAt = Date.now();
    clearInterval(state.timer);
    state.timer = setInterval(pollJob, 900);
  } catch (err) {
    fail(err.message, err.stack || '');
  }
}

async function pollJob() {
  if (!state.jobId) return;
  const elapsed = ((Date.now() - state.startedAt) / 1000).toFixed(0);
  $('#statusElapsed').textContent = `${elapsed} s`;

  let job;
  try {
    const resp = await fetch(`/api/job/${state.jobId}`);
    if (!resp.ok) throw new Error('The job has expired.');
    job = await resp.json();
  } catch (err) {
    fail(err.message, '');
    return;
  }

  if (job.state === 'done') {
    clearInterval(state.timer);
    setStatus('done', `Done in ${(job.elapsedMs / 1000).toFixed(1)} s`);
    showResult(job);
  } else if (job.state === 'failed') {
    clearInterval(state.timer);
    setStatus('failed', 'Failed');
    const firstLine = (job.error || 'Unknown error').split('\n')[0];
    fail(firstLine, job.error || '');
  }
}

function showResult(job) {
  // Token usage and per-run warnings stay in the downloaded .txt report; the dialog shows
  // only the generated file, so long DocRunSplitMidWord-style lists never flood this panel.
  const meta = [];
  if (job.extra) meta.push(escapeHtml(job.extra));
  meta.push(`File: <b>${escapeHtml(job.fileName || '')}</b>`);

  $('#resultMeta').innerHTML = meta.join('<br/>');
  if (job.preview) {
    $('#resultPreview').textContent = job.preview;
    $('#resultPreview').classList.remove('hidden');
  } else {
    $('#resultPreview').classList.add('hidden');
  }

  // The license warning only appears for a product with no key applied.
  $('#licenseWarn').classList.toggle('hidden', job.licensed === true);

  const link = $('#downloadBtn');
  link.href = job.downloadUrl;
  link.setAttribute('download', job.fileName || '');

  $('#resultBlock').classList.remove('hidden');
  $('#runBtn').disabled = false;
  $('#runBtn').textContent = 'Run again';

  // The code block and the options can push the result below the fold.
  $('#resultBlock').scrollIntoView({ block: 'nearest' });

  // Trigger one download automatically; the button stays for repeat saves.
  const a = document.createElement('a');
  a.href = job.downloadUrl;
  a.download = job.fileName || '';
  document.body.appendChild(a);
  a.click();
  a.remove();
}

function setStatus(kind, text) {
  $('#statusDot').className = 'dot ' + kind;
  $('#statusText').textContent = text;
  if (kind === 'running') $('#statusElapsed').textContent = '0 s';
}

function fail(message, detail) {
  setStatus('failed', 'Failed');
  $('#runBtn').disabled = false;
  $('#runBtn').textContent = 'Run again';
  $('#errorText').textContent = message;
  $('#errorDetail').textContent = detail || message;
  $('#errorBlock').classList.remove('hidden');
}

/* ------------------------------------------------------------------ init */

function init() {
  renderTabs();
  renderActions();
  renderSample();
  bindLicense();
  renderLicense();
  loadLicense();

  $('#modalClose').onclick = closeModal;
  $('#modalMask').onclick = (e) => { if (e.target === $('#modalMask')) closeModal(); };
  $('#runBtn').onclick = startJob;

  $('#copyCode').onclick = async () => {
    const text = $('#codeBlock').textContent;
    try {
      await navigator.clipboard.writeText(text);
      $('#copyCode').textContent = 'Copied';
      setTimeout(() => ($('#copyCode').textContent = 'Copy'), 1500);
    } catch {
      alert('Copy failed — please select the code manually.');
    }
  };

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeModal();
  });
}

init();
