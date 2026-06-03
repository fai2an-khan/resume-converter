// ── Element refs ──
const dropZone          = document.getElementById('dropZone');
const browseBtn         = document.getElementById('browseBtn');
const fileInput         = document.getElementById('fileInput');
const fileName          = document.getElementById('fileName');
const convertBtn        = document.getElementById('convertBtn');
const btnText           = document.getElementById('btnText');
const btnSpinner        = document.getElementById('btnSpinner');
const errorBox          = document.getElementById('errorBox');
const errorMsg          = document.getElementById('errorMsg');
const stepsView         = document.getElementById('stepsView');
const processingView    = document.getElementById('processingView');
const successView       = document.getElementById('successView');
const successName       = document.getElementById('successName');
const successTemplate   = document.getElementById('successTemplate');
const downloadBtn       = document.getElementById('downloadBtn');
const convertAnotherBtn = document.getElementById('convertAnotherBtn');
const procSteps = [
  document.getElementById('proc1'),
  document.getElementById('proc2'),
  document.getElementById('proc3'),
  document.getElementById('proc4'),
];

// ── State ──
let selectedFile     = null;
let selectedTemplate = 'contractor';
let stepAnimActive   = false;

const TEMPLATE_LABELS = {
  contractor: 'Contractor Connect',
  amd:        'AMD Template',
  leadsoc:    'LeadSoc Template',
};

// ── Template card selection ──
document.querySelectorAll('.tcard').forEach(card => {
  card.addEventListener('click', () => {
    document.querySelectorAll('.tcard').forEach(c => c.classList.remove('selected'));
    card.classList.add('selected');
    selectedTemplate = card.dataset.template;
  });
});

// ── File input ──
browseBtn.addEventListener('click', e => { e.stopPropagation(); fileInput.value = ''; fileInput.click(); });
fileInput.addEventListener('change', () => { if (fileInput.files?.[0]) selectFile(fileInput.files[0]); });
dropZone.addEventListener('click',   e => { if (e.target === browseBtn) return; fileInput.value = ''; fileInput.click(); });
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('dragover'); });
dropZone.addEventListener('dragleave', e => { e.preventDefault(); dropZone.classList.remove('dragover'); });
dropZone.addEventListener('drop', e => {
  e.preventDefault(); dropZone.classList.remove('dragover');
  if (e.dataTransfer.files?.[0]) selectFile(e.dataTransfer.files[0]);
});

function selectFile(file) {
  hideError();
  if (!file.name.toLowerCase().endsWith('.pdf')) {
    showError('Only PDF files are supported. Please upload a .pdf file.');
    return;
  }
  if (file.size > 10 * 1024 * 1024) { showError('File too large. Max 10MB.'); return; }
  selectedFile = file;
  fileName.textContent = '📎 ' + file.name;
  fileName.style.color = '#4ade80';
  convertBtn.disabled  = false;
}

// ── Convert ──
convertBtn.addEventListener('click', async () => {
  if (!selectedFile) return;
  hideError();
  setLoading(true);
  showView('processing');
  stepAnimActive = true;
  animateSteps();

  const fd = new FormData();
  fd.append('resume', selectedFile);
  fd.append('template', selectedTemplate);

  try {
    const resp   = await fetch('/convert', { method: 'POST', body: fd });
    const result = await resp.json();
    stepAnimActive = false;

    if (!resp.ok || result.error) {
      setLoading(false); showView('steps');
      showError(result.error || 'Something went wrong. Please try again.');
      return;
    }

    procSteps.forEach(s => { s.classList.remove('dim'); s.classList.add('done'); });
    await delay(700);

    setLoading(false);
    successName.textContent     = result.name ? `✅ Converted: ${result.name}` : '✅ Conversion complete!';
    successTemplate.textContent = `Template: ${TEMPLATE_LABELS[result.template] || result.template}`;
    downloadBtn.href            = `/download/${result.download_id}`;
    showView('success');

  } catch (err) {
    stepAnimActive = false; setLoading(false); showView('steps');
    showError('Network error. Make sure the server is running.');
  }
});

// ── Convert Another ──
convertAnotherBtn.addEventListener('click', () => {
  selectedFile = null; fileInput.value = '';
  fileName.textContent = 'No file selected'; fileName.style.color = '#6c63ff';
  convertBtn.disabled = true; hideError(); showView('steps');
});

// ── Helpers ──
function setLoading(on) {
  convertBtn.disabled = on;
  btnSpinner.classList.toggle('hidden', !on);
  btnText.textContent = on ? 'Converting...' : 'Convert Resume';
}
function showView(v) {
  stepsView.classList.add('hidden');
  processingView.classList.add('hidden');
  successView.classList.add('hidden');
  if (v === 'steps')      stepsView.classList.remove('hidden');
  if (v === 'processing') processingView.classList.remove('hidden');
  if (v === 'success')    successView.classList.remove('hidden');
}
function showError(msg) { errorMsg.textContent = msg; errorBox.classList.remove('hidden'); }
function hideError()    { errorBox.classList.add('hidden'); }
function delay(ms)      { return new Promise(r => setTimeout(r, ms)); }

async function animateSteps() {
  procSteps.forEach(s => { s.classList.add('dim'); s.classList.remove('done'); });
  procSteps[0].classList.remove('dim');
  const timings = [1500, 4000, 7000, 10000];
  for (let i = 0; i < procSteps.length; i++) {
    if (!stepAnimActive) break;
    await delay(timings[i]);
    if (!stepAnimActive) break;
    procSteps[i].classList.add('done');
    if (i + 1 < procSteps.length) procSteps[i+1].classList.remove('dim');
  }
}
