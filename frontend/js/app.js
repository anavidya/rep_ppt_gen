// js/app.js
// OceanForge Comms Tool — main application logic

const API = 'http://localhost:8000';

let selectedOutputType = null;
let selectedFile       = null;
let outputTypes        = [];
let templates          = [];

// ── Init ──────────────────────────────────────────────────────────────────────

async function init() {
  await loadConfig();
  setupUploadArea();
}

async function loadConfig() {
  try {
    const res  = await fetch(`${API}/api/config`);
    const data = await res.json();

    outputTypes = data.output_types || [];
    templates   = data.templates    || [];

    renderOutputTypes();
    // renderTemplateSelect is called inside selectOutputType → renderOutputTypes
  } catch (err) {
    showError('Could not connect to backend. Make sure the server is running.');
  }
}

// ── Output type cards ─────────────────────────────────────────────────────────

function renderOutputTypes() {
  const grid = document.getElementById('outputGrid');
  grid.innerHTML = '';

  outputTypes.forEach((type, idx) => {
    const card = document.createElement('div');
    card.className = 'output-card' + (idx === 0 ? ' selected' : '');
    card.dataset.id = type.id;
    card.innerHTML = `
      <div class="output-icon">${type.icon}</div>
      <div class="output-name">${type.name}</div>
      <div class="output-desc">${type.description}</div>
    `;
    card.addEventListener('click', () => selectOutputType(card, type));
    grid.appendChild(card);
  });

  // Select first by default
  if (outputTypes.length > 0) {
    selectOutputType(grid.firstChild, outputTypes[0]);
  }
}

function selectOutputType(el, type) {
  document.querySelectorAll('.output-card').forEach(c => c.classList.remove('selected'));
  el.classList.add('selected');
  selectedOutputType = type;

  // Update audience options
  renderAudienceSelect(type.audiences || []);

  // Filter template dropdown and label to match output type
  document.getElementById('templateLabel').textContent =
    type.id === 'report'      ? 'Report template' :
    type.id === 'infographic' ? 'Theme'            :
    'Brand template';
  renderTemplateSelect(type.id);

  // Update slide count range
  const range        = type.slide_range || {};
  const slidesField  = document.getElementById('slidesField');
  const nSlidesInput = document.getElementById('nSlides');
  nSlidesInput.min   = range.min     || 1;
  nSlidesInput.max   = range.max     || 20;
  nSlidesInput.value = range.default || 5;

  // Grey out slides field for types where slide count is not applicable
  const greySlides = type.hide_slide_count || type.id === 'report' || type.id === 'infographic';
  slidesField.style.display  = '';
  nSlidesInput.disabled      = greySlides;
  nSlidesInput.style.opacity = greySlides ? '0.4' : '';
  nSlidesInput.title         = greySlides ? 'Not applicable for this output type' : '';
    
}

function renderAudienceSelect(audiences) {
  const select = document.getElementById('audienceSelect');
  select.innerHTML = '';
  audiences.forEach(a => {
    const opt = document.createElement('option');
    opt.value       = a.id;
    opt.textContent = a.name;
    opt.title       = a.description;
    select.appendChild(opt);
  });
}

function renderTemplateSelect(outputTypeId) {
  const select = document.getElementById('templateSelect');
  select.disabled = false;
  select.innerHTML = '';

  // Infographic uses a built-in ocean theme — no external template needed
  if (outputTypeId === 'infographic') {
    const opt = document.createElement('option');
    opt.value       = 'infographic';
    opt.textContent = '🌊 Ocean theme (built-in)';
    select.appendChild(opt);
    select.value    = 'infographic';
    select.disabled = true;
    return;
  }

  select.innerHTML = '<option value="">-- select template --</option>';
  const isDocx = outputTypeId === 'report';
  const filtered = templates.filter(t => {
    if (t.for)      return t.for === outputTypeId;
    if (t.doc_type) return isDocx ? t.doc_type === 'docx' : t.doc_type !== 'docx';
    return isDocx
      ? t.name.toLowerCase().includes('report')
      : !t.name.toLowerCase().includes('report');
  });

  filtered.forEach(t => {
    const opt = document.createElement('option');
    opt.value       = t.name;
    opt.textContent = t.name;
    select.appendChild(opt);
  });
  if (filtered.length === 1) select.value = filtered[0].name;
}

// ── Upload area ───────────────────────────────────────────────────────────────

function setupUploadArea() {
  const area  = document.getElementById('uploadArea');
  const input = document.getElementById('fileInput');

  input.addEventListener('change', e => handleFileSelect(e.target.files[0]));

  area.addEventListener('dragover',  e => { e.preventDefault(); area.classList.add('dragover'); });
  area.addEventListener('dragleave', ()  => area.classList.remove('dragover'));
  area.addEventListener('drop', e => {
    e.preventDefault();
    area.classList.remove('dragover');
    if (e.dataTransfer.files[0]) handleFileSelect(e.dataTransfer.files[0]);
  });
}

function handleFileSelect(file) {
  if (!file) return;
  selectedFile = file;
  document.getElementById('uploadFilename').textContent = '📎 ' + file.name;
}

// ── Generate ──────────────────────────────────────────────────────────────────

async function generate() {
  const content     = document.getElementById('contentText').value.trim();
  const brandName   = document.getElementById('templateSelect').value;
  const audience    = document.getElementById('audienceSelect').value;
  const nSlides     = parseInt(document.getElementById('nSlides').value);
  const guidelines  = document.getElementById('guidelines').value.trim();

  if (!content && !selectedFile) { showError('Please add some content.'); return; }
  if (!brandName)                 { showError('Please select a brand template.'); return; }
  if (!selectedOutputType)        { showError('Please select an output type.'); return; }

  setLoading(true);
  hideResult();
  hideError();
  setStatus('Reading your content...');

  try {
    const formData = new FormData();
    formData.append('output_type',  selectedOutputType.id);
    formData.append('audience',     audience);
    formData.append('n_slides',     nSlides);
    formData.append('brand_name',   brandName);
    formData.append('content_text', content);
    formData.append('guidelines',   guidelines);
    if (selectedFile) formData.append('file', selectedFile);

    setStatus('AI is structuring your content...');
    const res  = await fetch(`${API}/api/generate`, { method: 'POST', body: formData });
    const data = await res.json();

    if (!res.ok) throw new Error(data.detail || 'Generation failed');

    setStatus('');
    setLoading(false);
    showResult(data);

  } catch (err) {
    setLoading(false);
    setStatus('');
    showError(err.message);
  }
}

// ── Admin modal ───────────────────────────────────────────────────────────────

function openAdmin() {
  document.getElementById('adminModal').classList.add('visible');
}

function closeAdmin() {
  document.getElementById('adminModal').classList.remove('visible');
  document.getElementById('adminStatus').textContent = '';
  document.getElementById('adminStatus').className = 'admin-status';
}

async function uploadTemplate() {
  const name    = document.getElementById('adminName').value.trim();
  const orgName = document.getElementById('adminOrgName').value.trim();
  const file    = document.getElementById('adminFile').files[0];

  if (!name)    { setAdminStatus('Please enter a template name.', 'error'); return; }
  if (!orgName) { setAdminStatus('Please enter an organisation name.', 'error'); return; }
  if (!file)    { setAdminStatus('Please select a .pptx file.', 'error'); return; }

  document.getElementById('btnUpload').disabled = true;
  setAdminStatus('Extracting brand from template...');

  try {
    const formData = new FormData();
    formData.append('name',     name);
    formData.append('org_name', orgName);
    formData.append('file',     file);

    const res  = await fetch(`${API}/api/admin/upload-template`, { method: 'POST', body: formData });
    const data = await res.json();

    if (!res.ok) throw new Error(data.detail || 'Upload failed');

    setAdminStatus(`✅ "${name}" uploaded — ${data.fonts.heading} / ${data.fonts.body}`, 'success');
    await loadConfig();  // refresh template list

  } catch (err) {
    setAdminStatus('Error: ' + err.message, 'error');
  } finally {
    document.getElementById('btnUpload').disabled = false;
  }
}

function setAdminStatus(msg, type = '') {
  const el = document.getElementById('adminStatus');
  el.textContent = msg;
  el.className = 'admin-status ' + type;
}

// ── UI helpers ────────────────────────────────────────────────────────────────

function showResult(data) {
  document.getElementById('resultTitle').textContent = data.title || 'Your output is ready';
  const countLabel = data.is_report
    ? `${data.slides} sections`
    : `${data.slides} slides`;
  document.getElementById('resultMeta').textContent  =
    `${countLabel} · ${selectedOutputType?.name || ''} · ${document.getElementById('audienceSelect').selectedOptions[0]?.text || ''}`;
  const link    = document.getElementById('downloadLink');
  link.href     = `${API}${data.download_url}`;
  link.download = data.filename;
  document.getElementById('resultCard').classList.add('visible');
}

function hideResult()         { document.getElementById('resultCard').classList.remove('visible'); }
function showError(msg)       { const e = document.getElementById('errorMsg'); e.textContent = msg; e.classList.add('visible'); }
function hideError()          { document.getElementById('errorMsg').classList.remove('visible'); }
function setStatus(msg)       { document.getElementById('statusMsg').textContent = msg; }

function setLoading(on) {
  const btn = document.getElementById('generateBtn');
  btn.disabled = on;
  btn.innerHTML = on
    ? '<span>⏳</span> Generating...'
    : '<span>🌊</span> Generate';
  document.getElementById('progressBar').classList.toggle('active', on);
}

document.addEventListener('DOMContentLoaded', init);
