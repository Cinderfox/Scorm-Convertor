let selectedFile = null;
const dropZone = document.getElementById('upload-zone');
const fileInput = document.getElementById('file-input');
const fileDetails = document.getElementById('file-details');
const fileNameEl = document.getElementById('file-name');
const fileSizeEl = document.getElementById('file-size');
const convertBtn = document.getElementById('convert-btn');
const errorBox = document.getElementById('error-box');
const loadingOverlay = document.getElementById('loading-overlay');

['dragenter', 'dragover'].forEach(eventName => {
  dropZone.addEventListener(eventName, (e) => {
    e.preventDefault();
    dropZone.classList.add('dragover');
  }, false);
});

['dragleave', 'drop'].forEach(eventName => {
  dropZone.addEventListener(eventName, (e) => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
  }, false);
});

dropZone.addEventListener('drop', (e) => {
  const files = e.dataTransfer.files;
  if (files.length > 0) validateAndSetFile(files[0]);
});

function triggerFileSelect() { fileInput.click(); }
function handleFileSelect(e) {
  if (e.target.files.length > 0) validateAndSetFile(e.target.files[0]);
}

function validateAndSetFile(file) {
  errorBox.style.display = 'none';
  if (!file.name.toLowerCase().endsWith('.pptx')) {
    showError("Invalid file type. Please select a valid PowerPoint (.pptx) file.");
    return;
  }
  selectedFile = file;
  fileNameEl.textContent = file.name;
  fileSizeEl.textContent = formatBytes(file.size);
  dropZone.style.display = 'none';
  fileDetails.classList.add('show');
  convertBtn.disabled = false;
}

function clearFile(e) {
  if (e) e.stopPropagation();
  selectedFile = null;
  fileInput.value = '';
  fileDetails.classList.remove('show');
  dropZone.style.display = 'flex';
  convertBtn.disabled = true;
}

function formatBytes(bytes, decimals = 2) {
  if (bytes === 0) return '0 Bytes';
  const k = 1024;
  const sizes = ['Bytes', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(decimals)) + ' ' + sizes[i];
}

function showAppDialog({ title = 'Notice', message = '', confirmText = 'OK', cancelText = 'Cancel', isConfirm = false, danger = false } = {}) {
  return new Promise((resolve) => {
    const modal = document.getElementById('app-dialog-modal');
    const titleEl = document.getElementById('app-dialog-title');
    const msgEl = document.getElementById('app-dialog-msg');
    const okBtn = document.getElementById('app-dialog-ok');
    const cancelBtn = document.getElementById('app-dialog-cancel');
    const xBtn = document.getElementById('app-dialog-x');
    if (!modal || !okBtn) { resolve(isConfirm ? false : true); return; }

    titleEl.textContent = title;
    msgEl.textContent = message;
    okBtn.textContent = confirmText;
    okBtn.style.background = danger ? 'linear-gradient(135deg, #ef4444, #dc2626)' : '';
    okBtn.style.color = danger ? '#ffffff' : '';
    okBtn.style.borderColor = danger ? '#ef4444' : '';
    if (cancelBtn) {
      cancelBtn.textContent = cancelText;
      cancelBtn.style.display = isConfirm ? 'inline-flex' : 'none';
    }

    const done = (val) => {
      modal.style.display = 'none';
      document.removeEventListener('keydown', onKey);
      resolve(val);
    };
    const onKey = (e) => {
      if (e.key === 'Escape') done(false);
      else if (e.key === 'Enter') done(true);
    };
    okBtn.onclick = () => done(true);
    if (cancelBtn) cancelBtn.onclick = () => done(false);
    if (xBtn) xBtn.onclick = () => done(false);
    modal.onclick = (e) => { if (e.target === modal) done(false); };
    document.addEventListener('keydown', onKey);
    modal.style.display = 'flex';
    okBtn.focus();
  });
}

function showError(msg) {
  errorBox.textContent = msg;
  errorBox.style.display = 'block';
}

async function startConversion() {
  if (!selectedFile) return;
  loadingOverlay.classList.remove('simple-mode');
  loadingOverlay.classList.add('active');
  errorBox.style.display = 'none';

  const steps = {
    upload: document.getElementById('step-upload'),
    engine: document.getElementById('step-engine'),
    render: document.getElementById('step-render'),
    video: document.getElementById('step-video'),
    finish: document.getElementById('step-finish')
  };
  setStepActive(steps.upload);

  try {
    const arrayBuffer = await selectedFile.arrayBuffer();
    let stage = 0;
    const stageInterval = setInterval(() => {
      stage++;
      if (stage === 1) { setStepCompleted(steps.upload); setStepActive(steps.engine); }
      else if (stage === 3) { setStepCompleted(steps.engine); setStepActive(steps.render); }
      else if (stage === 8) { setStepCompleted(steps.render); setStepActive(steps.video); }
      else if (stage === 12) { setStepCompleted(steps.video); setStepActive(steps.finish); }
    }, 1200);

    const response = await fetch('/upload', {
      method: 'POST',
      headers: { 'X-File-Name': selectedFile.name },
      body: arrayBuffer
    });
    clearInterval(stageInterval);

    if (!response.ok) {
      throw new Error((await response.text()) || "Conversion failed on server.");
    }

    const data = await response.json();
    Object.keys(steps).forEach(k => setStepCompleted(steps[k]));
    document.getElementById('status-title').textContent = "Opening SCORM Studio...";
    setTimeout(() => { window.location.href = data.redirect; }, 600);
  } catch (err) {
    loadingOverlay.classList.remove('active');
    showError("Conversion error: " + err.message);
    clearFile();
  }
}

function setStepActive(el) { el.classList.add('active'); }
function setStepCompleted(el) { el.classList.remove('active'); el.classList.add('completed'); }

function _escHtml(s) {
  return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function _fmtTimeAgo(ts) {
  if (!ts) return 'Recently';
  const diff = Math.max(0, Math.floor(Date.now() / 1000) - Number(ts));
  if (diff < 60) return 'Just now';
  if (diff < 3600) return `${Math.floor(diff / 60)}m ago`;
  if (diff < 86400) return `${Math.floor(diff / 3600)}h ago`;
  return new Date(ts * 1000).toLocaleDateString();
}

function _fmtDuration(sec) {
  const s = Math.max(0, Math.round(Number(sec) || 0));
  const m = Math.floor(s / 60);
  const rem = s % 60;
  return `${String(m).padStart(2, '0')}:${String(rem).padStart(2, '0')}`;
}

let _hubProjects = [];
let _hubActiveId = '';
let _hubOutputSizeBytes = 0;
let _hubTab = 'all';
let _hubSort = 'recent';
let _hubView = 'grid';

function _updateKpis() {
  const kp = document.getElementById('kpi-projects');
  const ks = document.getElementById('kpi-slides');
  const kst = document.getElementById('kpi-storage');
  const totalSlides = _hubProjects.reduce((acc, p) => acc + (Number(p.slideCount) || 0), 0);
  if (kp) kp.textContent = String(_hubProjects.length);
  if (ks) ks.textContent = String(totalSlides);
  if (kst) kst.textContent = formatBytes(_hubOutputSizeBytes);
}

async function _hydrateCardThumb(card, pid) {
  const thumbBox = card.querySelector('.project-thumb');
  if (!thumbBox || thumbBox.dataset.loaded) return;
  thumbBox.dataset.loaded = '1';
  try {
    const r = await fetch(`/api/studio/projects/${encodeURIComponent(pid)}/thumb`);
    if (!r.ok) return;
    const data = await r.json();
    if (!data.domHtml) return;
    const sw = data.slideWidth || 1280;
    const sh = data.slideHeight || 720;
    const stage = document.createElement('div');
    stage.className = 'project-thumb-stage';
    stage.style.width = sw + 'px';
    stage.style.height = sh + 'px';
    stage.innerHTML = data.domHtml;
    if (data.images) {
      stage.querySelectorAll('img[data-img-key]').forEach(img => {
        const src = data.images[img.dataset.imgKey];
        if (src) img.src = src;
      });
    }
    const scale = thumbBox.clientWidth ? (thumbBox.clientWidth / sw) : 0.22;
    stage.style.transform = `scale(${scale})`;
    thumbBox.insertBefore(stage, thumbBox.firstChild);
  } catch (_) { }
}

function renderProjectsHub(filter = '') {
  _updateKpis();
  const hero = document.getElementById('dash-hero');
  const otherSec = document.getElementById('dash-other-section');
  const grid = document.getElementById('projects-grid');
  const empty = document.getElementById('projects-empty');
  if (!grid || !empty) return;
  const q = filter.trim().toLowerCase();
  let filtered = q ? _hubProjects.filter(p => (p.name || '').toLowerCase().includes(q)) : _hubProjects.slice();
  if (_hubTab === 'active') {
    filtered = filtered.filter(p => p.id === _hubActiveId);
  }
  if (_hubSort === 'name') {
    filtered.sort((a, b) => String(a.name || '').localeCompare(String(b.name || '')));
  } else if (_hubSort === 'slides') {
    filtered.sort((a, b) => (Number(b.slideCount) || 0) - (Number(a.slideCount) || 0));
  } else {
    filtered.sort((a, b) => (Number(b.updatedAt) || 0) - (Number(a.updatedAt) || 0));
  }
  if (!_hubProjects.length) {
    if (hero) hero.style.display = 'none';
    if (otherSec) otherSec.style.display = 'none';
    grid.innerHTML = '';
    empty.style.display = 'flex';
    return;
  }
  empty.style.display = 'none';
  const maxSlides = Math.max(1, ..._hubProjects.map(p => Number(p.slideCount) || 1));

  const activeProj = (!q && _hubTab === 'all' && (_hubProjects.find(p => p.id === _hubActiveId) || _hubProjects[0])) || null;
  const gridList = filtered;

  if (hero) {
    if (activeProj) {
      const sc = Number(activeProj.slideCount) || 0;
      const durSec = Number(activeProj.totalDurationSec) || (sc * 5);
      hero.style.display = 'grid';
      hero.dataset.projId = activeProj.id;
      hero.innerHTML = `
        <svg class="dash-hero-art" viewBox="0 0 420 220" preserveAspectRatio="none" aria-hidden="true">
          <defs>
            <linearGradient id="heroRibbon1" x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stop-color="#f3cfa0" stop-opacity="0.24" />
              <stop offset="60%" stop-color="#b77b43" stop-opacity="0.12" />
              <stop offset="100%" stop-color="#17120f" stop-opacity="0" />
            </linearGradient>
            <linearGradient id="heroRibbon2" x1="20%" y1="100%" x2="100%" y2="0%">
              <stop offset="0%" stop-color="#e0ac73" stop-opacity="0.06" />
              <stop offset="100%" stop-color="#f3cfa0" stop-opacity="0.32" />
            </linearGradient>
          </defs>
          <path d="M90,220 C160,120 260,145 420,25 L420,220 Z" fill="url(#heroRibbon1)" />
          <path d="M180,220 C250,140 315,90 420,95 L420,220 Z" fill="url(#heroRibbon2)" />
          <path d="M240,220 L240,75 L340,20 L340,220 Z" fill="rgba(255,230,200,0.04)" stroke="rgba(240,201,147,0.16)" stroke-width="1" />
          <path d="M310,220 L310,48 L405,5 L405,220 Z" fill="rgba(224,172,115,0.06)" stroke="rgba(240,201,147,0.22)" stroke-width="1" />
        </svg>
        <div class="project-thumb">
          <span class="project-thumb-chip">${sc} Slides</span>
        </div>
        <div class="dash-hero-info">
          <span class="dash-hero-eyebrow">Last activity</span>
          <div class="dash-hero-title" title="${_escHtml(activeProj.name)}">${_escHtml(activeProj.name)}</div>
          <div class="dash-hero-stats">
            <div>
              <div class="project-stat-val">${sc}</div>
              <div class="project-stat-lbl">Slides</div>
            </div>
            <div>
              <div class="project-stat-val">${_fmtDuration(durSec)}</div>
              <div class="project-stat-lbl">Total Duration</div>
            </div>
            <div>
              <div class="project-stat-val">${_fmtTimeAgo(activeProj.updatedAt)}</div>
              <div class="project-stat-lbl">Last Edited</div>
            </div>
          </div>
          <div class="dash-hero-actions">
            <button type="button" class="btn btn-primary">Resume in Studio &rarr;</button>
          </div>
        </div>
      `;
      _hydrateCardThumb(hero, activeProj.id);
      hero.onclick = async () => {
        const statusTitle = document.getElementById('status-title');
        if (statusTitle) statusTitle.textContent = `Opening "${activeProj.name}"...`;
        loadingOverlay.classList.add('simple-mode', 'active');
        const r = await fetch('/api/studio/projects/switch', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ projectId: activeProj.id }),
        });
        if (r.ok) window.location.href = '/studio';
        else { loadingOverlay.classList.remove('active'); showError('Could not open project.'); }
      };
    } else {
      hero.style.display = 'none';
    }
  }

  if (otherSec) {
    otherSec.style.display = 'flex';
    const titleEl = document.getElementById('dash-grid-title');
    if (titleEl) titleEl.textContent = q ? 'Matching Projects' : 'All Projects';
  }
  grid.classList.toggle('list-view', _hubView === 'list');

  const cardsHtml = gridList.map(p => {
    const isAct = p.id === _hubActiveId;
    const sc = Number(p.slideCount) || 0;
    const durSec = Number(p.totalDurationSec) || (sc * 5);
    return `
      <article class="project-card${isAct ? ' is-active' : ''}" data-proj-id="${_escHtml(p.id)}">
        <div class="project-thumb">
          <span class="project-thumb-chip">${sc} Slides</span>
        </div>
        <div class="project-card-body">
          <div class="project-card-head">
            <div class="project-card-title" title="${_escHtml(p.name)}">${_escHtml(p.name)}</div>
            <button type="button" class="project-card-del" data-del-id="${_escHtml(p.id)}" title="Delete project" aria-label="Delete project">
              <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/></svg>
            </button>
          </div>
          <div class="project-stats">
            <div>
              <div class="project-stat-val">${sc}</div>
              <div class="project-stat-lbl">Slides</div>
            </div>
            <div>
              <div class="project-stat-val">${_fmtDuration(durSec)}</div>
              <div class="project-stat-lbl">Duration</div>
            </div>
            <div>
              <div class="project-stat-val">${_fmtTimeAgo(p.updatedAt)}</div>
              <div class="project-stat-lbl">Updated</div>
            </div>
          </div>
        </div>
      </article>
    `;
  }).join('');

  const createTileHtml = _hubView === 'grid' ? `
    <div class="create-project-card" id="grid-create-project">
      <div class="create-plus-box">+</div>
      <div style="font-size:13.5px;font-weight:700;color:var(--text-primary);">Create New Project</div>
      <div style="font-size:11.5px;color:var(--text-muted);max-width:190px;">Import a PowerPoint (.pptx) deck to start authoring</div>
    </div>
  ` : '';
  grid.innerHTML = cardsHtml + createTileHtml;
  const gridCreate = document.getElementById('grid-create-project');
  if (gridCreate) gridCreate.onclick = () => { const m = document.getElementById('new-project-modal'); if (m) m.style.display = 'flex'; };

  grid.querySelectorAll('.project-card').forEach(card => {
    const pid = card.dataset.projId;
    if (pid) _hydrateCardThumb(card, pid);
    card.onclick = async (e) => {
      const delBtn = e.target.closest('[data-del-id]');
      if (delBtn) {
        e.stopPropagation();
        const delId = delBtn.dataset.delId;
        const projName = _hubProjects.find(x => x.id === delId)?.name || 'this project';
        const ok = await showAppDialog({
          title: 'Delete Project',
          message: `Delete "${projName}" from SCORM Studio? This removes its saved slides and assets.`,
          confirmText: 'Delete',
          cancelText: 'Cancel',
          isConfirm: true,
          danger: true,
        });
        if (!ok) return;
        const statusTitle = document.getElementById('status-title');
        if (statusTitle) statusTitle.textContent = `Deleting "${projName}"...`;
        loadingOverlay.classList.add('simple-mode', 'active');
        try {
          const r = await fetch(`/api/studio/projects/${encodeURIComponent(delId)}`, { method: 'DELETE' });
          if (r.ok) {
            await loadProjectsHub();
          } else {
            showError('Could not delete project.');
          }
        } catch (_) {
          showError('Could not delete project.');
        } finally {
          loadingOverlay.classList.remove('active');
        }
        return;
      }
      if (!pid) return;
      const proj = _hubProjects.find(x => x.id === pid);
      const statusTitle = document.getElementById('status-title');
      if (statusTitle) statusTitle.textContent = `Opening "${proj?.name || 'Project'}"...`;
      loadingOverlay.classList.add('simple-mode', 'active');
      const r = await fetch('/api/studio/projects/switch', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ projectId: pid }),
      });
      if (r.ok) {
        window.location.href = '/studio';
      } else {
        loadingOverlay.classList.remove('active');
        showError('Could not open project.');
      }
    };
  });
}

function showHubLoadingSkeleton() {
  const hero = document.getElementById('dash-hero');
  const otherSec = document.getElementById('dash-other-section');
  const grid = document.getElementById('projects-grid');
  const empty = document.getElementById('projects-empty');
  if (empty) empty.style.display = 'none';
  if (otherSec) otherSec.style.display = '';
  ['kpi-projects', 'kpi-slides', 'kpi-storage'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.classList.add('is-loading', 'sk-shimmer');
  });
  if (hero) {
    hero.classList.add('is-loading');
    hero.style.display = 'grid';
    hero.innerHTML = `
      <div class="sk-hero-thumb sk-shimmer"></div>
      <div class="dash-hero-info">
        <div class="sk-pill sk-shimmer"></div>
        <div class="sk-line sk-shimmer" style="height:24px;width:68%;"></div>
        <div class="sk-line sk-shimmer" style="width:45%;"></div>
        <div style="display:flex;gap:10px;margin-top:6px;">
          <div class="sk-btn sk-shimmer"></div>
          <div class="sk-btn sk-shimmer" style="width:104px;"></div>
        </div>
      </div>
    `;
  }
  if (grid) {
    grid.innerHTML = Array.from({ length: 3 }, () => `
      <div class="project-card-sk" aria-hidden="true">
        <div class="project-card-sk-thumb sk-shimmer"></div>
        <div class="project-card-sk-body">
          <div class="sk-line sk-shimmer" style="width:72%;height:15px;"></div>
          <div style="display:flex;gap:8px;">
            <div class="sk-line sk-shimmer" style="width:60px;height:11px;"></div>
            <div class="sk-line sk-shimmer" style="width:52px;height:11px;"></div>
          </div>
        </div>
      </div>
    `).join('');
  }
}

function clearHubLoadingSkeleton() {
  const hero = document.getElementById('dash-hero');
  if (hero) hero.classList.remove('is-loading');
  ['kpi-projects', 'kpi-slides', 'kpi-storage'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.classList.remove('is-loading', 'sk-shimmer');
  });
}

async function loadProjectsHub() {
  showHubLoadingSkeleton();
  try {
    const r = await fetch('/api/studio/projects');
    if (!r.ok) { clearHubLoadingSkeleton(); return; }
    const data = await r.json();
    _hubProjects = data.projects || [];
    _hubActiveId = data.activeId || '';
    _hubOutputSizeBytes = Number(data.outputSizeBytes) || 0;
    const storageCard = document.getElementById('kpi-storage-card');
    if (storageCard) {
      if (data.outputDir) storageCard.title = `${data.outputDir} (click to open)`;
      if (!storageCard._wired) {
        storageCard._wired = true;
        storageCard.onclick = async () => {
          await fetch('/api/studio/open-output', { method: 'POST' }).catch(() => {});
        };
      }
    }
    const outBtn = document.getElementById('btn-output-dir');
    if (outBtn && data.outputDir) {
      outBtn.title = `${data.outputDir} (click to open)`;
      outBtn.style.display = 'flex';
      if (!outBtn._wired) {
        outBtn._wired = true;
        outBtn.onclick = async () => {
          await fetch('/api/studio/open-output', { method: 'POST' }).catch(() => {});
        };
      }
    }
    clearHubLoadingSkeleton();
    const openBtn = document.getElementById('btn-open-studio');
    if (openBtn && _hubProjects.length) openBtn.style.display = 'inline-flex';
    const searchEl = document.getElementById('project-search');
    renderProjectsHub(searchEl ? searchEl.value : '');
  } catch (_) {
    clearHubLoadingSkeleton();
  }
}

(function initHubControls() {
  const searchEl = document.getElementById('project-search');
  if (searchEl) searchEl.oninput = () => renderProjectsHub(searchEl.value);
  document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
      e.preventDefault();
      if (searchEl) searchEl.focus();
    }
  });
  document.querySelectorAll('#dash-tabs .dash-tab').forEach(tab => {
    tab.onclick = () => {
      document.querySelectorAll('#dash-tabs .dash-tab').forEach(t => t.classList.remove('active'));
      tab.classList.add('active');
      _hubTab = tab.dataset.tab || 'all';
      renderProjectsHub(searchEl ? searchEl.value : '');
    };
  });
  const sortEl = document.getElementById('project-sort');
  if (sortEl) {
    sortEl.onchange = () => {
      _hubSort = sortEl.value || 'recent';
      renderProjectsHub(searchEl ? searchEl.value : '');
    };
  }
  const vgBtn = document.getElementById('view-grid-btn');
  const vlBtn = document.getElementById('view-list-btn');
  if (vgBtn && vlBtn) {
    vgBtn.onclick = () => { _hubView = 'grid'; vgBtn.classList.add('active'); vlBtn.classList.remove('active'); renderProjectsHub(searchEl ? searchEl.value : ''); };
    vlBtn.onclick = () => { _hubView = 'list'; vlBtn.classList.add('active'); vgBtn.classList.remove('active'); renderProjectsHub(searchEl ? searchEl.value : ''); };
  }
  const navDash = document.getElementById('nav-dashboard');
  const navProj = document.getElementById('nav-projects');
  if (navDash && navProj) {
    navDash.onclick = () => {
      navDash.classList.add('active'); navProj.classList.remove('active');
      window.scrollTo({ top: 0, behavior: 'smooth' });
    };
    navProj.onclick = () => {
      navProj.classList.add('active'); navDash.classList.remove('active');
      document.getElementById('dash-other-section')?.scrollIntoView({ behavior: 'smooth' });
    };
  }
  const impInput = document.getElementById('home-import-proj-input');
  if (impInput) {
    impInput.onchange = async () => {
      const f = impInput.files && impInput.files[0];
      if (!f) return;
      const statusTitle = document.getElementById('status-title');
      if (statusTitle) statusTitle.textContent = 'Importing .scormproj...';
      loadingOverlay.classList.add('simple-mode', 'active');
      try {
        const fd = new FormData();
        fd.append('file', f);
        const res = await fetch('/api/studio/project/import', { method: 'POST', body: fd });
        if (res.ok) {
          window.location.href = '/studio';
        } else {
          const msg = await res.text().catch(() => '');
          loadingOverlay.classList.remove('active');
          await showAppDialog({ title: 'Cannot Open Project', message: msg || 'Failed to import .scormproj file.' });
        }
      } catch (err) {
        loadingOverlay.classList.remove('active');
        await showAppDialog({ title: 'Import Error', message: 'Failed to import .scormproj file: ' + (err?.message || err) });
      }
      impInput.value = '';
    };
  }
  const npModal = document.getElementById('new-project-modal');
  const openNewProj = () => { if (npModal) npModal.style.display = 'flex'; };
  const closeNewProj = () => { if (npModal) npModal.style.display = 'none'; };
  const npBtn = document.getElementById('btn-new-project');
  const npEmptyBtn = document.getElementById('btn-empty-new-project');
  const npCloseBtn = document.getElementById('btn-close-new-project');
  if (npBtn) npBtn.onclick = openNewProj;
  if (npEmptyBtn) npEmptyBtn.onclick = openNewProj;
  if (npCloseBtn) npCloseBtn.onclick = closeNewProj;
  if (npModal) {
    npModal.addEventListener('click', (e) => { if (e.target === npModal) closeNewProj(); });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && npModal.style.display === 'flex') closeNewProj();
    });
  }
  const guideBtn = document.getElementById('btn-scorm-guide');
  const guideModal = document.getElementById('scorm-guide-modal');
  const guideClose = document.getElementById('btn-close-scorm-guide');
  if (guideBtn && guideModal) {
    guideBtn.onclick = () => { guideModal.style.display = 'flex'; };
    if (guideClose) guideClose.onclick = () => { guideModal.style.display = 'none'; };
    guideModal.addEventListener('click', (e) => { if (e.target === guideModal) guideModal.style.display = 'none'; });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && guideModal.style.display === 'flex') guideModal.style.display = 'none';
    });
  }
  loadProjectsHub();
})();

// Studio Version & Forced Auto-Updater
(async function initUpdater() {
  const btn = document.getElementById('btn-app-update');
  const label = btn ? btn.querySelector('.update-label') : null;
  const verText = document.getElementById('app-version-text');
  if (btn) btn.style.display = 'none';

  function showForceUpdateModal(latestVer, downloadUrl, releaseUrl, assetSize) {
    let ov = document.getElementById('force-update-overlay');
    if (!ov) {
      ov = document.createElement('div');
      ov.id = 'force-update-overlay';
      ov.style.cssText = 'position:fixed;inset:0;z-index:99999;background:rgba(10,12,18,0.88);backdrop-filter:blur(6px);display:flex;align-items:center;justify-content:center;padding:20px;';
      ov.innerHTML = `<div style="background:#161922;color:#f8fafc;border:1px solid rgba(255,255,255,0.12);border-radius:14px;padding:24px 28px;max-width:400px;width:100%;box-shadow:0 24px 60px rgba(0,0,0,0.55);text-align:center;">
        <div style="font-size:16px;font-weight:700;margin-bottom:6px;">Updating SCORM Studio to v${_escHtml(latestVer)}</div>
        <div id="force-update-sub" style="font-size:12.5px;color:#94a3b8;margin-bottom:16px;">Downloading required update...</div>
        <div style="width:100%;height:8px;background:rgba(255,255,255,0.08);border-radius:999px;overflow:hidden;margin-bottom:10px;">
          <div id="force-update-bar" style="width:0%;height:100%;background:linear-gradient(90deg,#f59e0b,#fbbf24);transition:width 0.15s linear;"></div>
        </div>
        <div id="force-update-pct" style="font-size:12px;font-weight:600;color:#e2e8f0;font-variant-numeric:tabular-nums;">0%</div>
        <div id="force-update-err" style="display:none;margin-top:12px;font-size:12px;color:#f87171;"></div>
        <div id="force-update-actions" style="display:none;margin-top:12px;gap:8px;justify-content:center;flex-wrap:wrap;">
          <button id="force-update-retry" type="button" style="padding:7px 14px;border-radius:8px;border:none;background:#f59e0b;color:#0f172a;font-weight:600;font-size:12.5px;cursor:pointer;">Retry</button>
          <a id="force-update-browser" href="#" target="_blank" rel="noopener" style="display:none;padding:7px 14px;border-radius:8px;border:1px solid rgba(255,255,255,0.2);color:#e2e8f0;text-decoration:none;font-size:12.5px;">Open Release</a>
          <button id="force-update-skip" type="button" style="padding:7px 14px;border-radius:8px;border:1px solid rgba(255,255,255,0.2);background:transparent;color:#94a3b8;font-size:12.5px;cursor:pointer;">Continue Offline</button>
        </div>
      </div>`;
      document.body.appendChild(ov);
    }
    const barEl = document.getElementById('force-update-bar');
    const pctEl = document.getElementById('force-update-pct');
    const subEl = document.getElementById('force-update-sub');
    const errEl = document.getElementById('force-update-err');
    const actionsEl = document.getElementById('force-update-actions');
    const retryBtn = document.getElementById('force-update-retry');
    const browserLink = document.getElementById('force-update-browser');
    const skipBtn = document.getElementById('force-update-skip');
    if (browserLink && releaseUrl) {
      browserLink.href = releaseUrl;
      browserLink.style.display = 'inline-block';
    }
    if (skipBtn) skipBtn.onclick = () => ov.remove();

    async function startApply() {
      if (errEl) errEl.style.display = 'none';
      if (actionsEl) actionsEl.style.display = 'none';
      if (barEl) barEl.style.width = '0%';
      if (pctEl) pctEl.textContent = '0%';
      if (subEl) subEl.textContent = 'Downloading required update...';
      try {
        const ar = await fetch('/api/update/apply', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ downloadUrl, assetSize: assetSize || 0 }),
        });
        if (!ar.ok) throw new Error(await ar.text());
        const res = await ar.json().catch(() => ({}));
        if (res.mode === 'git') {
          if (barEl) barEl.style.width = '100%';
          if (pctEl) pctEl.textContent = '100%';
          if (subEl) subEl.textContent = 'Relaunching...';
          setTimeout(() => location.reload(), 2500);
          return;
        }
        let pollFailures = 0;
        const poll = setInterval(async () => {
          try {
            const pr = await fetch('/api/update/progress');
            if (!pr.ok) return;
            pollFailures = 0;
            const p = await pr.json();
            const pct = Number(p.pct || 0);
            if (barEl) barEl.style.width = `${pct}%`;
            if (p.total > 0) {
              const dlMb = (p.downloaded / (1024 * 1024)).toFixed(1);
              const totMb = (p.total / (1024 * 1024)).toFixed(1);
              if (pctEl) pctEl.textContent = `${dlMb} / ${totMb} MB (${pct}%)`;
            } else if (p.downloaded > 0 && pctEl) {
              const dlMb = (p.downloaded / (1024 * 1024)).toFixed(1);
              pctEl.textContent = `${dlMb} MB`;
            } else if (pctEl) {
              pctEl.textContent = `${pct}%`;
            }
            if (p.state === 'relaunching') {
              clearInterval(poll);
              if (barEl) barEl.style.width = '100%';
              if (subEl) subEl.textContent = 'Installing & relaunching...';
            } else if (p.state === 'error') {
              clearInterval(poll);
              if (errEl) { errEl.textContent = p.error || 'Update failed.'; errEl.style.display = 'block'; }
              if (actionsEl) actionsEl.style.display = 'flex';
            }
          } catch (_) {
            pollFailures += 1;
            if (pollFailures >= 15) clearInterval(poll);
          }
        }, 180);
      } catch (e) {
        if (errEl) { errEl.textContent = e.message || 'Update failed.'; errEl.style.display = 'block'; }
        if (actionsEl) actionsEl.style.display = 'flex';
      }
    }

    if (retryBtn) retryBtn.onclick = startApply;
    startApply();
  }

  try {
    const r = await fetch('/api/update/check');
    if (!r.ok) return;
    const u = await r.json();
    if (verText && u.current) {
      verText.textContent = `Version ${u.current}`;
    }
    if (!u.supported || !u.desktop || !u.hasUpdate) {
      if (btn) btn.style.display = 'none';
      return;
    }
    if (btn && label) {
      btn.style.display = 'none';
      label.textContent = `Updating · v${u.latest}`;
    }
    showForceUpdateModal(u.latest, u.downloadUrl, u.releaseUrl, u.assetSize);
  } catch (_) { }
})();
