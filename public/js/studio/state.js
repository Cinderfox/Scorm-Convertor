let studioState = { hasDeck: false, name: '', slides: [] };
let pxPerSec = 55;
let playheadSec = 0;
let currentSlide = 0;
let currentStep = 0;
let selectedAudioKey = null;
let selectedAudioKeys = new Set();
let activeStudioAudioLang = null;
let pendingUploadLang = null;
const hiddenStudioAudioLangs = new Set();

function _hiddenLangsStorageKey() {
  const pid = (studioState && studioState.projectId) ? studioState.projectId : 'default';
  return `studio_hidden_langs_${pid}`;
}

function loadHiddenStudioAudioLangs() {
  hiddenStudioAudioLangs.clear();
  try {
    const raw = localStorage.getItem(_hiddenLangsStorageKey());
    if (!raw) return;
    const arr = JSON.parse(raw);
    if (Array.isArray(arr)) {
      const valid = new Set(getStudioAudioLanguages());
      arr.forEach(l => {
        if (typeof l === 'string' && valid.has(l)) hiddenStudioAudioLangs.add(l);
      });
    }
  } catch (_) {}
}

function saveHiddenStudioAudioLangs() {
  try {
    localStorage.setItem(_hiddenLangsStorageKey(), JSON.stringify(Array.from(hiddenStudioAudioLangs)));
  } catch (_) {}
}

function getStudioAudioLanguages() {
  const ps = (studioState && studioState.playerSettings) || {};
  const list = Array.isArray(ps.audioLanguages)
    ? ps.audioLanguages.map(l => (l && typeof l === 'object') ? String(l.label || l.code || '').trim() : String(l || '').trim()).filter(Boolean)
    : [];
  return list.length ? Array.from(new Set(list)) : ['English'];
}

function getStudioDefaultAudioLang() {
  const ps = (studioState && studioState.playerSettings) || {};
  const langs = getStudioAudioLanguages();
  const def = String(ps.defaultAudioLang || langs[0]).trim();
  return langs.includes(def) ? def : langs[0];
}

function getActiveStudioAudioLang() {
  const langs = getStudioAudioLanguages();
  if (activeStudioAudioLang && langs.includes(activeStudioAudioLang)) {
    return activeStudioAudioLang;
  }
  activeStudioAudioLang = getStudioDefaultAudioLang();
  return activeStudioAudioLang;
}

function getCueLang(cue) {
  const raw = cue && cue.lang ? String(cue.lang).trim() : '';
  return raw || getStudioDefaultAudioLang();
}

function getLangLabel(lang) {
  return String(lang || getStudioDefaultAudioLang());
}

function selectSingleAudio(k) {
  selectedAudioKey = k || null;
  selectedAudioKeys = k ? new Set([k]) : new Set();
}

function clearAudioSelection() {
  selectedAudioKey = null;
  selectedAudioKeys = new Set();
}

function isAudioSelected(k) {
  return !!k && (selectedAudioKeys.has(k) || selectedAudioKey === k);
}

let isPlaying = false;
let playRaf = null;
let lastTickMs = 0;
const previewAudioMap = {};
const waveformCache = {};
let waveCtx = null;

function drawClipWaveform(canvas, audioKey, trimInSec, durSec, isLoop = false) {
  const wf = waveformCache[audioKey];
  if (!canvas || !wf || !wf.peaks || !wf.duration) return;
  const w = Math.max(20, Math.round(canvas.clientWidth || parseFloat(canvas.parentElement.style.width) || 60));
  const h = Math.max(20, Math.round(canvas.clientHeight || 42));
  if (canvas.width !== w) canvas.width = w;
  if (canvas.height !== h) canvas.height = h;
  const ctx = canvas.getContext('2d');
  ctx.clearRect(0, 0, w, h);
  ctx.fillStyle = '#2dd4bf';
  const total = wf.peaks.length;
  const barW = 2;
  const step = 3;
  const loopSpan = Math.max(0.1, wf.duration - trimInSec);
  for (let x = 0; x < w; x += step) {
    const elapsed = (x / w) * durSec;
    let tSec = trimInSec + elapsed;
    if (isLoop && tSec >= wf.duration) {
      tSec = trimInSec + (elapsed % loopSpan);
    }
    if (!isLoop && tSec > wf.duration) {
      ctx.fillRect(x, Math.round(h / 2), barW, 1);
      continue;
    }
    const frac = Math.max(0, Math.min(0.9999, tSec / wf.duration));
    const idx = Math.min(total - 1, Math.floor(frac * total));
    const amp = wf.peaks[idx] || 0;
    const barH = Math.max(2, Math.round(amp * (h - 6)));
    ctx.fillRect(x, Math.round((h - barH) / 2), barW, barH);
  }
}

async function _decodeWaveformBuffer(audioKey, buf) {
  if (!waveCtx) waveCtx = new (window.AudioContext || window.webkitAudioContext)();
  const decoded = await waveCtx.decodeAudioData(buf);
  const ch = decoded.getChannelData(0);
  const bins = Math.min(2000, Math.max(120, Math.round(decoded.duration * 25)));
  const blockSize = Math.max(1, Math.floor(ch.length / bins));
  const peaks = new Float32Array(bins);
  let maxPeak = 0.01;
  for (let i = 0; i < bins; i++) {
    let peak = 0;
    const start = i * blockSize;
    const end = Math.min(ch.length, start + blockSize);
    for (let j = start; j < end; j += Math.max(1, Math.floor(blockSize / 32))) {
      const v = Math.abs(ch[j]);
      if (v > peak) peak = v;
    }
    peaks[i] = peak;
    if (peak > maxPeak) maxPeak = peak;
  }
  for (let i = 0; i < bins; i++) peaks[i] /= maxPeak;
  waveformCache[audioKey] = { duration: decoded.duration, peaks };
}

async function cacheWaveformFromFile(audioKey, file) {
  if (!audioKey || !file || (waveformCache[audioKey] && waveformCache[audioKey] !== 'loading')) return;
  waveformCache[audioKey] = 'loading';
  try {
    const buf = await file.arrayBuffer();
    await _decodeWaveformBuffer(audioKey, buf);
    renderTimeline();
  } catch (_) {
    delete waveformCache[audioKey];
  }
}

async function ensureWaveform(audioKey, canvas, trimInSec, durSec, isLoop = false) {
  if (waveformCache[audioKey] === 'loading') return;
  if (waveformCache[audioKey]) {
    drawClipWaveform(canvas, audioKey, trimInSec, durSec, isLoop);
    return;
  }
  waveformCache[audioKey] = 'loading';
  try {
    const res = await fetch(`/api/studio/audio/${encodeURIComponent(audioKey)}`);
    const buf = await res.arrayBuffer();
    await _decodeWaveformBuffer(audioKey, buf);
    renderTimeline();
  } catch (_) {
    delete waveformCache[audioKey];
  }
}

function showToast(msg, opts = null) {
  const t = document.getElementById('toast');
  if (!t) return;
  const text = String(msg || '');
  const isLoading = (opts && typeof opts.loading === 'boolean')
    ? opts.loading
    : /^(downloading|preparing|exporting|building|uploading|loading|saving|checking)/i.test(text);
  const durMs = (opts && Number(opts.duration)) || (isLoading ? 3600 : 2800);
  t.innerHTML = isLoading
    ? `<span class="toast-spinner" aria-hidden="true"></span><span>${escapeHtml(text)}</span>`
    : `<span>${escapeHtml(text)}</span>`;
  t.style.display = 'inline-flex';
  clearTimeout(t._timer);
  t._timer = setTimeout(() => { t.style.display = 'none'; }, durMs);
}

function fmtTime(sec) {
  const s = Math.max(0, sec);
  const mins = Math.floor(s / 60);
  const rem = (s % 60).toFixed(1).padStart(4, '0');
  return `${String(mins).padStart(2, '0')}:${rem}`;
}

function getSlideRanges() {
  let cursor = 0;
  return studioState.slides.map((s, idx) => {
    const dur = Math.max(1, Number(s.durationSec) || 6);
    const r = { index: idx, start: cursor, end: cursor + dur, duration: dur };
    cursor += dur;
    return r;
  });
}

function getTotalDuration() {
  const ranges = getSlideRanges();
  return ranges.length ? ranges[ranges.length - 1].end : 0;
}

function getSlideStepTimes(slide) {
  const sc = Math.max(1, slide?.stepsCount || 1);
  const dur = Math.max(1, Number(slide?.durationSec) || 6);
  if (Array.isArray(slide?.stepTimes) && slide.stepTimes.length === sc) {
    return slide.stepTimes.map(Number);
  }
  return Array.from({ length: sc }, (_, i) => Number(((i / sc) * dur).toFixed(2)));
}

function timeToSlideOffset(tSec) {
  const ranges = getSlideRanges();
  if (!ranges.length) return { slideIndex: 0, stepIndex: 0, offsetSec: 0 };
  const clamped = Math.max(0, Math.min(tSec, ranges[ranges.length - 1].end - 0.01));
  for (let ri = 0; ri < ranges.length; ri++) {
    const r = ranges[ri];
    if (clamped >= r.start && clamped < r.end) {
      // Snap clips sitting within 50ms of a slide's end cleanly onto the start of the next slide
      if (ri + 1 < ranges.length && (r.end - clamped) <= 0.05) {
        return { slideIndex: ranges[ri + 1].index, stepIndex: 0, offsetSec: 0 };
      }
      const offsetSec = Math.max(0, clamped - r.start);
      const times = getSlideStepTimes(studioState.slides[r.index]);
      let stepIndex = 0;
      for (let i = 0; i < times.length; i++) {
        if (offsetSec + 0.02 >= times[i]) stepIndex = i;
      }
      return { slideIndex: r.index, stepIndex, offsetSec };
    }
  }
  const last = ranges[ranges.length - 1];
  return { slideIndex: last.index, stepIndex: 0, offsetSec: 0 };
}

function getAllClips() {
  const ranges = getSlideRanges();
  const clips = [];
  studioState.slides.forEach((s, sIdx) => {
    const slideStart = ranges[sIdx] ? ranges[sIdx].start : 0;
    const times = getSlideStepTimes(s);
    (s.audioCues || []).forEach(c => {
      if (c.triggerStep !== null && c.triggerStep !== undefined) return;
      const stepIdx = Math.min(times.length - 1, Math.max(0, Number(c.step) || 0));
      const stepBaseSec = times[stepIdx] || 0;
      const delaySec = (Number(c.delayMs) || 0) / 1000;
      clips.push({
        ...c,
        slideIndex: sIdx,
        step: stepIdx,
        startSec: slideStart + stepBaseSec + delaySec,
        durationSec: Math.max(0.5, Number(c.durationSec) || 5),
      });
    });
  });
  return clips;
}

async function loadProjectsList() {
  const sel = document.getElementById('project-switcher');
  if (!sel) return;
  try {
    const res = await fetch('/api/studio/projects');
    if (!res.ok) return;
    const data = await res.json();
    const list = data.projects || [];
    const activeId = data.activeId || studioState.projectId;
    sel.innerHTML = list.length
      ? list.map(p => `<option value="${escapeHtml(p.id)}" ${p.id === activeId ? 'selected' : ''}>${escapeHtml(p.name)}</option>`).join('')
      : `<option value="">${escapeHtml(studioState.name || 'No Project')}</option>`;
    sel.onchange = async () => {
      const pid = sel.value;
      if (!pid || pid === studioState.projectId) return;
      const overlay = document.getElementById('studio-switching-overlay');
      const titleEl = document.getElementById('studio-switch-title');
      const selectedLabel = sel.options[sel.selectedIndex]?.textContent || 'Project';
      if (titleEl) titleEl.textContent = `Opening "${selectedLabel}"...`;
      if (overlay) overlay.style.display = 'flex';
      try {
        const r = await fetch('/api/studio/projects/switch', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ projectId: pid }),
        });
        if (r.ok) {
          playheadSec = 0;
          currentSlide = 0;
          currentStep = 0;
          if (typeof clearStudioHistory === 'function') clearStudioHistory();
          await loadState();
          showToast(`Loaded "${selectedLabel}"`);
        } else {
          showToast('Failed to switch project');
        }
      } finally {
        if (overlay) overlay.style.display = 'none';
      }
    };
  } catch (_) {}
}

function wireHeaderProjectAndPreviewControls() {
  const prevBtn = document.getElementById('btn-learner-preview');
  const modal = document.getElementById('learner-preview-modal');
  const frame = document.getElementById('learner-preview-frame');
  const closeBtn = document.getElementById('btn-close-preview');
  const repairInput = document.getElementById('input-repair-deck');
  if (repairInput && !repairInput._wired) {
    repairInput._wired = true;
    repairInput.onchange = async () => {
      const file = repairInput.files && repairInput.files[0];
      repairInput.value = '';
      if (!file) return;
      showToast('Checking PPTX deck match...', { loading: true, duration: 60000 });
      try {
        const fd = new FormData();
        fd.append('file', file);
        const res = await fetch('/api/studio/deck/repair/preview', { method: 'POST', body: fd });
        if (!res.ok) throw new Error(await res.text());
        const info = await res.json();
        _openRepairDeckConfirmModal(info);
      } catch (err) {
        showToast('Deck check failed: ' + (err.message || err), { loading: false, duration: 4500 });
      }
    };
  }

  const prevLoading = document.getElementById('learner-preview-loading');
  const closePreviewModal = () => {
    if (!modal || modal.style.display === 'none') return;
    modal.style.display = 'none';
    if (prevLoading) prevLoading.style.display = 'flex';
    if (frame) frame.src = 'about:blank';
  };
  if (prevBtn && modal && frame && !prevBtn._wired) {
    prevBtn._wired = true;
    prevBtn.onclick = () => {
      if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
      if (prevLoading) prevLoading.style.display = 'flex';
      modal.style.display = 'flex';
      frame.src = '/preview?t=' + Date.now();
    };
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closePreviewModal();
    });
    frame.addEventListener('load', () => {
      try {
        const href = String(frame.contentWindow?.location?.href || frame.src || '');
        if (href && href !== 'about:blank') {
          if (prevLoading) prevLoading.style.display = 'none';
        }
        frame.contentWindow?.focus?.();
        frame.contentWindow?.document?.addEventListener('keydown', (ev) => {
          if (ev.key === 'Escape') closePreviewModal();
        });
      } catch (_) {
        if (prevLoading) prevLoading.style.display = 'none';
      }
    });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && modal.style.display === 'flex') {
        e.preventDefault();
        closePreviewModal();
      }
    });
  }
  if (closeBtn && modal && frame && !closeBtn._wired) {
    closeBtn._wired = true;
    closeBtn.onclick = closePreviewModal;
  }
  async function _saveExportWithPicker(kind, fallbackUrl) {
    try {
      const res = await fetch('/api/studio/export/save', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ kind }),
      });
      if (res.ok) {
        const data = await res.json();
        if (data.status === 'saved') {
          showToast(`Saved to ${data.path}`);
          return;
        }
        if (data.status === 'cancelled') return;
      }
    } catch (_) {}

    if (typeof window.showSaveFilePicker === 'function') {
      const projName = (studioState && studioState.name ? studioState.name : 'presentation').trim() || 'presentation';
      const metaMap = {
        scorm2004: { name: `${projName}_SCORM2004.zip`, desc: 'SCORM 2004 ZIP', accept: { 'application/zip': ['.zip'] } },
        scorm12: { name: `${projName}_SCORM12.zip`, desc: 'SCORM 1.2 ZIP', accept: { 'application/zip': ['.zip'] } },
        html: { name: `${projName}.html`, desc: 'HTML Document', accept: { 'text/html': ['.html'] } },
        project: { name: `${projName}.scormproj`, desc: 'SCORM Studio Project', accept: { 'application/octet-stream': ['.scormproj'] } },
      };
      const cfg = metaMap[kind] || metaMap.scorm2004;
      try {
        const fileHandle = await window.showSaveFilePicker({
          suggestedName: cfg.name,
          types: [{ description: cfg.desc, accept: cfg.accept }],
        });
        showToast('Preparing export...');
        const dlRes = await fetch(fallbackUrl);
        if (!dlRes.ok) throw new Error(await dlRes.text());
        const blob = await dlRes.blob();
        const writable = await fileHandle.createWritable();
        await writable.write(blob);
        await writable.close();
        showToast(`Saved ${fileHandle.name}`);
        return;
      } catch (err) {
        if (err && err.name === 'AbortError') return;
      }
    }
    window.location.href = fallbackUrl;
  }

  const btnExportProj = document.getElementById('btn-export-proj');
  if (btnExportProj && !btnExportProj._wired) {
    btnExportProj._wired = true;
    btnExportProj.onclick = () => _saveExportWithPicker('project', '/api/studio/project/export');
  }
  const inputImportProj = document.getElementById('input-import-proj');
  if (inputImportProj && !inputImportProj._wired) {
    inputImportProj._wired = true;
    inputImportProj.onchange = async () => {
      const file = inputImportProj.files && inputImportProj.files[0];
      if (!file) return;
      const fd = new FormData();
      fd.append('file', file);
      const res = await fetch('/api/studio/project/import', { method: 'POST', body: fd });
      if (res.ok) {
        showToast('Project loaded');
        window.location.reload();
      } else {
        const msg = await res.text().catch(() => '');
        showToast(msg || 'Failed to load project');
      }
      inputImportProj.value = '';
    };
  }
  const expBtn = document.getElementById('btn-export-menu');
  const expMenu = document.getElementById('export-menu');
  if (expBtn && expMenu && !expBtn._wired) {
    expBtn._wired = true;
    expBtn.onclick = (e) => {
      e.stopPropagation();
      const ps = (studioState && studioState.playerSettings) || {};
      if (ps.showMenu !== false && !ps.tocFinalized) {
        expMenu.classList.remove('open');
        expBtn.setAttribute('aria-expanded', 'false');
        showToast('Please review and save the Module Outline (TOC) before exporting');
        if (typeof openTocEditorModal === 'function') {
          openTocEditorModal('Please review your Table of Contents and click "Save & Finalize TOC" below to continue exporting (or turn off Show Lesson Outline in SCORM settings).');
        }
        return;
      }
      const open = expMenu.classList.toggle('open');
      expBtn.setAttribute('aria-expanded', open ? 'true' : 'false');
    };
    document.addEventListener('click', () => {
      expMenu.classList.remove('open');
      expBtn.setAttribute('aria-expanded', 'false');
    });
    expMenu.querySelectorAll('a').forEach(a => {
      a.addEventListener('click', (ev) => {
        expMenu.classList.remove('open');
        expBtn.setAttribute('aria-expanded', 'false');
        const href = a.getAttribute('href') || '';
        if (a.dataset.directDl === 'true') {
          ev.preventDefault();
          const dl = document.createElement('a');
          dl.href = href;
          dl.download = '';
          document.body.appendChild(dl);
          dl.click();
          dl.remove();
          showToast('Preparing audio tracks ZIP...');
          return;
        }
        let kind = 'scorm2004';
        if (href.includes('version=1.2')) kind = 'scorm12';
        else if (href.includes('/download/html')) kind = 'html';
        ev.preventDefault();
        _saveExportWithPicker(kind, href);
      });
    });
  }
}

function showStudioLoadingSkeleton() {
  const empty = document.getElementById('empty-state');
  const shell = document.getElementById('editor-shell');
  if (empty) empty.style.display = 'none';
  if (shell) shell.style.display = 'flex';
  const titleEl = document.getElementById('deck-title');
  if (titleEl) titleEl.textContent = 'Loading…';

  const bin = document.getElementById('slide-bin-list');
  if (bin) {
    bin.innerHTML = Array.from({ length: 4 }, () => `
      <div class="sk-slide-card" aria-hidden="true">
        <div class="sk-shimmer" style="width:100%;aspect-ratio:16/9;"></div>
        <div class="sk-shimmer" style="width:55%;height:11px;"></div>
      </div>
    `).join('');
  }
  const stage = document.getElementById('monitor-stage');
  if (stage) {
    stage.style.display = 'flex';
    stage.style.alignItems = 'center';
    stage.style.justifyContent = 'center';
    stage.innerHTML = '<div class="sk-monitor-box sk-shimmer" aria-hidden="true"></div>';
  }
  const insp = document.getElementById('inspector-body');
  if (insp) {
    insp.innerHTML = `
      <div class="prop-group" aria-hidden="true">
        <div class="sk-shimmer" style="width:48%;height:13px;"></div>
        <div class="sk-shimmer" style="width:100%;height:32px;"></div>
        <div style="display:flex;gap:6px;">
          <div class="sk-shimmer" style="flex:1;height:26px;"></div>
          <div class="sk-shimmer" style="flex:1;height:26px;"></div>
          <div class="sk-shimmer" style="flex:1;height:26px;"></div>
        </div>
        <div class="sk-shimmer" style="width:100%;height:34px;margin-top:4px;"></div>
      </div>
    `;
  }
  const vLane = document.getElementById('video-lane');
  if (vLane) {
    vLane.innerHTML = `
      <div class="sk-track-clip sk-shimmer" style="left:0;width:220px;"></div>
      <div class="sk-track-clip sk-shimmer" style="left:226px;width:190px;"></div>
      <div class="sk-track-clip sk-shimmer" style="left:422px;width:210px;"></div>
    `;
  }
  const aLane = document.getElementById('audio-lane');
  if (aLane) {
    aLane.innerHTML = `
      <div class="sk-track-clip sk-shimmer" style="left:12px;width:180px;"></div>
      <div class="sk-track-clip sk-shimmer" style="left:240px;width:230px;"></div>
    `;
  }
}

const _slideDomPromises = {};
async function ensureSlideDom(slideIdx) {
  const s = studioState && studioState.slides && studioState.slides[slideIdx];
  if (!s) return null;
  if (s._domLoaded || s.domHtml) {
    s._domLoaded = true;
    return s;
  }
  const cacheKey = `${studioState.projectId || 'default'}:${slideIdx}`;
  if (_slideDomPromises[cacheKey]) return _slideDomPromises[cacheKey];
  _slideDomPromises[cacheKey] = fetch(`/api/studio/slide/${slideIdx}/dom`)
    .then(r => (r.ok ? r.json() : null))
    .then(d => {
      if (d && studioState.slides && studioState.slides[slideIdx] === s) {
        s.domHtml = d.domHtml || '';
        s.animWaves = d.animWaves || [];
        s.interactiveEffects = d.interactiveEffects || {};
        s._domLoaded = true;
      }
      delete _slideDomPromises[cacheKey];
      return s;
    })
    .catch(() => {
      delete _slideDomPromises[cacheKey];
      return s;
    });
  return _slideDomPromises[cacheKey];
}

async function loadState() {
  if (!studioState || !studioState.hasDeck) {
    showStudioLoadingSkeleton();
  }
  const res = await fetch('/api/studio/state');
  studioState = await res.json();
  wireHeaderProjectAndPreviewControls();
  await loadProjectsList();

  if (!studioState.hasDeck) {
    document.getElementById('deck-title').textContent = 'No Deck';
    document.getElementById('empty-state').style.display = 'flex';
    document.getElementById('editor-shell').style.display = 'none';
    return;
  }

  const stage = document.getElementById('monitor-stage');
  if (stage) {
    stage.style.display = '';
    stage.style.alignItems = '';
    stage.style.justifyContent = '';
  }

  document.getElementById('deck-title').textContent = studioState.name;
  document.getElementById('empty-state').style.display = 'none';
  document.getElementById('editor-shell').style.display = 'flex';
  mountedMonitorSlide = -1;

  syncPlayheadToSlideStep();
  loadHiddenStudioAudioLangs();
  renderAll();
}

function syncPlayheadToSlideStep() {
  const pos = timeToSlideOffset(playheadSec);
  currentSlide = pos.slideIndex;
  currentStep = pos.stepIndex;
}

function renderAll() {
  renderMediaBin();
  renderMonitor();
  renderInspector();
  renderTimeline();
}

function escapeHtml(str) {
  return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function _openRepairDeckConfirmModal(info) {
  let modal = document.getElementById('repair-deck-modal');
  if (!modal) {
    modal = document.createElement('div');
    modal.id = 'repair-deck-modal';
    modal.style.cssText = 'position:fixed;inset:0;z-index:9998;background:rgba(0,0,0,0.68);display:flex;align-items:center;justify-content:center;padding:20px;';
    document.body.appendChild(modal);
  }
  const countOk = !!info.slideCountMatch;
  const pct = Number(info.matchPct || 0);
  const badgeColor = !countOk || pct < 50 ? '#ef4444' : (pct < 80 ? '#f59e0b' : '#14b8a6');
  const badgeBg = !countOk || pct < 50 ? 'rgba(239,68,68,0.16)' : (pct < 80 ? 'rgba(245,158,11,0.16)' : 'rgba(20,184,166,0.16)');
  const videosText = (info.videosFound && info.videosFound.length)
    ? `Slide ${info.videosFound.join(', Slide ')}`
    : 'None detected';
  const lowNote = (countOk && info.lowSlides && info.lowSlides.length)
    ? `<div style="font-size:11.5px;color:#fcd34d;background:rgba(245,158,11,0.12);border:1px solid rgba(245,158,11,0.35);border-radius:7px;padding:8px 10px;">Low match on: ${info.lowSlides.map(x => `Slide ${x.slide} (${x.pct}%)`).join(', ')}</div>`
    : '';

  modal.innerHTML = `
    <div style="width:440px;max-width:100%;background:var(--bg-panel);border:1px solid var(--border-strong);border-radius:12px;padding:20px;box-shadow:0 22px 54px rgba(0,0,0,0.65);display:flex;flex-direction:column;gap:12px;overflow-wrap:anywhere;">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;">
        <strong style="font-size:14.5px;color:var(--text-primary);">Repair / Swap PPTX Deck</strong>
        <span style="font-size:11.5px;font-weight:700;padding:3px 9px;border-radius:999px;color:${badgeColor};background:${badgeBg};border:1px solid ${badgeColor};white-space:nowrap;">
          ${countOk ? `${pct}% match` : 'Slide mismatch'}
        </span>
      </div>
      <div style="font-size:12px;color:var(--text-secondary);line-height:1.5;">
        ${countOk
          ? `<strong>${escapeHtml(info.filename || 'Uploaded deck')}</strong> has a <strong>${pct}% match</strong> with your current project. Are you sure this is the correct deck and want to proceed?`
          : `<strong>${escapeHtml(info.filename || 'Uploaded deck')}</strong> has <strong>${info.newCount}</strong> slides, but this project has <strong>${info.existingCount}</strong> slides. Please select the matching deck.`}
      </div>
      <div style="background:var(--bg-canvas);border:1px solid var(--border);border-radius:8px;padding:10px 12px;font-size:12px;color:var(--text-secondary);display:flex;flex-direction:column;gap:5px;">
        <div>Slides: <strong style="color:var(--text-primary);">${info.existingCount}</strong> &rarr; <strong style="color:var(--text-primary);">${info.newCount}</strong></div>
        <div>Videos in uploaded deck: <strong style="color:var(--text-primary);">${escapeHtml(videosText)}</strong></div>
        <div>Kept untouched: <strong style="color:var(--audio-text);">${info.audioClipsKept} audio clip(s)</strong>, all language tracks, timings, and TOC</div>
      </div>
      ${lowNote}
      <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:4px;">
        <button type="button" class="btn btn-sm" id="repair-deck-cancel">Cancel</button>
        ${countOk
          ? `<button type="button" class="btn ${pct < 60 ? 'btn-danger' : 'btn-primary'} btn-sm" id="repair-deck-apply">${pct < 60 ? 'Swap Anyway' : 'Proceed & Swap Deck'}</button>`
          : ''}
      </div>
    </div>
  `;
  modal.style.display = 'flex';
  const close = () => { modal.style.display = 'none'; };
  modal.onclick = (ev) => { if (ev.target === modal) close(); };
  modal.querySelector('#repair-deck-cancel').onclick = close;

  const applyBtn = modal.querySelector('#repair-deck-apply');
  if (applyBtn) {
    applyBtn.onclick = async () => {
      applyBtn.disabled = true;
      close();
      showToast('Swapping deck & restoring videos...', { loading: true, duration: 30000 });
      try {
        const res = await fetch('/api/studio/deck/repair/apply', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ token: info.token }),
        });
        if (!res.ok) throw new Error(await res.text());
        const d = await res.json();
        await loadState();
        const vidMsg = (d.videosRestored && d.videosRestored.length)
          ? ` Restored video on Slide ${d.videosRestored.join(', ')}.`
          : '';
        showToast(`Deck updated! Kept all audio & timings.${vidMsg}`, { loading: false, duration: 4200 });
      } catch (err) {
        showToast('Swap failed: ' + (err.message || err), { loading: false, duration: 4500 });
      }
    };
  }
}
