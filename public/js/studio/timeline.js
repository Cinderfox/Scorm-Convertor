let activeInspectorTab = 'slide';
const _accChev = '<svg class="insp-acc-chev" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="6 9 12 15 18 9"/></svg>';
function _wrapAcc(title, inner, collapsed = false) {
  return `<div class="insp-acc${collapsed ? ' collapsed' : ''}"><button type="button" class="insp-acc-head"><span>${title}</span>${_accChev}</button><div class="insp-acc-body">${inner}</div></div>`;
}
function _infoTip(text) {
  return `<span class="info-tip" data-info="${escapeHtml(text)}">i</span>`;
}

const _scormDebug = {
  visited: new Set(),
};

function _getScormDebugSnapshot() {
  const total = (studioState.slides || []).length;
  const ps = studioState.playerSettings || {};
  const visitedCount = _scormDebug.visited.size;
  const ratio = total > 0 ? visitedCount / total : 0;
  const pct = Math.round(ratio * 100);
  const isComplete = total > 0 && visitedCount >= total;
  return {
    total,
    visitedCount,
    location: total > 0 ? String(currentSlide + 1) : '0',
    progressPct: `${pct}%`,
    completion: isComplete ? 'completed' : 'incomplete',
    score: ps.reportScore ? String(pct) : null,
  };
}

function _syncScormDebugState() {
  const total = (studioState.slides || []).length;
  if (!total) return;
  _scormDebug.visited.add(currentSlide);
}

function _renderScormDebugCard() {
  const snap = _getScormDebugSnapshot();
  const rows = [
    ['cmi.location', snap.location],
    ['cmi.progress_measure', `${snap.progressPct} (${snap.visitedCount}/${snap.total})`],
    ['cmi.completion_status', snap.completion],
    ...(snap.score !== null ? [['cmi.score.raw', `${snap.score} / 100`]] : []),
  ].map(([k, v]) => `<div style="display:flex;justify-content:space-between;gap:8px;font-size:10.5px;"><span style="color:var(--text-secondary);font-family:monospace;">${k}</span><span style="color:var(--text-primary);font-family:monospace;font-weight:600;">${v}</span></div>`).join('');
  return `<div class="prop-group">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:6px;">
      <div class="prop-title" style="margin-bottom:0;">SCORM API Debug Console</div>
    </div>
    <div style="display:flex;flex-direction:column;gap:4px;padding:8px;background:var(--bg-canvas);border:1px solid var(--border-subtle);border-radius:6px;">${rows}</div>
    <div style="display:flex;flex-wrap:wrap;gap:5px;">
      <button type="button" class="btn btn-sm" id="scorm-dbg-visit-all" style="font-size:10.5px;padding:3px 7px;">Mark All Viewed</button>
      <button type="button" class="btn btn-sm" id="scorm-dbg-reset" style="font-size:10.5px;padding:3px 7px;">Reset Session</button>
    </div>
  </div>`;
}

function renderInspector() {
  _syncScormDebugState();
  const body = document.getElementById('inspector-body');
  const clip = selectedAudioKey ? getAllClips().find(c => c.audioKey === selectedAudioKey) : null;
  const tabsBar = document.getElementById('insp-tabs');
  const headerTitle = document.getElementById('insp-header-title');
  const backSlideBtn = document.getElementById('insp-back-slide');
  if (tabsBar) tabsBar.style.display = clip ? 'none' : 'grid';
  if (backSlideBtn) {
    backSlideBtn.style.display = clip ? 'inline-flex' : 'none';
    backSlideBtn.onclick = () => {
      selectedAudioKey = null;
      document.querySelectorAll('.a-clip').forEach(n => n.classList.remove('selected'));
      renderInspector();
    };
  }
  if (headerTitle) {
    headerTitle.innerHTML = clip
      ? '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 18V5l12-2v13"/><circle cx="6" cy="18" r="3"/><circle cx="18" cy="16" r="3"/></svg> Audio Settings'
      : '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/></svg> Slide Settings';
  }
  if (!clip && !['slide', 'interactions', 'scorm'].includes(activeInspectorTab)) {
    activeInspectorTab = 'slide';
  }
  document.querySelectorAll('#insp-tabs .insp-tab').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.inspTab === activeInspectorTab);
    btn.onclick = () => {
      activeInspectorTab = btn.dataset.inspTab || 'slide';
      selectedAudioKey = null;
      renderInspector();
    };
  });
  const slide = studioState.slides[currentSlide];
  const trigEntries = slide ? Object.entries(slide.triggerMap || {}).sort((a, b) => a[1] - b[1]) : [];
  let triggersHtml = '';
  if (trigEntries.length) {
    const rows = trigEntries.map(([tid, stIdx]) => {
      const lbl = (slide.triggerLabels && slide.triggerLabels[tid]) || `Item ${tid}`;
      const cue = (slide.audioCues || []).find(c => Number(c.triggerStep) === Number(stIdx));
      return `
        <div style="background:var(--bg-canvas);border:1px solid var(--border);border-radius:6px;padding:8px;display:flex;flex-direction:column;gap:6px;">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
            <span style="font-size:11px;font-weight:600;color:var(--text-primary);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(lbl)}</span>
            <button class="btn btn-sm" data-test-trig="${stIdx}">Test</button>
          </div>
          ${cue ? `
            <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
              <span style="font-size:11px;color:var(--audio-text);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(cue.label)}</span>
              <button class="btn btn-danger btn-sm" data-del-trig="${escapeHtml(cue.audioKey)}">Remove</button>
            </div>
          ` : `
            <button class="btn btn-sm" data-add-trig="${stIdx}" style="border-style:dashed;color:var(--audio-text);">+ Attach On-Click MP3</button>
          `}
        </div>
      `;
    }).join('');
    triggersHtml = `
      <div class="prop-sub">Clicking an item stops any other non-BGM audio and plays its MP3 (no overlap).</div>
      <div style="display:flex;flex-direction:column;gap:8px;">${rows}</div>
    `;
  }

  let clipHtml = '';
  if (clip) {
    const trimIn = (Number(clip.trimStartSec) || 0).toFixed(1);
    const clipDur = (Number(clip.durationSec) || 5).toFixed(1);
    const curVol = Math.min(1, Math.max(0, Number(clip.volume ?? 1)));
    clipHtml = `
      <div class="prop-sub">Slide ${clip.slideIndex + 1} · Step ${clip.step + 1} · ${clipDur}s${Number(trimIn) > 0 ? ` (in ${trimIn}s)` : ''}</div>
      <audio id="insp-audio-preview" controls src="/api/studio/audio/${encodeURIComponent(clip.audioKey)}"></audio>
      <label class="prop-field">
        <span id="insp-vol-label">Volume (${Math.round(curVol * 100)}%)</span>
        <input type="range" id="insp-vol" min="0" max="1" step="0.05" value="${curVol}" />
      </label>
      <label class="prop-check">
        <input type="checkbox" id="insp-loop" ${clip.loop ? 'checked' : ''} />
        Loop audio
      </label>
      <div style="display:flex; gap:8px; margin-top:4px;">
        <button class="btn btn-primary btn-sm" id="insp-save" style="flex:1;">Apply</button>
        <button class="btn btn-sm" id="insp-crop-ph" title="Crop end of audio to current playhead">Crop @ Playhead</button>
        <button class="btn btn-danger btn-sm" id="insp-del">Delete</button>
      </div>
    `;
  }

  let slideHtml = '';
  if (!clip && slide) {
    const sDur = Number(slide.durationSec) || 5;
    const stTimes = getSlideStepTimes(slide);
    const presets = [5, 10, 20, 30].map(sec =>
      `<button class="btn btn-sm${Math.abs(sDur - sec) < 0.05 ? ' btn-primary' : ''}" data-slide-preset="${sec}">${sec}s</button>`
    ).join('');
    const stepsRows = stTimes.length > 1 ? `
      <div style="display:flex;flex-direction:column;gap:6px;margin-top:6px;padding-top:10px;border-top:1px solid var(--border-subtle);">
        <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;">
          <div class="prop-sub" style="margin-bottom:0;">Animation Step Times (sec)</div>
          <button type="button" class="btn btn-sm" id="insp-reset-steps" title="Reset step times to equal spacing" style="display:inline-flex;align-items:center;gap:4px;padding:2px 8px;font-size:10.5px;">
            <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/></svg>
            <span>Reset</span>
          </button>
        </div>
        ${stTimes.slice(1).map((t, idx) => {
      const prevT = Number(stTimes[idx]) || 0;
      const nextT = (idx + 2 < stTimes.length) ? Number(stTimes[idx + 2]) : sDur;
      const minT = Math.round((prevT + 0.1) * 10) / 10;
      const maxT = Math.max(minT, Math.round(((idx + 2 < stTimes.length) ? (nextT - 0.1) : sDur) * 10) / 10);
      return `
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;">
            <span style="font-size:11px;color:var(--text-secondary);">Step ${idx + 2}</span>
            <input type="number" class="insp-step-time" data-step-idx="${idx + 1}" min="${minT.toFixed(1)}" max="${maxT.toFixed(1)}" step="0.1" value="${Number(t).toFixed(1)}" style="width:76px;padding:4px 6px;font-size:11px;background:var(--bg-canvas);color:var(--text-primary);border:1px solid var(--border-strong);border-radius:5px;" />
          </div>
        `;
    }).join('')}
      </div>
    ` : '';
    slideHtml = `
      <label class="prop-field">
        <span>Duration (sec)${_infoTip("How long this slide's animations play before stopping at the end.")}</span>
        <input type="number" id="insp-slide-dur" min="1" step="0.5" value="${sDur.toFixed(1)}" style="width:100%;padding:5px 8px;font-size:12px;background:var(--bg-canvas);color:var(--text-primary);border:1px solid var(--border-strong);border-radius:6px;" />
      </label>
      <div style="display:flex;flex-wrap:wrap;gap:5px;">${presets}</div>
      ${stepsRows}
    `;
  }
  let gateOnlyHtml = '';
  if (!clip && slide && trigEntries.length) {
    gateOnlyHtml = `
      <label class="prop-field">
        <span>Next Button Gate${_infoTip('Choose whether learners must click every interactive item on this slide before Next unlocks.')}</span>
        <select id="insp-slide-gate" style="width:100%;padding:5px 8px;font-size:11.5px;background:var(--bg-canvas);color:var(--text-primary);border:1px solid var(--border-strong);border-radius:6px;">
          <option value="strict" ${slide.requireAllClicks !== false ? 'selected' : ''}>Block Next Until All Items Clicked</option>
          <option value="free" ${slide.requireAllClicks === false ? 'selected' : ''}>Allow Next Anytime</option>
        </select>
      </label>
    `;
  }

  let playerSettingsHtml = '';
  if (!clip) {
    const ps = studioState.playerSettings || { playbackMode: 'autoplay', navMode: 'strict', completionRule: 'all_viewed', reportScore: false, showMute: true, showMenu: true };
    playerSettingsHtml = `
        <label class="prop-field">
          <span>Resume Behavior${_infoTip('Controls what happens when a learner re-opens the course in the LMS.')}</span>
          <select id="ps-resume" style="width:100%;padding:5px 8px;font-size:11.5px;background:var(--bg-canvas);color:var(--text-primary);border:1px solid var(--border-strong);border-radius:6px;">
            <option value="always" ${(ps.resumeMode || 'always') === 'always' ? 'selected' : ''}>Always Resume</option>
            <option value="prompt" ${ps.resumeMode === 'prompt' ? 'selected' : ''}>Prompt to Resume</option>
            <option value="restart" ${ps.resumeMode === 'restart' ? 'selected' : ''}>Always Restart (Slide 1)</option>
          </select>
        </label>
        <label class="prop-check">
          <input type="checkbox" id="ps-score" ${ps.reportScore ? 'checked' : ''} />
          Report numeric score to LMS${_infoTip('Sends a 0-100 grade to the LMS gradebook. Keep unchecked for non-quiz decks so incomplete views do not show as a failing grade.')}
        </label>
        <label class="prop-check">
          <input type="checkbox" id="ps-speed" ${ps.showSpeed ? 'checked' : ''} />
          Show Playback Speed (1x-2x)${_infoTip('Lets learners adjust audio and animation speed in the exported SCORM player.')}
        </label>
        <label class="prop-check">
          <input type="checkbox" id="ps-menu" ${ps.showMenu !== false ? 'checked' : ''} />
          Show Module Outline (TOC)${_infoTip('Shows the slide-out table of contents drawer in the exported SCORM player.')}
        </label>
    `;
  }

  const _wrapCard = (title, inner) => `<div class="prop-group"><div class="prop-title">${title}</div>${inner}</div>`;
  body.innerHTML = (() => {
    if (clip) {
      return _wrapCard(`${escapeHtml(clip.label || clip.audioKey)}`, clipHtml);
    }
    if (activeInspectorTab === 'interactions') {
      return triggersHtml ? _wrapCard(`On-Click Items (${trigEntries.length})`, triggersHtml) : '<div class="prop-group"><div class="prop-sub">No interactive click triggers detected on this slide.</div></div>';
    }
    if (activeInspectorTab === 'scorm') {
      return _wrapCard('SCORM Player Settings', playerSettingsHtml) + _renderScormDebugCard();
    }
    if (slideHtml && gateOnlyHtml) {
      return _wrapAcc(`Slide ${currentSlide + 1} · Basic Details`, slideHtml) + _wrapAcc('Navigation & Gate', gateOnlyHtml);
    }
    return slideHtml ? _wrapCard(`Slide ${currentSlide + 1} · Basic Details`, slideHtml) : '';
  })();

  body.querySelectorAll('.insp-acc-head').forEach(h => {
    h.onclick = () => h.parentElement?.classList.toggle('collapsed');
  });

  let pop = document.getElementById('studio-info-popover');
  if (!pop) {
    pop = document.createElement('div');
    pop.id = 'studio-info-popover';
    pop.className = 'studio-info-popover';
    document.body.appendChild(pop);
  }
  pop.style.display = 'none';
  body.querySelectorAll('.info-tip').forEach(tipEl => {
    tipEl.onmouseenter = (ev) => {
      ev.stopPropagation();
      const txt = tipEl.getAttribute('data-info') || '';
      if (!txt) return;
      pop.textContent = txt;
      pop.style.display = 'block';
      const rect = tipEl.getBoundingClientRect();
      const pw = pop.offsetWidth || 230;
      const ph = pop.offsetHeight || 60;
      const left = Math.max(10, Math.min(window.innerWidth - pw - 12, rect.right - pw));
      const top = (rect.top - ph - 8 > 10) ? (rect.top - ph - 8) : (rect.bottom + 8);
      pop.style.left = left + 'px';
      pop.style.top = top + 'px';
    };
    tipEl.onmouseleave = () => { pop.style.display = 'none'; };
    tipEl.onclick = (ev) => { ev.preventDefault(); ev.stopPropagation(); };
  });

  if (clip) {
    const inspAudioEl = document.getElementById('insp-audio-preview');
    const volInput = document.getElementById('insp-vol');
    const volLabel = document.getElementById('insp-vol-label');
    const initVol = Math.min(1, Math.max(0, Number(clip.volume ?? 1)));
    if (inspAudioEl) inspAudioEl.volume = initVol;
    if (volInput) {
      volInput.oninput = () => {
        const v = Math.min(1, Math.max(0, Number(volInput.value)));
        if (volLabel) volLabel.textContent = `Volume (${Math.round(v * 100)}%)`;
        if (inspAudioEl) inspAudioEl.volume = v;
        const cObj = (studioState.slides[clip.slideIndex]?.audioCues || []).find(c => c.audioKey === clip.audioKey);
        if (cObj) cObj.volume = v;
        if (previewAudioMap[clip.audioKey]) previewAudioMap[clip.audioKey].volume = v;
      };
      volInput.onchange = async () => {
        const v = Math.min(1, Math.max(0, Number(volInput.value)));
        await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ volume: v }),
        });
      };
    }
    document.getElementById('insp-save').onclick = async () => {
      if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
      const vol = Number(document.getElementById('insp-vol').value);
      const loop = document.getElementById('insp-loop').checked;
      const wf = waveformCache[clip.audioKey];
      const trimIn = Number(clip.trimStartSec) || 0;
      const maxDur = (!loop && wf && wf.duration) ? Math.max(0.2, Math.round((wf.duration - trimIn) * 100) / 100) : null;
      const clampedDur = (maxDur !== null && Number(clip.durationSec) > maxDur) ? maxDur : undefined;
      const patchBody = { volume: vol, loop };
      if (clampedDur !== undefined) patchBody.durationSec = clampedDur;
      const r = await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(patchBody),
      });
      if (r.ok) {
        const cObj = (studioState.slides[clip.slideIndex]?.audioCues || []).find(c => c.audioKey === clip.audioKey);
        if (cObj) {
          cObj.volume = vol;
          cObj.loop = loop;
          if (clampedDur !== undefined) cObj.durationSec = clampedDur;
        }
        showToast('Audio clip updated');
        renderAll();
      }
    };
    document.getElementById('insp-crop-ph').onclick = async () => {
      if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
      const newDur = Math.max(0.2, Math.round((playheadSec - clip.startSec) * 10) / 10);
      if (playheadSec <= clip.startSec + 0.15) {
        showToast('Move playhead inside the audio clip to crop');
        return;
      }
      const r = await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ durationSec: newDur }),
      });
      if (r.ok) {
        const cObj = (studioState.slides[clip.slideIndex]?.audioCues || []).find(c => c.audioKey === clip.audioKey);
        if (cObj) cObj.durationSec = newDur;
        showToast(`Cropped audio to ${newDur.toFixed(1)}s`);
        renderAll();
      }
    };
    document.getElementById('insp-del').onclick = async () => {
      if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
      stopPreviewAudioKey(clip.audioKey);
      const r = await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, { method: 'DELETE' });
      if (r.ok) {
        studioState.slides.forEach(s => { s.audioCues = (s.audioCues || []).filter(c => c.audioKey !== clip.audioKey); });
        selectedAudioKey = null;
        showToast('Audio clip removed');
        renderAll();
      }
    };
  }

  if (!slide) return;
  const saveSlideTiming = async (newDur, newStepTimes) => {
    if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
    const payload = {};
    if (newDur !== undefined) payload.durationSec = Math.max(1, Number(newDur) || 5);
    if (Array.isArray(newStepTimes)) payload.stepTimes = newStepTimes;
    const res = await fetch(`/api/studio/slide/${currentSlide}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    if (res.ok) {
      const data = await res.json();
      slide.durationSec = data.durationSec;
      slide.stepTimes = data.stepTimes;
      showToast(`Slide ${currentSlide + 1} updated (${Number(data.durationSec).toFixed(1)}s)`);
      renderAll();
    }
  };
  const triggerTimingAutoSave = (changedInp = null) => {
    const durVal = Math.max(1, Number(document.getElementById('insp-slide-dur')?.value || slide.durationSec || 5));
    const stepInputs = Array.from(body.querySelectorAll('.insp-step-time'));
    let nextStepTimes;
    if (stepInputs.length) {
      const curTimes = getSlideStepTimes(slide).slice();
      if (changedInp && changedInp.classList?.contains('insp-step-time')) {
        const idx = Number(changedInp.dataset.stepIdx);
        const prevT = Number(curTimes[idx - 1]) || 0;
        const hasNext = idx + 1 < curTimes.length;
        const maxBound = hasNext ? Math.min(durVal, Number(curTimes[idx + 1]) - 0.1) : durVal;
        const minBound = Math.min(maxBound, Math.round((prevT + 0.1) * 10) / 10);
        const clamped = Math.max(minBound, Math.min(maxBound, Math.round((Number(changedInp.value) || minBound) * 10) / 10));
        changedInp.value = clamped.toFixed(1);
        curTimes[idx] = clamped;
      }
      nextStepTimes = [0];
      for (let i = 0; i < stepInputs.length; i++) {
        const prevT = nextStepTimes[i];
        const raw = Math.round((Number(stepInputs[i].value) || (prevT + 0.1)) * 10) / 10;
        const clamped = Math.max(prevT + 0.1, Math.min(durVal, raw));
        stepInputs[i].value = clamped.toFixed(1);
        nextStepTimes.push(Math.round(clamped * 10) / 10);
      }
    }
    saveSlideTiming(durVal, nextStepTimes);
  };
  const slideDurInp = document.getElementById('insp-slide-dur');
  if (slideDurInp) slideDurInp.onchange = () => triggerTimingAutoSave(slideDurInp);
  body.querySelectorAll('.insp-step-time').forEach(inp => {
    inp.oninput = () => {
      const maxVal = Number(inp.max);
      const val = Number(inp.value);
      if (inp.value !== '' && !isNaN(val) && !isNaN(maxVal) && val > maxVal) {
        inp.value = maxVal.toFixed(1);
      }
    };
    inp.onchange = () => triggerTimingAutoSave(inp);
  });
  const resetStepsBtn = document.getElementById('insp-reset-steps');
  if (resetStepsBtn) {
    resetStepsBtn.onclick = () => {
      const durInp = document.getElementById('insp-slide-dur');
      const durVal = Math.max(1, Number(durInp?.value || slide.durationSec || 5));
      const sc = getSlideStepTimes(slide).length;
      const defaultTimes = Array.from({ length: sc }, (_, i) => Math.round(((i / sc) * durVal) * 10) / 10);
      saveSlideTiming(durVal, defaultTimes);
    };
  }
  body.querySelectorAll('[data-slide-preset]').forEach(btn => {
    btn.onclick = () => saveSlideTiming(Number(btn.dataset.slidePreset));
  });
  const gateSel = document.getElementById('insp-slide-gate');
  if (gateSel) {
    gateSel.onchange = async () => {
      if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
      const v = gateSel.value === 'free' ? false : true;
      const res = await fetch(`/api/studio/slide/${currentSlide}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ requireAllClicks: v }),
      });
      if (res.ok) {
        slide.requireAllClicks = v;
        showToast(v ? 'Next blocked until all items clicked' : 'Next allowed anytime');
      }
    };
  }
  const savePlayerSettings = async () => {
    if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
    const payload = {
      playbackMode: 'autoplay',
      navMode: 'strict',
      resumeMode: document.getElementById('ps-resume')?.value || 'always',
      playerTheme: 'light',
      reportScore: !!document.getElementById('ps-score')?.checked,
      showSpeed: !!document.getElementById('ps-speed')?.checked,
      showMute: true,
      showMenu: !!document.getElementById('ps-menu')?.checked,
    };
    const res = await fetch('/api/studio/settings', {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    if (res.ok) {
      const data = await res.json();
      studioState.playerSettings = data.playerSettings;
      _syncScormDebugState();
      showToast('Player settings saved');
      if (activeInspectorTab === 'scorm') renderInspector();
    }
  };
  ['ps-resume', 'ps-score', 'ps-speed', 'ps-menu'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.onchange = savePlayerSettings;
  });
  const dbgVisitAll = document.getElementById('scorm-dbg-visit-all');
  if (dbgVisitAll) {
    dbgVisitAll.onclick = () => {
      (studioState.slides || []).forEach((_, i) => _scormDebug.visited.add(i));
      _syncScormDebugState();
      renderInspector();
    };
  }
  const dbgReset = document.getElementById('scorm-dbg-reset');
  if (dbgReset) {
    dbgReset.onclick = () => {
      _scormDebug.visited.clear();
      _syncScormDebugState();
      renderInspector();
    };
  }

  body.querySelectorAll('[data-test-trig]').forEach(btn => {
    btn.onclick = () => {
      const stIdx = Number(btn.dataset.testTrig);
      triggerStudioInteractive(slide, stIdx, true);
    };
  });
  body.querySelectorAll('[data-add-trig]').forEach(btn => {
    btn.onclick = () => {
      const stIdx = Number(btn.dataset.addTrig);
      const inp = document.createElement('input');
      inp.type = 'file';
      inp.accept = '.mp3,.wav,.m4a,audio/*';
      inp.onchange = async () => {
        if (!inp.files || !inp.files[0]) return;
        const fd = new FormData();
        fd.append('file', inp.files[0]);
        fd.append('slideIndex', String(currentSlide));
        fd.append('stepIndex', '0');
        fd.append('triggerStep', String(stIdx));
        fd.append('delayMs', '0');
        fd.append('acrossSlides', 'false');
        const res = await fetch('/api/studio/audio', { method: 'POST', body: fd });
        if (res.ok) {
          showToast(`Attached ${inp.files[0].name} to click item`);
          await loadState();
        }
      };
      inp.click();
    };
  });
  body.querySelectorAll('[data-del-trig]').forEach(btn => {
    btn.onclick = async () => {
      const res = await fetch(`/api/studio/audio/${encodeURIComponent(btn.dataset.delTrig)}`, { method: 'DELETE' });
      if (res.ok) {
        showToast('Removed on-click MP3');
        await loadState();
      }
    };
  });
}

function renderTimeline() {
  const totalDur = Math.max(10, getTotalDuration());
  const widthPx = Math.max(document.getElementById('timeline-scroll').clientWidth, Math.ceil((totalDur + 4) * pxPerSec));
  const canvas = document.getElementById('timeline-canvas');
  canvas.style.width = widthPx + 'px';

  // Ruler ticks
  const ruler = document.getElementById('time-ruler');
  ruler.innerHTML = '';
  const stepSec = pxPerSec >= 70 ? 1 : 2;
  for (let t = 0; t <= totalDur + 2; t += stepSec) {
    const tick = document.createElement('div');
    tick.className = 'ruler-tick';
    tick.style.left = (t * pxPerSec) + 'px';
    tick.textContent = fmtTime(t).slice(0, 5);
    ruler.appendChild(tick);
  }

  // V1 Slides Lane (with draggable animation step keyframe lines & drag-resize handle)
  const vLane = document.getElementById('video-lane');
  vLane.innerHTML = '';
  const ranges = getSlideRanges();
  ranges.forEach(r => {
    const s = studioState.slides[r.index];
    const times = getSlideStepTimes(s);
    const el = document.createElement('div');
    el.className = 'v-clip' + (r.index === currentSlide ? ' active' : '');
    el.style.left = (r.start * pxPerSec) + 'px';
    el.style.width = Math.max(32, r.duration * pxPerSec - 2) + 'px';

    let linesHtml = '';
    for (let st = 1; st < times.length; st++) {
      const isAct = (r.index === currentSlide && st === currentStep);
      const leftPx = Math.max(10, Math.min(r.duration * pxPerSec - 12, times[st] * pxPerSec));
      linesHtml += `<div class="v-step-line${isAct ? ' active' : ''}" data-step="${st}" data-label="${st + 1}" style="left:${leftPx}px;" title="Step ${st + 1} at ${times[st].toFixed(1)}s — drag to retime"></div>`;
    }

    el.innerHTML = `
      <div class="v-clip-head">
        <div class="v-clip-title">Slide ${r.index + 1}</div>
        <div class="v-clip-dur">${r.duration.toFixed(1)}s</div>
      </div>
      ${linesHtml}
      <div class="v-clip-resize" title="Drag to extend/shorten slide duration"></div>
    `;

    el.onclick = (e) => {
      if (e.target.classList.contains('v-step-line') || e.target.classList.contains('v-clip-resize')) return;
      const rect = canvas.getBoundingClientRect();
      scrubTo(Math.max(0, (e.clientX - rect.left) / pxPerSec));
    };

    el.querySelectorAll('.v-step-line').forEach(lineEl => {
      lineEl.onmousedown = (ev) => {
        ev.stopPropagation();
        const st = Number(lineEl.dataset.step);
        const startX = ev.clientX;
        const origTime = times[st];
        let newTime = origTime;
        let dragged = false;

        const prevLimit = Math.round(((Number(times[st - 1]) || 0) + 0.1) * 10) / 10;
        const nextLimit = (st + 1 < times.length)
          ? Math.round((Number(times[st + 1]) - 0.1) * 10) / 10
          : Math.round((r.duration - 0.1) * 10) / 10;
        const maxLimit = Math.max(prevLimit, nextLimit);

        const onMove = (me) => {
          const dx = me.clientX - startX;
          if (Math.abs(dx) > 3) dragged = true;
          newTime = Math.max(prevLimit, Math.min(maxLimit, Math.round((origTime + dx / pxPerSec) * 10) / 10));
          lineEl.style.left = (newTime * pxPerSec) + 'px';
        };

        const onUp = async () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          if (!dragged) {
            playheadSec = r.start + origTime;
            currentSlide = r.index;
            currentStep = st;
            selectedAudioKey = null;
            renderAll();
            return;
          }
          const updated = [...times];
          updated[st] = newTime;
          const res = await fetch(`/api/studio/slide/${r.index}`, {
            method: 'PATCH',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ stepTimes: updated }),
          });
          if (res.ok) {
            playheadSec = r.start + newTime;
            currentSlide = r.index;
            currentStep = st;
            showToast(`Step ${st + 1} moved to ${newTime.toFixed(1)}s`);
            await loadState();
          }
        };

        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      };
    });

    const resizeHandle = el.querySelector('.v-clip-resize');
    resizeHandle.onmousedown = (ev) => {
      ev.stopPropagation();
      const startX = ev.clientX;
      const origDur = r.duration;
      const origWidth = Math.max(32, origDur * pxPerSec - 2);
      const allSlideEls = Array.from(vLane.querySelectorAll('.v-clip'));
      const origLefts = allSlideEls.map(node => parseFloat(node.style.left) || 0);
      let newDur = origDur;

      const onMove = (me) => {
        const dx = me.clientX - startX;
        newDur = Math.max(1.0, Math.round((origDur + dx / pxPerSec) * 2) / 2);
        const newWidth = Math.max(32, newDur * pxPerSec - 2);
        const deltaPx = newWidth - origWidth;
        el.style.width = newWidth + 'px';
        el.querySelector('.v-clip-dur').textContent = newDur.toFixed(1) + 's';
        for (let k = r.index + 1; k < allSlideEls.length; k++) {
          allSlideEls[k].style.left = (origLefts[k] + deltaPx) + 'px';
        }
      };

      const onUp = async () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        if (newDur === origDur) return;
        const res = await fetch(`/api/studio/slide/${r.index}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ durationSec: newDur }),
        });
        if (res.ok) {
          showToast(`Slide ${r.index + 1} extended to ${newDur.toFixed(1)}s`);
          await loadState();
        } else {
          renderTimeline();
        }
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    };

    vLane.appendChild(el);
  });

  // A1 Audio Lane (pack overlapping clips into separate sub-tracks with stable lane memory)
  if (!window._audioLanePrefs) window._audioLanePrefs = {};
  const aLane = document.getElementById('audio-lane');
  aLane.innerHTML = '';
  const allAudioClips = getAllClips().slice().sort((a, b) => (a.startSec - b.startSec) || a.audioKey.localeCompare(b.audioKey));
  const laneEnds = [];
  const clipLanes = new Map();
  allAudioClips.forEach(c => {
    const cStart = Number(c.startSec) || 0;
    const cDur = Math.max(0.2, Number(c.durationSec) || 5.0);
    const pref = window._audioLanePrefs[c.audioKey];
    let laneIdx = -1;
    if (typeof pref === 'number' && pref >= 0) {
      while (laneEnds.length <= pref) laneEnds.push(0);
      if (laneEnds[pref] <= cStart + 0.01) laneIdx = pref;
    }
    if (laneIdx === -1) {
      laneIdx = laneEnds.findIndex(endT => endT <= cStart + 0.01);
      if (laneIdx === -1) {
        laneIdx = laneEnds.length;
        laneEnds.push(cStart + cDur);
      } else {
        laneEnds[laneIdx] = cStart + cDur;
      }
    } else {
      laneEnds[laneIdx] = cStart + cDur;
    }
    window._audioLanePrefs[c.audioKey] = laneIdx;
    clipLanes.set(c.audioKey, laneIdx);
  });
  const laneCount = Math.max(1, laneEnds.length);
  const aLaneHeight = Math.max(56, laneCount * 48 + 14);
  aLane.style.height = aLaneHeight + 'px';
  const aHdr = document.getElementById('audio-track-header');
  if (aHdr) aHdr.style.height = aLaneHeight + 'px';
  const aSub = document.getElementById('audio-track-sub');
  if (aSub) aSub.textContent = laneCount > 1 ? `${laneCount} Tracks` : 'MP3 Track';

  if (!allAudioClips.length) {
    const emptyBox = document.createElement('div');
    const firstW = Math.max(240, (studioState.slides[0]?.durationSec || 5) * pxPerSec);
    emptyBox.className = 'a-empty-tile';
    emptyBox.style.width = `${firstW}px`;
    emptyBox.textContent = '+ Add audio file or drop .mp3';
    emptyBox.title = 'Click to add audio or drop an MP3 anywhere on the timeline';
    emptyBox.onclick = () => document.getElementById('mp3-picker').click();
    aLane.appendChild(emptyBox);
  }
  const getSnapTargets = (excludeKey) => {
    const set = new Set([0, playheadSec]);
    ranges.forEach(r => { set.add(r.start); set.add(r.end); });
    allAudioClips.forEach(c => {
      if (c.audioKey !== excludeKey) {
        set.add(c.startSec);
        set.add(c.startSec + (Number(c.durationSec) || 5.0));
      }
    });
    return Array.from(set);
  };
  const snapGuideEl = document.getElementById('snap-guide');
  const showSnapGuide = (tSec) => {
    if (!snapGuideEl) return;
    snapGuideEl.style.left = (tSec * pxPerSec) + 'px';
    snapGuideEl.style.display = 'block';
  };
  const hideSnapGuide = () => {
    if (snapGuideEl) snapGuideEl.style.display = 'none';
  };
  const findBestSnap = (valSec, targets) => {
    const thresh = 10 / pxPerSec;
    let best = null;
    let bestDist = thresh;
    for (const t of targets) {
      const d = Math.abs(valSec - t);
      if (d <= bestDist) { bestDist = d; best = t; }
    }
    return best;
  };

  allAudioClips.forEach(clip => {
    const el = document.createElement('div');
    const laneIdx = clipLanes.get(clip.audioKey) || 0;
    el.className = 'a-clip' + (clip.audioKey === selectedAudioKey ? ' selected' : '') + (clip.loop ? ' is-looped' : '');
    el.style.left = (clip.startSec * pxPerSec) + 'px';
    el.style.top = (7 + laneIdx * 48) + 'px';
    el.style.width = Math.max(44, clip.durationSec * pxPerSec) + 'px';
    const loopBadge = clip.loop ? '<span class="a-clip-loop-badge" title="Looped Audio">&#8734; Loop</span>' : '';
    el.innerHTML = `
      <canvas class="a-clip-wave"></canvas>
      <div class="a-clip-resize-left" title="Drag left edge to crop start"></div>
      <div class="a-clip-title">${loopBadge}${escapeHtml(clip.label || clip.audioKey)}</div>
      <div class="a-clip-meta">S${clip.slideIndex + 1} · Step ${clip.step + 1} · ${clip.durationSec.toFixed(1)}s</div>
      <div class="a-clip-resize" title="Drag right edge to crop end"></div>
    `;
    const waveCanvas = el.querySelector('.a-clip-wave');
    ensureWaveform(clip.audioKey, waveCanvas, Number(clip.trimStartSec) || 0, Number(clip.durationSec) || 5.0, !!clip.loop);
    el.oncontextmenu = (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      selectedAudioKey = clip.audioKey;
      aLane.querySelectorAll('.a-clip').forEach(n => n.classList.toggle('selected', n === el));
      renderInspector();
      const menu = document.getElementById('audio-ctx-menu');
      menu.style.left = ev.clientX + 'px';
      menu.style.top = ev.clientY + 'px';
      menu.style.display = 'block';
      document.getElementById('ctx-del-audio').onclick = () => {
        menu.style.display = 'none';
        deleteAudioClip(clip.audioKey);
      };
    };

    const aResizeLeft = el.querySelector('.a-clip-resize-left');
    aResizeLeft.onmousedown = (ev) => {
      ev.stopPropagation();
      ev.preventDefault();
      selectedAudioKey = clip.audioKey;
      aLane.querySelectorAll('.a-clip').forEach(n => n.classList.toggle('selected', n === el));
      renderInspector();
      const startX = ev.clientX;
      const origStart = clip.startSec;
      const origDur = Number(clip.durationSec) || 5.0;
      const origTrim = Number(clip.trimStartSec) || 0.0;
      let newStart = origStart;
      let newDur = origDur;
      let newTrim = origTrim;
      const onMove = (me) => {
        const dxSec = (me.clientX - startX) / pxPerSec;
        const minTrim = 0;
        const maxTrim = origTrim + origDur - 0.2;
        newTrim = Math.max(minTrim, Math.min(maxTrim, Math.round((origTrim + dxSec) * 10) / 10));
        let rawStart = Math.max(0, origStart + dxSec);
        const snapT = me.altKey ? null : findBestSnap(rawStart, getSnapTargets(clip.audioKey));
        if (snapT !== null) {
          rawStart = snapT;
          showSnapGuide(snapT);
        } else {
          hideSnapGuide();
        }
        const snappedDelta = rawStart - origStart;
        newTrim = Math.max(minTrim, Math.min(maxTrim, Math.round((origTrim + snappedDelta) * 100) / 100));
        const actualDelta = newTrim - origTrim;
        newStart = Math.max(0, Math.round((origStart + actualDelta) * 10) / 10);
        newDur = Math.max(0.2, Math.round((origDur - actualDelta) * 10) / 10);
        newStart = Math.max(0, Math.round((origStart + actualDelta) * 100) / 100);
        newDur = Math.max(0.2, Math.round((origDur - actualDelta) * 100) / 100);
        el.style.left = (newStart * pxPerSec) + 'px';
        el.style.width = Math.max(20, newDur * pxPerSec) + 'px';
        el.querySelector('.a-clip-meta').textContent = `S${clip.slideIndex + 1} · ${newDur.toFixed(1)} s(in ${newTrim.toFixed(1)}s)`;
        drawClipWaveform(waveCanvas, clip.audioKey, newTrim, newDur);
        el.querySelector('.a-clip-meta').textContent = `S${clip.slideIndex + 1} · ${newDur.toFixed(1)}s (in ${newTrim.toFixed(1)}s)`;
        drawClipWaveform(waveCanvas, clip.audioKey, newTrim, newDur, !!clip.loop);
      };
      const onUp = async () => {
        hideSnapGuide();
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        if (newTrim === origTrim && newDur === origDur) return;
        const loc = timeToSlideOffset(newStart);
        const times = getSlideStepTimes(studioState.slides[loc.slideIndex]);
        const stepBaseSec = times[loc.stepIndex] || 0;
        const delayAfterStepMs = Math.max(0, Math.round((loc.offsetSec - stepBaseSec) * 1000));
        let movedCue = null;
        studioState.slides.forEach(s => {
          const idx = (s.audioCues || []).findIndex(c => c.audioKey === clip.audioKey);
          if (idx >= 0) movedCue = s.audioCues.splice(idx, 1)[0];
        });
        if (movedCue) {
          movedCue.step = loc.stepIndex;
          movedCue.delayMs = delayAfterStepMs;
          movedCue.trimStartSec = newTrim;
          movedCue.durationSec = newDur;
          studioState.slides[loc.slideIndex].audioCues.push(movedCue);
        }
        renderAll();
        const r = await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            slideIndex: loc.slideIndex,
            stepIndex: loc.stepIndex,
            delayMs: delayAfterStepMs,
            trimStartSec: newTrim,
            durationSec: newDur,
          }),
        });
        if (r.ok) showToast(`Cropped start to ${newTrim.toFixed(1)} s(${newDur.toFixed(1)}s)`);
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    };

    const aResize = el.querySelector('.a-clip-resize');
    aResize.onmousedown = (ev) => {
      ev.stopPropagation();
      ev.preventDefault();
      selectedAudioKey = clip.audioKey;
      aLane.querySelectorAll('.a-clip').forEach(n => n.classList.toggle('selected', n === el));
      renderInspector();
      const startX = ev.clientX;
      const origDur = Number(clip.durationSec) || 5.0;
      const trimIn = Number(clip.trimStartSec) || 0;
      const wf = waveformCache[clip.audioKey];
      const maxDur = clip.loop ? Infinity : ((wf && wf.duration) ? Math.max(0.2, Math.round((wf.duration - trimIn) * 100) / 100) : Infinity);
      let newDur = origDur;
      const onMove = (me) => {
        const dx = me.clientX - startX;
        let rawDur = Math.min(maxDur, Math.max(0.2, origDur + dx / pxPerSec));
        const rawEnd = clip.startSec + rawDur;
        const snapT = me.altKey ? null : findBestSnap(rawEnd, getSnapTargets(clip.audioKey));
        if (snapT !== null && snapT >= clip.startSec + 0.2 && (snapT - clip.startSec) <= maxDur) {
          newDur = Math.round((snapT - clip.startSec) * 100) / 100;
          showSnapGuide(snapT);
        } else {
          newDur = Math.min(maxDur, Math.round(rawDur * 10) / 10);
          hideSnapGuide();
        }
        el.style.width = Math.max(20, newDur * pxPerSec) + 'px';
        el.querySelector('.a-clip-meta').textContent = `S${clip.slideIndex + 1} · Step ${clip.step + 1} · ${newDur.toFixed(1)}s${clip.loop ? ' · Loop' : ''}`;
        drawClipWaveform(waveCanvas, clip.audioKey, Number(clip.trimStartSec) || 0, newDur, !!clip.loop);
      };
      const onUp = async () => {
        hideSnapGuide();
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        if (newDur === origDur) return;
        const cObj = (studioState.slides[clip.slideIndex]?.audioCues || []).find(c => c.audioKey === clip.audioKey);
        if (cObj) cObj.durationSec = newDur;
        renderInspector();
        const r = await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ durationSec: newDur }),
        });
        if (r.ok) {
          showToast(`Cropped audio to ${newDur.toFixed(1)} s`);
        } else {
          renderTimeline();
        }
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    };

    el.onclick = (ev) => { ev.stopPropagation(); };
    el.onmousedown = (ev) => {
      if (ev.target.classList.contains('a-clip-resize') || ev.target.classList.contains('a-clip-resize-left')) return;
      ev.stopPropagation();
      ev.preventDefault();
      selectedAudioKey = clip.audioKey;
      aLane.querySelectorAll('.a-clip').forEach(n => n.classList.toggle('selected', n === el));
      renderInspector();

      const startX = ev.clientX;
      const origStartSec = clip.startSec;
      let newStart = origStartSec;
      let moved = false;

      const onMove = (me) => {
        const dx = me.clientX - startX;
        if (Math.abs(dx) > 3) moved = true;
        newStart = Math.max(0, Math.round((origStartSec + dx / pxPerSec) * 10) / 10);
        if (Math.abs(newStart - playheadSec) < 0.15) newStart = Math.round(playheadSec * 10) / 10;
        const clipDur = Number(clip.durationSec) || 5.0;
        let rawStart = Math.max(0, origStartSec + dx / pxPerSec);
        if (!me.altKey) {
          const targets = getSnapTargets(clip.audioKey);
          const snapLeft = findBestSnap(rawStart, targets);
          const snapRight = findBestSnap(rawStart + clipDur, targets);
          const leftDist = snapLeft !== null ? Math.abs(rawStart - snapLeft) : Infinity;
          const rightDist = snapRight !== null ? Math.abs((rawStart + clipDur) - snapRight) : Infinity;
          if (leftDist <= rightDist && snapLeft !== null) {
            rawStart = snapLeft;
            showSnapGuide(snapLeft);
          } else if (snapRight !== null && snapRight >= clipDur) {
            rawStart = snapRight - clipDur;
            showSnapGuide(snapRight);
          } else {
            hideSnapGuide();
          }
        } else {
          hideSnapGuide();
        }
        newStart = Math.max(0, Math.round(rawStart * 100) / 100);
        el.style.left = (newStart * pxPerSec) + 'px';
        const loc = timeToSlideOffset(newStart);
        el.querySelector('.a-clip-meta').textContent = `S${loc.slideIndex + 1} · Step ${loc.stepIndex + 1} · ${(Number(clip.durationSec) || 5).toFixed(1)}s${clip.acrossSlides ? ' · BGM' : ''} `;
        el.querySelector('.a-clip-meta').textContent = `S${loc.slideIndex + 1} · Step ${loc.stepIndex + 1} · ${clipDur.toFixed(1)}s${clip.loop ? ' · Loop' : ''}`;
      };

      const onUp = async () => {
        hideSnapGuide();
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        if (!moved) return;
        const loc = timeToSlideOffset(newStart);
        const times = getSlideStepTimes(studioState.slides[loc.slideIndex]);
        const stepBaseSec = times[loc.stepIndex] || 0;
        const delayAfterStepMs = Math.max(0, Math.round((loc.offsetSec - stepBaseSec) * 1000));

        let movedCue = null;
        studioState.slides.forEach(s => {
          const idx = (s.audioCues || []).findIndex(c => c.audioKey === clip.audioKey);
          if (idx >= 0) movedCue = s.audioCues.splice(idx, 1)[0];
        });
        if (movedCue) {
          movedCue.step = loc.stepIndex;
          movedCue.delayMs = delayAfterStepMs;
          studioState.slides[loc.slideIndex].audioCues.push(movedCue);
        }
        renderAll();

        const r = await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            slideIndex: loc.slideIndex,
            stepIndex: loc.stepIndex,
            delayMs: delayAfterStepMs,
          }),
        });
        if (r.ok) {
          showToast(`Moved to Slide ${loc.slideIndex + 1} · ${fmtTime(newStart)} `);
        }
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    };

    aLane.appendChild(el);
  });

  updatePlayheadUI();
}

function updatePlayheadUI() {
  const px = playheadSec * pxPerSec;
  document.getElementById('playhead').style.left = px + 'px';
  const scroller = document.getElementById('timeline-scroll');
  if (scroller && (isPlaying || px < scroller.scrollLeft || px > scroller.scrollLeft + scroller.clientWidth - 40)) {
    if (px > scroller.scrollLeft + scroller.clientWidth - 60 || px < scroller.scrollLeft + 20) {
      scroller.scrollLeft = Math.max(0, px - scroller.clientWidth * 0.3);
    }
  }
}

function scrubTo(tSec) {
  playheadSec = Math.max(0, Math.min(tSec, getTotalDuration()));
  if (isPlaying) {
    stopPreviewAudio();
    lastTickMs = performance.now();
  }
  syncPlayheadToSlideStep();
  renderMediaBin();
  renderMonitor();
  updatePlayheadUI();
}

// Resizable timeline dock (drag top edge, double-click to reset)
(function initTimelineResizer() {
  const dock = document.getElementById('timeline-dock');
  const resizer = document.getElementById('timeline-resizer');
  if (!dock || !resizer) return;
  const DEFAULT_DOCK_H = 210;
  resizer.ondblclick = () => {
    dock.style.height = DEFAULT_DOCK_H + 'px';
    scaleMonitorStage();
  };
  resizer.onmousedown = (e) => {
    e.preventDefault();
    const startY = e.clientY;
    const startH = dock.getBoundingClientRect().height;
    resizer.classList.add('dragging');
    const onMove = (me) => {
      const maxH = Math.max(260, Math.round(window.innerHeight * 0.72));
      const nextH = Math.max(130, Math.min(maxH, Math.round(startH - (me.clientY - startY))));
      dock.style.height = nextH + 'px';
      scaleMonitorStage();
    };
    const onUp = () => {
      resizer.classList.remove('dragging');
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };
})();

// Scrubbing on time ruler
const rulerEl = document.getElementById('time-ruler');
rulerEl.onmousedown = (e) => {
  const canvas = document.getElementById('timeline-canvas');
  const updateFromEvent = (ev) => {
    const rect = canvas.getBoundingClientRect();
    scrubTo((ev.clientX - rect.left) / pxPerSec);
  };
  updateFromEvent(e);
  const onMove = (ev) => updateFromEvent(ev);
  const onUp = () => {
    window.removeEventListener('mousemove', onMove);
    window.removeEventListener('mouseup', onUp);
  };
  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp);
};

// Clicking outside audio clips & inspector deselects audio and shows the active slide in Inspector
document.addEventListener('mousedown', (e) => {
  if (!selectedAudioKey) return;
  if (e.target && (e.target.closest('.a-clip') || e.target.closest('.inspector') || e.target.closest('#audio-ctx-menu'))) {
    return;
  }
  selectedAudioKey = null;
  document.querySelectorAll('.a-clip.selected').forEach(n => n.classList.remove('selected'));
  renderInspector();
});
