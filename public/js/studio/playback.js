// Real-time timeline playback in Studio
function stopPreviewAudioKey(audioKey) {
  const a = previewAudioMap[audioKey];
  if (!a) return;
  try {
    if (a._cropTimer) { clearTimeout(a._cropTimer); a._cropTimer = null; }
    a.pause();
    a.currentTime = 0;
  } catch (e) { }
  delete previewAudioMap[audioKey];
}

function stopPreviewAudio() {
  Object.values(previewAudioMap).forEach(a => {
    try {
      if (a._cropTimer) { clearTimeout(a._cropTimer); a._cropTimer = null; }
      a.pause();
      a.currentTime = 0;
    } catch (e) { }
  });
  Object.keys(previewAudioMap).forEach(k => delete previewAudioMap[k]);
}

function stopSlideLocalAudio(clips) {
  const keepKeys = new Set(
    (clips || []).filter(c => c.loop && c.acrossSlides).map(c => c.audioKey)
  );
  Object.keys(previewAudioMap).forEach(k => {
    if (!keepKeys.has(k)) stopPreviewAudioKey(k);
  });
}

function pauseStudioPlayback() {
  if (isPlaying) {
    isPlaying = false;
    cancelAnimationFrame(playRaf);
    updatePlayButtonIcon(false);
  }
  stopPreviewAudio();
  document.querySelectorAll('#monitor-stage video').forEach(v => {
    try { v.pause(); } catch (_) { }
  });
}

function deleteAudioClipsInstant(keys) {
  const list = Array.isArray(keys) ? keys.filter(Boolean) : [keys].filter(Boolean);
  if (!list.length) return;
  if (typeof pushStudioHistory === 'function') pushStudioHistory(list.length > 1 ? `Delete ${list.length} audio clips` : 'Delete audio');
  const delSet = new Set(list);
  list.forEach(k => stopPreviewAudioKey(k));
  studioState.slides.forEach(s => {
    s.audioCues = (s.audioCues || []).filter(c => !delSet.has(c.audioKey));
  });
  if (selectedAudioKeys && selectedAudioKeys.size) {
    list.forEach(k => selectedAudioKeys.delete(k));
    selectedAudioKey = selectedAudioKeys.size ? Array.from(selectedAudioKeys)[0] : null;
  } else if (delSet.has(selectedAudioKey)) {
    selectedAudioKey = null;
  }
  showToast(list.length > 1 ? `${list.length} audio clips removed` : 'Audio clip removed');
  renderAll();
  list.forEach(k => {
    fetch(`/api/studio/audio/${encodeURIComponent(k)}`, { method: 'DELETE' }).catch(() => {});
  });
}

async function deleteAudioClip(audioKey) {
  deleteAudioClipsInstant([audioKey]);
}
window.addEventListener('click', () => {
  const menu = document.getElementById('audio-ctx-menu');
  if (menu) menu.style.display = 'none';
});

function playStudioTriggerAudio(slide, triggerStepIdx) {
  const cue = (slide.audioCues || []).find(c => c.triggerStep !== null && c.triggerStep !== undefined && Number(c.triggerStep) === Number(triggerStepIdx));
  if (!cue) return;
  stopPreviewAudio();
  const a = new Audio(`/api/studio/audio/${encodeURIComponent(cue.audioKey)}`);
  a.volume = cue.volume ?? 1;
  a.loop = !!cue.loop;
  previewAudioMap[cue.audioKey] = a;
  const cropDur = Number(cue.durationSec);
  const trimIn = Math.max(0, Number(cue.trimStartSec) || 0);
  if (trimIn > 0) a.addEventListener('loadedmetadata', () => { try { a.currentTime = trimIn; } catch (_) { } }, { once: true });
  if (cropDur > 0) {
    a._cropTimer = setTimeout(() => {
      if (previewAudioMap[cue.audioKey] === a) {
        try { a.pause(); a.currentTime = 0; } catch (e) { }
        delete previewAudioMap[cue.audioKey];
      }
    }, Math.round(cropDur * 1000));
  }
  a.play().catch(() => { });
}

function updatePlayButtonIcon(playing) {
  document.getElementById('studio-play-icon').style.display = playing ? 'none' : 'block';
  document.getElementById('studio-pause-icon').style.display = playing ? 'block' : 'none';
}

function togglePlay() {
  isPlaying = !isPlaying;
  updatePlayButtonIcon(isPlaying);
  if (!isPlaying) {
    cancelAnimationFrame(playRaf);
    stopPreviewAudio();
    return;
  }
  if (playheadSec >= getTotalDuration()) playheadSec = 0;
  const startRanges = getSlideRanges();
  const startR = startRanges[currentSlide];
  if (startR && playheadSec >= startR.end - 0.05 && !isStudioSlideInteractionComplete(currentSlide)) {
    isPlaying = false;
    updatePlayButtonIcon(false);
    updateStudioNextButtonGate();
    return;
  }
  lastTickMs = performance.now();
  const _activeLang = (typeof getActiveStudioAudioLang === 'function') ? getActiveStudioAudioLang() : 'English';
  const clips = getAllClips().filter(c => (typeof getCueLang === 'function' ? getCueLang(c) : 'English') === _activeLang);

  const tick = (now) => {
    if (!isPlaying) return;
    const _curLang = (typeof getActiveStudioAudioLang === 'function') ? getActiveStudioAudioLang() : 'English';
    const clips = getAllClips().filter(c => (typeof getCueLang === 'function' ? getCueLang(c) : 'English') === _curLang);
    const dt = Math.max(0, (now - lastTickMs) / 1000);
    lastTickMs = now;
    const prevSec = playheadSec;
    playheadSec += dt;

    // Trigger any MP3 clips crossed or active during this tick, and stop any clip whose cropped time ran out
    clips.forEach(c => {
      const trimIn = Math.max(0, Number(c.trimStartSec) || 0);
      const cropDur = Number(c.durationSec) || 5.0;
      const clipEnd = c.startSec + cropDur;
      const crossedOrInside = (playheadSec >= c.startSec && playheadSec < clipEnd && (prevSec <= c.startSec || !previewAudioMap[c.audioKey]));
      if (crossedOrInside && !previewAudioMap[c.audioKey]) {
        const a = new Audio(`/api/studio/audio/${encodeURIComponent(c.audioKey)}`);
        a.volume = Math.min(1, Math.max(0, Number(c.volume ?? 1)));
        a.loop = !!c.loop && trimIn === 0;
        const elapsedInClip = Math.max(0, playheadSec - c.startSec);
        const remainingMs = Math.max(20, Math.round((clipEnd - playheadSec) * 1000));
        a._cropTimer = setTimeout(() => {
          if (previewAudioMap[c.audioKey] === a) {
            try { a.pause(); a.currentTime = 0; } catch (e) { }
            delete previewAudioMap[c.audioKey];
          }
        }, remainingMs);
        if (c.loop && trimIn > 0) {
          a.addEventListener('ended', () => {
            if (previewAudioMap[c.audioKey] === a && isPlaying) {
              try { a.currentTime = trimIn; a.play().catch(() => { }); } catch (_) { }
            }
          });
        }
        previewAudioMap[c.audioKey] = a;
        const startAtPlayhead = () => {
          if (previewAudioMap[c.audioKey] !== a || !isPlaying) return;
          const dur = isFinite(a.duration) && a.duration > 0 ? a.duration : 0;
          const playableLen = dur > trimIn ? (dur - trimIn) : dur;
          let targetTime = trimIn + elapsedInClip;
          if (c.loop && playableLen > 0.05) {
            targetTime = trimIn + (elapsedInClip % playableLen);
          } else if (dur > 0 && targetTime >= dur) {
            return;
          }
          if (targetTime > 0.02) {
            a.addEventListener('seeked', () => {
              if (previewAudioMap[c.audioKey] === a && isPlaying) a.play().catch(() => { });
            }, { once: true });
            try {
              a.currentTime = targetTime;
            } catch (_) {
              a.play().catch(() => { });
            }
          } else {
            a.play().catch(() => { });
          }
        };
        if (a.readyState >= 1) {
          startAtPlayhead();
        } else {
          a.addEventListener('loadedmetadata', startAtPlayhead, { once: true });
        }
      }
      const activeA = previewAudioMap[c.audioKey];
      if (activeA && (playheadSec >= clipEnd || (!c.loop && activeA.currentTime >= (trimIn + cropDur)))) {
        if (activeA._cropTimer) { clearTimeout(activeA._cropTimer); activeA._cropTimer = null; }
        try { activeA.pause(); activeA.currentTime = 0; } catch (e) { }
        delete previewAudioMap[c.audioKey];
      }
    });

    if (playheadSec >= getTotalDuration()) {
      playheadSec = getTotalDuration();
      isPlaying = false;
      updatePlayButtonIcon(false);
      stopPreviewAudio();
      syncPlayheadToSlideStep();
      renderMonitor();
      updatePlayheadUI();
      return;
    }

    const prevSlide = currentSlide;
    const prevStep = currentStep;
    const prevRange = getSlideRanges()[prevSlide];
    if (prevRange && playheadSec >= prevRange.end) {
      playheadSec = Math.max(0, prevRange.end - 0.01);
      isPlaying = false;
      updatePlayButtonIcon(false);
      stopSlideLocalAudio(clips);
      syncPlayheadToSlideStep();
      renderMonitor();
      updatePlayheadUI();
      updateStudioNextButtonGate();
      return;
    }
    syncPlayheadToSlideStep();
    if (currentSlide !== prevSlide) {
      // Cut slide-local audio when advancing slides in Studio preview
      clips.forEach(c => {
        const activeA = previewAudioMap[c.audioKey];
        if (!c.acrossSlides && c.slideIndex !== currentSlide && activeA) {
          if (activeA._cropTimer) { clearTimeout(activeA._cropTimer); activeA._cropTimer = null; }
          try { activeA.pause(); activeA.currentTime = 0; } catch (e) { }
          delete previewAudioMap[c.audioKey];
        }
      });
      renderMediaBin();
    }
    if (currentSlide !== prevSlide || currentStep !== prevStep) {
      renderMonitor();
    } else {
      document.getElementById('timecode-label').textContent =
        `${fmtTime(playheadSec)} / ${fmtTime(getTotalDuration())} · Slide ${currentSlide + 1}`;
    }
    updatePlayheadUI();
    playRaf = requestAnimationFrame(tick);
  };
  playRaf = requestAnimationFrame(tick);
}

document.getElementById('btn-play').onclick = togglePlay;
document.addEventListener('keydown', (e) => {
  const tag = (e.target && e.target.tagName) ? e.target.tagName.toLowerCase() : '';
  if (tag === 'input' || tag === 'textarea' || tag === 'select') return;
  const lpModal = document.getElementById('learner-preview-modal');
  if (lpModal && lpModal.style.display && lpModal.style.display !== 'none') {
    if (e.code === 'Space') {
      e.preventDefault();
      try { document.getElementById('learner-preview-frame')?.contentWindow?.togglePlayPause?.(); } catch (_) {}
    }
    return;
  }
  const keyLower = (e.key || '').toLowerCase();
  if ((e.ctrlKey || e.metaKey) && !e.altKey) {
    if (keyLower === 'z' && !e.shiftKey) {
      e.preventDefault();
      if (typeof undoStudio === 'function') undoStudio();
      return;
    }
    if (keyLower === 'y' || (keyLower === 'z' && e.shiftKey)) {
      e.preventDefault();
      if (typeof redoStudio === 'function') redoStudio();
      return;
    }
  }
  if (e.code === 'Space') {
    e.preventDefault();
    togglePlay();
  } else if (e.code === 'ArrowLeft') {
    e.preventDefault();
    stopPreviewAudio();
    scrubTo(playheadSec - (e.shiftKey ? 0.5 : 2.0));
  } else if (e.code === 'ArrowRight') {
    e.preventDefault();
    stopPreviewAudio();
    scrubTo(playheadSec + (e.shiftKey ? 0.5 : 2.0));
  } else if ((e.code === 'Delete' || e.code === 'Backspace') && (selectedAudioKeys.size > 0 || selectedAudioKey)) {
    e.preventDefault();
    const keysToDel = selectedAudioKeys.size > 0 ? Array.from(selectedAudioKeys) : [selectedAudioKey];
    deleteAudioClipsInstant(keysToDel);
  }
});
document.getElementById('btn-prev-step').onclick = () => {
  stopPreviewAudio();
  const ranges = getSlideRanges();
  const target = Math.max(0, currentSlide - 1);
  if (ranges[target]) scrubTo(ranges[target].start);
};
document.getElementById('btn-next-step').onclick = () => {
  stopPreviewAudio();
  const ranges = getSlideRanges();
  const target = Math.min(studioState.slides.length - 1, currentSlide + 1);
  if (ranges[target]) scrubTo(ranges[target].start);
};

const _zoomSliderEl = document.getElementById('zoom-slider');
if (_zoomSliderEl) {
  const _syncZoomPct = () => {
    const min = Number(_zoomSliderEl.min) || 25;
    const max = Number(_zoomSliderEl.max) || 120;
    const pct = ((Number(_zoomSliderEl.value) - min) / (max - min)) * 100;
    _zoomSliderEl.style.setProperty('--pct', `${Math.min(100, Math.max(0, pct)).toFixed(1)}%`);
  };
  _syncZoomPct();
  _zoomSliderEl.oninput = (e) => {
    pxPerSec = Number(e.target.value);
    _syncZoomPct();
    renderTimeline();
  };
}

// Trackpad pinch-in / pinch-out (and Ctrl+wheel) to zoom timeline anchored at cursor
const _tlScrollEl = document.getElementById('timeline-scroll');
if (_tlScrollEl) {
  _tlScrollEl.addEventListener('wheel', (e) => {
    if (!e.ctrlKey && !e.metaKey) return;
    e.preventDefault();
    const rect = _tlScrollEl.getBoundingClientRect();
    const cursorOffsetX = e.clientX - rect.left;
    const cursorTimeSec = (_tlScrollEl.scrollLeft + cursorOffsetX) / pxPerSec;
    const factor = Math.exp(-e.deltaY * 0.008);
    const nextPx = Math.min(120, Math.max(25, Math.round(pxPerSec * factor * 10) / 10));
    if (Math.abs(nextPx - pxPerSec) < 0.05) return;
    pxPerSec = nextPx;
    if (_zoomSliderEl) {
      _zoomSliderEl.value = String(Math.round(pxPerSec));
      const min = Number(_zoomSliderEl.min) || 25;
      const max = Number(_zoomSliderEl.max) || 120;
      const pct = ((pxPerSec - min) / (max - min)) * 100;
      _zoomSliderEl.style.setProperty('--pct', `${Math.min(100, Math.max(0, pct)).toFixed(1)}%`);
    }
    renderTimeline();
    _tlScrollEl.scrollLeft = Math.max(0, cursorTimeSec * pxPerSec - cursorOffsetX);
  }, { passive: false });
}

let _pendingAudioUploads = 0;
function _syncAddAudioBtnUI() {
  const btn = document.getElementById('btn-add-mp3');
  if (!btn) return;
  if (_pendingAudioUploads > 0) {
    btn.innerHTML = `<span class="a-clip-spinner"></span>Adding ${_pendingAudioUploads}…`;
  } else {
    btn.textContent = '+ Add';
  }
}

// Upload 1 or more MP3s at a given timeline timestamp in a single batch
async function attachAudioFilesAt(filesInput, targetSec, targetLang = null) {
  const files = Array.isArray(filesInput) ? filesInput.filter(Boolean) : [filesInput].filter(Boolean);
  if (!files.length) return;
  const uploadLang = targetLang || pendingUploadLang || ((typeof getActiveStudioAudioLang === 'function') ? getActiveStudioAudioLang() : 'English');
  pendingUploadLang = null;
  _pendingAudioUploads += files.length;
  _syncAddAudioBtnUI();

  const loc = timeToSlideOffset(targetSec);
  const times = getSlideStepTimes(studioState.slides[loc.slideIndex]);
  const stepBaseSec = times[loc.stepIndex] || 0;
  const delayAfterStepMs = Math.max(0, Math.round((loc.offsetSec - stepBaseSec) * 1000));
  if (typeof pushStudioHistory === 'function') pushStudioHistory(files.length > 1 ? `Add ${files.length} audio clips` : 'Add audio');
  studioState.slides[loc.slideIndex].audioCues = studioState.slides[loc.slideIndex].audioCues || [];
  const cues = studioState.slides[loc.slideIndex].audioCues;

  const pendingItems = files.map((file, i) => {
    const tempKey = `__pending_${Date.now()}_${i}_${Math.random().toString(36).slice(2, 7)}`;
    const cue = {
      audioKey: tempKey,
      _pending: true,
      step: loc.stepIndex,
      triggerStep: null,
      delayMs: delayAfterStepMs,
      trimStartSec: 0,
      durationSec: 5.0,
      volume: 1.0,
      acrossSlides: true,
      endSlide: null,
      loop: false,
      lang: uploadLang,
      label: file.name,
    };
    cues.push(cue);
    return { file, tempKey, cue };
  });
  renderAll();

  try {
    const durations = await Promise.all(files.map(file => new Promise(resolve => {
      const objUrl = URL.createObjectURL(file);
      const probe = new Audio(objUrl);
      probe.addEventListener('loadedmetadata', () => {
        const d = isFinite(probe.duration) && probe.duration > 0 ? probe.duration : 5.0;
        URL.revokeObjectURL(objUrl);
        resolve(d);
      });
      probe.addEventListener('error', () => {
        URL.revokeObjectURL(objUrl);
        resolve(5.0);
      });
    })));
    pendingItems.forEach((it, idx) => { it.cue.durationSec = durations[idx]; });
    renderTimeline();

    const fd = new FormData();
    files.forEach(file => fd.append('files', file));
    fd.append('slideIndex', String(loc.slideIndex));
    fd.append('stepIndex', String(loc.stepIndex));
    fd.append('delayMs', String(delayAfterStepMs));
    fd.append('durations', JSON.stringify(durations.map(d => Number(d.toFixed(2)))));
    fd.append('acrossSlides', 'true');
    fd.append('lang', uploadLang);

    const res = await fetch('/api/studio/audio/batch', { method: 'POST', body: fd });
    if (!res.ok) {
      pendingItems.forEach(it => {
        const idx = cues.indexOf(it.cue);
        if (idx >= 0) cues.splice(idx, 1);
      });
      showToast('Error: ' + await res.text());
      renderAll();
      return;
    }
    const data = await res.json();
    const addedCues = data.cues || [];
    pendingItems.forEach((it, idx) => {
      const realCue = addedCues[idx];
      const pIdx = cues.indexOf(it.cue);
      if (realCue) {
        if (typeof audioLaneMemory !== 'undefined' && audioLaneMemory.has(it.tempKey)) {
          audioLaneMemory.set(realCue.audioKey, audioLaneMemory.get(it.tempKey));
          audioLaneMemory.delete(it.tempKey);
        }
        if (typeof cacheWaveformFromFile === 'function') {
          cacheWaveformFromFile(realCue.audioKey, it.file);
        }
        if (pIdx >= 0) cues[pIdx] = realCue;
        else cues.push(realCue);
      } else if (pIdx >= 0) {
        cues.splice(pIdx, 1);
      }
    });
    if (addedCues.length) {
      selectSingleAudio(addedCues[addedCues.length - 1].audioKey);
      showToast(addedCues.length > 1 ? `Added ${addedCues.length} audio files at ${fmtTime(targetSec)}` : `Added ${addedCues[0].label} at ${fmtTime(targetSec)}`);
    }
    renderAll();
  } catch (_) {
    pendingItems.forEach(it => {
      const idx = cues.indexOf(it.cue);
      if (idx >= 0) cues.splice(idx, 1);
    });
    renderAll();
    showToast('Error uploading audio');
  } finally {
    _pendingAudioUploads = Math.max(0, _pendingAudioUploads - files.length);
    _syncAddAudioBtnUI();
  }
}

// Track A1 "+ Add" button
const btnAddMp3 = document.getElementById('btn-add-mp3');
const picker = document.getElementById('mp3-picker');
if (btnAddMp3 && picker) {
  btnAddMp3.onclick = () => picker.click();
  picker.onchange = async () => {
    const files = Array.from(picker.files || []);
    picker.value = '';
    if (files.length) await attachAudioFilesAt(files, playheadSec);
  };
}

// Drop MP3 anywhere on the timeline canvas (V1 or A1) at exact cursor timestamp
const tCanvasEl = document.getElementById('timeline-canvas');
const aLaneEl = document.getElementById('audio-lane');
tCanvasEl.ondragover = (e) => { e.preventDefault(); aLaneEl.classList.add('dragover'); };
tCanvasEl.ondragleave = (e) => {
  if (!tCanvasEl.contains(e.relatedTarget)) aLaneEl.classList.remove('dragover');
};
tCanvasEl.ondrop = async (e) => {
  e.preventDefault();
  aLaneEl.classList.remove('dragover');
  const files = Array.from(e.dataTransfer.files || []);
  if (!files.length) return;
  const rect = tCanvasEl.getBoundingClientRect();
  const dropSec = Math.max(0, (e.clientX - rect.left) / pxPerSec);
  await attachAudioFilesAt(files, dropSec);
};

loadState();

(async function initUpdater() {
  const btn = document.getElementById('btn-app-update');
  const label = btn ? btn.querySelector('.update-label') : null;
  if (!btn || !label) return;

  async function checkUpdates(manual) {
    try {
      if (manual) label.textContent = 'Checking...';
      const r = await fetch('/api/update/check');
      if (!r.ok) return;
      const u = await r.json();
      if (!u.supported || !u.desktop) {
        btn.style.display = 'none';
        return;
      }
      btn.style.display = 'inline-flex';

      if (u.hasUpdate) {
        btn.classList.add('has-update');
        label.textContent = `Update · v${u.latest}`;
        btn.title = `Current: v${u.current} — Click to install v${u.latest}`;
        btn.onclick = async () => {
          btn.disabled = true;
          label.textContent = 'Downloading 0%...';
          showToast('Downloading update...');
          try {
            const ar = await fetch('/api/update/apply', {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({ downloadUrl: u.downloadUrl }),
            });
            if (!ar.ok) throw new Error(await ar.text());
            const res = await ar.json().catch(() => ({}));
            if (res.mode === 'git') {
              label.textContent = 'Relaunching...';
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
                if (p.state === 'downloading') {
                  label.textContent = p.total > 0 ? `Downloading ${pct}%` : 'Downloading...';
                } else if (p.state === 'relaunching') {
                  clearInterval(poll);
                  label.textContent = 'Installing...';
                  showToast('Opening updater window & relaunching...');
                } else if (p.state === 'error') {
                  clearInterval(poll);
                  btn.disabled = false;
                  label.textContent = `Update · v${u.latest}`;
                  showToast('Update failed: ' + (p.error || 'Unknown error'));
                }
              } catch (_) {
                pollFailures += 1;
                if (pollFailures >= 15) clearInterval(poll);
              }
            }, 250);
          } catch (err) {
            btn.disabled = false;
            label.textContent = `Update · v${u.latest}`;
            showToast('Update failed: ' + (err.message || err));
          }
        };
      } else {
        btn.classList.remove('has-update');
        label.textContent = `v${u.current}`;
        btn.title = `SCORM Studio v${u.current} — Click to check for updates`;
        if (manual) showToast(`You're on the latest version (v${u.current})`);
        btn.onclick = () => checkUpdates(true);
      }
    } catch (_) { }
  }
  checkUpdates(false);
})();
