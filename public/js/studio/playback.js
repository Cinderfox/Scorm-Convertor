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
}

async function deleteAudioClip(audioKey) {
  stopPreviewAudioKey(audioKey);
  const r = await fetch(`/api/studio/audio/${encodeURIComponent(audioKey)}`, { method: 'DELETE' });
  if (r.ok) {
    studioState.slides.forEach(s => { s.audioCues = (s.audioCues || []).filter(c => c.audioKey !== audioKey); });
    if (selectedAudioKey === audioKey) selectedAudioKey = null;
    showToast('Audio clip removed');
    renderAll();
  }
}
window.addEventListener('click', () => {
  const menu = document.getElementById('audio-ctx-menu');
  if (menu) menu.style.display = 'none';
});

function playStudioTriggerAudio(slide, triggerStepIdx) {
  stopPreviewAudio();
  const cue = (slide.audioCues || []).find(c => Number(c.triggerStep) === Number(triggerStepIdx));
  if (!cue) return;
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
  const clips = getAllClips();

  const tick = (now) => {
    if (!isPlaying) return;
    const clips = getAllClips();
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
  } else if ((e.code === 'Delete' || e.code === 'Backspace') && selectedAudioKey) {
    e.preventDefault();
    const k = selectedAudioKey;
    stopPreviewAudioKey(k);
    fetch(`/api/studio/audio/${encodeURIComponent(k)}`, { method: 'DELETE' }).then(r => {
      if (r.ok) {
        studioState.slides.forEach(s => { s.audioCues = (s.audioCues || []).filter(c => c.audioKey !== k); });
        selectedAudioKey = null;
        showToast('Audio clip removed');
        renderAll();
      }
    });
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

// Upload MP3 at a given timeline timestamp (detects real MP3 duration!)
async function attachAudioFileAt(file, targetSec) {
  if (!file) return;
  const loc = timeToSlideOffset(targetSec);
  const ranges = getSlideRanges();
  const slideEnd = ranges[loc.slideIndex]?.end || (targetSec + 5);

  const detectedDur = await new Promise(resolve => {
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
  });

  const times = getSlideStepTimes(studioState.slides[loc.slideIndex]);
  const stepBaseSec = times[loc.stepIndex] || 0;
  const delayAfterStepMs = Math.max(0, Math.round((loc.offsetSec - stepBaseSec) * 1000));

  const fd = new FormData();
  fd.append('file', file);
  fd.append('slideIndex', String(loc.slideIndex));
  fd.append('stepIndex', String(loc.stepIndex));
  fd.append('delayMs', String(delayAfterStepMs));
  fd.append('durationSec', String(detectedDur.toFixed(2)));
  fd.append('acrossSlides', 'true');

  showToast(`Adding ${file.name}...`);
  const res = await fetch('/api/studio/audio', { method: 'POST', body: fd });
  if (!res.ok) {
    showToast('Error: ' + await res.text());
    return;
  }
  const data = await res.json();
  selectedAudioKey = data.cue.audioKey;
  studioState.slides[loc.slideIndex].audioCues = studioState.slides[loc.slideIndex].audioCues || [];
  studioState.slides[loc.slideIndex].audioCues.push(data.cue);
  showToast(`Added ${file.name} at ${fmtTime(targetSec)}`);
  renderAll();
}

// Track A1 "+ Add" button
const btnAddMp3 = document.getElementById('btn-add-mp3');
const picker = document.getElementById('mp3-picker');
if (btnAddMp3 && picker) {
  btnAddMp3.onclick = () => picker.click();
  picker.onchange = async () => {
    const files = Array.from(picker.files || []);
    picker.value = '';
    for (const f of files) {
      await attachAudioFileAt(f, playheadSec);
    }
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
  for (const f of files) {
    await attachAudioFileAt(f, dropSec);
  }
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
          label.textContent = 'Downloading...';
          showToast('Downloading update & relaunching...');
          const ar = await fetch('/api/update/apply', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ downloadUrl: u.downloadUrl }),
          });
          if (ar.ok) {
            const res = await ar.json().catch(() => ({}));
            label.textContent = 'Relaunching...';
            if (res.mode === 'git') {
              setTimeout(() => location.reload(), 2500);
            }
          } else {
            btn.disabled = false;
            label.textContent = `Update · v${u.latest}`;
            showToast('Update failed: ' + await ar.text());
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
