// Undo / Redo history manager for SCORM Studio
const _HISTORY_LIMIT = 40;
let _undoStack = [];
let _redoStack = [];
let _historyBusy = false;

function _cloneHistoryJson(val) {
  try {
    return JSON.parse(JSON.stringify(val));
  } catch (_) {
    return null;
  }
}

function captureStudioSnapshot(label = '') {
  if (!studioState || !Array.isArray(studioState.slides)) return null;
  const slides = studioState.slides.map((s, idx) => ({
    index: typeof s.index === 'number' ? s.index : idx,
    durationSec: Number(s.durationSec) || 5,
    stepTimes: Array.isArray(s.stepTimes) ? s.stepTimes.map(Number) : [],
    audioCues: _cloneHistoryJson((s.audioCues || []).filter(c => c && !c._pending && !c._uploading)) || [],
    requireAllClicks: s.requireAllClicks,
    isQuiz: !!s.isQuiz,
    correctTriggers: Array.isArray(s.correctTriggers) ? _cloneHistoryJson(s.correctTriggers) : [],
    tocTitle: s.tocTitle || '',
    tocHidden: !!s.tocHidden,
    tocLevel: s.tocLevel ?? 0,
    transition: _cloneHistoryJson(s.transition || { type: 'none', dur: 600 }),
  }));
  const playerSettings = _cloneHistoryJson(studioState.playerSettings || {});
  return { label: String(label || ''), slides, playerSettings };
}

function _historySig(snap) {
  if (!snap) return '';
  return JSON.stringify({ slides: snap.slides, playerSettings: snap.playerSettings });
}

function syncUndoRedoButtons() {
  const undoBtn = document.getElementById('btn-undo');
  const redoBtn = document.getElementById('btn-redo');
  if (undoBtn) {
    const canUndo = _undoStack.length > 0 && !_historyBusy;
    undoBtn.disabled = !canUndo;
    const nextLbl = _undoStack.length ? _undoStack[_undoStack.length - 1].label : '';
    undoBtn.setAttribute('data-tip', nextLbl ? `Undo: ${nextLbl} (Ctrl+Z)` : 'Undo (Ctrl+Z)');
  }
  if (redoBtn) {
    const canRedo = _redoStack.length > 0 && !_historyBusy;
    redoBtn.disabled = !canRedo;
    const nextLbl = _redoStack.length ? _redoStack[_redoStack.length - 1].label : '';
    redoBtn.setAttribute('data-tip', nextLbl ? `Redo: ${nextLbl} (Ctrl+Y)` : 'Redo (Ctrl+Y)');
  }
}

function pushStudioHistory(label = '', preCapturedSnap = null) {
  const snap = preCapturedSnap || captureStudioSnapshot(label);
  if (!snap) return;
  if (label && !snap.label) snap.label = String(label);
  // Avoid pushing duplicate consecutive snapshots
  if (_undoStack.length && _historySig(_undoStack[_undoStack.length - 1]) === _historySig(snap)) {
    return;
  }
  _undoStack.push(snap);
  if (_undoStack.length > _HISTORY_LIMIT) _undoStack.shift();
  _redoStack = [];
  syncUndoRedoButtons();
}

function clearStudioHistory() {
  _undoStack = [];
  _redoStack = [];
  syncUndoRedoButtons();
}

async function _applyStudioSnapshot(snap) {
  const res = await fetch('/api/studio/history/restore', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      slides: snap.slides,
      playerSettings: snap.playerSettings,
    }),
  });
  if (!res.ok) {
    throw new Error(await res.text() || 'Failed to restore history');
  }
  const data = await res.json();

  if (Array.isArray(snap.slides) && Array.isArray(studioState.slides)) {
    snap.slides.forEach(sSnap => {
      const target = studioState.slides[sSnap.index];
      if (!target) return;
      target.durationSec = Number(sSnap.durationSec) || 5;
      target.stepTimes = Array.isArray(sSnap.stepTimes) ? sSnap.stepTimes.slice() : target.stepTimes;
      target.audioCues = _cloneHistoryJson(sSnap.audioCues) || [];
      target.requireAllClicks = sSnap.requireAllClicks;
      target.isQuiz = !!sSnap.isQuiz;
      target.correctTriggers = Array.isArray(sSnap.correctTriggers) ? _cloneHistoryJson(sSnap.correctTriggers) : [];
      target.tocTitle = sSnap.tocTitle || '';
      target.tocHidden = !!sSnap.tocHidden;
      target.tocLevel = sSnap.tocLevel ?? 0;
      target.transition = _cloneHistoryJson(sSnap.transition || { type: 'none', dur: 600 });
    });
  }
  if (data && data.playerSettings) {
    studioState.playerSettings = _cloneHistoryJson(data.playerSettings);
  } else if (snap.playerSettings) {
    studioState.playerSettings = _cloneHistoryJson(snap.playerSettings);
  }

  // Prune any selected audio keys that no longer exist
  const validKeys = new Set();
  studioState.slides.forEach(s => (s.audioCues || []).forEach(c => { if (c && c.audioKey) validKeys.add(c.audioKey); }));
  if (typeof selectedAudioKeys !== 'undefined' && selectedAudioKeys.size) {
    Array.from(selectedAudioKeys).forEach(k => {
      if (!validKeys.has(k)) selectedAudioKeys.delete(k);
    });
    selectedAudioKey = selectedAudioKeys.size ? Array.from(selectedAudioKeys)[0] : null;
  } else if (selectedAudioKey && !validKeys.has(selectedAudioKey)) {
    selectedAudioKey = null;
  }

  // Keep playhead within total duration
  const totalDur = (typeof getTotalDuration === 'function') ? getTotalDuration() : 0;
  if (totalDur > 0 && playheadSec > totalDur) {
    playheadSec = totalDur;
  }
  if (typeof loadHiddenStudioAudioLangs === 'function') loadHiddenStudioAudioLangs();
  if (typeof renderAll === 'function') renderAll();
}

async function undoStudio() {
  if (_historyBusy || !_undoStack.length || !studioState.hasDeck) return;
  const target = _undoStack.pop();
  const current = captureStudioSnapshot(target.label || '');
  _historyBusy = true;
  syncUndoRedoButtons();
  try {
    if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
    await _applyStudioSnapshot(target);
    if (current) _redoStack.push(current);
    showToast(target.label ? `Undone: ${target.label}` : 'Undone');
  } catch (err) {
    _undoStack.push(target);
    showToast('Undo failed');
  } finally {
    _historyBusy = false;
    syncUndoRedoButtons();
  }
}

async function redoStudio() {
  if (_historyBusy || !_redoStack.length || !studioState.hasDeck) return;
  const target = _redoStack.pop();
  const current = captureStudioSnapshot(target.label || '');
  _historyBusy = true;
  syncUndoRedoButtons();
  try {
    if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
    await _applyStudioSnapshot(target);
    if (current) _undoStack.push(current);
    showToast(target.label ? `Redone: ${target.label}` : 'Redone');
  } catch (err) {
    _redoStack.push(target);
    showToast('Redo failed');
  } finally {
    _historyBusy = false;
    syncUndoRedoButtons();
  }
}

document.addEventListener('DOMContentLoaded', () => {
  const undoBtn = document.getElementById('btn-undo');
  const redoBtn = document.getElementById('btn-redo');
  if (undoBtn) undoBtn.addEventListener('click', () => undoStudio());
  if (redoBtn) redoBtn.addEventListener('click', () => redoStudio());
  syncUndoRedoButtons();
});
