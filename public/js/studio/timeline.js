let activeInspectorTab = 'slide';
const audioLaneMemory = new Map();
function _fmtAudioSlideSpan(startSec, durSec, startSlideIdx, isLoop = false, explicitEndSlide = null) {
  const ranges = (typeof getSlideRanges === 'function') ? getSlideRanges() : [];
  let endSlideIdx = startSlideIdx;
  if (ranges.length) {
    const endTime = startSec + Math.max(0.2, Number(durSec) || 5) - 0.05;
    for (let i = 0; i < ranges.length; i++) {
      if (endTime >= ranges[i].start) endSlideIdx = ranges[i].index;
    }
  }
  if (isLoop && explicitEndSlide !== null && explicitEndSlide !== undefined) {
    const expIdx = Number(explicitEndSlide);
    if (!Number.isNaN(expIdx) && expIdx > endSlideIdx) endSlideIdx = expIdx;
  }
  return endSlideIdx > startSlideIdx ? `Slide ${startSlideIdx + 1} to ${endSlideIdx + 1}` : `Slide ${startSlideIdx + 1}`;
}
const _accChev = '<svg class="insp-acc-chev" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="6 9 12 15 18 9"/></svg>';
function _scaleStepTimesClient(stTimes, oldDur, newDur) {
  if (!Array.isArray(stTimes) || !stTimes.length) return stTimes;
  const sc = stTimes.length;
  const dur = Math.max(1.0, Number(newDur) || 5.0);
  if (sc <= 1) return sc === 1 ? [0] : [];
  if ((sc - 1) * 0.1 > dur) {
    return Array.from({ length: sc }, (_, i) => Math.round(((i / sc) * dur) * 100) / 100);
  }
  const baseOld = (oldDur && oldDur > 0) ? oldDur : dur;
  const scaled = [0];
  for (let i = 1; i < sc; i++) {
    const prevT = scaled[scaled.length - 1];
    const nxt = Math.round((Number(stTimes[i]) * (dur / baseOld)) * 100) / 100;
    scaled.push(Math.max(Math.round((prevT + 0.1) * 100) / 100, Math.min(Math.round(dur * 100) / 100, nxt)));
  }
  for (let idxB = sc - 1; idxB > 0; idxB--) {
    const maxAllowed = idxB === sc - 1 ? Math.round(dur * 100) / 100 : Math.round((scaled[idxB + 1] - 0.1) * 100) / 100;
    if (scaled[idxB] > maxAllowed) scaled[idxB] = Math.max(Math.round(idxB * 0.1 * 100) / 100, maxAllowed);
  }
  return scaled;
}

function _wrapAcc(title, inner, collapsed = false) {
  return `<div class="insp-acc${collapsed ? ' collapsed' : ''}"><button type="button" class="insp-acc-head"><span>${title}</span>${_accChev}</button><div class="insp-acc-body">${inner}</div></div>`;
}
function _autoExtractSlideTitle(slideObj, idx) {
  const html = (slideObj && slideObj.domHtml) || '';
  if (!html) {
    return (slideObj && slideObj.autoTitle) ? slideObj.autoTitle : `Slide ${idx + 1}`;
  }
  const tmp = document.createElement('div');
  tmp.innerHTML = html;
  const candidates = [];
  tmp.querySelectorAll('p, span').forEach(n => {
    const t = (n.textContent || '').replace(/\s+/g, ' ').trim();
    if (t.length < 2 || t.length > 80) return;
    const fs = parseFloat((n.style && n.style.fontSize) || '') || 0;
    candidates.push({ t, fs });
  });
  if (candidates.length) {
    candidates.sort((a, b) => b.fs - a.fs);
    return candidates[0].t;
  }
  return `Slide ${idx + 1}`;
}

function _tocDepth(val) {
  if (val === 'child') return 1;
  if (val === 'topic' || val === '' || val === null || val === undefined) return 0;
  const n = parseInt(val, 10);
  return isNaN(n) ? 0 : Math.max(0, n);
}

function _slideThumbVideoHtml(s) {
  if (!s || !s.hasVideo || !s.videoKey) return '';
  return `<video preload="metadata" muted playsinline src="/api/studio/video/${encodeURIComponent(s.videoKey)}#t=0.5" style="position:absolute;left:${s.left || 0}%;top:${s.top || 0}%;width:${s.width || 100}%;height:${s.height || 100}%;object-fit:contain;background:#000;z-index:20;pointer-events:none;"></video>`;
}

function openTocEditorModal(reasonMsg = '') {
  const slides = studioState.slides || [];
  if (!slides.length) return;
  const reason = (typeof reasonMsg === 'string') ? reasonMsg : '';
  const reasonBannerHtml = reason
    ? `<div style="padding:9px 18px;background:rgba(224,172,115,0.14);border-bottom:1px solid rgba(224,172,115,0.35);color:var(--accent,#e0ac73);font-size:12px;font-weight:600;display:flex;align-items:center;gap:8px;">
         <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="flex-shrink:0;"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>
         <span>${escapeHtml(reason)}</span>
       </div>`
    : '';
  let ov = document.getElementById('toc-editor-modal');
  if (ov) ov.remove();
  ov = document.createElement('div');
  ov.id = 'toc-editor-modal';
  ov.style.cssText = 'position:fixed;inset:0;z-index:9999;background:rgba(10,12,18,0.82);backdrop-filter:blur(4px);display:flex;align-items:center;justify-content:center;padding:20px;';

  const thumbsHtml = slides.map((s, idx) => {
    const sw = s.slideWidth || 1280;
    const sh = s.slideHeight || 720;
    const scale = 160 / sw;
    return `
      <div class="toc-ed-thumb-card" data-idx="${idx}" style="display:flex;flex-direction:column;gap:4px;align-items:flex-start;padding:6px;border-radius:8px;border:1px solid var(--border-subtle);background:var(--bg-canvas);cursor:pointer;">
        <div class="toc-ed-thumb" data-zoom-idx="${idx}" title="Click to expand Slide ${idx + 1}" style="position:relative;width:160px;height:${Math.round(sh * scale)}px;border-radius:5px;overflow:hidden;border:1px solid var(--border-strong);background:#ffffff;cursor:zoom-in;">
          <div class="toc-ed-thumb-inner" style="width:${sw}px;height:${sh}px;transform:scale(${scale});transform-origin:top left;pointer-events:none;position:relative;">${s.domHtml || ''}${_slideThumbVideoHtml(s)}</div>
        </div>
        <span style="font-size:10.5px;font-weight:600;color:var(--text-secondary);padding-left:2px;">Slide ${idx + 1}</span>
      </div>
    `;
  }).join('');

  const _eyeOnSvg = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>';
  const _eyeOffSvg = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19m-6.72-1.07a3 3 0 1 1-4.24-4.24"/><line x1="1" y1="1" x2="23" y2="23"/></svg>';
  const _autofillSvg = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/></svg>';
  const outlineHtml = slides.map((s, idx) => {
    const autoTitle = _autoExtractSlideTitle(s, idx);
    const hasCustom = !!(s.tocTitle && s.tocTitle.trim());
    const val = hasCustom ? s.tocTitle.trim() : autoTitle;
    const depth = _tocDepth(s.tocLevel);
    const isHidden = !!s.tocHidden;
    return `
      <div class="toc-ed-row" data-idx="${idx}" data-depth="${depth}" data-hidden="${isHidden ? '1' : '0'}" style="display:flex;align-items:center;gap:6px;padding:6px 10px;padding-left:${10 + depth * 20}px;border-radius:8px;background:var(--bg-canvas);border:1px solid var(--border-subtle);opacity:${isHidden ? '0.48' : '1'};transition:padding-left 0.12s ease, opacity 0.12s ease;">
        <span class="toc-ed-num" style="font-size:11px;font-weight:700;color:var(--text-muted);font-variant-numeric:tabular-nums;min-width:18px;text-align:center;flex-shrink:0;"></span>
        <input type="text" class="toc-ed-title" maxlength="120" value="${escapeHtml(val)}" data-auto="${escapeHtml(autoTitle)}" style="flex:1;min-width:0;padding:4px 7px;font-size:${depth === 0 ? '13px' : '12px'};font-weight:${depth === 0 ? '600' : '400'};background:transparent;color:${depth === 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};text-decoration:${isHidden ? 'line-through' : 'none'};border:1px solid transparent;border-radius:5px;outline:none;" />
        <button type="button" class="btn btn-sm toc-ed-reset-btn" title="Restore auto-detected slide title" style="padding:3px 6px;opacity:0.72;flex-shrink:0;">${_autofillSvg}</button>
        <span style="font-size:10px;font-weight:600;color:var(--text-muted);background:rgba(255,255,255,0.04);border:1px solid var(--border-subtle);padding:2px 6px;border-radius:4px;white-space:nowrap;flex-shrink:0;">Slide ${idx + 1}</span>
        <button type="button" class="btn btn-sm toc-ed-vis-btn" title="${isHidden ? 'Excluded from TOC (click to include)' : 'Included in TOC (click to exclude)'}" style="padding:3px 6px;opacity:${isHidden ? '0.9' : '0.75'};color:${isHidden ? 'var(--danger,#ef4444)' : 'var(--text-secondary)'};flex-shrink:0;">${isHidden ? _eyeOffSvg : _eyeOnSvg}</button>
        <div style="display:flex;align-items:center;gap:3px;flex-shrink:0;">
          <button type="button" class="btn btn-sm toc-ed-outdent-btn" title="Outdent (Shift+Tab)" style="padding:2px 6px;font-size:10.5px;opacity:0.75;">&#8592;</button>
          <button type="button" class="btn btn-sm toc-ed-indent-btn" title="Indent (Tab)" style="padding:2px 6px;font-size:10.5px;opacity:0.75;">&#8594;</button>
        </div>
      </div>
    `;
  }).join('');

  ov.innerHTML = `
    <div style="background:var(--bg-panel);color:var(--text-primary);border:1px solid var(--border-strong);border-radius:14px;width:min(920px,96vw);max-height:88vh;display:flex;flex-direction:column;box-shadow:0 24px 60px rgba(0,0,0,0.55);overflow:hidden;">
      <div style="padding:14px 18px;border-bottom:1px solid var(--border-subtle);display:flex;align-items:center;justify-content:space-between;gap:12px;">
        <div>
          <div style="font-size:15px;font-weight:700;">Module Outline (Table of Contents)</div>
          <div style="font-size:11.5px;color:var(--text-secondary);margin-top:2px;">Headers were auto-picked from each slide. Edit titles, press <kbd style="padding:1px 4px;border:1px solid var(--border-strong);border-radius:3px;font-size:10px;">Tab</kbd> / <kbd style="padding:1px 4px;border:1px solid var(--border-strong);border-radius:3px;font-size:10px;">Shift+Tab</kbd> to indent, use the restore icon to auto-fill, or click the eye icon to hide slides from the TOC.</div>
        </div>
        <button type="button" class="modal-close-x" id="toc-ed-close" title="Close (Esc)" aria-label="Close">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor"><path d="M19 6.41L17.59 5 12 10.59 6.41 5 5 6.41 10.59 12 5 17.59 6.41 19 12 13.41 17.59 19 19 17.59 13.41 12z"/></svg>
        </button>
      </div>
      ${reasonBannerHtml}
      <div style="display:grid;grid-template-columns:196px 1fr;flex:1;min-height:0;overflow:hidden;">
        <div id="toc-ed-thumbs" style="padding:12px;overflow-y:auto;display:flex;flex-direction:column;gap:8px;border-right:1px solid var(--border-subtle);background:var(--bg-canvas);">
          ${thumbsHtml}
        </div>
        <div id="toc-ed-list" style="padding:14px 16px;overflow-y:auto;display:flex;flex-direction:column;gap:6px;">
          ${outlineHtml}
        </div>
      </div>
      <div style="padding:12px 18px;border-top:1px solid var(--border-subtle);display:flex;align-items:center;justify-content:flex-end;gap:10px;">
        <span id="toc-ed-warn" style="margin-right:auto;font-size:11.5px;color:#f87171;font-weight:500;display:none;"></span>
        <button type="button" class="btn btn-sm" id="toc-ed-cancel">Cancel</button>
        <button type="button" class="btn btn-primary btn-sm" id="toc-ed-save">Save &amp; Finalize TOC</button>
      </div>
    </div>
  `;
  document.body.appendChild(ov);
  if (typeof resolveStageImages === 'function') resolveStageImages(ov);

  const rows = Array.from(ov.querySelectorAll('.toc-ed-row'));
  const warnEl = document.getElementById('toc-ed-warn');
  const syncEmptyWarn = (forceShow = false) => {
    const emptyList = rows.filter(row => row.dataset.hidden !== '1' && !(row.querySelector('.toc-ed-title')?.value || '').trim());
    if (warnEl) {
      if (emptyList.length && (forceShow || warnEl.style.display !== 'none')) {
        warnEl.textContent = `Please add a title for ${emptyList.length === 1 ? 'this slide' : `these ${emptyList.length} slides`}, or click the eye icon to hide ${emptyList.length === 1 ? 'it' : 'them'} from the TOC.`;
        warnEl.style.display = 'inline';
      } else if (!emptyList.length) {
        warnEl.style.display = 'none';
      }
    }
    return emptyList;
  };
  const refreshRowNumbers = () => {
    let topicIdx = 0;
    rows.forEach(row => {
      const isHidden = row.dataset.hidden === '1';
      const depth = Math.max(0, parseInt(row.dataset.depth, 10) || 0);
      const numEl = row.querySelector('.toc-ed-num');
      if (!numEl) return;
      if (isHidden) {
        numEl.textContent = '-';
        numEl.style.opacity = '0.35';
        return;
      }
      if (depth === 0) {
        topicIdx++;
        numEl.textContent = topicIdx < 10 ? `0${topicIdx}` : String(topicIdx);
        numEl.style.opacity = '0.85';
      } else {
        numEl.textContent = '•';
        numEl.style.opacity = '0.45';
      }
    });
  };
  const setRowDepth = (row, depth) => {
    const d = Math.max(0, depth);
    row.dataset.depth = String(d);
    row.style.paddingLeft = `${10 + d * 20}px`;
    const inp = row.querySelector('.toc-ed-title');
    if (inp) {
      inp.style.fontSize = d === 0 ? '13px' : '12px';
      inp.style.fontWeight = d === 0 ? '600' : '400';
      inp.style.color = d === 0 ? 'var(--text-primary)' : 'var(--text-secondary)';
    }
    refreshRowNumbers();
  };
  refreshRowNumbers();

  rows.forEach((row, rIdx) => {
    const inp = row.querySelector('.toc-ed-title');
    const outBtn = row.querySelector('.toc-ed-outdent-btn');
    const inBtn = row.querySelector('.toc-ed-indent-btn');
    const visBtn = row.querySelector('.toc-ed-vis-btn');
    const resetBtn = row.querySelector('.toc-ed-reset-btn');
    if (visBtn) {
      visBtn.onclick = () => {
        const nextHidden = row.dataset.hidden !== '1';
        row.dataset.hidden = nextHidden ? '1' : '0';
        row.style.opacity = nextHidden ? '0.48' : '1';
        if (inp) inp.style.textDecoration = nextHidden ? 'line-through' : 'none';
        visBtn.innerHTML = nextHidden ? _eyeOffSvg : _eyeOnSvg;
        visBtn.title = nextHidden ? 'Excluded from TOC (click to include)' : 'Included in TOC (click to exclude)';
        visBtn.style.color = nextHidden ? 'var(--danger,#ef4444)' : 'var(--text-secondary)';
        visBtn.style.opacity = nextHidden ? '0.9' : '0.75';
        refreshRowNumbers();
        syncEmptyWarn(false);
      };
    }
    if (resetBtn && inp) {
      resetBtn.onclick = () => {
        const autoVal = (inp.dataset.auto || _autoExtractSlideTitle(slides[rIdx], rIdx) || `Slide ${rIdx + 1}`).trim();
        inp.value = autoVal;
        inp.style.borderColor = 'var(--border-strong)';
        syncEmptyWarn(false);
        inp.focus();
      };
    }
    if (outBtn) {
      outBtn.onclick = () => {
        setRowDepth(row, Math.max(0, (parseInt(row.dataset.depth, 10) || 0) - 1));
        if (inp) inp.focus();
      };
    }
    if (inBtn) {
      inBtn.onclick = () => {
        setRowDepth(row, (parseInt(row.dataset.depth, 10) || 0) + 1);
        if (inp) inp.focus();
      };
    }
    if (inp) {
      inp.onfocus = () => {
        inp.style.borderColor = 'var(--border-strong)';
        inp.style.background = 'var(--bg-panel)';
        const thumbCard = ov.querySelector(`.toc-ed-thumb-card[data-idx="${rIdx}"]`);
        if (thumbCard) thumbCard.scrollIntoView({ block: 'nearest' });
      };
      inp.onblur = () => {
        inp.style.borderColor = 'transparent';
        inp.style.background = 'transparent';
      };
      inp.oninput = () => {
        if ((inp.value || '').trim()) {
          inp.style.borderColor = 'var(--border-strong)';
        }
        syncEmptyWarn(false);
      };
      inp.onkeydown = (e) => {
        if (e.key === 'Tab') {
          e.preventDefault();
          const curD = parseInt(row.dataset.depth, 10) || 0;
          setRowDepth(row, e.shiftKey ? Math.max(0, curD - 1) : curD + 1);
        } else if (e.key === 'ArrowDown' || e.key === 'Enter') {
          e.preventDefault();
          const next = rows[rIdx + 1]?.querySelector('.toc-ed-title');
          if (next) next.focus();
        } else if (e.key === 'ArrowUp') {
          e.preventDefault();
          const prev = rows[rIdx - 1]?.querySelector('.toc-ed-title');
          if (prev) prev.focus();
        }
      };
    }
  });

  const openSlideZoom = async (idx) => {
    const s = slides[idx];
    if (!s) return;
    if (!s._domLoaded && typeof ensureSlideDom === 'function') {
      await ensureSlideDom(idx);
    }
    let zoomOv = document.getElementById('toc-ed-zoom');
    if (zoomOv) zoomOv.remove();
    const sw = s.slideWidth || 1280;
    const sh = s.slideHeight || 720;
    const maxW = Math.min(860, window.innerWidth - 64);
    const maxH = window.innerHeight - 100;
    const scale = Math.min(maxW / sw, maxH / sh);
    zoomOv = document.createElement('div');
    zoomOv.id = 'toc-ed-zoom';
    zoomOv.style.cssText = 'position:fixed;inset:0;z-index:10000;background:rgba(0,0,0,0.85);display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;padding:20px;';
    zoomOv.innerHTML = `
      <div style="display:flex;align-items:center;justify-content:space-between;width:${Math.round(sw * scale)}px;color:#f8fafc;font-size:13px;font-weight:600;">
        <span>Slide ${idx + 1}</span>
        <button type="button" id="toc-zoom-close" class="modal-close-x" title="Close (Esc)" aria-label="Close">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor"><path d="M19 6.41L17.59 5 12 10.59 6.41 5 5 6.41 10.59 12 5 17.59 6.41 19 12 13.41 17.59 19 19 17.59 13.41 12z"/></svg>
        </button>
      </div>
      <div style="width:${Math.round(sw * scale)}px;height:${Math.round(sh * scale)}px;border-radius:8px;overflow:hidden;background:#ffffff;box-shadow:0 20px 60px rgba(0,0,0,0.6);">
        <div style="width:${sw}px;height:${sh}px;transform:scale(${scale});transform-origin:top left;pointer-events:none;position:relative;">${s.domHtml || ''}${_slideThumbVideoHtml(s)}</div>
      </div>
    `;
    document.body.appendChild(zoomOv);
    if (typeof resolveStageImages === 'function') resolveStageImages(zoomOv);
    document.getElementById('toc-zoom-close').onclick = () => zoomOv.remove();
    zoomOv.onclick = (e) => { if (e.target === zoomOv) zoomOv.remove(); };
  };
  ov.querySelectorAll('.toc-ed-thumb').forEach(th => {
    th.onclick = () => openSlideZoom(Number(th.dataset.zoomIdx));
  });

  const thumbsScroll = document.getElementById('toc-ed-thumbs');
  const mountTocThumb = async (card) => {
    if (!card || card.dataset.tocMounted === '1') return;
    card.dataset.tocMounted = '1';
    const idx = Number(card.dataset.idx);
    const s = slides[idx];
    if (!s) return;
    if (!s._domLoaded && typeof ensureSlideDom === 'function') {
      await ensureSlideDom(idx);
    }
    const inner = card.querySelector('.toc-ed-thumb-inner');
    if (inner && !inner.dataset.filled) {
      inner.dataset.filled = '1';
      inner.innerHTML = (s.domHtml || '') + _slideThumbVideoHtml(s);
      if (typeof resolveStageImages === 'function') resolveStageImages(inner);
    }
    const rowInput = ov.querySelector(`.toc-ed-row[data-idx="${idx}"] .toc-ed-title`);
    if (rowInput && !(s.tocTitle && s.tocTitle.trim())) {
      const betterTitle = _autoExtractSlideTitle(s, idx);
      if (betterTitle && rowInput.value === (rowInput.dataset.auto || '')) {
        rowInput.value = betterTitle;
        rowInput.dataset.auto = betterTitle;
      }
    }
  };
  let tocObs = null;
  if (typeof IntersectionObserver !== 'undefined' && thumbsScroll) {
    tocObs = new IntersectionObserver((entries) => {
      entries.forEach(ent => {
        if (!ent.isIntersecting) return;
        mountTocThumb(ent.target);
        tocObs.unobserve(ent.target);
      });
    }, { root: thumbsScroll, rootMargin: '240px 0px' });
    ov.querySelectorAll('.toc-ed-thumb-card').forEach(card => tocObs.observe(card));
  } else {
    ov.querySelectorAll('.toc-ed-thumb-card').forEach(card => mountTocThumb(card));
  }

  let modalClosed = false;
  const closeModal = () => {
    modalClosed = true;
    if (tocObs) { tocObs.disconnect(); tocObs = null; }
    document.removeEventListener('keydown', onEsc);
    const z = document.getElementById('toc-ed-zoom');
    if (z) z.remove();
    ov.remove();
  };
  const onEsc = (e) => {
    if (e.key !== 'Escape') return;
    const z = document.getElementById('toc-ed-zoom');
    if (z) { z.remove(); return; }
    closeModal();
  };
  document.addEventListener('keydown', onEsc);
  document.getElementById('toc-ed-close').onclick = closeModal;
  document.getElementById('toc-ed-cancel').onclick = closeModal;
  ov.onclick = (e) => { if (e.target === ov) closeModal(); };

  const saveBtnEl = document.getElementById('toc-ed-save');
  const unloadedIndices = slides.map((s, idx) => (!s._domLoaded ? idx : -1)).filter(idx => idx >= 0);
  if (unloadedIndices.length && saveBtnEl && typeof ensureSlideDom === 'function') {
    let loadedDone = slides.length - unloadedIndices.length;
    const syncSaveBtn = () => {
      if (modalClosed || !saveBtnEl) return;
      if (loadedDone < slides.length) {
        saveBtnEl.disabled = true;
        saveBtnEl.style.opacity = '0.55';
        saveBtnEl.textContent = `Loading slides (${loadedDone}/${slides.length})…`;
      } else {
        saveBtnEl.disabled = false;
        saveBtnEl.style.opacity = '';
        saveBtnEl.textContent = 'Save & Finalize TOC';
      }
    };
    syncSaveBtn();
    let cursor = 0;
    const worker = async () => {
      while (!modalClosed && cursor < unloadedIndices.length) {
        const idx = unloadedIndices[cursor++];
        await ensureSlideDom(idx);
        if (modalClosed) return;
        const s = slides[idx];
        const rowInput = ov.querySelector(`.toc-ed-row[data-idx="${idx}"] .toc-ed-title`);
        if (rowInput && s && !(s.tocTitle && s.tocTitle.trim())) {
          const betterTitle = _autoExtractSlideTitle(s, idx);
          if (betterTitle && rowInput.value === (rowInput.dataset.auto || '')) {
            rowInput.value = betterTitle;
            rowInput.dataset.auto = betterTitle;
          }
        }
        loadedDone += 1;
        syncSaveBtn();
      }
    };
    Promise.all(Array.from({ length: Math.min(6, unloadedIndices.length) }, worker));
  }

  document.getElementById('toc-ed-save').onclick = async () => {
    const saveBtn = document.getElementById('toc-ed-save');
    if (slides.some(s => !s._domLoaded)) {
      showToast('Please wait until all slides finish loading');
      return;
    }
    const emptyRows = syncEmptyWarn(true);
    if (emptyRows.length) {
      emptyRows.forEach(row => {
        const tInp = row.querySelector('.toc-ed-title');
        if (tInp) tInp.style.borderColor = '#ef4444';
      });
      const firstInp = emptyRows[0].querySelector('.toc-ed-title');
      emptyRows[0].scrollIntoView({ block: 'center', behavior: 'smooth' });
      if (firstInp) firstInp.focus();
      showToast(`Please add a title or hide ${emptyRows.length} empty slide${emptyRows.length > 1 ? 's' : ''} before saving`);
      return;
    }
    if (saveBtn) { saveBtn.disabled = true; saveBtn.textContent = 'Saving...'; }
    const items = rows.map(row => {
      const idx = Number(row.dataset.idx);
      const tInp = row.querySelector('.toc-ed-title');
      const raw = (tInp?.value || '').trim();
      const autoT = (tInp?.dataset.auto || '').trim();
      const tocTitle = (raw && raw !== autoT) ? raw : (slides[idx]?.tocTitle ? raw : '');
      const tocLevel = Math.max(0, parseInt(row.dataset.depth, 10) || 0);
      const tocHidden = row.dataset.hidden === '1';
      return { index: idx, tocTitle, tocLevel, tocHidden };
    });
    const res = await fetch('/api/studio/toc', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ items }),
    });
    if (res.ok) {
      items.forEach(it => {
        if (slides[it.index]) {
          slides[it.index].tocTitle = it.tocTitle;
          slides[it.index].tocLevel = it.tocLevel;
          slides[it.index].tocHidden = !!it.tocHidden;
        }
      });
      studioState.playerSettings = studioState.playerSettings || {};
      studioState.playerSettings.tocFinalized = true;
      closeModal();
      renderInspector();
      showToast('Table of Contents finalized');
    } else if (saveBtn) {
      saveBtn.disabled = false;
      saveBtn.textContent = 'Save & Finalize TOC';
      showToast('Failed to save TOC', 'error');
    }
  };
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
      <div class="prop-title" style="margin-bottom:0;">SCORM API Progress</div>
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
  const allClipsNow = getAllClips();
  const multiClips = selectedAudioKeys.size > 1 ? allClipsNow.filter(c => selectedAudioKeys.has(c.audioKey)) : [];
  const clip = multiClips.length > 1 ? null : (selectedAudioKey ? allClipsNow.find(c => c.audioKey === selectedAudioKey) : null);
  const hasAudioSel = !!(clip || multiClips.length > 1);
  const tabsBar = document.getElementById('insp-tabs');
  const headerTitle = document.getElementById('insp-header-title');
  const backSlideBtn = document.getElementById('insp-back-slide');
  if (tabsBar) tabsBar.style.display = hasAudioSel ? 'none' : 'grid';
  if (backSlideBtn) {
    backSlideBtn.style.display = hasAudioSel ? 'inline-flex' : 'none';
    backSlideBtn.onclick = () => {
      clearAudioSelection();
      document.querySelectorAll('.a-clip').forEach(n => n.classList.remove('selected'));
      renderInspector();
    };
  }
  if (headerTitle) {
    headerTitle.innerHTML = hasAudioSel
      ? '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 18V5l12-2v13"/><circle cx="6" cy="18" r="3"/><circle cx="18" cy="16" r="3"/></svg> Audio Settings'
      : '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/></svg> Slide Settings';
  }
  if (!hasAudioSel && !['slide', 'interactions', 'scorm'].includes(activeInspectorTab)) {
    activeInspectorTab = 'slide';
  }
  document.querySelectorAll('#insp-tabs .insp-tab').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.inspTab === activeInspectorTab);
    btn.onclick = () => {
      activeInspectorTab = btn.dataset.inspTab || 'slide';
      clearAudioSelection();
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
    const volPct = Math.round(curVol * 100);
    const fmtSec = (s) => {
      const n = Math.max(0, Math.floor(Number(s) || 0));
      return `${Math.floor(n / 60)}:${String(n % 60).padStart(2, '0')}`;
    };
    const slideSpanText = _fmtAudioSlideSpan(clip.startSec, Number(clip.durationSec) || 5, clip.slideIndex, !!clip.loop, clip.endSlide);
    const _langsList = (typeof getStudioAudioLanguages === 'function') ? getStudioAudioLanguages() : ['English'];
    const _curClipLang = (typeof getCueLang === 'function') ? getCueLang(clip) : 'English';
    const langFieldHtml = _langsList.length > 1 ? `
      <label class="prop-field">
        <span>Language Track</span>
        <select id="insp-lang" class="select-dark" style="width:100%;">
          ${_langsList.map(l => `<option value="${escapeHtml(l)}"${l === _curClipLang ? ' selected' : ''}>${escapeHtml(l)}</option>`).join('')}
        </select>
      </label>
    ` : '';
    clipHtml = `
      <div class="prop-sub">${slideSpanText} · ${clipDur}s${Number(trimIn) > 0 ? ` (in ${trimIn}s)` : ''}</div>
      <audio id="insp-audio-preview" preload="metadata" style="display:none;" src="/api/studio/audio/${encodeURIComponent(clip.audioKey)}"></audio>
      <div class="insp-audio-player">
        <div class="insp-ap-top">
          <button type="button" class="insp-ap-play" id="insp-ap-play" title="Play / Pause preview" aria-label="Play audio preview">
            <svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor"><polygon points="6 4 20 12 6 20 6 4"/></svg>
          </button>
          <div class="insp-ap-time"><span id="insp-ap-cur">0:00</span> / <span id="insp-ap-dur">${fmtSec(clip.durationSec || 0)}</span></div>
        </div>
        <input type="range" id="insp-ap-seek" class="insp-ap-seek" min="0" max="1000" step="1" value="0" style="--pct:0%" aria-label="Seek audio preview" />
      </div>
      ${langFieldHtml}
      <label class="prop-field">
        <span id="insp-vol-label">Volume (${volPct}%)</span>
        <input type="range" id="insp-vol" min="0" max="1" step="0.05" value="${curVol}" style="--pct:${volPct}%" />
      </label>
      <div style="display:grid; grid-template-columns:1fr 1fr; gap:6px; margin-top:4px;">
        <button class="btn btn-sm" id="insp-crop-ph" title="Crop end of audio to current playhead" style="display:inline-flex;align-items:center;justify-content:center;gap:6px;">
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="6" cy="6" r="3"/><circle cx="6" cy="18" r="3"/><line x1="20" y1="4" x2="8.12" y2="15.88"/><line x1="14.47" y1="14.48" x2="20" y2="20"/><line x1="8.12" y1="8.12" x2="12" y2="12"/></svg>
          <span>Crop @ Playhead</span>
        </button>
        <button class="btn btn-sm" id="insp-revert-crop" title="Restore audio to its full uncropped length" style="display:inline-flex;align-items:center;justify-content:center;gap:6px;">
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><polyline points="3 3 3 8 8 8"/></svg>
          <span>Revert Crop</span>
        </button>
        <button class="btn btn-sm" id="insp-dl-audio" style="grid-column:1 / -1;display:inline-flex;align-items:center;justify-content:center;gap:7px;">
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
          <span>Download Audio</span>
        </button>
        <button class="btn btn-danger btn-sm" id="insp-del" style="grid-column:1 / -1;display:inline-flex;align-items:center;justify-content:center;gap:7px;">
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg>
          <span>Delete Audio</span>
        </button>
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
          <button type="button" class="btn btn-sm" id="insp-reset-steps" title="Equally distribute step times across slide duration" style="display:inline-flex;align-items:center;gap:4px;padding:2px 8px;font-size:10.5px;">
            <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="6" y1="4" x2="6" y2="20"/><line x1="12" y1="4" x2="12" y2="20"/><line x1="18" y1="4" x2="18" y2="20"/></svg>
            <span>Evenly Space</span>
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
          <option value="strict" ${slide.requireAllClicks === true ? 'selected' : ''}>Block Next Until All Items Clicked</option>
          <option value="free" ${slide.requireAllClicks !== true ? 'selected' : ''}>Allow Next Anytime</option>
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
          Show Lesson Outline (TOC)${_infoTip('Shows the slide-out table of contents drawer in the exported SCORM player.')}
        </label>
        ${ps.showMenu !== false ? `<button type="button" class="btn btn-sm" id="btn-open-toc-editor" style="width:100%;margin-top:4px;display:flex;align-items:center;justify-content:space-between;gap:8px;padding:7px 10px;background:var(--bg-canvas);border:1px solid var(--border-strong);border-radius:7px;font-weight:600;color:var(--text-primary);">
          <span style="display:inline-flex;align-items:center;gap:7px;">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="color:var(--accent,#e0ac73);"><line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><line x1="3" y1="6" x2="3.01" y2="6"/><line x1="3" y1="12" x2="3.01" y2="12"/><line x1="3" y1="18" x2="3.01" y2="18"/></svg>
            <span>Edit Module Outline (TOC)</span>
          </span>
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" style="opacity:0.75;"><polyline points="9 18 15 12 9 6"/></svg>
        </button>` : ''}
    `;
  }

  const _wrapCard = (title, inner) => `<div class="prop-group"><div class="prop-title">${title}</div>${inner}</div>`;
  body.innerHTML = (() => {
    if (multiClips.length > 1) {
      const avgVol = multiClips.reduce((acc, c) => acc + Math.min(1, Math.max(0, Number(c.volume ?? 1))), 0) / multiClips.length;
      const volPct = Math.round(avgVol * 100);
      const _langsList = (typeof getStudioAudioLanguages === 'function') ? getStudioAudioLanguages() : ['English'];
      const multiLangHtml = _langsList.length > 1 ? `
        <label class="prop-field">
          <span>Move to Language Track</span>
          <select id="insp-multi-lang" class="select-dark" style="width:100%;">
            <option value="">— Keep current —</option>
            ${_langsList.map(l => `<option value="${escapeHtml(l)}">${escapeHtml(l)}</option>`).join('')}
          </select>
        </label>
      ` : '';
      return _wrapCard(`${multiClips.length} Audio Clips Selected`, `
        <div class="prop-sub">Drag any selected clip horizontally to time, or vertically onto another language track.</div>
        ${multiLangHtml}
        <label class="prop-field">
          <span id="insp-multi-vol-label">Volume (${volPct}%)</span>
          <input type="range" id="insp-multi-vol" min="0" max="1" step="0.05" value="${avgVol.toFixed(2)}" style="--pct:${volPct}%" />
        </label>
        <button class="btn btn-sm" id="insp-multi-dl" style="width:100%;margin-top:4px;display:inline-flex;align-items:center;justify-content:center;gap:7px;">
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
          <span>Download ${multiClips.length} Selected (.zip)</span>
        </button>
        <button class="btn btn-danger btn-sm" id="insp-multi-del" style="width:100%;margin-top:4px;display:inline-flex;align-items:center;justify-content:center;gap:7px;">
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg>
          <span>Delete ${multiClips.length} Selected</span>
        </button>
      `);
    }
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

  if (multiClips.length > 1) {
    const mv = document.getElementById('insp-multi-vol');
    const mvLbl = document.getElementById('insp-multi-vol-label');
    if (mv) {
      mv.oninput = () => {
        const v = Math.min(1, Math.max(0, Number(mv.value)));
        const pct = Math.round(v * 100);
        mv.style.setProperty('--pct', `${pct}%`);
        if (mvLbl) mvLbl.textContent = `Volume (${pct}%)`;
        multiClips.forEach(mc => {
          const cObj = (studioState.slides[mc.slideIndex]?.audioCues || []).find(c => c.audioKey === mc.audioKey);
          if (cObj) cObj.volume = v;
          if (previewAudioMap[mc.audioKey]) previewAudioMap[mc.audioKey].volume = v;
        });
      };
      mv.onchange = async () => {
        const v = Math.min(1, Math.max(0, Number(mv.value)));
        await Promise.all(multiClips.map(mc => fetch(`/api/studio/audio/${encodeURIComponent(mc.audioKey)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ volume: v }),
        })));
      };
    }
    const ml = document.getElementById('insp-multi-lang');
    if (ml) {
      ml.onchange = async () => {
        const nextLang = ml.value;
        if (!nextLang) return;
        if (typeof pushStudioHistory === 'function') pushStudioHistory('Move clips to track');
        multiClips.forEach(mc => {
          const cObj = (studioState.slides[mc.slideIndex]?.audioCues || []).find(c => c.audioKey === mc.audioKey);
          if (cObj) cObj.lang = nextLang;
        });
        renderAll();
        await Promise.all(multiClips.map(mc => fetch(`/api/studio/audio/${encodeURIComponent(mc.audioKey)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ lang: nextLang }),
        })));
        showToast(`Moved ${multiClips.length} clips to ${getLangLabel(nextLang)}`);
      };
    }
    const md = document.getElementById('insp-multi-del');
    const mdl = document.getElementById('insp-multi-dl');
    if (mdl) {
      mdl.onclick = () => {
        const keys = multiClips.map(mc => mc.audioKey).join(',');
        _triggerAudioDownload(`/api/studio/audio/download-all?keys=${encodeURIComponent(keys)}`);
        showToast(`Downloading ${multiClips.length} selected audio clip(s)...`);
      };
    }
    if (md) {
      md.onclick = () => {
        if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
        deleteAudioClipsInstant(multiClips.map(mc => mc.audioKey));
      };
    }
  }

  if (clip) {
    const inspAudioEl = document.getElementById('insp-audio-preview');
    const apPlayBtn = document.getElementById('insp-ap-play');
    const apCurEl = document.getElementById('insp-ap-cur');
    const apDurEl = document.getElementById('insp-ap-dur');
    const apSeek = document.getElementById('insp-ap-seek');
    const volInput = document.getElementById('insp-vol');
    const volLabel = document.getElementById('insp-vol-label');
    const langSel = document.getElementById('insp-lang');
    if (langSel) {
      langSel.onchange = async () => {
        const nextLang = langSel.value;
        if (typeof pushStudioHistory === 'function') pushStudioHistory('Move clip to track');
        const cObj = (studioState.slides[clip.slideIndex]?.audioCues || []).find(c => c.audioKey === clip.audioKey);
        if (cObj) cObj.lang = nextLang;
        renderAll();
        const r = await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ lang: nextLang }),
        });
        if (r.ok) {
          showToast(`Moved to ${getLangLabel(nextLang)} track`);
        }
      };
    }
    const initVol = Math.min(1, Math.max(0, Number(clip.volume ?? 1)));
    const fmtTime = (s) => {
      const n = Math.max(0, Math.floor(Number(s) || 0));
      return `${Math.floor(n / 60)}:${String(n % 60).padStart(2, '0')}`;
    };
    const playSvg = '<svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor"><polygon points="6 4 20 12 6 20 6 4"/></svg>';
    const pauseSvg = '<svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor"><rect x="6" y="4" width="4" height="16"/><rect x="14" y="4" width="4" height="16"/></svg>';
    let isSeeking = false;
    if (inspAudioEl) {
      inspAudioEl.volume = initVol;
      const getDur = () => (Number.isFinite(inspAudioEl.duration) && inspAudioEl.duration > 0) ? inspAudioEl.duration : (Number(clip.durationSec) || 0);
      const syncSeekUi = () => {
        const d = getDur();
        const t = inspAudioEl.currentTime || 0;
        const pct = d > 0 ? Math.min(100, Math.max(0, (t / d) * 100)) : 0;
        if (apCurEl) apCurEl.textContent = fmtTime(t);
        if (apDurEl && d > 0) apDurEl.textContent = fmtTime(d);
        if (apSeek) {
          apSeek.value = String(Math.round(pct * 10));
          apSeek.style.setProperty('--pct', `${pct.toFixed(2)}%`);
        }
      };
      inspAudioEl.addEventListener('loadedmetadata', syncSeekUi);
      inspAudioEl.addEventListener('durationchange', syncSeekUi);
      inspAudioEl.addEventListener('timeupdate', () => { if (!isSeeking) syncSeekUi(); });
      inspAudioEl.addEventListener('play', () => { if (apPlayBtn) apPlayBtn.innerHTML = pauseSvg; });
      inspAudioEl.addEventListener('pause', () => { if (apPlayBtn) apPlayBtn.innerHTML = playSvg; });
      inspAudioEl.addEventListener('ended', () => {
        if (apPlayBtn) apPlayBtn.innerHTML = playSvg;
        syncSeekUi();
      });
    }
    if (apPlayBtn && inspAudioEl) {
      apPlayBtn.onclick = () => {
        if (inspAudioEl.paused) inspAudioEl.play().catch(() => { });
        else inspAudioEl.pause();
      };
    }
    if (apSeek && inspAudioEl) {
      const startSeek = () => { isSeeking = true; };
      const endSeek = () => { isSeeking = false; };
      apSeek.addEventListener('pointerdown', startSeek);
      apSeek.addEventListener('pointerup', endSeek);
      apSeek.addEventListener('pointercancel', endSeek);
      apSeek.oninput = () => {
        const d = (Number.isFinite(inspAudioEl.duration) && inspAudioEl.duration > 0) ? inspAudioEl.duration : (Number(clip.durationSec) || 0);
        const pct = Math.min(100, Math.max(0, Number(apSeek.value) / 10));
        apSeek.style.setProperty('--pct', `${pct.toFixed(2)}%`);
        const targetT = (pct / 100) * d;
        if (apCurEl) apCurEl.textContent = fmtTime(targetT);
        if (d > 0) inspAudioEl.currentTime = targetT;
      };
      apSeek.onchange = endSeek;
    }
    if (volInput) {
      volInput.oninput = () => {
        const v = Math.min(1, Math.max(0, Number(volInput.value)));
        const pct = Math.round(v * 100);
        volInput.style.setProperty('--pct', `${pct}%`);
        if (volLabel) volLabel.textContent = `Volume (${pct}%)`;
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
    document.getElementById('insp-crop-ph').onclick = async () => {
      if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
      const newDur = Math.max(0.2, Math.round((playheadSec - clip.startSec) * 10) / 10);
      if (playheadSec <= clip.startSec + 0.15) {
        showToast('Move playhead inside the audio clip to crop');
        return;
      }
      if (typeof pushStudioHistory === 'function') pushStudioHistory('Crop audio');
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
    document.getElementById('insp-revert-crop').onclick = async () => {
      if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
      const wf = waveformCache[clip.audioKey];
      let fullDur = (wf && Number.isFinite(wf.duration) && wf.duration > 0)
        ? wf.duration
        : ((inspAudioEl && Number.isFinite(inspAudioEl.duration) && inspAudioEl.duration > 0) ? inspAudioEl.duration : 0);
      if (!fullDur) {
        fullDur = await new Promise((resolve) => {
          const probe = new Audio(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`);
          probe.preload = 'metadata';
          probe.onloadedmetadata = () => resolve(Number.isFinite(probe.duration) ? probe.duration : 0);
          probe.onerror = () => resolve(0);
        });
      }
      if (!fullDur || fullDur <= 0) {
        showToast('Could not read full audio duration');
        return;
      }
      const restoredDur = Math.max(0.2, Math.round(fullDur * 100) / 100);
      if (typeof pushStudioHistory === 'function') pushStudioHistory('Revert audio crop');
      const r = await fetch(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ trimStartSec: 0, durationSec: restoredDur }),
      });
      if (r.ok) {
        const cObj = (studioState.slides[clip.slideIndex]?.audioCues || []).find(c => c.audioKey === clip.audioKey);
        if (cObj) {
          cObj.trimStartSec = 0;
          cObj.durationSec = restoredDur;
        }
        showToast(`Reverted crop to full length (${restoredDur.toFixed(1)}s)`);
        renderAll();
      }
    };
    const dlAudioBtn = document.getElementById('insp-dl-audio');
    if (dlAudioBtn) {
      dlAudioBtn.onclick = () => {
        _triggerAudioDownload(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}/download`);
        showToast(`Downloading ${clip.label || 'audio'}...`);
      };
    }
    document.getElementById('insp-del').onclick = () => {
      if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
      deleteAudioClipsInstant([clip.audioKey]);
    };
  }

  if (!slide) return;
  const saveSlideTiming = async (newDur, newStepTimes) => {
    if (typeof pauseStudioPlayback === 'function') pauseStudioPlayback();
    const payload = {};
    const prevDur = Number(slide.durationSec) || 5;
    if (newDur !== undefined) payload.durationSec = Math.max(1, Number(newDur) || 5);
    if (Array.isArray(newStepTimes)) payload.stepTimes = newStepTimes;
    if (typeof pushStudioHistory === 'function') pushStudioHistory(`Slide ${currentSlide + 1} timing`);
    if (payload.durationSec !== undefined) {
      slide.durationSec = payload.durationSec;
      if (payload.stepTimes === undefined && Array.isArray(slide.stepTimes)) {
        slide.stepTimes = _scaleStepTimesClient(slide.stepTimes, prevDur, payload.durationSec);
      }
    }
    if (payload.stepTimes !== undefined) slide.stepTimes = payload.stepTimes;
    renderAll();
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
      if (typeof pushStudioHistory === 'function') pushStudioHistory('Change next button gate');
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
  ['ps-resume', 'ps-score', 'ps-speed'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.onchange = savePlayerSettings;
  });
  const psMenuEl = document.getElementById('ps-menu');
  if (psMenuEl) {
    psMenuEl.onchange = async () => {
      await savePlayerSettings();
      if (psMenuEl.checked) openTocEditorModal();
    };
  }
  const openTocBtn = document.getElementById('btn-open-toc-editor');
  if (openTocBtn) openTocBtn.onclick = openTocEditorModal;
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
  const snapClipsList = getAllClips();
  const getSnapTargets = (excludeAudioKey = null, excludeSlideEnd = null, excludeStepKey = null) => {
    const set = new Set([0, playheadSec]);
    ranges.forEach(r => {
      set.add(r.start);
      if (excludeSlideEnd === null || Math.abs(r.end - excludeSlideEnd) > 0.001) set.add(r.end);
      const sObj = studioState.slides[r.index];
      const stTimes = getSlideStepTimes(sObj);
      for (let st = 1; st < stTimes.length; st++) {
        if (excludeStepKey === `${r.index}:${st}`) continue;
        set.add(r.start + (Number(stTimes[st]) || 0));
      }
    });
    snapClipsList.forEach(c => {
      if (c.audioKey !== excludeAudioKey) {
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
          const rawTime = Math.max(prevLimit, Math.min(maxLimit, origTime + dx / pxPerSec));
          const rawGlobal = r.start + rawTime;
          const snapT = me.altKey ? null : findBestSnap(rawGlobal, getSnapTargets(null, null, `${r.index}:${st}`));
          if (snapT !== null && snapT >= r.start + prevLimit - 1e-6 && snapT <= r.start + maxLimit + 1e-6) {
            newTime = Math.max(prevLimit, Math.min(maxLimit, Math.round((snapT - r.start) * 100) / 100));
            showSnapGuide(snapT);
          } else {
            newTime = Math.max(prevLimit, Math.min(maxLimit, Math.round(rawTime * 10) / 10));
            hideSnapGuide();
          }
          lineEl.style.left = (newTime * pxPerSec) + 'px';
        };

        const onUp = async () => {
          hideSnapGuide();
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
          if (typeof pushStudioHistory === 'function') pushStudioHistory('Move step marker');
          const updated = [...times];
          updated[st] = newTime;
          s.stepTimes = updated;
          playheadSec = r.start + newTime;
          currentSlide = r.index;
          currentStep = st;
          renderAll();
          const res = await fetch(`/api/studio/slide/${r.index}`, {
            method: 'PATCH',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ stepTimes: updated }),
          });
          if (res.ok) {
            const data = await res.json();
            s.stepTimes = data.stepTimes;
          } else {
            s.stepTimes = times;
            renderAll();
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
        const rawDur = Math.max(1.0, origDur + dx / pxPerSec);
        const rawEnd = r.start + rawDur;
        const snapT = me.altKey ? null : findBestSnap(rawEnd, getSnapTargets(null, r.end));
        if (snapT !== null && snapT >= r.start + 1.0) {
          newDur = Math.round((snapT - r.start) * 100) / 100;
          showSnapGuide(snapT);
        } else {
          newDur = Math.max(1.0, Math.round(rawDur * 2) / 2);
          hideSnapGuide();
        }
        const newWidth = Math.max(32, newDur * pxPerSec - 2);
        const deltaPx = newWidth - origWidth;
        el.style.width = newWidth + 'px';
        el.querySelector('.v-clip-dur').textContent = newDur.toFixed(1) + 's';
        const previewTimes = _scaleStepTimesClient(times, origDur, newDur);
        el.querySelectorAll('.v-step-line').forEach(lineEl => {
          const stIdx = Number(lineEl.dataset.step);
          if (previewTimes && previewTimes[stIdx] !== undefined) {
            const leftPx = Math.max(10, Math.min(newDur * pxPerSec - 12, previewTimes[stIdx] * pxPerSec));
            lineEl.style.left = leftPx + 'px';
          }
        });
        for (let k = r.index + 1; k < allSlideEls.length; k++) {
          allSlideEls[k].style.left = (origLefts[k] + deltaPx) + 'px';
        }
      };

      const onUp = async () => {
        hideSnapGuide();
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        if (newDur === origDur) return;
        if (typeof pushStudioHistory === 'function') pushStudioHistory(`Resize Slide ${r.index + 1}`);
        const origStepTimes = Array.isArray(s.stepTimes) ? s.stepTimes.slice() : s.stepTimes;
        s.durationSec = newDur;
        if (Array.isArray(s.stepTimes)) {
          s.stepTimes = _scaleStepTimesClient(s.stepTimes, origDur, newDur);
        }
        renderAll();
        const res = await fetch(`/api/studio/slide/${r.index}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ durationSec: newDur }),
        });
        if (res.ok) {
          const data = await res.json();
          s.durationSec = data.durationSec;
          if (Array.isArray(data.stepTimes)) s.stepTimes = data.stepTimes;
          showToast(`Slide ${r.index + 1} extended to ${newDur.toFixed(1)}s`);
        } else {
          s.durationSec = origDur;
          s.stepTimes = origStepTimes;
          renderAll();
        }
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    };

    vLane.appendChild(el);
  });

  // Multi-Language Audio Tracks (one labeled lane per language, drag vertically to move clips between languages)
  _bindStudioLanguageToolbar();
  const langs = (typeof getStudioAudioLanguages === 'function') ? getStudioAudioLanguages() : ['English'];
  const hdrsWrap = document.getElementById('audio-track-headers-wrap');
  const lanesWrap = document.getElementById('audio-lanes-wrap');
  const allAudioClipsAllLangs = getAllClips();

  if (hdrsWrap && lanesWrap) {
    hdrsWrap.innerHTML = '';
    lanesWrap.innerHTML = '';
  }

  langs.forEach((langName, langIdx) => {
    const langCode = langName;
    const langLabel = langName;
    const isHidden = langs.length > 1 && hiddenStudioAudioLangs.has(langCode);
    const isPrimary = langIdx === 0;
    const aLane = document.createElement('div');
    aLane.className = 'track-lane audio-lane' + (isHidden ? ' is-lang-hidden' : '');
    aLane.dataset.lang = langCode;
    if (isPrimary) aLane.id = 'audio-lane';

    const hdrEl = document.createElement('div');
    hdrEl.className = 'track-label lang-track-header' + (getActiveStudioAudioLang() === langCode ? ' is-active-lang' : '') + (isHidden ? ' is-lang-hidden' : '');
    hdrEl.dataset.lang = langCode;
    if (isPrimary) hdrEl.id = 'audio-track-header';
    hdrEl.style.cssText = 'display:flex; flex-direction:column; align-items:flex-start; justify-content:flex-start; gap:6px; padding:10px 10px;';

    const allAudioClips = allAudioClipsAllLangs
      .filter(c => (typeof getCueLang === 'function' ? getCueLang(c) : 'English') === langCode)
      .slice()
      .sort((a, b) => {
        const la = audioLaneMemory.has(a.audioKey) ? audioLaneMemory.get(a.audioKey) : Number.MAX_SAFE_INTEGER;
        const lb = audioLaneMemory.has(b.audioKey) ? audioLaneMemory.get(b.audioKey) : Number.MAX_SAFE_INTEGER;
        return (la - lb) || (a.startSec - b.startSec) || a.audioKey.localeCompare(b.audioKey);
      });
    const laneIntervals = [];
    const clipLanes = new Map();
    const fitsInLane = (intervals, start, end) => !intervals.some(iv => start < iv.end - 0.01 && end > iv.start + 0.01);
    allAudioClips.forEach(c => {
      const cStart = Number(c.startSec) || 0;
      const cEnd = cStart + Math.max(0.2, Number(c.durationSec) || 5.0);
      let laneIdx = laneIntervals.findIndex(intervals => fitsInLane(intervals, cStart, cEnd));
      if (laneIdx === -1) {
        laneIdx = laneIntervals.length;
        laneIntervals.push([{ start: cStart, end: cEnd }]);
      } else {
        laneIntervals[laneIdx].push({ start: cStart, end: cEnd });
      }
      clipLanes.set(c.audioKey, laneIdx);
      audioLaneMemory.set(c.audioKey, laneIdx);
    });
    const laneCount = Math.max(1, laneIntervals.length);
    const aLaneHeight = isHidden ? 30 : Math.max(56, laneCount * 48 + 14);
    aLane.style.height = aLaneHeight + 'px';
    hdrEl.style.height = aLaneHeight + 'px';
    if (isHidden) {
      hdrEl.style.padding = '5px 10px';
      hdrEl.style.justifyContent = 'center';
    }

    const eyeSvg = isHidden
      ? '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94"/><path d="M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19"/><line x1="1" y1="1" x2="23" y2="23"/></svg>'
      : '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>';
    const dlSvg = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>';

    hdrEl.innerHTML = isHidden ? `
      <div style="display:flex;align-items:center;justify-content:space-between;width:100%;gap:4px;">
        <span style="font-size:11px;color:var(--text-muted);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">A${langIdx + 1} · ${escapeHtml(langLabel)} (hidden)</span>
        <div style="display:inline-flex;align-items:center;gap:2px;flex-shrink:0;">
          ${allAudioClips.length ? `<button type="button" class="lang-icon-btn" data-dl-lang="${escapeHtml(langCode)}" title="Download ${escapeHtml(langLabel)} audio${allAudioClips.length > 1 ? ' (.zip)' : ''}">${dlSvg}</button>` : ''}
          <button type="button" class="lang-icon-btn" data-toggle-hide-lang="${escapeHtml(langCode)}" title="Show ${escapeHtml(langLabel)} track">${eyeSvg}</button>
        </div>
      </div>
    ` : `
      <div style="display:flex;align-items:center;justify-content:space-between;width:100%;gap:4px;">
        <div style="min-width:0;cursor:pointer;" class="lang-hdr-activate" title="Click to preview this language">
          <strong style="display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">A${langIdx + 1} · ${escapeHtml(langLabel)}</strong>
          <span ${isPrimary ? 'id="audio-track-sub"' : ''}>${allAudioClips.length ? `${allAudioClips.length} clip${allAudioClips.length > 1 ? 's' : ''}` : 'Empty'}</span>
        </div>
        <div style="display:inline-flex;align-items:center;gap:2px;flex-shrink:0;">
          ${allAudioClips.length ? `<button type="button" class="lang-icon-btn" data-dl-lang="${escapeHtml(langCode)}" title="Download ${escapeHtml(langLabel)} audio${allAudioClips.length > 1 ? ' (.zip)' : ''}">${dlSvg}</button>` : ''}
          ${langs.length > 1 ? `<button type="button" class="lang-icon-btn" data-toggle-hide-lang="${escapeHtml(langCode)}" title="Hide ${escapeHtml(langLabel)} track while editing">${eyeSvg}</button>` : ''}
          ${langs.length > 1 ? `<button type="button" class="lang-del-btn" data-del-lang="${escapeHtml(langCode)}" title="Remove ${escapeHtml(langLabel)} track">&times;</button>` : ''}
        </div>
      </div>
      <button class="btn btn-sm"${isPrimary ? ' id="btn-add-mp3"' : ''} data-add-lang="${escapeHtml(langCode)}" title="Add MP3 to ${escapeHtml(langLabel)} track at playhead"
        style="padding:2px 8px; font-size:10px; border-color:var(--audio-border); color:var(--audio-text);">+ Add</button>
    `;
    const activateEl = hdrEl.querySelector('.lang-hdr-activate');
    if (activateEl) {
      activateEl.onclick = () => {
        activeStudioAudioLang = langCode;
        if (typeof stopPreviewAudio === 'function') stopPreviewAudio();
        showToast(`Previewing ${langLabel} audio`);
        renderTimeline();
      };
    }
    const toggleHideBtn = hdrEl.querySelector('[data-toggle-hide-lang]');
    if (toggleHideBtn) {
      toggleHideBtn.onclick = (ev) => {
        ev.stopPropagation();
        if (hiddenStudioAudioLangs.has(langCode)) {
          hiddenStudioAudioLangs.delete(langCode);
        } else {
          hiddenStudioAudioLangs.add(langCode);
        }
        saveHiddenStudioAudioLangs();
        renderTimeline();
      };
    }
    const addLangBtn = hdrEl.querySelector('[data-add-lang]');
    if (addLangBtn) {
      addLangBtn.onclick = () => {
        pendingUploadLang = langCode;
        const picker = document.getElementById('mp3-picker');
        if (picker) picker.click();
      };
    }
    const dlLangBtn = hdrEl.querySelector('[data-dl-lang]');
    if (dlLangBtn) {
      dlLangBtn.onclick = (ev) => {
        ev.stopPropagation();
        _triggerAudioDownload(`/api/studio/audio/download-all?lang=${encodeURIComponent(langCode)}`);
        showToast(allAudioClips.length > 1 ? `Downloading ${langLabel} audio (.zip)...` : `Downloading ${langLabel} audio...`);
      };
    }
    const delLangBtn = hdrEl.querySelector('[data-del-lang]');
    if (delLangBtn) {
      delLangBtn.onclick = (ev) => {
        ev.stopPropagation();
        _openRemoveLanguageModal(langCode);
      };
    }

    if (hdrsWrap && lanesWrap) {
      hdrsWrap.appendChild(hdrEl);
      lanesWrap.appendChild(aLane);
    }

    if (isHidden) {
      aLane.innerHTML = `<div class="lang-hidden-strip" title="Hidden while editing — click the eye icon or Show All to expand">${escapeHtml(langLabel)} track hidden (${allAudioClips.length} clip${allAudioClips.length !== 1 ? 's' : ''})</div>`;
      return;
    }

    if (!allAudioClips.length) {
      const emptyBox = document.createElement('div');
      const firstW = Math.max(240, (studioState.slides[0]?.durationSec || 5) * pxPerSec);
      emptyBox.className = 'a-empty-tile';
      emptyBox.style.width = `${firstW}px`;
      emptyBox.textContent = `+ Add ${langLabel} audio or drop .mp3`;
      emptyBox.title = `Click to add ${langLabel} audio or drag a clip here`;
      emptyBox.onclick = () => {
        pendingUploadLang = langCode;
        document.getElementById('mp3-picker').click();
      };
      aLane.appendChild(emptyBox);
    }
    allAudioClips.forEach(clip => {
      const el = document.createElement('div');
      const laneIdx = clipLanes.get(clip.audioKey) || 0;
      const isPending = !!clip._pending;
      el.className = 'a-clip' + (isAudioSelected(clip.audioKey) ? ' selected' : '') + (isPending ? ' is-pending' : '');
      el.dataset.audioKey = clip.audioKey;
      el.style.left = (clip.startSec * pxPerSec) + 'px';
      el.style.top = (7 + laneIdx * 48) + 'px';
      el.style.width = Math.max(44, clip.durationSec * pxPerSec) + 'px';
      el.innerHTML = isPending ? `
      <div class="a-clip-title"><span class="a-clip-spinner"></span>${escapeHtml(clip.label || 'Audio')}</div>
      <div class="a-clip-meta">Loading audio…</div>
    ` : `
      <canvas class="a-clip-wave"></canvas>
      <div class="a-clip-resize-left" title="Drag left edge to crop start"></div>
      <div class="a-clip-title">${escapeHtml(clip.label || clip.audioKey)}</div>
      <div class="a-clip-meta">${_fmtAudioSlideSpan(clip.startSec, clip.durationSec, clip.slideIndex, false, clip.endSlide)} · ${clip.durationSec.toFixed(1)}s</div>
      <div class="a-clip-resize" title="Drag right edge to crop end"></div>
    `;
      if (isPending) {
        aLane.appendChild(el);
        return;
      }
      const waveCanvas = el.querySelector('.a-clip-wave');
      ensureWaveform(clip.audioKey, waveCanvas, Number(clip.trimStartSec) || 0, Number(clip.durationSec) || 5.0, false);
      el.oncontextmenu = (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        selectedAudioKey = clip.audioKey;
        document.querySelectorAll('#audio-lanes-wrap .a-clip').forEach(n => n.classList.toggle('selected', n === el));
        renderInspector();
        const menu = document.getElementById('audio-ctx-menu');
        menu.style.left = ev.clientX + 'px';
        menu.style.top = ev.clientY + 'px';
        menu.style.display = 'block';
        const ctxDl = document.getElementById('ctx-dl-audio');
      if (ctxDl) {
        ctxDl.onclick = () => {
          menu.style.display = 'none';
          _triggerAudioDownload(`/api/studio/audio/${encodeURIComponent(clip.audioKey)}/download`);
          showToast(`Downloading ${clip.label || 'audio'}...`);
        };
      }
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
        document.querySelectorAll('#audio-lanes-wrap .a-clip').forEach(n => n.classList.toggle('selected', n === el));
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
          el.querySelector('.a-clip-meta').textContent = `${_fmtAudioSlideSpan(newStart, newDur, clip.slideIndex, false, clip.endSlide)} · ${newDur.toFixed(1)}s (in ${newTrim.toFixed(1)}s)`;
          drawClipWaveform(waveCanvas, clip.audioKey, newTrim, newDur, false);
        };
        const onUp = async () => {
          hideSnapGuide();
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          if (newTrim === origTrim && newDur === origDur) return;
          if (typeof pushStudioHistory === 'function') pushStudioHistory('Trim audio start');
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
        document.querySelectorAll('#audio-lanes-wrap .a-clip').forEach(n => n.classList.toggle('selected', n === el));
        renderInspector();
        const startX = ev.clientX;
        const origDur = Number(clip.durationSec) || 5.0;
        const trimIn = Number(clip.trimStartSec) || 0;
        const wf = waveformCache[clip.audioKey];
        const maxDur = (wf && wf.duration) ? Math.max(0.2, Math.round((wf.duration - trimIn) * 100) / 100) : Infinity;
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
          el.querySelector('.a-clip-meta').textContent = `${_fmtAudioSlideSpan(clip.startSec, newDur, clip.slideIndex, false, clip.endSlide)} · ${newDur.toFixed(1)}s`;
          drawClipWaveform(waveCanvas, clip.audioKey, Number(clip.trimStartSec) || 0, newDur, false);
        };
        const onUp = async () => {
          hideSnapGuide();
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          if (newDur === origDur) return;
          if (typeof pushStudioHistory === 'function') pushStudioHistory('Trim audio end');
          const cObj = (studioState.slides[clip.slideIndex]?.audioCues || []).find(c => c.audioKey === clip.audioKey);
          if (cObj) cObj.durationSec = newDur;
          renderAll();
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
        if (ev.ctrlKey || ev.metaKey || ev.shiftKey) {
          if (selectedAudioKeys.has(clip.audioKey)) {
            selectedAudioKeys.delete(clip.audioKey);
            if (selectedAudioKey === clip.audioKey) {
              selectedAudioKey = selectedAudioKeys.size ? Array.from(selectedAudioKeys)[0] : null;
            }
          } else {
            selectedAudioKeys.add(clip.audioKey);
            selectedAudioKey = clip.audioKey;
          }
          document.querySelectorAll('#audio-lanes-wrap .a-clip').forEach(n => n.classList.toggle('selected', isAudioSelected(n.dataset.audioKey)));
          renderInspector();
          return;
        }
        if (!isAudioSelected(clip.audioKey)) {
          selectSingleAudio(clip.audioKey);
        } else {
          selectedAudioKey = clip.audioKey;
        }
        document.querySelectorAll('#audio-lanes-wrap .a-clip').forEach(n => n.classList.toggle('selected', isAudioSelected(n.dataset.audioKey)));
        renderInspector();

        const startX = ev.clientX;
        const origStartSec = clip.startSec;
        const dragGroup = (selectedAudioKeys.size > 1 && isAudioSelected(clip.audioKey))
          ? allAudioClips.filter(c => selectedAudioKeys.has(c.audioKey) && !c._pending).map(c => ({
            clip: c,
            origStart: c.startSec,
            el: aLane.querySelector(`.a-clip[data-audio-key="${CSS.escape(c.audioKey)}"]`),
            newStart: c.startSec,
          }))
          : [{ clip, origStart: origStartSec, el, newStart: origStartSec }];
        let newStart = origStartSec;
        let moved = false;
        let hoveredLang = langCode;

        const onMove = (me) => {
          const dx = me.clientX - startX;
          if (Math.abs(dx) > 3) moved = true;
          // Detect if user dragged clip vertically onto a different language lane
          hoveredLang = langCode;
          document.querySelectorAll('#audio-lanes-wrap .audio-lane').forEach(ln => {
            const lr = ln.getBoundingClientRect();
            const hit = me.clientY >= lr.top && me.clientY <= lr.bottom;
            ln.classList.toggle('is-lang-drop-target', hit && ln.dataset.lang !== langCode);
            if (hit && ln.dataset.lang) {
              hoveredLang = ln.dataset.lang;
              if (hoveredLang !== langCode) moved = true;
            }
          });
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
          const deltaSec = newStart - origStartSec;
          dragGroup.forEach(item => {
            item.newStart = Math.max(0, Math.round((item.origStart + deltaSec) * 100) / 100);
            if (item.el) {
              item.el.style.left = (item.newStart * pxPerSec) + 'px';
              const loc = timeToSlideOffset(item.newStart);
              const dur = Number(item.clip.durationSec) || 5.0;
              item.el.querySelector('.a-clip-meta').textContent = `${_fmtAudioSlideSpan(item.newStart, dur, loc.slideIndex, false, item.clip.endSlide)} · ${dur.toFixed(1)}s`;
            }
          });
        };

        const onUp = async () => {
          hideSnapGuide();
          document.querySelectorAll('#audio-lanes-wrap .audio-lane.is-lang-drop-target').forEach(ln => ln.classList.remove('is-lang-drop-target'));
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          if (!moved) return;
          const langChanged = hoveredLang && hoveredLang !== langCode;
          if (typeof pushStudioHistory === 'function') pushStudioHistory(langChanged ? 'Move clip to track' : 'Move audio clip');
          const patches = [];
          dragGroup.forEach(item => {
            const loc = timeToSlideOffset(item.newStart);
            const times = getSlideStepTimes(studioState.slides[loc.slideIndex]);
            const stepBaseSec = times[loc.stepIndex] || 0;
            const delayAfterStepMs = Math.max(0, Math.round((loc.offsetSec - stepBaseSec) * 1000));
            let movedCue = null;
            studioState.slides.forEach(s => {
              const idx = (s.audioCues || []).findIndex(c => c.audioKey === item.clip.audioKey);
              if (idx >= 0) movedCue = s.audioCues.splice(idx, 1)[0];
            });
            if (movedCue) {
              movedCue.step = loc.stepIndex;
              movedCue.delayMs = delayAfterStepMs;
              if (langChanged) movedCue.lang = hoveredLang;
              studioState.slides[loc.slideIndex].audioCues.push(movedCue);
            }
            const bodyPatch = {
              slideIndex: loc.slideIndex,
              stepIndex: loc.stepIndex,
              delayMs: delayAfterStepMs,
            };
            if (langChanged) bodyPatch.lang = hoveredLang;
            patches.push(fetch(`/api/studio/audio/${encodeURIComponent(item.clip.audioKey)}`, {
              method: 'PATCH',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify(bodyPatch),
            }));
          });
          renderAll();
          await Promise.all(patches);
          if (langChanged) showToast(`Moved to ${getLangLabel(hoveredLang)} track`);
        };

        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      };

      aLane.appendChild(el);
    });

    // Marquee / rubber-band drag selection on empty space in audio lane
    aLane.onmousedown = (ev) => {
      if (ev.button !== 0 || ev.target !== aLane) return;
      ev.preventDefault();
      const laneRect = aLane.getBoundingClientRect();
      const startX = ev.clientX - laneRect.left;
      const startY = ev.clientY - laneRect.top;
      const additive = ev.ctrlKey || ev.metaKey || ev.shiftKey;
      const baseSelection = additive ? new Set(selectedAudioKeys) : new Set();
      let boxEl = null;
      let dragged = false;

      const onMove = (me) => {
        const curX = Math.max(0, Math.min(laneRect.width, me.clientX - laneRect.left));
        const curY = Math.max(0, Math.min(laneRect.height, me.clientY - laneRect.top));
        if (!dragged && (Math.abs(curX - startX) > 4 || Math.abs(curY - startY) > 4)) {
          dragged = true;
          boxEl = document.createElement('div');
          boxEl.className = 'a-marquee-box';
          aLane.appendChild(boxEl);
        }
        if (!dragged || !boxEl) return;
        const x1 = Math.min(startX, curX);
        const y1 = Math.min(startY, curY);
        const x2 = Math.max(startX, curX);
        const y2 = Math.max(startY, curY);
        boxEl.style.left = x1 + 'px';
        boxEl.style.top = y1 + 'px';
        boxEl.style.width = (x2 - x1) + 'px';
        boxEl.style.height = (y2 - y1) + 'px';

        const nextSel = new Set(baseSelection);
        aLane.querySelectorAll('.a-clip:not(.is-pending)').forEach(clipEl => {
          const cx1 = parseFloat(clipEl.style.left) || 0;
          const cy1 = parseFloat(clipEl.style.top) || 0;
          const cx2 = cx1 + (clipEl.offsetWidth || parseFloat(clipEl.style.width) || 0);
          const cy2 = cy1 + (clipEl.offsetHeight || 42);
          const overlaps = x1 < cx2 && x2 > cx1 && y1 < cy2 && y2 > cy1;
          if (overlaps && clipEl.dataset.audioKey) nextSel.add(clipEl.dataset.audioKey);
        });
        selectedAudioKeys = nextSel;
        selectedAudioKey = nextSel.size ? Array.from(nextSel)[0] : null;
        document.querySelectorAll('#audio-lanes-wrap .a-clip').forEach(n => n.classList.toggle('selected', isAudioSelected(n.dataset.audioKey)));
      };

      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        if (boxEl && boxEl.parentNode) boxEl.parentNode.removeChild(boxEl);
        if (!dragged && !additive) {
          clearAudioSelection();
          document.querySelectorAll('#audio-lanes-wrap .a-clip').forEach(n => n.classList.remove('selected'));
        }
        renderInspector();
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    };
  }); // end langs.forEach

  updatePlayheadUI(false);
  _syncTimelineHeaderScroll();
}

let _tlScrollSyncBound = false;
function _syncTimelineHeaderScroll() {
  const scrollEl = document.getElementById('timeline-scroll');
  const hdrsEl = document.querySelector('.track-headers');
  if (!scrollEl || !hdrsEl) return;
  hdrsEl.scrollTop = scrollEl.scrollTop;
  if (_tlScrollSyncBound) return;
  _tlScrollSyncBound = true;
  scrollEl.addEventListener('scroll', () => {
    hdrsEl.scrollTop = scrollEl.scrollTop;
  }, { passive: true });
  hdrsEl.addEventListener('wheel', (ev) => {
    if (Math.abs(ev.deltaY) > 0) {
      scrollEl.scrollTop += ev.deltaY;
      hdrsEl.scrollTop = scrollEl.scrollTop;
      ev.preventDefault();
    }
  }, { passive: false });
}

function updatePlayheadUI(autoScroll = isPlaying) {
  const px = playheadSec * pxPerSec;
  document.getElementById('playhead').style.left = px + 'px';
  const scroller = document.getElementById('timeline-scroll');
  if (autoScroll && scroller && (isPlaying || px < scroller.scrollLeft || px > scroller.scrollLeft + scroller.clientWidth - 40)) {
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
  updatePlayheadUI(true);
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
  if (!selectedAudioKey && !selectedAudioKeys.size) return;
  if (e.target && (e.target.closest('.a-clip') || e.target.closest('.inspector') || e.target.closest('#audio-ctx-menu') || e.target.closest('.audio-lane'))) {
    return;
  }
  clearAudioSelection();
  document.querySelectorAll('.a-clip.selected').forEach(n => n.classList.remove('selected'));
  renderInspector();
});

const STUDIO_LANG_PRESETS = [
  'English', 'Hindi', 'Tamil', 'Telugu', 'Malayalam', 'Kannada',
  'Bengali', 'Marathi', 'Gujarati', 'Punjabi', 'Odia', 'Assamese',
];

async function _saveStudioAudioLanguages(nextLangs, nextDefault = null) {
  studioState.playerSettings = studioState.playerSettings || {};
  studioState.playerSettings.audioLanguages = nextLangs;
  if (nextDefault) studioState.playerSettings.defaultAudioLang = nextDefault;
  const r = await fetch('/api/studio/settings', {
    method: 'PATCH',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      audioLanguages: nextLangs,
      defaultAudioLang: studioState.playerSettings.defaultAudioLang || nextLangs[0],
    }),
  });
  if (r.ok) {
    const d = await r.json();
    if (d.playerSettings) studioState.playerSettings = d.playerSettings;
  }
}

function _openRemoveLanguageModal(langName) {
  const langs = getStudioAudioLanguages();
  if (langs.length <= 1) return;
  const others = langs.filter(l => l !== langName);
  const affected = getAllClips().filter(c => getCueLang(c) === langName);

  let modal = document.getElementById('studio-remove-lang-modal');
  if (!modal) {
    modal = document.createElement('div');
    modal.id = 'studio-remove-lang-modal';
    modal.style.cssText = 'position:fixed;inset:0;z-index:9998;background:rgba(0,0,0,0.68);display:flex;align-items:center;justify-content:center;padding:20px;';
    document.body.appendChild(modal);
  }

  const hasClips = affected.length > 0;
  modal.innerHTML = `
    <div style="width:400px;max-width:100%;background:var(--bg-panel);border:1px solid var(--border-strong);border-radius:12px;padding:20px;box-shadow:0 20px 50px rgba(0,0,0,0.6);overflow-wrap:anywhere;">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;margin-bottom:8px;">
        <strong style="font-size:14px;color:var(--text-primary);">Remove "${escapeHtml(langName)}" track?</strong>
        <button type="button" class="btn btn-sm" id="rm-lang-close" style="padding:2px 7px;">&times;</button>
      </div>
      ${hasClips ? `
        <div style="font-size:12px;color:var(--text-secondary);line-height:1.45;margin-bottom:14px;">
          This track has <strong>${affected.length}</strong> audio clip${affected.length > 1 ? 's' : ''}. Choose whether to move them to another language track or delete them permanently.
        </div>
        <label class="prop-field" style="margin-bottom:14px;">
          <span>Move clips to</span>
          <select id="rm-lang-target" class="select-dark" style="width:100%;">
            ${others.map(l => `<option value="${escapeHtml(l)}">${escapeHtml(l)}</option>`).join('')}
          </select>
        </label>
        <div style="display:flex;flex-direction:column;gap:8px;">
          <button type="button" class="btn btn-primary btn-sm" id="rm-lang-move" style="width:100%;padding:8px 12px;">Move ${affected.length} clip${affected.length > 1 ? 's' : ''} &amp; Remove Track</button>
          <button type="button" class="btn btn-danger btn-sm" id="rm-lang-delete" style="width:100%;padding:8px 12px;">Delete ${affected.length} clip${affected.length > 1 ? 's' : ''} &amp; Remove Track</button>
          <button type="button" class="btn btn-sm" id="rm-lang-cancel" style="width:100%;padding:7px 12px;">Cancel</button>
        </div>
      ` : `
        <div style="font-size:12px;color:var(--text-secondary);line-height:1.45;margin-bottom:16px;">
          This track is currently empty. Removing it will delete the track from this project.
        </div>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn btn-sm" id="rm-lang-cancel">Cancel</button>
          <button type="button" class="btn btn-danger btn-sm" id="rm-lang-delete">Remove Track</button>
        </div>
      `}
    </div>
  `;
  modal.style.display = 'flex';
  const close = () => { modal.style.display = 'none'; };
  modal.onclick = (ev) => { if (ev.target === modal) close(); };
  modal.querySelector('#rm-lang-close').onclick = close;
  modal.querySelector('#rm-lang-cancel').onclick = close;

  const finalizeRemove = async (nextDefaultCandidate) => {
    hiddenStudioAudioLangs.delete(langName);
    saveHiddenStudioAudioLangs();
    const nextLangs = langs.filter(l => l !== langName);
    const nextDef = getStudioDefaultAudioLang() === langName ? nextDefaultCandidate : getStudioDefaultAudioLang();
    if (activeStudioAudioLang === langName) activeStudioAudioLang = nextDef;
    await _saveStudioAudioLanguages(nextLangs, nextDef);
    close();
    renderAll();
  };

  const moveBtn = modal.querySelector('#rm-lang-move');
  if (moveBtn) {
    moveBtn.onclick = async () => {
      const target = modal.querySelector('#rm-lang-target').value || others[0];
      moveBtn.disabled = true;
      if (typeof pushStudioHistory === 'function') pushStudioHistory(`Remove ${langName} track`);
      affected.forEach(mc => {
        const cObj = (studioState.slides[mc.slideIndex]?.audioCues || []).find(c => c.audioKey === mc.audioKey);
        if (cObj) cObj.lang = target;
      });
      await Promise.all(affected.map(mc => fetch(`/api/studio/audio/${encodeURIComponent(mc.audioKey)}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ lang: target }),
      })));
      await finalizeRemove(target);
      showToast(`Moved ${affected.length} clip(s) to ${target} and removed ${langName}`);
    };
  }

  modal.querySelector('#rm-lang-delete').onclick = async () => {
    const keys = affected.map(mc => mc.audioKey);
    if (typeof pushStudioHistory === 'function') pushStudioHistory(`Remove ${langName} track`);
    if (keys.length) {
      if (typeof stopPreviewAudio === 'function') stopPreviewAudio();
      studioState.slides.forEach(s => {
        if (Array.isArray(s.audioCues)) {
          s.audioCues = s.audioCues.filter(c => !keys.includes(c.audioKey));
        }
      });
      await Promise.all(keys.map(k => fetch(`/api/studio/audio/${encodeURIComponent(k)}`, { method: 'DELETE' })));
    }
    await finalizeRemove(others[0]);
    showToast(keys.length ? `Deleted ${keys.length} clip(s) and removed ${langName}` : `Removed ${langName} track`);
  };
}

function _openAddLanguageModal() {
  let modal = document.getElementById('studio-add-lang-modal');
  if (!modal) {
    modal = document.createElement('div');
    modal.id = 'studio-add-lang-modal';
    modal.style.cssText = 'position:fixed;inset:0;z-index:9998;background:rgba(0,0,0,0.65);display:flex;align-items:center;justify-content:center;padding:20px;';
    document.body.appendChild(modal);
  }
  const existing = new Set(getStudioAudioLanguages().map(l => l.toLowerCase()));
  const avail = STUDIO_LANG_PRESETS.filter(p => !existing.has(p.toLowerCase()));
  modal.innerHTML = `
    <div style="width:360px;max-width:100%;background:var(--bg-panel);border:1px solid var(--border-strong);border-radius:10px;padding:16px;box-shadow:0 18px 40px rgba(0,0,0,0.5);">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
        <strong style="font-size:13px;color:var(--text-primary);">Add Audio Language Track</strong>
        <button type="button" class="btn btn-sm" id="lang-modal-close">&times;</button>
      </div>
      ${avail.length ? `
        <div style="font-size:11px;color:var(--text-muted);margin-bottom:6px;">Quick Add</div>
        <div style="display:flex;flex-wrap:wrap;gap:6px;margin-bottom:12px;">
          ${avail.map(p => `<button type="button" class="btn btn-sm" data-pick-lang="${escapeHtml(p)}">+ ${escapeHtml(p)}</button>`).join('')}
        </div>
      ` : ''}
      <div style="font-size:11px;color:var(--text-muted);margin-bottom:6px;">Or Custom Language</div>
      <div style="margin-bottom:10px;">
        <input type="text" id="lang-custom-label" placeholder="e.g. Konkani, Manipuri, Sindhi..." style="width:100%;background:var(--bg-canvas);border:1px solid var(--border-strong);color:var(--text-primary);border-radius:5px;padding:6px 8px;font-size:12px;" />
      </div>
      <button type="button" class="btn btn-primary btn-sm" id="lang-custom-add" style="width:100%;">Add Custom Language</button>
    </div>
  `;
  modal.style.display = 'flex';
  const close = () => { modal.style.display = 'none'; };
  modal.onclick = (ev) => { if (ev.target === modal) close(); };
  modal.querySelector('#lang-modal-close').onclick = close;
  const doAdd = async (name) => {
    const cleanName = String(name || '').trim().slice(0, 40);
    if (!cleanName) return showToast('Enter a language name');
    const cur = getStudioAudioLanguages().slice();
    if (cur.some(l => l.toLowerCase() === cleanName.toLowerCase())) {
      return showToast(`${cleanName} already exists`);
    }
    cur.push(cleanName);
    activeStudioAudioLang = cleanName;
    await _saveStudioAudioLanguages(cur);
    close();
    showToast(`Added ${cleanName} audio track`);
    renderAll();
  };
  modal.querySelectorAll('[data-pick-lang]').forEach(btn => {
    btn.onclick = () => doAdd(btn.dataset.pickLang);
  });
  modal.querySelector('#lang-custom-add').onclick = () => {
    doAdd(modal.querySelector('#lang-custom-label').value);
  };
}

function _triggerAudioDownload(url) {
  const a = document.createElement('a');
  a.href = url;
  a.download = '';
  document.body.appendChild(a);
  a.click();
  a.remove();
}

function _bindStudioLanguageToolbar() {
  const addBtn = document.getElementById('btn-add-lang');
  const sel = document.getElementById('studio-active-lang');
  const bar = document.getElementById('studio-lang-bar');
  const langs = (typeof getStudioAudioLanguages === 'function') ? getStudioAudioLanguages() : [];
  if (addBtn) addBtn.onclick = _openAddLanguageModal;

  // Show compact "Show all (N hidden)" button when any language track is hidden
  if (bar) {
    let showAllBtn = document.getElementById('btn-show-all-langs');
    const hiddenCount = langs.filter(l => hiddenStudioAudioLangs.has(l)).length;
    if (langs.length > 1 && hiddenCount > 0) {
      if (!showAllBtn) {
        showAllBtn = document.createElement('button');
        showAllBtn.type = 'button';
        showAllBtn.id = 'btn-show-all-langs';
        showAllBtn.className = 'btn btn-sm';
        showAllBtn.style.cssText = 'padding:2px 8px;font-size:10.5px;border-color:var(--audio-border);color:var(--audio-text);';
        bar.insertBefore(showAllBtn, addBtn || null);
      }
      showAllBtn.textContent = `Show all (${hiddenCount} hidden)`;
      showAllBtn.onclick = () => {
        hiddenStudioAudioLangs.clear();
        saveHiddenStudioAudioLangs();
        renderTimeline();
      };
    } else if (showAllBtn) {
      showAllBtn.remove();
    }
  }
  if (sel) {
    if (langs.length > 1) {
      sel.style.display = 'inline-block';
      const cur = getActiveStudioAudioLang();
      sel.innerHTML = langs.map(l => `<option value="${escapeHtml(l)}"${l === cur ? ' selected' : ''}>${escapeHtml(l)}</option>`).join('');
      sel.onchange = () => {
        activeStudioAudioLang = sel.value;
        if (typeof stopPreviewAudio === 'function') stopPreviewAudio();
        showToast(`Previewing ${getLangLabel(activeStudioAudioLang)} audio`);
        renderTimeline();
      };
    } else {
      sel.style.display = 'none';
    }
  }
}
