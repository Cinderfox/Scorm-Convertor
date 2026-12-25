let mountedMonitorSlide = -1;
let lastMonitorStateKey = '';
let studioRevealed = [];

function resolveStageImages(rootEl) {
  const imgs = studioState.imageData || {};
  rootEl.querySelectorAll('img[data-img-key]').forEach(el => {
    const k = el.dataset.imgKey;
    if (!k) return;
    el.loading = 'lazy';
    el.src = imgs[k] || `/api/studio/image/${encodeURIComponent(k)}`;
  });
}

function scaleMonitorStage() {
  const frame = document.getElementById('monitor-frame');
  const stage = document.getElementById('monitor-stage');
  const slide = studioState.slides[currentSlide];
  if (!frame || !stage || !slide) return;
  const sw = slide.slideWidth || 1280;
  const sh = slide.slideHeight || 720;
  const scale = Math.min(frame.clientWidth / sw, frame.clientHeight / sh);
  stage.style.width = sw + 'px';
  stage.style.height = sh + 'px';
  stage.style.left = Math.max(0, (frame.clientWidth - sw * scale) / 2) + 'px';
  stage.style.top = Math.max(0, (frame.clientHeight - sh * scale) / 2) + 'px';
  stage.style.transform = `scale(${scale})`;
}
window.addEventListener('resize', scaleMonitorStage);

const STUDIO_PRESET_MAP = {
  'appear': '', 'disappear': '',
  'fade': 'pptFadeIn', 'fade-out': 'pptFadeOut',
  'pulse': 'pptPulse',
};
const STUDIO_EMPH_KEYFRAMES = new Set(['pptPulse']);

function evalStudioSmilExpr(raw, elX, elY, elW, elH, tNorm = 0) {
  if (typeof raw === 'number') return raw;
  if (typeof raw !== 'string') return NaN;
  const expr = raw
    .replace(/#ppt_x/g, String(elX))
    .replace(/#ppt_y/g, String(elY))
    .replace(/#ppt_w/g, String(elW))
    .replace(/#ppt_h/g, String(elH))
    .replace(/\$/g, String(tNorm))
    .replace(/\bpi\b/g, 'Math.PI')
    .replace(/\b(sin|cos|abs|sqrt)\b/g, 'Math.$1');
  if (!/^[\d\s+\-*/().eEMathPIsincobqrt]+$/.test(expr)) return NaN;
  try { return Number(Function('"use strict";return (' + expr + ')')()); }
  catch (_) { return NaN; }
}

function studioSmilEase(op) {
  if (op.calc === 'discrete') return 'steps(1, end)';
  if (op.bounceEnd > 0) return 'cubic-bezier(0.34, 1.56, 0.64, 1)';
  const a = Number(op.accel) || 0;
  const d = Number(op.decel) || 0;
  if (a > 0 || d > 0) return `cubic-bezier(${(a * 0.85).toFixed(2)}, 0, ${(1 - d * 0.85).toFixed(2)}, 1)`;
  return 'cubic-bezier(0.22, 1, 0.36, 1)';
}

function studioSplitIterTokens(el, iterType) {
  if (!el) return [];
  if (el.dataset.iterSplit === iterType) return Array.from(el.querySelectorAll('.ppt-iter-tok'));
  const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, null);
  const nodes = [];
  let n;
  while ((n = walk.nextNode())) {
    if (n.nodeValue && n.nodeValue.trim().length > 0 && !n.parentElement.closest('svg')) nodes.push(n);
  }
  nodes.forEach(tn => {
    const parts = iterType === 'lt' ? Array.from(tn.nodeValue) : tn.nodeValue.split(/(\s+)/);
    const frag = document.createDocumentFragment();
    parts.forEach(pt => {
      if (!pt) return;
      if (/^\s+$/.test(pt)) {
        frag.appendChild(document.createTextNode(pt));
      } else {
        const sp = document.createElement('span');
        sp.className = 'ppt-iter-tok';
        sp.style.display = 'inline-block';
        sp.textContent = pt;
        frag.appendChild(sp);
      }
    });
    tn.parentNode.replaceChild(frag, tn);
  });
  el.dataset.iterSplit = iterType;
  return Array.from(el.querySelectorAll('.ppt-iter-tok'));
}

function runStudioSmilOps(el, ops, fallbackDur, sw, sh, extraDelay = 0) {
  if (!el || !el.animate || !Array.isArray(ops) || !ops.length) return false;
  let ran = false;
  ops.forEach(op => {
    const dur = Math.max(120, Number(op.dur) || fallbackDur || 400);
    const delay = Math.max(0, (Number(op.delay) || 0) + (extraDelay || 0));
    const ease = studioSmilEase(op);
    const timing = { duration: dur, delay, easing: ease, fill: 'both' };
    if (op.op === 'effect') {
      const flt = String(op.filter || 'fade').toLowerCase();
      const isOut = (op.dir === 'out');
      let kfs = null;
      if (flt.startsWith('wipe(')) {
        const d = flt.slice(5, -1);
        const map = { right: 'inset(0 100% 0 0)', left: 'inset(0 0 0 100%)', up: 'inset(100% 0 0 0)', down: 'inset(0 0 100% 0)' };
        const edge = map[d] || 'inset(0 100% 0 0)';
        kfs = isOut
          ? [{ opacity: 1, clipPath: 'inset(0 0 0 0)' }, { opacity: 0, clipPath: edge }]
          : [{ opacity: 0, clipPath: edge }, { opacity: 1, clipPath: 'inset(0 0 0 0)' }];
      } else if (flt.startsWith('barn(') || flt.startsWith('split(')) {
        const isH = flt.includes('horizontal');
        const mid = isH ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)';
        kfs = isOut
          ? [{ opacity: 1, clipPath: 'inset(0 0 0 0)' }, { opacity: 0, clipPath: mid }]
          : [{ opacity: 0, clipPath: mid }, { opacity: 1, clipPath: 'inset(0 0 0 0)' }];
      } else if (flt.startsWith('box(')) {
        kfs = isOut
          ? [{ opacity: 1, clipPath: 'inset(0 0 0 0)' }, { opacity: 0, clipPath: 'inset(50% 50% 50% 50%)' }]
          : [{ opacity: 0, clipPath: 'inset(50% 50% 50% 50%)' }, { opacity: 1, clipPath: 'inset(0 0 0 0)' }];
      } else if (flt.startsWith('circle(')) {
        kfs = isOut
          ? [{ opacity: 1, clipPath: 'circle(75% at 50% 50%)' }, { opacity: 0, clipPath: 'circle(0% at 50% 50%)' }]
          : [{ opacity: 0, clipPath: 'circle(0% at 50% 50%)' }, { opacity: 1, clipPath: 'circle(75% at 50% 50%)' }];
      } else if (flt.startsWith('plus(')) {
        const c0 = 'polygon(45% 0, 55% 0, 55% 45%, 100% 45%, 100% 55%, 55% 55%, 55% 100%, 45% 100%, 45% 55%, 0 55%, 0 45%, 45% 45%)';
        const c1 = 'polygon(0 0, 100% 0, 100% 0, 100% 0, 100% 100%, 100% 100%, 100% 100%, 0 100%, 0 100%, 0 100%, 0 0, 0 0)';
        kfs = isOut ? [{ opacity: 1, clipPath: c1 }, { opacity: 0, clipPath: c0 }] : [{ opacity: 0, clipPath: c0 }, { opacity: 1, clipPath: c1 }];
      } else if (flt.startsWith('blinds(') || flt.startsWith('randombar(')) {
        const isV = flt.includes('vertical');
        const dir = isV ? 'to right' : 'to bottom';
        el.style.webkitMaskImage = el.style.maskImage = `repeating-linear-gradient(${dir}, #000 0% var(--ppt-p), transparent var(--ppt-p) 10%)`;
        const anim = el.animate([{ '--ppt-p': isOut ? '10%' : '0%' }, { '--ppt-p': isOut ? '0%' : '10%' }], timing);
        anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; }, () => { });
        ran = true;
        return;
      } else if (flt.startsWith('wheel(') || flt.startsWith('wedge')) {
        const spMatch = flt.match(/wheel\((\d+)\)/);
        const spokes = spMatch ? Math.max(1, Math.min(8, Number(spMatch[1]))) : 1;
        const step = (100 / spokes).toFixed(3);
        el.style.webkitMaskImage = el.style.maskImage = `repeating-conic-gradient(#000 0% var(--ppt-p), transparent var(--ppt-p) ${step}%)`;
        const anim = el.animate([{ '--ppt-p': isOut ? `${step}%` : '0%' }, { '--ppt-p': isOut ? '0%' : `${step}%` }], { ...timing, easing: 'linear' });
        anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; }, () => { });
        ran = true;
        return;
      } else if (flt.startsWith('strips(')) {
        const ang = flt.includes('upleft') ? '315deg' : flt.includes('upright') ? '45deg' : flt.includes('downright') ? '135deg' : '225deg';
        el.style.webkitMaskImage = el.style.maskImage = `linear-gradient(${ang}, #000 var(--ppt-p), transparent calc(var(--ppt-p) + 4%))`;
        const anim = el.animate([{ '--ppt-p': isOut ? '100%' : '-4%' }, { '--ppt-p': isOut ? '-4%' : '100%' }], timing);
        anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; }, () => { });
        ran = true;
        return;
      } else if (flt.startsWith('checkerboard(')) {
        el.style.webkitMaskImage = el.style.maskImage = 'linear-gradient(90deg, #000 var(--ppt-p), transparent var(--ppt-p))';
        el.style.webkitMaskSize = el.style.maskSize = '48px 48px';
        const anim = el.animate([{ '--ppt-p': isOut ? '100%' : '0%' }, { '--ppt-p': isOut ? '0%' : '100%' }], timing);
        anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; el.style.webkitMaskSize = el.style.maskSize = ''; }, () => { });
        ran = true;
        return;
      } else if (flt.startsWith('diamond(')) {
        const pt = 'polygon(50% 50%, 50% 50%, 50% 50%, 50% 50%)';
        const full = 'polygon(50% -50%, 150% 50%, 50% 150%, -50% 50%)';
        kfs = isOut ? [{ opacity: 1, clipPath: full }, { opacity: 0, clipPath: pt }] : [{ opacity: 0, clipPath: pt }, { opacity: 1, clipPath: full }];
      } else if (flt.startsWith('dissolve')) {
        kfs = isOut
          ? [{ opacity: 1, filter: 'blur(0px)' }, { opacity: 0, filter: 'blur(6px)' }]
          : [{ opacity: 0, filter: 'blur(6px)' }, { opacity: 1, filter: 'blur(0px)' }];
      } else {
        kfs = isOut ? [{ opacity: 1 }, { opacity: 0 }] : [{ opacity: 0 }, { opacity: 1 }];
      }
      el.animate(kfs, timing);
      ran = true;
    } else if (op.op === 'scale') {
      const f = op.from || [1, 1];
      const t = op.to || (op.by ? [f[0] * op.by[0], f[1] * op.by[1]] : [1, 1]);
      el.animate([{ transform: `scale(${f[0]}, ${f[1]})` }, { transform: `scale(${t[0]}, ${t[1]})` }], { ...timing, composite: 'add' });
      ran = true;
    } else if (op.op === 'rot') {
      const f = op.from ?? 0;
      const t = op.to ?? (f + (op.by ?? 360));
      el.animate([{ transform: `rotate(${f}deg)` }, { transform: `rotate(${t}deg)` }], { ...timing, composite: 'add' });
      ran = true;
    } else if (op.op === 'motion' && Array.isArray(op.pts) && op.pts.length >= 2) {
      const kfs = op.pts.map(p => ({ transform: `translate(${(p[0] * sw).toFixed(1)}px, ${(p[1] * sh).toFixed(1)}px)` }));
      el.animate(kfs, { ...timing, composite: 'add' });
      ran = true;
    } else if (op.op === 'clr') {
      const prop = (op.attr === 'style.color' || op.attr === 'ppt_c') ? 'color' : (op.attr === 'stroke.color' ? 'borderColor' : 'backgroundColor');
      const cs = getComputedStyle(el);
      const fc = op.from || cs[prop] || 'inherit';
      const tc = op.to || cs[prop] || 'inherit';
      el.animate([{ [prop]: fc }, { [prop]: tc }], timing);
      ran = true;
    } else if (op.op === 'anim') {
      const attr = op.attr;
      const elW = (parseFloat(el.style.width) || el.offsetWidth || 1) / sw;
      const elH = (parseFloat(el.style.height) || el.offsetHeight || 1) / sh;
      const elX = (parseFloat(el.style.left) || el.offsetLeft || 0) / sw + elW / 2;
      const elY = (parseFloat(el.style.top) || el.offsetTop || 0) / sh + elH / 2;
      let rawKfs = op.kfs;
      if (!rawKfs || !rawKfs.length) {
        if (op.from !== undefined && op.to !== undefined) rawKfs = [{ t: 0, v: op.from }, { t: 1, v: op.to }];
        else if (op.by !== undefined) {
          const bv = evalStudioSmilExpr(op.by, elX, elY, elW, elH);
          const base = (attr === 'ppt_x') ? elX : (attr === 'ppt_y') ? elY : (attr === 'ppt_w') ? elW : (attr === 'ppt_h') ? elH : 0;
          if (isFinite(bv)) rawKfs = [{ t: 0, v: base }, { t: 1, v: base + bv }];
        }
      }
      if (rawKfs && rawKfs.length) {
        const kfs = rawKfs.map(kf => {
          const val = evalStudioSmilExpr(kf.v, elX, elY, elW, elH, kf.t || 0);
          if (!isFinite(val)) return null;
          const obj = { offset: kf.t };
          if (attr === 'ppt_x') obj.transform = `translateX(${((val - elX) * sw).toFixed(1)}px)`;
          else if (attr === 'ppt_y') obj.transform = `translateY(${((val - elY) * sh).toFixed(1)}px)`;
          else if (attr === 'ppt_w') obj.transform = `scaleX(${Math.max(0.01, val / Math.max(0.001, elW)).toFixed(4)})`;
          else if (attr === 'ppt_h') obj.transform = `scaleY(${Math.max(0.01, val / Math.max(0.001, elH)).toFixed(4)})`;
          else if (attr === 'style.opacity') obj.opacity = Math.max(0, Math.min(1, val));
          else if (attr === 'style.rotation' || attr === 'r' || attr === 'ppt_r') obj.transform = `rotate(${val}deg)`;
          else if (attr === 'xshear') obj.transform = `skewX(${val}deg)`;
          else if (attr === 'yshear') obj.transform = `skewY(${val}deg)`;
          else if (attr === 'style.fontSize') obj.fontSize = val < 5 ? `${(val * 100).toFixed(1)}%` : `${val}px`;
          return Object.keys(obj).length > 1 ? obj : null;
        }).filter(Boolean);
        if (kfs.length >= 2) {
          const useAdd = (attr !== 'style.opacity' && attr !== 'style.fontSize');
          el.animate(kfs, useAdd ? { ...timing, composite: 'add' } : timing);
          ran = true;
        }
      }
    }
  });
  return ran;
}

function applyStudioStepAnimations(slide, forceReplay = false, smoothTransition = true, activeTrigStep = null) {
  const stage = document.getElementById('monitor-stage');
  if (!stage || !slide) return;
  const waves = slide.animWaves || [];
  const interEffects = slide.interactiveEffects || {};
  const sw = slide.slideWidth || 1280;
  const sh = slide.slideHeight || 720;
  const visMap = {};
  const pVisMap = {};
  const offsetMap = {};
  const activeStepAnims = {};
  const pStepAnims = {};

  const markInit = (e) => {
    const sid = String(e[0]);
    const kind = e[2] || 'entr';
    const prg = e[7];
    if (kind === 'entr') {
      if (Array.isArray(prg)) {
        pVisMap[sid] = pVisMap[sid] || {};
        for (let pi = prg[0]; pi <= prg[1]; pi++) if (!(pi in pVisMap[sid])) pVisMap[sid][pi] = false;
      } else if (!(sid in visMap)) {
        visMap[sid] = false;
      }
    }
  };
  waves.forEach(effs => (effs || []).forEach(markInit));
  Object.values(interEffects).forEach(effs => (effs || []).forEach(markInit));

  const applyEff = (e, isCur) => {
    const sid = String(e[0]);
    const kind = e[2] || 'entr';
    const path = e[3];
    const preset = e[4] || 'fade';
    const dur = Math.max(150, Number(e[5]) || 400);
    const ops = e[6] || [];
    const prg = e[7];
    const iter = e[8];
    const spec = { kf: STUDIO_PRESET_MAP[preset] ?? (kind === 'exit' ? 'pptFadeOut' : kind === 'emph' ? 'pptPulse' : 'pptFadeIn'), dur, ops, iter };
    if (Array.isArray(prg)) {
      pVisMap[sid] = pVisMap[sid] || {};
      pStepAnims[sid] = pStepAnims[sid] || {};
      for (let pi = prg[0]; pi <= prg[1]; pi++) {
        if (kind === 'entr') { pVisMap[sid][pi] = true; if (isCur) pStepAnims[sid][pi] = spec; }
        else if (kind === 'exit') { pVisMap[sid][pi] = false; if (isCur) pStepAnims[sid][pi] = spec; }
        else if (kind === 'emph' && isCur) { pStepAnims[sid][pi] = spec; }
      }
      return;
    }
    if (kind === 'entr') {
      visMap[sid] = true;
      if (isCur) activeStepAnims[sid] = spec;
    } else if (kind === 'exit') {
      visMap[sid] = false;
      if (isCur) activeStepAnims[sid] = spec;
    } else if (kind === 'emph' && isCur) {
      activeStepAnims[sid] = spec;
    } else if (kind === 'path' && path) {
      const cur = offsetMap[sid] || [0, 0];
      offsetMap[sid] = [cur[0] + path[0], cur[1] + path[1]];
    }
  };

  for (let w = 0; w < Math.min(currentStep, waves.length); w++) {
    const isCur = (activeTrigStep === null && w === currentStep - 1);
    (waves[w] || []).forEach(e => applyEff(e, isCur));
  }

  const revLookup = {};
  Object.entries(slide.triggerMap || {}).forEach(([tid, stepIdx]) => { revLookup[stepIdx] = tid; });
  if (window._studioInterDelayTimers) {
    while (window._studioInterDelayTimers.length) clearTimeout(window._studioInterDelayTimers.pop());
  } else {
    window._studioInterDelayTimers = [];
  }
  const delayedEffs = [];
  studioRevealed.forEach(stepIdx => {
    const tid = revLookup[stepIdx];
    const isCur = (activeTrigStep !== null) ? (Number(stepIdx) === Number(activeTrigStep)) : false;
    (interEffects[tid] || []).forEach(e => {
      const effDelay = Number(e[9]) || 0;
      if (isCur && effDelay > 0) {
        delayedEffs.push({ e, effDelay });
      } else {
        applyEff(e, isCur);
      }
    });
  });

  const runTarget = (targetEl, nowHidden, animSpec) => {
    const wasHidden = targetEl.classList.contains('ppt-hidden');
    if (!smoothTransition) targetEl.classList.add('no-anim');
    else targetEl.classList.remove('no-anim');
    if (nowHidden) targetEl.classList.add('ppt-hidden');
    else targetEl.classList.remove('ppt-hidden');
    const stateChanged = (wasHidden !== nowHidden);
    const isEmphasis = animSpec && STUDIO_EMPH_KEYFRAMES.has(animSpec.kf);
    if (targetEl.getAnimations) targetEl.getAnimations().forEach(a => a.cancel());
    targetEl.classList.remove('ppt-exiting');
    const execSpec = () => {
      if (animSpec && animSpec.iter && animSpec.ops && animSpec.ops.length) {
        const toks = studioSplitIterTokens(targetEl, animSpec.iter.type);
        if (toks.length) {
          toks.forEach((tk, ti) => {
            if (tk.getAnimations) tk.getAnimations().forEach(a => a.cancel());
            runStudioSmilOps(tk, animSpec.ops, animSpec.dur, sw, sh, ti * (animSpec.iter.stepMs || 50));
          });
          return;
        }
      }
      if (animSpec && (!runStudioSmilOps(targetEl, animSpec.ops, animSpec.dur, sw, sh)) && animSpec.kf) {
        void targetEl.offsetWidth;
        targetEl.style.animation = `${animSpec.kf} ${animSpec.dur}ms cubic-bezier(0.22, 1, 0.36, 1) both`;
      }
    };
    if (forceReplay) {
      targetEl.style.animation = 'none';
      execSpec();
    } else if (smoothTransition && animSpec && (stateChanged || isEmphasis)) {
      targetEl.style.animation = 'none';
      if (nowHidden) {
        targetEl.classList.add('ppt-exiting');
        const totalMs = animSpec.dur + (animSpec.iter ? (animSpec.iter.stepMs * 24) : 0) + 60;
        setTimeout(() => targetEl.classList.remove('ppt-exiting'), totalMs);
      }
      execSpec();
    } else if (nowHidden) {
      targetEl.style.animation = 'none';
    }
  };

  stage.querySelectorAll('.ppt-slide-layer [data-shape-id]').forEach(el => {
    const sid = String(el.dataset.shapeId);
    runTarget(el, visMap[sid] === false, activeStepAnims[sid]);
    if (pVisMap[sid]) {
      const pEls = el.querySelectorAll('p');
      pEls.forEach((pEl, pi) => {
        if (pi in pVisMap[sid]) runTarget(pEl, pVisMap[sid][pi] === false, pStepAnims[sid] && pStepAnims[sid][pi]);
      });
    }
    const off = offsetMap[sid];
    if (off) {
      el.style.transform = `translate(${(off[0] * sw).toFixed(1)}px, ${(off[1] * sh).toFixed(1)}px)`;
    }
  });

  if (delayedEffs.length) {
    delayedEffs.forEach(({ e, effDelay }) => {
      const tId = setTimeout(() => {
        const sid = String(e[0]);
        const kind = e[2] || 'entr';
        const preset = e[4] || 'fade';
        const dur = Math.max(150, Number(e[5]) || 400);
        const ops = e[6] || [];
        const iter = e[8];
        const spec = { kf: STUDIO_PRESET_MAP[preset] ?? (kind === 'exit' ? 'pptFadeOut' : kind === 'emph' ? 'pptPulse' : 'pptFadeIn'), dur, ops, iter };
        stage.querySelectorAll(`.ppt-slide-layer [data-shape-id="${sid}"]`).forEach(el => {
          runTarget(el, kind === 'exit', spec);
        });
      }, effDelay);
      window._studioInterDelayTimers.push(tId);
    });
  }
}

let lastRenderedBinSignature = '';
let _binObserver = null;
function renderMediaBin(force = false) {
  const sig = studioState.slides.map(s => `${s.index}:${s.durationSec}:${(s.audioCues || []).length}`).join('|');
  const list = document.getElementById('slide-bin-list');
  if (!force && sig === lastRenderedBinSignature && list.children.length === studioState.slides.length) {
    Array.from(list.children).forEach((el, idx) => {
      el.classList.toggle('active', idx === currentSlide);
    });
    return;
  }
  lastRenderedBinSignature = sig;
  if (_binObserver) { _binObserver.disconnect(); _binObserver = null; }
  list.innerHTML = '';

  const mountThumb = async (card, s, idx) => {
    if (card.dataset.thumbMounted === '1') return;
    card.dataset.thumbMounted = '1';
    if (!s._domLoaded && typeof ensureSlideDom === 'function') {
      await ensureSlideDom(idx);
    }
    const inner = card.querySelector('.slide-card-thumb-inner');
    if (inner && !inner.dataset.filled) {
      inner.dataset.filled = '1';
      inner.innerHTML = s.domHtml || '';
      resolveStageImages(inner);
    }
  };

  const binScroll = document.getElementById('media-bin');
  if (typeof IntersectionObserver !== 'undefined') {
    _binObserver = new IntersectionObserver((entries) => {
      entries.forEach(ent => {
        if (!ent.isIntersecting) return;
        const card = ent.target;
        const idx = Number(card.dataset.slideIdx);
        const s = studioState.slides[idx];
        if (s) mountThumb(card, s, idx);
        _binObserver.unobserve(card);
      });
    }, { root: binScroll || null, rootMargin: '260px 0px' });
  }

  studioState.slides.forEach((s, idx) => {
    const card = document.createElement('div');
    card.className = 'slide-card' + (idx === currentSlide ? ' active' : '');
    card.dataset.slideIdx = String(idx);
    const cues = (s.audioCues || []).length;
    const sw = s.slideWidth || 1280;
    const sh = s.slideHeight || 720;
    const thumbScale = 196 / sw;
    card.innerHTML = `
      <div class="slide-card-thumb">
        <div class="slide-card-thumb-inner" style="width:${sw}px;height:${sh}px;transform:scale(${thumbScale});"></div>
      </div>
      <div class="slide-card-foot">
        <span>Slide ${idx + 1} (${(Number(s.durationSec) || 6).toFixed(1)}s)</span>
        <span>${cues ? cues + ' MP3' : ''}</span>
      </div>
    `;
    if (s._domLoaded || idx < 6 || !_binObserver) {
      mountThumb(card, s, idx);
    } else {
      _binObserver.observe(card);
    }
    card.onclick = () => {
      if (typeof stopPreviewAudio === 'function') stopPreviewAudio();
      const ranges = getSlideRanges();
      playheadSec = ranges[idx].start;
      currentSlide = idx;
      currentStep = 0;
      selectedAudioKey = null;
      renderAll();
    };
    list.appendChild(card);
  });
}

const STUDIO_GL_SHADERS = {
  cube: `
    vec2 project(vec2 p) { return p * vec2(1.0, -1.2) + vec2(0.0, -0.02); }
    bool inBounds(vec2 p) { return all(lessThan(vec2(0.0), p)) && all(lessThan(p, vec2(1.0))); }
    vec4 bgColor(vec2 p, vec2 pfr, vec2 pto) {
      vec4 c = vec4(0.0, 0.0, 0.0, 1.0);
      pfr = project(pfr); if (inBounds(pfr)) c += mix(vec4(0.0), getFromColor(pfr), 0.35);
      pto = project(pto); if (inBounds(pto)) c += mix(vec4(0.0), getToColor(pto), 0.35);
      return c;
    }
    vec2 xskew(vec2 p, float persp, float center) {
      float x = mix(p.x, 1.0 - p.x, center);
      return ((vec2(x, (p.y - 0.5 * (1.0 - persp) * x) / (1.0 + (persp - 1.0) * x)) - vec2(0.5 - 0.5 * center, 0.0)) * vec2(0.5 / (0.5 - 0.5 * center), 1.0) + vec2(center, 0.0));
    }
    vec4 transition(vec2 op) {
      float uz = 0.2 * (1.0 - abs(2.0 * progress - 1.0));
      vec2 p = -uz * 0.5 + (1.0 + uz) * op;
      vec2 fromP = xskew((p - vec2(progress, 0.0)) / vec2(1.0 - progress, 1.0), 1.0 - mix(progress, 0.0, 0.7), 0.0);
      vec2 toP = xskew(p / vec2(progress, 1.0), mix(pow(progress, 2.0), 1.0, 0.7), 1.0);
      if (inBounds(fromP)) return getFromColor(fromP);
      if (inBounds(toP)) return getToColor(toP);
      return bgColor(op, fromP, toP);
    }`,
  doorway: `
    bool inBounds(vec2 p) { return all(lessThan(vec2(0.0), p)) && all(lessThan(p, vec2(1.0))); }
    vec4 transition(vec2 uv) {
      vec2 pfr = vec2(-1.0), pto = vec2(-1.0);
      float middleSlit = 2.0 * abs(uv.x - 0.5) - progress;
      if (middleSlit > 0.0) {
        pfr = uv + (uv.x > 0.5 ? -1.0 : 1.0) * vec2(0.5 * progress, 0.0);
        float d = 1.0 / (1.0 + 0.4 * progress * (1.0 - middleSlit));
        pfr.y -= d / 2.0; pfr.y *= d; pfr.y += d / 2.0;
      }
      float size = mix(1.0, 2.4, 1.0 - progress);
      pto = (uv - vec2(0.5)) * size + vec2(0.5);
      if (inBounds(pfr)) return getFromColor(pfr);
      if (inBounds(pto)) return mix(vec4(0.0,0.0,0.0,1.0), getToColor(pto), progress);
      return vec4(0.0, 0.0, 0.0, 1.0);
    }`,
  pagecurl: `
    const float MIN_A = -0.16; const float MAX_A = 1.2;
    const float PI = 3.14159265; const float RAD = 1.0 / 6.0;
    vec4 seeThrough(float yc, vec2 p, mat3 rot, mat3 rrot) {
      if (yc < 0.0) {
        vec3 pt = rrot * vec3(p, 1.0);
        return pt.y > 0.0 ? getFromColor(pt.xy) : getToColor(p);
      }
      return getToColor(p);
    }
    vec4 transition(vec2 uv) {
      float amt = progress * (MAX_A - MIN_A) + MIN_A;
      float cylC = amt; float cylA = amt * 1.5;
      float c = cos(-cylA); float s = sin(-cylA);
      mat3 rot = mat3(c, s, 0.0, -s, c, 0.0, 0.12, 0.258, 1.0);
      c = cos(cylA); s = sin(cylA);
      mat3 rrot = mat3(c, s, 0.0, -s, c, 0.0, 0.15, -0.5, 1.0);
      vec3 pt = rot * vec3(uv, 1.0);
      float yc = pt.y - cylC;
      if (yc < -RAD) return seeThrough(yc, uv, rot, rrot);
      if (yc > RAD) return getToColor(uv);
      float sh = (1.0 - (-yc / RAD)) * 0.35;
      vec4 col = getFromColor(uv);
      return mix(col, getToColor(uv), smoothstep(-RAD, RAD, yc)) * (1.0 - sh * 0.4);
    }`,
  ripple: `
    vec4 transition(vec2 uv) {
      vec2 dir = uv - vec2(0.5);
      float dist = length(dir);
      vec2 offset = dir * (sin(progress * dist * 12.0 - progress * 10.0) + 0.5) / 30.0;
      return mix(getFromColor(uv + offset), getToColor(uv), smoothstep(0.2, 1.0, progress));
    }`,
  swirl: `
    vec4 transition(vec2 uv) {
      float radius = 1.0;
      float T = progress;
      uv -= vec2(0.5);
      float dist = length(uv);
      if (dist < radius) {
        float pct = (radius - dist) / radius;
        float a = (T <= 0.5) ? mix(0.0, 1.0, T / 0.5) : mix(1.0, 0.0, (T - 0.5) / 0.5);
        float theta = pct * pct * a * 8.0 * 3.14159;
        float s = sin(theta); float c = cos(theta);
        uv = vec2(dot(uv, vec2(c, -s)), dot(uv, vec2(s, c)));
      }
      uv += vec2(0.5);
      return mix(getFromColor(uv), getToColor(uv), smoothstep(0.0, 1.0, T));
    }`,
  hexagonalize: `
    vec4 transition(vec2 uv) {
      float dist = 2.0 * min(progress, 1.0 - progress);
      float size = mix(1.0, 50.0, dist);
      vec2 r = vec2(1.0, 1.73205);
      vec2 h = r * 0.5;
      vec2 p = uv * size;
      vec2 a = mod(p, r) - h;
      vec2 b = mod(p - h, r) - h;
      vec2 gv = dot(a, a) < dot(b, b) ? a : b;
      vec2 cell = (p - gv) / size;
      return mix(getFromColor(cell), getToColor(cell), progress);
    }`,
  dissolve: `
    float rand(vec2 co) { return fract(sin(dot(co.xy, vec2(12.9898, 78.233))) * 43758.5453); }
    vec4 transition(vec2 uv) {
      vec2 cell = floor(uv * vec2(22.0, 14.0));
      float r = rand(cell);
      float m = smoothstep(0.0, -0.25, r - progress * 1.25);
      return mix(getFromColor(uv), getToColor(uv), m);
    }`,
  mosaic: `
    vec4 transition(vec2 uv) {
      vec2 p = uv + progress * sign(vec2(0.5) - uv) * 0.15;
      vec2 cell = fract(uv * vec2(12.0, 8.0));
      float edge = step(progress, (cell.x + cell.y) * 0.5);
      return mix(getToColor(uv), getFromColor(p), edge * (1.0 - progress));
    }`,
  wind: `
    float rand(vec2 co) { return fract(sin(dot(co.xy, vec2(12.9898, 78.233))) * 43758.5453); }
    vec4 transition(vec2 uv) {
      float r = rand(vec2(0.0, floor(uv.y * 40.0)));
      float m = smoothstep(0.0, -0.45, uv.x * (1.0 - 0.45) + 0.45 * r - progress * (1.0 + 0.45));
      return mix(getFromColor(uv), getToColor(uv), m);
    }`,
  swap: `
    bool inBounds(vec2 p) { return all(lessThan(vec2(0.0), p)) && all(lessThan(p, vec2(1.0))); }
    vec4 transition(vec2 uv) {
      float size = mix(1.0, 0.72, progress);
      vec2 pfr = (uv - vec2(0.5)) * (1.0 / mix(1.0, 0.72, 1.0 - progress)) + vec2(0.5 + progress * 0.35, 0.5) - vec2(0.5);
      vec2 pto = (uv - vec2(0.5)) * (1.0 / size) + vec2(0.5 - (1.0 - progress) * 0.35, 0.5) - vec2(0.5);
      if (progress < 0.5) {
        if (inBounds(pfr)) return getFromColor(pfr);
        if (inBounds(pto)) return getToColor(pto);
      } else {
        if (inBounds(pto)) return getToColor(pto);
        if (inBounds(pfr)) return getFromColor(pfr);
      }
      return vec4(0.0, 0.0, 0.0, 1.0);
    }`,
  flash: `
    vec4 transition(vec2 uv) {
      float intensity = smoothstep(0.0, 0.5, progress) * (1.0 - smoothstep(0.5, 1.0, progress));
      vec4 c = progress < 0.5 ? getFromColor(uv) : getToColor(uv);
      return c + vec4(vec3(intensity * 2.5), 0.0);
    }`,
  zoomrotate: `
    vec4 transition(vec2 uv) {
      float a = (1.0 - progress) * 6.28318;
      float s = max(0.05, progress);
      vec2 p = (uv - 0.5) / s;
      float c = cos(a); float sn = sin(a);
      p = vec2(p.x * c - p.y * sn, p.x * sn + p.y * c) + 0.5;
      if (progress < 0.15) return getFromColor(uv);
      if (p.x < 0.0 || p.x > 1.0 || p.y < 0.0 || p.y > 1.0) return getFromColor(uv);
      return getToColor(p);
    }`
};

function studioDomToCanvas(rootEl, w, h) {
  const c = document.createElement('canvas');
  c.width = w; c.height = h;
  const ctx = c.getContext('2d');
  if (!ctx || !rootEl) return c;
  const rCs = getComputedStyle(rootEl);
  ctx.fillStyle = (rCs.backgroundColor && rCs.backgroundColor !== 'rgba(0, 0, 0, 0)') ? rCs.backgroundColor : '#ffffff';
  ctx.fillRect(0, 0, w, h);
  const rRect = rootEl.getBoundingClientRect();
  const sx = rRect.width > 0 ? w / rRect.width : 1;
  const sy = rRect.height > 0 ? h / rRect.height : 1;
  rootEl.querySelectorAll('.ppt-slide-layer [data-shape-id]').forEach(el => {
    if (el.classList.contains('ppt-hidden') && !el.classList.contains('ppt-exiting')) return;
    const cs = getComputedStyle(el);
    if (parseFloat(cs.opacity) === 0) return;
    const rc = el.getBoundingClientRect();
    const x = (rc.left - rRect.left) * sx;
    const y = (rc.top - rRect.top) * sy;
    const ew = rc.width * sx;
    const eh = rc.height * sy;
    if (ew <= 0 || eh <= 0) return;
    ctx.save();
    if (cs.backgroundColor && cs.backgroundColor !== 'rgba(0, 0, 0, 0)' && cs.backgroundColor !== 'transparent') {
      ctx.fillStyle = cs.backgroundColor;
      ctx.fillRect(x, y, ew, eh);
    }
    el.querySelectorAll('img').forEach(img => {
      if (img.complete && img.naturalWidth > 0) {
        try {
          const ir = img.getBoundingClientRect();
          ctx.drawImage(img, (ir.left - rRect.left) * sx, (ir.top - rRect.top) * sy, ir.width * sx, ir.height * sy);
        } catch (_) { }
      }
    });
    const txt = (el.innerText || '').trim();
    if (txt) {
      const fs = Math.max(10, parseFloat(cs.fontSize) || 18);
      ctx.font = `${cs.fontWeight || '400'} ${fs}px ${cs.fontFamily || 'sans-serif'}`;
      ctx.fillStyle = cs.color || '#111111';
      ctx.textBaseline = 'top';
      const padL = parseFloat(cs.paddingLeft) || 6;
      const padT = parseFloat(cs.paddingTop) || 4;
      let ly = y + padT;
      txt.split(/\r?\n/).slice(0, 12).forEach(line => {
        if (ly < y + eh) { ctx.fillText(line.slice(0, 120), x + padL, ly, Math.max(10, ew - padL * 2)); ly += fs * 1.25; }
      });
    }
    ctx.restore();
  });
  return c;
}

let activeStudioGlCleanup = null;
function runStudioGlTransition(outRoot, inRoot, inStage, shaderKey, dur, token, getCurToken, onDone) {
  if (activeStudioGlCleanup) { activeStudioGlCleanup(); activeStudioGlCleanup = null; }
  const body = STUDIO_GL_SHADERS[shaderKey];
  if (!body || !outRoot || !inRoot) return false;
  const w = Math.max(1, Math.round(inRoot.offsetWidth || 1280));
  const h = Math.max(1, Math.round(inRoot.offsetHeight || 720));
  const canvas = document.createElement('canvas');
  canvas.width = w; canvas.height = h;
  canvas.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;z-index:20;pointer-events:none;';
  const gl = canvas.getContext('webgl', { premultipliedAlpha: false, alpha: true });
  if (!gl) return false;

  const vsSrc = 'attribute vec2 a_pos; varying vec2 vUv; void main(){ vUv = a_pos * 0.5 + 0.5; gl_Position = vec4(a_pos, 0.0, 1.0); }';
  const fsSrc = `precision mediump float; varying vec2 vUv; uniform sampler2D from, to; uniform float progress, ratio;
    vec4 getFromColor(vec2 uv){ return texture2D(from, clamp(uv, 0.0, 1.0)); }
    vec4 getToColor(vec2 uv){ return texture2D(to, clamp(uv, 0.0, 1.0)); }
    ${body}
    void main(){ gl_FragColor = transition(vUv); }`;
  const compile = (type, src) => {
    const s = gl.createShader(type); gl.shaderSource(s, src); gl.compileShader(s);
    return gl.getShaderParameter(s, gl.COMPILE_STATUS) ? s : null;
  };
  const vs = compile(gl.VERTEX_SHADER, vsSrc);
  const fs = compile(gl.FRAGMENT_SHADER, fsSrc);
  if (!vs || !fs) return false;
  const prog = gl.createProgram();
  gl.attachShader(prog, vs); gl.attachShader(prog, fs); gl.linkProgram(prog);
  if (!gl.getProgramParameter(prog, gl.LINK_STATUS)) return false;

  try {
    const fromC = studioDomToCanvas(outRoot, w, h);
    const toC = studioDomToCanvas(inRoot, w, h);
    inStage.appendChild(canvas);
    let rafId = 0;
    const clean = () => {
      if (rafId) cancelAnimationFrame(rafId);
      if (canvas.parentNode) canvas.parentNode.removeChild(canvas);
      if (activeStudioGlCleanup === clean) activeStudioGlCleanup = null;
    };
    activeStudioGlCleanup = clean;

    gl.useProgram(prog);
    const buf = gl.createBuffer();
    gl.bindBuffer(gl.ARRAY_BUFFER, buf);
    gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([-1, -1, 1, -1, -1, 1, 1, 1]), gl.STATIC_DRAW);
    const loc = gl.getAttribLocation(prog, 'a_pos');
    gl.enableVertexAttribArray(loc);
    gl.vertexAttribPointer(loc, 2, gl.FLOAT, false, 0, 0);

    const mkTex = (unit, img) => {
      const t = gl.createTexture();
      gl.activeTexture(gl.TEXTURE0 + unit);
      gl.bindTexture(gl.TEXTURE_2D, t);
      gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, true);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
      gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, img);
    };
    mkTex(0, fromC); mkTex(1, toC);
    gl.uniform1i(gl.getUniformLocation(prog, 'from'), 0);
    gl.uniform1i(gl.getUniformLocation(prog, 'to'), 1);
    gl.uniform1f(gl.getUniformLocation(prog, 'ratio'), w / h);
    const uProg = gl.getUniformLocation(prog, 'progress');

    const drawP = (p) => {
      gl.viewport(0, 0, w, h);
      gl.uniform1f(uProg, p);
      gl.drawArrays(gl.TRIANGLE_STRIP, 0, 4);
    };
    drawP(0);
    const t0 = performance.now();
    const frame = (now) => {
      if (token !== getCurToken()) { clean(); return; }
      const raw = Math.min(1, (now - t0) / dur);
      const p = raw < 0.5 ? 2 * raw * raw : 1 - Math.pow(-2 * raw + 2, 2) / 2;
      drawP(p);
      if (raw < 1) rafId = requestAnimationFrame(frame);
      else { clean(); onDone(); }
    };
    rafId = requestAnimationFrame(frame);
    return true;
  } catch (err) {
    if (canvas.parentNode) canvas.parentNode.removeChild(canvas);
    return false;
  }
}

let studioTransitionToken = 0;
function runStudioDualTransition(outStage, inStage, tr) {
  const outRoot = outStage ? outStage.querySelector('.ppt-slide-root') : null;
  const inRoot = inStage ? inStage.querySelector('.ppt-slide-root') : null;
  const type = (tr && tr.type) || 'none';
  const dur = Math.max(150, Number(tr && tr.dur) || 600);
  const token = ++studioTransitionToken;
  const cleanup = () => {
    if (token === studioTransitionToken && outStage) {
      outStage.innerHTML = '';
      outStage.style.zIndex = '1';
    }
  };
  if (!inRoot || type === 'none' || !inRoot.animate) {
    if (activeStudioGlCleanup) activeStudioGlCleanup();
    cleanup();
    return;
  }
  if (type.startsWith('gl:')) {
    outStage.style.zIndex = '1';
    inStage.style.zIndex = '2';
    if (runStudioGlTransition(outRoot, inRoot, inStage, type.slice(3), dur, token, () => studioTransitionToken, cleanup)) return;
  }
  const ease = 'cubic-bezier(0.22, 1, 0.36, 1)';
  outStage.style.zIndex = type.startsWith('uncover-') ? '3' : '1';
  inStage.style.zIndex = '2';
  const finishOn = (anim) => {
    if (anim && anim.finished) anim.finished.then(cleanup, cleanup);
    else setTimeout(cleanup, dur + 50);
  };
  if (type === 'push-left') {
    if (outRoot) outRoot.animate([{ transform: 'translateX(0)' }, { transform: 'translateX(-100%)' }], { duration: dur, easing: ease, fill: 'forwards' });
    finishOn(inRoot.animate([{ transform: 'translateX(100%)' }, { transform: 'translateX(0)' }], { duration: dur, easing: ease }));
  } else if (type === 'push-right') {
    if (outRoot) outRoot.animate([{ transform: 'translateX(0)' }, { transform: 'translateX(100%)' }], { duration: dur, easing: ease, fill: 'forwards' });
    finishOn(inRoot.animate([{ transform: 'translateX(-100%)' }, { transform: 'translateX(0)' }], { duration: dur, easing: ease }));
  } else if (type === 'push-up') {
    if (outRoot) outRoot.animate([{ transform: 'translateY(0)' }, { transform: 'translateY(-100%)' }], { duration: dur, easing: ease, fill: 'forwards' });
    finishOn(inRoot.animate([{ transform: 'translateY(100%)' }, { transform: 'translateY(0)' }], { duration: dur, easing: ease }));
  } else if (type === 'push-down') {
    if (outRoot) outRoot.animate([{ transform: 'translateY(0)' }, { transform: 'translateY(100%)' }], { duration: dur, easing: ease, fill: 'forwards' });
    finishOn(inRoot.animate([{ transform: 'translateY(-100%)' }, { transform: 'translateY(0)' }], { duration: dur, easing: ease }));
  } else if (type.startsWith('cover-')) {
    const fromMap = { 'cover-left': 'translateX(100%)', 'cover-right': 'translateX(-100%)', 'cover-up': 'translateY(100%)', 'cover-down': 'translateY(-100%)' };
    finishOn(inRoot.animate([{ transform: fromMap[type] || 'translateX(100%)' }, { transform: 'translate(0,0)' }], { duration: dur, easing: ease }));
  } else if (type.startsWith('uncover-') && outRoot) {
    const toMap = { 'uncover-left': 'translateX(-100%)', 'uncover-right': 'translateX(100%)', 'uncover-up': 'translateY(-100%)', 'uncover-down': 'translateY(100%)' };
    finishOn(outRoot.animate([{ transform: 'translate(0,0)' }, { transform: toMap[type] || 'translateX(-100%)' }], { duration: dur, easing: ease, fill: 'forwards' }));
  } else if (type.startsWith('wipe-')) {
    const clipFrom = { 'wipe-left': 'inset(0 0 0 100%)', 'wipe-right': 'inset(0 100% 0 0)', 'wipe-up': 'inset(100% 0 0 0)', 'wipe-down': 'inset(0 0 100% 0)' };
    finishOn(inRoot.animate([{ clipPath: clipFrom[type] || 'inset(0 100% 0 0)' }, { clipPath: 'inset(0 0 0 0)' }], { duration: dur, easing: ease }));
  } else if (type === 'split-h-in' || type === 'split-v-in') {
    const clipTo = (type === 'split-h-in') ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)';
    outStage.style.zIndex = '3';
    if (outRoot) finishOn(outRoot.animate([{ clipPath: 'inset(0 0 0 0)' }, { clipPath: clipTo }], { duration: dur, easing: ease, fill: 'forwards' }));
    else cleanup();
  } else if (type.startsWith('split-')) {
    const clipFrom = (type === 'split-h-out') ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)';
    finishOn(inRoot.animate([{ clipPath: clipFrom }, { clipPath: 'inset(0 0 0 0)' }], { duration: dur, easing: ease }));
  } else if (type === 'circle') {
    finishOn(inRoot.animate([{ clipPath: 'circle(0% at 50% 50%)' }, { clipPath: 'circle(75% at 50% 50%)' }], { duration: dur, easing: ease }));
  } else if (type === 'diamond') {
    finishOn(inRoot.animate([{ clipPath: 'polygon(50% 50%, 50% 50%, 50% 50%, 50% 50%)' }, { clipPath: 'polygon(50% -50%, 150% 50%, 50% 150%, -50% 50%)' }], { duration: dur, easing: ease }));
  } else if (type === 'plus') {
    finishOn(inRoot.animate([
      { clipPath: 'polygon(45% 0, 55% 0, 55% 45%, 100% 45%, 100% 55%, 55% 55%, 55% 100%, 45% 100%, 45% 55%, 0 55%, 0 45%, 45% 45%)' },
      { clipPath: 'polygon(0 0, 100% 0, 100% 0, 100% 0, 100% 100%, 100% 100%, 100% 100%, 0 100%, 0 100%, 0 100%, 0 0, 0 0)' }
    ], { duration: dur, easing: ease }));
  } else if (type === 'wheel') {
    inRoot.style.webkitMaskImage = inRoot.style.maskImage = 'conic-gradient(#000 var(--ppt-p), transparent var(--ppt-p))';
    const anim = inRoot.animate([{ '--ppt-p': '0%' }, { '--ppt-p': '100%' }], { duration: dur, easing: 'linear' });
    anim.finished.then(() => { inRoot.style.webkitMaskImage = inRoot.style.maskImage = ''; }, () => { });
    finishOn(anim);
  } else if (type === 'blinds-h' || type === 'blinds-v' || type === 'bars-h' || type === 'bars-v') {
    const dir = type.endsWith('-v') ? 'to right' : 'to bottom';
    inRoot.style.webkitMaskImage = inRoot.style.maskImage = `repeating-linear-gradient(${dir}, #000 0% var(--ppt-p), transparent var(--ppt-p) 10%)`;
    const anim = inRoot.animate([{ '--ppt-p': '0%' }, { '--ppt-p': '10%' }], { duration: dur, easing: ease });
    anim.finished.then(() => { inRoot.style.webkitMaskImage = inRoot.style.maskImage = ''; }, () => { });
    finishOn(anim);
  } else if (type === 'checker-h' || type === 'checker-v') {
    inRoot.style.webkitMaskImage = inRoot.style.maskImage = 'linear-gradient(90deg, #000 var(--ppt-p), transparent var(--ppt-p))';
    inRoot.style.webkitMaskSize = inRoot.style.maskSize = '64px 64px';
    const anim = inRoot.animate([{ '--ppt-p': '0%' }, { '--ppt-p': '100%' }], { duration: dur, easing: ease });
    anim.finished.then(() => { inRoot.style.webkitMaskImage = inRoot.style.maskImage = ''; inRoot.style.webkitMaskSize = inRoot.style.maskSize = ''; }, () => { });
    finishOn(anim);
  } else if (type === 'zoom-in') {
    if (outRoot) outRoot.animate([{ opacity: 1, transform: 'scale(1)' }, { opacity: 0, transform: 'scale(1.1)' }], { duration: dur, easing: ease, fill: 'forwards' });
    finishOn(inRoot.animate([{ opacity: 0, transform: 'scale(0.82)' }, { opacity: 1, transform: 'scale(1)' }], { duration: dur, easing: ease }));
  } else if (type === 'zoom-out') {
    if (outRoot) outRoot.animate([{ opacity: 1, transform: 'scale(1)' }, { opacity: 0, transform: 'scale(0.82)' }], { duration: dur, easing: ease, fill: 'forwards' });
    finishOn(inRoot.animate([{ opacity: 0, transform: 'scale(1.12)' }, { opacity: 1, transform: 'scale(1)' }], { duration: dur, easing: ease }));
  } else if (type.startsWith('reveal-black-')) {
    const dx = type.endsWith('-right') ? '100%' : '-100%';
    if (outRoot) outRoot.animate([{ opacity: 1, filter: 'brightness(1)', transform: 'translateX(0)' }, { opacity: 0, filter: 'brightness(0)', transform: `translateX(${dx})` }], { duration: dur * 0.5, easing: 'ease-in', fill: 'forwards' });
    finishOn(inRoot.animate([{ opacity: 0, filter: 'brightness(0)' }, { opacity: 1, filter: 'brightness(1)' }], { duration: dur * 0.5, delay: dur * 0.5, easing: 'ease-out', fill: 'both' }));
  } else if (type.startsWith('reveal-')) {
    const outDx = (type === 'reveal-right') ? '18%' : '-18%';
    const inDx = (type === 'reveal-right') ? '-12%' : '12%';
    outStage.style.zIndex = '3';
    if (outRoot) outRoot.animate([{ opacity: 1, transform: 'translateX(0)' }, { opacity: 0, transform: `translateX(${outDx})` }], { duration: dur * 0.55, easing: 'ease-in', fill: 'forwards' });
    finishOn(inRoot.animate([{ opacity: 0, transform: `translateX(${inDx})` }, { opacity: 1, transform: 'translateX(0)' }], { duration: dur * 0.55, delay: dur * 0.45, easing: 'ease-out', fill: 'both' }));
  } else if (type === 'fade-black') {
    if (outRoot) outRoot.animate([{ opacity: 1, filter: 'brightness(1)' }, { opacity: 0, filter: 'brightness(0)' }], { duration: dur * 0.5, easing: 'ease-in', fill: 'forwards' });
    finishOn(inRoot.animate([{ opacity: 0, filter: 'brightness(0)' }, { opacity: 1, filter: 'brightness(1)' }], { duration: dur * 0.5, delay: dur * 0.5, easing: 'ease-out', fill: 'both' }));
  } else if (type === 'morph' && outRoot) {
    const outShapes = {};
    outRoot.querySelectorAll('[data-shape-name]').forEach(el => {
      const nm = el.dataset.shapeName;
      if (nm && nm.startsWith('!!')) outShapes[nm] = el;
      else if (nm && !outShapes[nm]) outShapes[nm] = el;
    });
    inRoot.querySelectorAll('[data-shape-name]').forEach(inEl => {
      const nm = inEl.dataset.shapeName;
      const oEl = nm ? outShapes[nm] : null;
      if (oEl && !inEl.classList.contains('ppt-hidden')) {
        const dx = parseFloat(oEl.style.left || 0) - parseFloat(inEl.style.left || 0);
        const dy = parseFloat(oEl.style.top || 0) - parseFloat(inEl.style.top || 0);
        const sw = (parseFloat(oEl.style.width || 1) / Math.max(1, parseFloat(inEl.style.width || 1)));
        const sh = (parseFloat(oEl.style.height || 1) / Math.max(1, parseFloat(inEl.style.height || 1)));
        if (isFinite(dx) && isFinite(dy)) {
          inEl.animate([
            { transform: `translate(${dx}px, ${dy}px) scale(${isFinite(sw) ? sw : 1}, ${isFinite(sh) ? sh : 1})` },
            { transform: 'translate(0, 0) scale(1, 1)' }
          ], { duration: dur, easing: ease });
        }
      }
    });
    finishOn(inRoot.animate([{ opacity: 0.25 }, { opacity: 1 }], { duration: dur, easing: ease }));
  } else {
    finishOn(inRoot.animate([{ opacity: 0 }, { opacity: 1 }], { duration: dur, easing: ease }));
  }
}

const studioCompletedInteractiveSlides = new Set();
const studioRevealedHistory = {};

function getStudioRequiredTriggerSteps(slideIdx) {
  const slide = studioState.slides[slideIdx];
  if (!slide || !slide.triggerMap) return [];
  return Array.from(new Set(Object.values(slide.triggerMap).map(Number)));
}

function getStudioSlideInteractionStatus(slideIdx) {
  const req = getStudioRequiredTriggerSteps(slideIdx);
  const slide = studioState.slides[slideIdx];
  const reqWidgets = (slide && Array.isArray(slide.interactiveWidgets))
    ? slide.interactiveWidgets.filter(w => w.required !== false)
    : [];
  const totalReq = req.length + reqWidgets.length;
  if (!totalReq) return { required: 0, done: 0, complete: true };
  if (studioCompletedInteractiveSlides.has(slideIdx)) return { required: totalReq, done: totalReq, complete: true };
  const rev = (slideIdx === currentSlide) ? studioRevealed : (studioRevealedHistory[slideIdx] || []);
  const doneTrig = req.filter(s => rev.includes(s)).length;
  const respMap = (typeof studioWidgetResponses === 'object' && studioWidgetResponses[slideIdx]) || {};
  const doneWidgets = reqWidgets.filter(w => respMap[w.id] && respMap[w.id].submitted).length;
  const done = doneTrig + doneWidgets;
  const complete = done >= totalReq;
  if (complete && !reqWidgets.length) studioCompletedInteractiveSlides.add(slideIdx);
  return { required: totalReq, done, complete };
}

function isStudioSlideInteractionComplete(slideIdx) {
  return getStudioSlideInteractionStatus(slideIdx).complete;
}

function updateStudioNextButtonGate() {
  const nextBtn = document.getElementById('btn-next-step');
  if (!nextBtn) return;
  nextBtn.classList.remove('is-gated');
  nextBtn.setAttribute('aria-disabled', 'false');
  nextBtn.setAttribute('data-tip', 'Next Slide');
}

function triggerStudioInteractive(slide, stIdx, replay = true) {
  if (!slide) return;
  const idxNum = Number(stIdx);
  const already = studioRevealed.includes(idxNum);
  if (already && replay) {
    studioRevealed = studioRevealed.filter(x => x !== idxNum);
    applyStudioStepAnimations(slide, false, false, null);
    const stage = document.getElementById('monitor-stage');
    if (stage) void stage.offsetWidth;
  }
  if (!studioRevealed.includes(idxNum)) {
    studioRevealed.push(idxNum);
  }
  studioRevealedHistory[currentSlide] = studioRevealed.slice();
  updateStudioNextButtonGate();
  applyStudioStepAnimations(slide, false, true, idxNum);
  playStudioTriggerAudio(slide, idxNum);
}

function handleStudioMediaControlTrigger(ctrlEl, slide, actions) {
  let anyPaused = false;
  (actions || []).forEach(act => {
    const aKey = act.audioKey;
    const action = act.action || 'togglePause';
    let a = previewAudioMap[aKey];
    if (!a) {
      if (action === 'pause' || action === 'stop') {
        anyPaused = true;
        return;
      }
      const cue = (slide && Array.isArray(slide.audioCues))
        ? slide.audioCues.find(c => c.audioKey === aKey)
        : null;
      a = new Audio(`/api/studio/audio/${encodeURIComponent(aKey)}`);
      a.volume = cue && cue.volume !== undefined ? Math.min(1, Math.max(0, Number(cue.volume))) : 1;
      previewAudioMap[aKey] = a;
      a.addEventListener('ended', () => {
        if (previewAudioMap[aKey] === a) delete previewAudioMap[aKey];
      });
      if (Number(act.startSec) > 0) {
        a.addEventListener('loadedmetadata', () => {
          try { a.currentTime = Number(act.startSec); } catch (_) {}
        }, { once: true });
      }
      a.play().catch(() => {});
      return;
    }
    if (action === 'togglePause') {
      if (!a.paused && !a.ended) {
        a.pause();
        anyPaused = true;
      } else {
        if (a.ended) { try { a.currentTime = 0; } catch (_) {} }
        a.play().catch(() => {});
      }
    } else if (action === 'pause') {
      a.pause();
      anyPaused = true;
    } else if (action === 'stop') {
      a.pause();
      try { a.currentTime = 0; } catch (_) {}
      anyPaused = true;
    } else if (action === 'play' || action === 'playFrom') {
      if (action === 'playFrom') { try { a.currentTime = Number(act.startSec) || 0; } catch (_) {} }
      a.play().catch(() => {});
    }
  });
  if (ctrlEl) {
    ctrlEl.classList.toggle('is-media-paused', anyPaused);
    ctrlEl.setAttribute('aria-pressed', anyPaused ? 'true' : 'false');
  }
}

function renderMonitor() {
  const slide = studioState.slides[currentSlide];
  if (!slide) return;
  const stage = document.getElementById('monitor-stage');
  const outStage = document.getElementById('monitor-outgoing');
  if (mountedMonitorSlide !== currentSlide) {
    if (mountedMonitorSlide >= 0) {
      studioRevealedHistory[mountedMonitorSlide] = studioRevealed.slice();
    }
    const hadPrev = (mountedMonitorSlide !== -1 && stage.innerHTML.trim().length > 0);
    if (hadPrev && outStage) {
      outStage.innerHTML = stage.innerHTML;
      outStage.style.width = stage.style.width;
      outStage.style.height = stage.style.height;
      outStage.style.left = stage.style.left;
      outStage.style.top = stage.style.top;
      outStage.style.transform = stage.style.transform;
    }
    mountedMonitorSlide = currentSlide;
    studioRevealed = (studioRevealedHistory[currentSlide] || []).slice();
    lastMonitorStateKey = `${currentSlide}:${currentStep}`;
    renderInspector();
    if (!slide._domLoaded && typeof ensureSlideDom === 'function') {
      const targetIdx = currentSlide;
      mountedMonitorSlide = -1;
      stage.style.visibility = 'visible';
      stage.innerHTML = '<div class="sk-shimmer" style="width:100%;height:100%;border-radius:6px;"></div>';
      ensureSlideDom(targetIdx).then(() => {
        if (currentSlide === targetIdx) renderMonitor();
      });
      return;
    }
    if (currentSlide + 1 < studioState.slides.length && typeof ensureSlideDom === 'function') {
      ensureSlideDom(currentSlide + 1);
    }
    stage.style.visibility = 'hidden';
    stage.innerHTML = slide.domHtml || '';
    resolveStageImages(stage);
    if (slide.hasVideo && slide.videoKey) {
      const v = document.createElement('video');
      v.controls = true;
      v.playsInline = true;
      v.preload = 'metadata';
      v.src = `/api/studio/video/${encodeURIComponent(slide.videoKey)}`;
      v.style.cssText = `position:absolute;left:${slide.left || 0}%;top:${slide.top || 0}%;width:${slide.width || 100}%;height:${slide.height || 100}%;object-fit:contain;background:#000;z-index:20;`;
      stage.appendChild(v);
    }
    Object.entries(slide.triggerMap || {}).forEach(([tid, interStepIdx]) => {
      const trigEl = stage.querySelector(`.ppt-slide-layer [data-shape-id="${tid}"]`);
      if (trigEl) {
        trigEl.style.cursor = 'pointer';
        trigEl.addEventListener('click', (ev) => {
          ev.stopPropagation();
          triggerStudioInteractive(slide, interStepIdx, true);
        });
      }
    });
    Object.entries(slide.mediaControlTriggers || {}).forEach(([tid, actions]) => {
      const ctrlEl = stage.querySelector(`.ppt-slide-layer [data-shape-id="${tid}"]`);
      if (ctrlEl && Array.isArray(actions) && actions.length) {
        ctrlEl.classList.add('ppt-media-ctrl');
        ctrlEl.setAttribute('role', 'button');
        ctrlEl.setAttribute('tabindex', '0');
        ctrlEl.addEventListener('click', (ev) => {
          ev.stopPropagation();
          handleStudioMediaControlTrigger(ctrlEl, slide, actions);
        });
      }
    });
    scaleMonitorStage();
    applyStudioStepAnimations(slide, false, false);
    if (typeof renderStudioInteractiveLayer === 'function') {
      renderStudioInteractiveLayer(stage, slide);
    }
    void stage.offsetHeight;
    stage.style.visibility = 'visible';
    if (hadPrev) {
      runStudioDualTransition(outStage, stage, slide.transition);
    }
  } else if (lastMonitorStateKey !== `${currentSlide}:${currentStep}`) {
    lastMonitorStateKey = `${currentSlide}:${currentStep}`;
    applyStudioStepAnimations(slide, false, true);
  }

  document.getElementById('timecode-label').textContent =
    `${fmtTime(playheadSec)} / ${fmtTime(getTotalDuration())} · Slide ${currentSlide + 1}`;
  updateStudioNextButtonGate();
  if (typeof syncInteractiveModeUI === 'function') syncInteractiveModeUI();
  stage.style.cursor = 'default';
}
