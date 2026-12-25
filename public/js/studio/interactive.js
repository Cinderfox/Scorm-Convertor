// Interactive Mode: Authoring, Stage Overlay, Drag/Resize, and Live Test Preview

function _iwGenId(prefix = 'iw') {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
}

function createDefaultInteractiveWidget(type, existingCount = 0) {
  const offset = (existingCount % 4) * 4;
  const base = {
    id: _iwGenId('iw'),
    type,
    x: 10 + offset,
    y: 16 + offset,
    width: 46,
    height: 24,
    theme: 'light',
    required: true,
    shuffleOptions: false,
    points: 10,
    attemptsAllowed: 0,
    feedbackCorrect: 'Correct! Well done.',
    feedbackIncorrect: 'Not quite. Please review and try again.',
    placeholder: 'Select an option...',
    acceptedAnswers: '',
    caseSensitive: false,
    options: [],
    pairs: [],
  };
  if (type === 'mcq') {
    return {
      ...base,
      title: 'Knowledge Check',
      question: 'Which option best describes this concept?',
      options: [
        { id: _iwGenId('opt'), text: 'First option (correct)', isCorrect: true },
        { id: _iwGenId('opt'), text: 'Second option', isCorrect: false },
        { id: _iwGenId('opt'), text: 'Third option', isCorrect: false },
      ],
    };
  }
  if (type === 'multi_select') {
    return {
      ...base,
      title: 'Select All That Apply',
      question: 'Choose all statements that are true:',
      options: [
        { id: _iwGenId('opt'), text: 'Statement A (correct)', isCorrect: true },
        { id: _iwGenId('opt'), text: 'Statement B (correct)', isCorrect: true },
        { id: _iwGenId('opt'), text: 'Statement C', isCorrect: false },
      ],
    };
  }
  if (type === 'dropdown') {
    return {
      ...base,
      height: 28,
      title: 'Quick Select',
      question: 'Choose the best answer from the dropdown:',
      placeholder: '-- Choose an answer --',
      options: [
        { id: _iwGenId('opt'), text: 'Correct choice', isCorrect: true },
        { id: _iwGenId('opt'), text: 'Distractor 1', isCorrect: false },
        { id: _iwGenId('opt'), text: 'Distractor 2', isCorrect: false },
      ],
    };
  }
  if (type === 'fill_blank') {
    return {
      ...base,
      height: 28,
      title: 'Fill in the Blank',
      question: 'Type the key term discussed on this slide:',
      placeholder: 'Type your answer...',
      acceptedAnswers: 'scorm, scorm 2004',
      caseSensitive: false,
    };
  }
  if (type === 'matching') {
    return {
      ...base,
      width: 54,
      height: 46,
      title: 'Match the Pairs',
      question: 'Match each item on the left with its pair on the right:',
      pairs: [
        { id: _iwGenId('pr'), prompt: 'Term A', match: 'Definition A' },
        { id: _iwGenId('pr'), prompt: 'Term B', match: 'Definition B' },
        { id: _iwGenId('pr'), prompt: 'Term C', match: 'Definition C' },
      ],
    };
  }
  return base;
}

const IW_TYPE_LABELS = {
  mcq: 'MCQ',
  multi_select: 'Multi-Select',
  dropdown: 'Dropdown',
  fill_blank: 'Fill Blank',
  matching: 'Matching',
};

function syncInteractiveModeUI() {
  const modeBtn = document.getElementById('btn-interactive-mode');
  const editBtn = document.getElementById('btn-iw-edit');
  const testBtn = document.getElementById('btn-iw-test');
  const slide = (studioState && studioState.slides) ? studioState.slides[currentSlide] : null;

  if (modeBtn) {
    modeBtn.classList.toggle('active', !!interactiveMode);
    modeBtn.onclick = () => {
      interactiveMode = !interactiveMode;
      if (interactiveMode && typeof activeInspectorTab !== 'undefined') {
        activeInspectorTab = 'interactions';
        if (typeof clearAudioSelection === 'function') clearAudioSelection();
      }
      if (!interactiveMode) interactivePreviewTest = false;
      syncInteractiveModeUI();
      if (typeof renderInspector === 'function') renderInspector();
      if (typeof renderMonitor === 'function') renderMonitor();
    };
  }

  if (editBtn && testBtn) {
    editBtn.classList.toggle('active', !interactivePreviewTest);
    testBtn.classList.toggle('active', !!interactivePreviewTest);
    editBtn.onclick = () => {
      interactivePreviewTest = false;
      syncInteractiveModeUI();
      renderStudioInteractiveLayer(document.getElementById('monitor-stage'), slide);
    };
    testBtn.onclick = () => {
      interactivePreviewTest = true;
      syncInteractiveModeUI();
      renderStudioInteractiveLayer(document.getElementById('monitor-stage'), slide);
    };
  }
}

function _gradeWidgetResponse(w, val) {
  if (!w) return false;
  if (w.type === 'mcq' || w.type === 'dropdown') {
    const correctIds = (w.options || []).filter(o => o.isCorrect).map(o => o.id);
    return !!val && correctIds.includes(val);
  }
  if (w.type === 'multi_select') {
    const sel = Array.isArray(val) ? val : [];
    const correctIds = (w.options || []).filter(o => o.isCorrect).map(o => o.id);
    if (!correctIds.length) return false;
    return sel.length === correctIds.length && correctIds.every(id => sel.includes(id));
  }
  if (w.type === 'fill_blank') {
    const raw = String(val || '').trim();
    if (!raw) return false;
    const accepted = String(w.acceptedAnswers || '').split(',').map(s => s.trim()).filter(Boolean);
    if (!accepted.length) return false;
    return accepted.some(ans => w.caseSensitive ? raw === ans : raw.toLowerCase() === ans.toLowerCase());
  }
  if (w.type === 'matching') {
    const map = (val && typeof val === 'object') ? val : {};
    const pairs = w.pairs || [];
    if (!pairs.length) return false;
    return pairs.every(p => String(map[p.id] || '') === String(p.match || ''));
  }
  return false;
}

function renderStudioInteractiveLayer(stage, slide) {
  if (!stage) return;
  const old = stage.querySelector('#studio-interactive-layer');
  if (old) old.remove();
  if (!slide) return;
  const widgets = Array.isArray(slide.interactiveWidgets) ? slide.interactiveWidgets : [];
  if (!widgets.length) return;

  const layer = document.createElement('div');
  layer.id = 'studio-interactive-layer';
  layer.className = 'studio-iw-layer' + (interactivePreviewTest ? ' is-test' : ' is-edit');

  const slideResp = studioWidgetResponses[currentSlide] || (studioWidgetResponses[currentSlide] = {});

  widgets.forEach(w => {
    const card = document.createElement('div');
    const isSel = !interactivePreviewTest && selectedWidgetId === w.id;
    card.className = `iw-card iw-theme-${w.theme || 'dark'}${isSel ? ' is-selected' : ''}`;
    card.dataset.widgetId = w.id;
    card.style.left = `${w.x}%`;
    card.style.top = `${w.y}%`;
    card.style.width = `${w.width}%`;

    const resp = slideResp[w.id] || { value: null, submitted: false, correct: false, attempts: 0 };

    if (!interactivePreviewTest) {
      const dragBar = document.createElement('div');
      dragBar.className = 'iw-edit-bar';
      dragBar.innerHTML = `
        <span class="iw-edit-badge">${escapeHtml(IW_TYPE_LABELS[w.type] || w.type)}</span>
        <span class="iw-edit-title">${escapeHtml(w.title || 'Widget')}</span>
        <button type="button" class="iw-edit-del" title="Delete widget">&times;</button>
      `;
      dragBar.querySelector('.iw-edit-del').onclick = (ev) => {
        ev.stopPropagation();
        slide.interactiveWidgets = slide.interactiveWidgets.filter(item => item.id !== w.id);
        if (selectedWidgetId === w.id) selectedWidgetId = slide.interactiveWidgets[0]?.id || null;
        saveSlideWidgets(currentSlide, true);
        syncInteractiveModeUI();
        renderStudioInteractiveLayer(stage, slide);
        if (typeof renderInspector === 'function') renderInspector();
      };
      card.appendChild(dragBar);
    }

    const bodyEl = document.createElement('div');
    bodyEl.className = 'iw-body';

    if (w.title) {
      const tEl = document.createElement('div');
      tEl.className = 'iw-title';
      tEl.textContent = w.title;
      bodyEl.appendChild(tEl);
    }
    if (w.question) {
      const qEl = document.createElement('div');
      qEl.className = 'iw-question';
      qEl.textContent = w.question;
      bodyEl.appendChild(qEl);
    }

    const inputWrap = document.createElement('div');
    inputWrap.className = 'iw-inputs';

    if (w.type === 'mcq' || w.type === 'multi_select') {
      const isMulti = w.type === 'multi_select';
      const curArr = Array.isArray(resp.value) ? resp.value : [];
      (w.options || []).forEach(opt => {
        const lbl = document.createElement('label');
        lbl.className = 'iw-opt';
        const checked = isMulti ? curArr.includes(opt.id) : resp.value === opt.id;
        if (checked) lbl.classList.add('is-checked');
        if (resp.submitted) {
          if (opt.isCorrect) lbl.classList.add('is-correct-opt');
          else if (checked) lbl.classList.add('is-wrong-opt');
        }
        const inp = document.createElement('input');
        inp.type = isMulti ? 'checkbox' : 'radio';
        inp.name = `iw_${w.id}`;
        inp.value = opt.id;
        inp.checked = checked;
        inp.disabled = !interactivePreviewTest;
        inp.onchange = () => {
          if (isMulti) {
            const prev = Array.isArray(resp.value) ? resp.value.slice() : [];
            resp.value = inp.checked ? [...prev, opt.id] : prev.filter(id => id !== opt.id);
          } else {
            resp.value = opt.id;
          }
          resp.submitted = false;
          slideResp[w.id] = resp;
          renderStudioInteractiveLayer(stage, slide);
        };
        const span = document.createElement('span');
        span.textContent = opt.text;
        lbl.appendChild(inp);
        lbl.appendChild(span);
        inputWrap.appendChild(lbl);
      });
    } else if (w.type === 'dropdown') {
      const sel = document.createElement('select');
      sel.className = 'iw-select';
      sel.disabled = !interactivePreviewTest;
      const ph = document.createElement('option');
      ph.value = '';
      ph.textContent = w.placeholder || 'Select an option...';
      sel.appendChild(ph);
      (w.options || []).forEach(opt => {
        const o = document.createElement('option');
        o.value = opt.id;
        o.textContent = opt.text;
        if (resp.value === opt.id) o.selected = true;
        sel.appendChild(o);
      });
      sel.onchange = () => {
        resp.value = sel.value;
        resp.submitted = false;
        slideResp[w.id] = resp;
      };
      inputWrap.appendChild(sel);
    } else if (w.type === 'fill_blank') {
      const inp = document.createElement('input');
      inp.type = 'text';
      inp.className = 'iw-text-input';
      inp.placeholder = w.placeholder || 'Type your answer...';
      inp.value = typeof resp.value === 'string' ? resp.value : '';
      inp.disabled = !interactivePreviewTest;
      inp.oninput = () => {
        resp.value = inp.value;
        resp.submitted = false;
        slideResp[w.id] = resp;
      };
      inputWrap.appendChild(inp);
    } else if (w.type === 'matching') {
      const pairs = w.pairs || [];
      const matchChoices = pairs.map(p => p.match).filter(Boolean);
      const curMap = (resp.value && typeof resp.value === 'object') ? resp.value : {};
      pairs.forEach(pr => {
        const row = document.createElement('div');
        row.className = 'iw-match-row';
        const left = document.createElement('span');
        left.className = 'iw-match-prompt';
        left.textContent = pr.prompt;
        const sel = document.createElement('select');
        sel.className = 'iw-select iw-match-select';
        sel.disabled = !interactivePreviewTest;
        const ph = document.createElement('option');
        ph.value = '';
        ph.textContent = 'Match...';
        sel.appendChild(ph);
        matchChoices.forEach(mc => {
          const o = document.createElement('option');
          o.value = mc;
          o.textContent = mc;
          if (curMap[pr.id] === mc) o.selected = true;
          sel.appendChild(o);
        });
        sel.onchange = () => {
          const nextMap = { ...(resp.value && typeof resp.value === 'object' ? resp.value : {}), [pr.id]: sel.value };
          resp.value = nextMap;
          resp.submitted = false;
          slideResp[w.id] = resp;
        };
        row.appendChild(left);
        row.appendChild(sel);
        inputWrap.appendChild(row);
      });
    }

    bodyEl.appendChild(inputWrap);

    if (interactivePreviewTest) {
      const footer = document.createElement('div');
      footer.className = 'iw-footer';
      const submitBtn = document.createElement('button');
      submitBtn.type = 'button';
      submitBtn.className = 'iw-submit-btn';
      submitBtn.textContent = resp.submitted && !resp.correct ? 'Retry' : 'Submit';
      submitBtn.onclick = (ev) => {
        ev.stopPropagation();
        if (resp.submitted && !resp.correct) {
          resp.submitted = false;
          slideResp[w.id] = resp;
          renderStudioInteractiveLayer(stage, slide);
          return;
        }
        resp.attempts = (resp.attempts || 0) + 1;
        resp.correct = _gradeWidgetResponse(w, resp.value);
        resp.submitted = true;
        slideResp[w.id] = resp;
        renderStudioInteractiveLayer(stage, slide);
        if (typeof updateStudioNextButtonGate === 'function') updateStudioNextButtonGate();
      };
      footer.appendChild(submitBtn);

      if (resp.submitted) {
        const fb = document.createElement('div');
        fb.className = `iw-feedback ${resp.correct ? 'is-ok' : 'is-err'}`;
        fb.textContent = resp.correct ? (w.feedbackCorrect || 'Correct!') : (w.feedbackIncorrect || 'Try again.');
        footer.appendChild(fb);
      }
      bodyEl.appendChild(footer);
    }

    card.appendChild(bodyEl);

    if (!interactivePreviewTest) {
      const resizeHandle = document.createElement('div');
      resizeHandle.className = 'iw-resize-handle';
      resizeHandle.title = 'Drag to resize';
      card.appendChild(resizeHandle);

      card.onmousedown = (ev) => {
        if (ev.target.closest('button, input, select, textarea')) return;
        ev.stopPropagation();
        selectedWidgetId = w.id;
        if (typeof activeInspectorTab !== 'undefined' && activeInspectorTab !== 'interactions') {
          activeInspectorTab = 'interactions';
        }
        if (typeof renderInspector === 'function') renderInspector();

        const isResize = ev.target === resizeHandle;
        const stageRect = stage.getBoundingClientRect();
        const startX = ev.clientX;
        const startY = ev.clientY;
        const origX = w.x;
        const origY = w.y;
        const origW = w.width;
        const origH = w.height;

        const onMove = (mv) => {
          const dxPct = ((mv.clientX - startX) / Math.max(1, stageRect.width)) * 100;
          const dyPct = ((mv.clientY - startY) / Math.max(1, stageRect.height)) * 100;
          if (isResize) {
            w.width = Math.round(Math.max(18, Math.min(100 - origX, origW + dxPct)) * 10) / 10;
            w.height = Math.round(Math.max(12, Math.min(100 - origY, origH + dyPct)) * 10) / 10;
            card.style.width = `${w.width}%`;
            card.style.minHeight = `${w.height}%`;
          } else {
            w.x = Math.round(Math.max(0, Math.min(100 - origW, origX + dxPct)) * 10) / 10;
            w.y = Math.round(Math.max(0, Math.min(100 - origH, origY + dyPct)) * 10) / 10;
            card.style.left = `${w.x}%`;
            card.style.top = `${w.y}%`;
          }
        };
        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          saveSlideWidgets(currentSlide, true);
          if (typeof renderInspector === 'function') renderInspector();
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      };
    }

    layer.appendChild(card);
  });

  stage.appendChild(layer);
}

function buildInteractiveWidgetsInspectorHtml(slide) {
  if (!slide) return '';
  const widgets = Array.isArray(slide.interactiveWidgets) ? slide.interactiveWidgets : [];
  if (selectedWidgetId && !widgets.some(w => w.id === selectedWidgetId)) {
    selectedWidgetId = widgets[0]?.id || null;
  }
  if (!selectedWidgetId && widgets.length) selectedWidgetId = widgets[0].id;
  const sel = widgets.find(w => w.id === selectedWidgetId) || null;

  const modeSwitchHtml = widgets.length ? `
    <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:8px;">
      <span style="font-size:11px;color:var(--text-secondary);">Stage Mode</span>
      <div class="iw-test-switch">
        <button type="button" class="iw-sw-btn${!interactivePreviewTest ? ' active' : ''}" id="btn-iw-edit" title="Drag & resize widgets">Edit</button>
        <button type="button" class="iw-sw-btn${interactivePreviewTest ? ' active' : ''}" id="btn-iw-test" title="Test dropdowns & MCQs live">Test Live</button>
      </div>
    </div>
  ` : '';

  const paletteHtml = `
    <div class="iw-add-bar">
      <select id="iw-add-type" class="select-dark" style="flex:1;min-width:0;">
        <option value="mcq">Multiple Choice (MCQ)</option>
        <option value="multi_select">Multi-Select (Checkboxes)</option>
        <option value="dropdown">Dropdown Select</option>
        <option value="fill_blank">Fill in the Blank</option>
        <option value="matching">Matching Pairs</option>
      </select>
      <button type="button" class="btn btn-primary btn-sm" id="iw-add-btn">+ Add</button>
    </div>
  `;

  const listHtml = widgets.length ? `
    <div class="iw-list">
      ${widgets.map((w, idx) => `
        <div class="iw-list-item${w.id === selectedWidgetId ? ' active' : ''}" data-sel-iw="${escapeHtml(w.id)}">
          <span class="iw-list-badge">${escapeHtml(IW_TYPE_LABELS[w.type] || w.type)}</span>
          <span class="iw-list-name">${escapeHtml(w.title || w.question || `Widget ${idx + 1}`)}</span>
          <button type="button" class="iw-list-del" data-del-iw="${escapeHtml(w.id)}" title="Delete">&times;</button>
        </div>
      `).join('')}
    </div>
  ` : `<div class="prop-sub" style="margin-top:6px;">Add an interactive widget above to place MCQs, dropdowns, blanks, or matching pairs on this slide.</div>`;

  let editorHtml = '';
  if (sel) {
    let typeEditor = '';
    if (sel.type === 'mcq' || sel.type === 'multi_select' || sel.type === 'dropdown') {
      const isMulti = sel.type === 'multi_select';
      typeEditor = `
        ${sel.type === 'dropdown' ? `
          <label class="prop-field">
            <span>Placeholder</span>
            <input type="text" id="iw-ed-placeholder" value="${escapeHtml(sel.placeholder || '')}" />
          </label>
        ` : ''}
        <div class="prop-field">
          <span>Options (check correct)</span>
          <div style="display:flex;flex-direction:column;gap:5px;">
            ${(sel.options || []).map((opt, oi) => `
              <div style="display:flex;align-items:center;gap:5px;">
                <input type="${isMulti ? 'checkbox' : 'radio'}" name="iw-ed-correct" class="iw-ed-opt-chk" data-opt-idx="${oi}" ${opt.isCorrect ? 'checked' : ''} title="Mark as correct" />
                <input type="text" class="iw-ed-opt-txt" data-opt-idx="${oi}" value="${escapeHtml(opt.text)}" style="flex:1;min-width:0;" />
                <button type="button" class="btn btn-sm btn-danger iw-ed-opt-del" data-opt-idx="${oi}" style="padding:2px 6px;">&times;</button>
              </div>
            `).join('')}
          </div>
          <button type="button" class="btn btn-sm" id="iw-ed-add-opt" style="margin-top:4px;border-style:dashed;">+ Add Option</button>
        </div>
      `;
    } else if (sel.type === 'fill_blank') {
      typeEditor = `
        <label class="prop-field">
          <span>Placeholder</span>
          <input type="text" id="iw-ed-placeholder" value="${escapeHtml(sel.placeholder || '')}" />
        </label>
        <label class="prop-field">
          <span>Accepted Answers (comma-separated)</span>
          <input type="text" id="iw-ed-accepted" value="${escapeHtml(sel.acceptedAnswers || '')}" />
        </label>
        <label style="display:flex;align-items:center;gap:7px;font-size:11.5px;color:var(--text-secondary);cursor:pointer;">
          <input type="checkbox" id="iw-ed-casesens" ${sel.caseSensitive ? 'checked' : ''} />
          <span>Case sensitive match</span>
        </label>
      `;
    } else if (sel.type === 'matching') {
      typeEditor = `
        <div class="prop-field">
          <span>Matching Pairs</span>
          <div style="display:flex;flex-direction:column;gap:5px;">
            ${(sel.pairs || []).map((pr, pi) => `
              <div style="display:flex;align-items:center;gap:4px;">
                <input type="text" class="iw-ed-pair-prompt" data-pair-idx="${pi}" value="${escapeHtml(pr.prompt)}" placeholder="Left" style="flex:1;min-width:0;" />
                <span style="color:var(--text-muted);font-size:11px;">&rarr;</span>
                <input type="text" class="iw-ed-pair-match" data-pair-idx="${pi}" value="${escapeHtml(pr.match)}" placeholder="Right" style="flex:1;min-width:0;" />
                <button type="button" class="btn btn-sm btn-danger iw-ed-pair-del" data-pair-idx="${pi}" style="padding:2px 6px;">&times;</button>
              </div>
            `).join('')}
          </div>
          <button type="button" class="btn btn-sm" id="iw-ed-add-pair" style="margin-top:4px;border-style:dashed;">+ Add Pair</button>
        </div>
      `;
    }

    editorHtml = `
      <div class="iw-editor">
        <label class="prop-field">
          <span>Title</span>
          <input type="text" id="iw-ed-title" value="${escapeHtml(sel.title || '')}" />
        </label>
        <label class="prop-field">
          <span>Question / Prompt</span>
          <textarea id="iw-ed-question" rows="2" style="resize:vertical;">${escapeHtml(sel.question || '')}</textarea>
        </label>
        ${typeEditor}
        <div style="display:grid;grid-template-columns:minmax(0,1fr) 84px;gap:6px;">
          <label class="prop-field">
            <span>Theme</span>
            <select id="iw-ed-theme">
              <option value="light" ${sel.theme === 'light' ? 'selected' : ''}>Clean Light</option>
              <option value="dark" ${sel.theme === 'dark' ? 'selected' : ''}>Dark Glass</option>
              <option value="accent" ${sel.theme === 'accent' ? 'selected' : ''}>Amber Card</option>
            </select>
          </label>
          <label class="prop-field">
            <span>Points</span>
            <input type="number" id="iw-ed-points" min="0" max="1000" value="${Number(sel.points ?? 10)}" />
          </label>
        </div>
        <label class="prop-field">
          <span>Correct Feedback</span>
          <input type="text" id="iw-ed-fb-ok" value="${escapeHtml(sel.feedbackCorrect || '')}" />
        </label>
        <label class="prop-field">
          <span>Incorrect Feedback</span>
          <input type="text" id="iw-ed-fb-err" value="${escapeHtml(sel.feedbackIncorrect || '')}" />
        </label>
        <label style="display:flex;align-items:center;gap:7px;font-size:11.5px;color:var(--text-secondary);cursor:pointer;">
          <input type="checkbox" id="iw-ed-req" ${sel.required !== false ? 'checked' : ''} />
          <span>Required to unlock Next slide (Strict nav)</span>
        </label>
      </div>
    `;
  }

  return modeSwitchHtml + paletteHtml + listHtml + editorHtml;
}

function bindInteractiveWidgetsInspector(body, slide) {
  if (!body || !slide) return;
  if (!Array.isArray(slide.interactiveWidgets)) slide.interactiveWidgets = [];

  const addBtn = document.getElementById('iw-add-btn');
  const addTypeEl = document.getElementById('iw-add-type');
  if (addBtn && addTypeEl) {
    addBtn.onclick = () => {
      const w = createDefaultInteractiveWidget(addTypeEl.value || 'mcq', slide.interactiveWidgets.length);
      slide.interactiveWidgets.push(w);
      selectedWidgetId = w.id;
      interactiveMode = true;
      interactivePreviewTest = false;
      saveSlideWidgets(currentSlide, true);
      syncInteractiveModeUI();
      renderStudioInteractiveLayer(document.getElementById('monitor-stage'), slide);
      if (typeof renderInspector === 'function') renderInspector();
    };
  }

  body.querySelectorAll('[data-sel-iw]').forEach(row => {
    row.onclick = (ev) => {
      if (ev.target.closest('[data-del-iw]')) return;
      selectedWidgetId = row.dataset.selIw;
      renderStudioInteractiveLayer(document.getElementById('monitor-stage'), slide);
      if (typeof renderInspector === 'function') renderInspector();
    };
  });

  body.querySelectorAll('[data-del-iw]').forEach(btn => {
    btn.onclick = (ev) => {
      ev.stopPropagation();
      const id = btn.dataset.delIw;
      slide.interactiveWidgets = slide.interactiveWidgets.filter(w => w.id !== id);
      if (selectedWidgetId === id) selectedWidgetId = slide.interactiveWidgets[0]?.id || null;
      saveSlideWidgets(currentSlide, true);
      syncInteractiveModeUI();
      renderStudioInteractiveLayer(document.getElementById('monitor-stage'), slide);
      if (typeof renderInspector === 'function') renderInspector();
    };
  });

  const sel = slide.interactiveWidgets.find(w => w.id === selectedWidgetId);
  if (!sel) return;

  const syncStageAndSave = (immediate = false) => {
    saveSlideWidgets(currentSlide, immediate);
    renderStudioInteractiveLayer(document.getElementById('monitor-stage'), slide);
  };

  const bindVal = (id, key, isNum = false) => {
    const el = document.getElementById(id);
    if (!el) return;
    el.oninput = () => {
      sel[key] = isNum ? Number(el.value || 0) : el.value;
      syncStageAndSave(false);
    };
    el.onchange = () => saveSlideWidgets(currentSlide, true);
  };

  bindVal('iw-ed-title', 'title');
  bindVal('iw-ed-question', 'question');
  bindVal('iw-ed-placeholder', 'placeholder');
  bindVal('iw-ed-accepted', 'acceptedAnswers');
  bindVal('iw-ed-theme', 'theme');
  bindVal('iw-ed-points', 'points', true);
  bindVal('iw-ed-fb-ok', 'feedbackCorrect');
  bindVal('iw-ed-fb-err', 'feedbackIncorrect');

  const reqChk = document.getElementById('iw-ed-req');
  if (reqChk) {
    reqChk.onchange = () => {
      sel.required = reqChk.checked;
      syncStageAndSave(true);
    };
  }
  const caseChk = document.getElementById('iw-ed-casesens');
  if (caseChk) {
    caseChk.onchange = () => {
      sel.caseSensitive = caseChk.checked;
      syncStageAndSave(true);
    };
  }

  body.querySelectorAll('.iw-ed-opt-txt').forEach(inp => {
    inp.oninput = () => {
      const i = Number(inp.dataset.optIdx);
      if (sel.options[i]) sel.options[i].text = inp.value;
      syncStageAndSave(false);
    };
    inp.onchange = () => saveSlideWidgets(currentSlide, true);
  });
  body.querySelectorAll('.iw-ed-opt-chk').forEach(chk => {
    chk.onchange = () => {
      const i = Number(chk.dataset.optIdx);
      if (sel.type === 'multi_select') {
        if (sel.options[i]) sel.options[i].isCorrect = chk.checked;
      } else {
        sel.options.forEach((o, oi) => { o.isCorrect = (oi === i); });
      }
      syncStageAndSave(true);
    };
  });
  body.querySelectorAll('.iw-ed-opt-del').forEach(btn => {
    btn.onclick = () => {
      const i = Number(btn.dataset.optIdx);
      sel.options.splice(i, 1);
      syncStageAndSave(true);
      if (typeof renderInspector === 'function') renderInspector();
    };
  });
  const addOptBtn = document.getElementById('iw-ed-add-opt');
  if (addOptBtn) {
    addOptBtn.onclick = () => {
      sel.options = sel.options || [];
      sel.options.push({ id: _iwGenId('opt'), text: `Option ${sel.options.length + 1}`, isCorrect: false });
      syncStageAndSave(true);
      if (typeof renderInspector === 'function') renderInspector();
    };
  }

  body.querySelectorAll('.iw-ed-pair-prompt').forEach(inp => {
    inp.oninput = () => {
      const i = Number(inp.dataset.pairIdx);
      if (sel.pairs[i]) sel.pairs[i].prompt = inp.value;
      syncStageAndSave(false);
    };
  });
  body.querySelectorAll('.iw-ed-pair-match').forEach(inp => {
    inp.oninput = () => {
      const i = Number(inp.dataset.pairIdx);
      if (sel.pairs[i]) sel.pairs[i].match = inp.value;
      syncStageAndSave(false);
    };
  });
  body.querySelectorAll('.iw-ed-pair-del').forEach(btn => {
    btn.onclick = () => {
      const i = Number(btn.dataset.pairIdx);
      sel.pairs.splice(i, 1);
      syncStageAndSave(true);
      if (typeof renderInspector === 'function') renderInspector();
    };
  });
  const addPairBtn = document.getElementById('iw-ed-add-pair');
  if (addPairBtn) {
    addPairBtn.onclick = () => {
      sel.pairs = sel.pairs || [];
      sel.pairs.push({ id: _iwGenId('pr'), prompt: `Item ${sel.pairs.length + 1}`, match: `Match ${sel.pairs.length + 1}` });
      syncStageAndSave(true);
      if (typeof renderInspector === 'function') renderInspector();
    };
  }
}
