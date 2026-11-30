(function () {
  'use strict';

  const buttonId = 'left-btn-r7-layout-switcher';
  const owner = '__r7LayoutSwitcher';
  const settingsId = 'r7-layout-switcher-auto-enable';
  const settingsKey = 'r7-layout-switcher:auto-enable';
  const settingsLabel = 'Включать автораскладку при открытии файла';  const {createCorrector, maxLength} = window.R7LayoutEngine;
  const inspect = createCorrector(window.R7LayoutDictionary);
  const separator = /^[ \u00a0]$/u;
  const idleDelay = 460;
  const idleMinLength = 5;
  const autoAttempts = 8;
  const autoRetry = 250;
  const markers = [];
  const settingsHooks = [];
  let host, button, anchor, context, observer, idleTimer, settingsRow, settingsClick;
  let trace = null;

  function debug(kind, payload) {
    if (trace && trace.length < 400) trace.push({kind, ...payload});
  }
  let autoTries = 0;
  let autoOff = false;
  let lastStroke = 0;
  let word = '';
  let wordStart = null;
  let blocked = false;
  let checkEmptySlide = false;
  let spaceHandled = false;
  let language = '';
  let activeLayout = '';
  let nativeCommonLanguage = '';
  let pending = null;
  let provisional = null;

  function resetToken(block = false) {
    if (idleTimer !== undefined) {
      host.clearTimeout(idleTimer);
      idleTimer = undefined;
    }
    word = '';
    wordStart = null;
    blocked = block;
    checkEmptySlide = block;
  }

  function reset(block = false) {
    resetToken(block);
    language = '';
    activeLayout = '';
    nativeCommonLanguage = '';
    pending = null;
    provisional = null;
    spaceHandled = false;
  }

  function canCorrect(api) {
    if (!api.asc_IsFocus() || api.isViewMode || api.isLongAction()
        || context.IsComposition || context.isInputHelpersPresent
        || context.ReadOnlyCounter > 0 || context.nativeFocusElement) return false;
    if (typeof api.asc_getCellEditMode !== 'function') return true;
    if (!api.asc_getCellEditMode()) return false;
    // Cells can start with formula syntax typed before activation or before a cursor move.
    const cell = api.wb?.cellEditor;
    return cell && !/^[=+\-@]/u.test(cell.getText(0, 1));
  }

  function batchSlideText(document) {
    const slide = document.Slides?.[document.CurPage];
    if (!slide || document.FocusOnNotes) return null;
    const controller = document.GetCurrentController?.();
    const body = controller?.selection?.textSelection?.txBody;
    const content = body?.content;
    if (!content || slide.graphicObjects !== controller
        || controller.getTargetDocContent(false, false) !== content
        || typeof content.MoveCursorLeft !== 'function' || typeof controller.paragraphAdd !== 'function'
        || Object.hasOwn(document, 'MoveCursorLeft') || Object.hasOwn(document, 'AddToParagraph')) {
      return null;
    }
    // Plain slide text uses these same operations internally. Keep the native
    // correction and its lock, exact-text check, history action and final layout.
    document.MoveCursorLeft = (select, byWord) => content.MoveCursorLeft(select, byWord);
    document.AddToParagraph = element => {
      controller.paragraphAdd(element, false);
      document.NeedUpdateTargetForCollaboration = true;
    };
    const history = document.History;
    const kinds = host.AscDFH;
    const check = history?.CheckAsYouTypeEnterText;
    const checkFit = typeof check === 'function' && kinds
      && !Object.hasOwn(history, 'CheckAsYouTypeEnterText');
    if (checkFit) {
      history.CheckAsYouTypeEnterText = function (run, position, codePoint) {
        if (check.call(this, run, position, codePoint)) return true;
        const point = this.Points[this.Index];
        if (this.Index !== this.Points.length - 1
            || (point?.Description !== kinds.historydescription_Presentation_ParagraphAdd
              && point?.Description !== kinds.historydescription_Document_CorrectEnterText)) return false;
        // Text autofit can append a shape change after the typed letter in the same
        // history point. Require that exact pair before the native text and lock checks.
        const fit = point.Items.at(-1)?.Data;
        const typed = point.Items.at(-2)?.Data;
        return fit?.Type === kinds.historyitem_TextBodySetBodyPr && fit.Class === body
          && typed?.Type === kinds.historyitem_ParaRun_AddItem && typed.Class === run
          && typed.Pos === position - 1 && typed.Items?.[0]?.GetCodePoint?.() === codePoint;
      };
    }
    return function restore() {
      if (checkFit) delete history.CheckAsYouTypeEnterText;
      delete document.MoveCursorLeft;
      delete document.AddToParagraph;
    };
  }

  function replaceSelected(api, previous, replacement) {
    const document = api.WordControl?.m_oLogicDocument;
    if (!document || typeof document.MoveCursorLeft !== 'function'
        || typeof document.EnterText !== 'function') return false;
    // The native correction refuses a word at the very start of a paragraph:
    // select the typed word and let the editor replace the selection.
    const length = Array.from(previous).length;
    for (let count = 0; count < length; count++) document.MoveCursorLeft(true, false);
    const selected = typeof document.GetSelectedText === 'function' ? document.GetSelectedText() : previous;
    // The editor may capitalize the first letter of a sentence, and a list marker
    // is part of the selection prefix; only those additions are safe to replace.
    const selectedLower = typeof selected === 'string' ? selected.toLowerCase() : '';
    const previousLower = previous.toLowerCase();
    const matches = selectedLower === previousLower || selectedLower.endsWith(previousLower);
    const prefix = matches && selectedLower !== previousLower
      ? selected.slice(0, selected.length - previous.length) : '';
    const safe = matches && /^[\s\d.,;:!?·•\-()«»\t]*$/u.test(prefix);
    debug('selectionTry', {previous, selected: typeof selected === 'string' ? selected : null, matches, safe, prefix});
    if (!safe) {
      if (selected && typeof document.MoveCursorRight === 'function') document.MoveCursorRight(false, false);
      return false;
    }
    const changed = document.EnterText(replacement) === true;
    debug('selection', {previous, replacement, changed});
    return changed;
  }

  function correctEditorText(api, previous, replacement) {
    debug('replace', {previous, replacement});
    if (api.asc_correctEnterText(previous, replacement) === true) return true;
    // The editor can change sentence-initial case, double capitals and keyboard quotes.
    const caseNormalized = previous.replace(/(^|\s|[«(])([A-ZА-ЯЁ])([A-ZА-ЯЁ])(?=[a-zа-яё])/gu,
      (_, prefix, first, second) => prefix + first + second.toLowerCase());
    const variants = new Set([previous, caseNormalized]);
    for (const text of Array.from(variants)) {
      variants.add(text.replace(/^([«(]?)([a-zа-яё])/u, (_, prefix, first) => prefix + first.toUpperCase()));
    }
    if (/["']/u.test(previous)) {
      for (const text of Array.from(variants)) {
        variants.add(text.replace(/"/gu, '«').replace(/'/gu, '‘'));
        variants.add(text.replace(/"/gu, '“').replace(/'/gu, '’'));
      }
    }
    variants.delete(previous);
    for (const actual of variants) {
      if (api.asc_correctEnterText(actual, replacement) === true) {
        debug('variant', {actual, replacement});
        return true;
      }
    }
    if (replaceSelected(api, previous, replacement)) return true;
    debug('failed', {previous, replacement, variants: Array.from(variants)});
    return false;
  }

  function replaceWord(api, previous, replacement) {
    const document = api.WordControl?.m_oLogicDocument;
    if (!document || document.TurnOffInterfaceEvents
        || typeof document.TurnOff_InterfaceEvents !== 'function'
        || typeof document.TurnOn_InterfaceEvents !== 'function') {
      return correctEditorText(api, previous, replacement);
    }
    // The native correction moves the selection one character at a time.
    // Batch its toolbar and selection refreshes using the editor's own flag.
    let changed = false;
    document.TurnOff_InterfaceEvents();
    let restore;
    try {
      restore = batchSlideText(document);
      changed = correctEditorText(api, previous, replacement);
    } finally {
      restore?.();
      document.TurnOn_InterfaceEvents(changed);
    }
    return changed;
  }

  function caretLocation() {
    const input = context.HtmlDiv?.style;
    return {x: parseFloat(input?.left), y: parseFloat(input?.top) - context.HtmlAreaOffset};
  }

  function createMarker() {
    const element = host.document.createElement('span');
    element.dataset.r7LayoutPulse = '';
    element.setAttribute('aria-hidden', 'true');
    element.style.cssText = 'position:fixed;z-index:1000;opacity:0;pointer-events:none;border-radius:4px';
    host.document.body.append(element);
    return {element, animation: null};
  }

  function acquireMarker() {
    const available = markers.findIndex(({animation}) => !animation
      || animation.playState === 'finished' || animation.playState === 'idle');
    const marker = available >= 0 ? markers.splice(available, 1)[0]
      : markers.length < 16 ? createMarker() : markers.shift();
    marker.animation?.cancel();
    markers.push(marker);
    return marker;
  }

  function showCorrection(length, start) {
    if (typeof host.Element.prototype.animate !== 'function') return;
    // R7 keeps the caret position on its fixed input container, including canvas cells.
    const {x, y} = caretLocation();
    if (!Number.isFinite(x) || !Number.isFinite(y) || x < 0 || x > host.innerWidth
        || y < 0 || y >= host.innerHeight) return;
    const height = Math.max(14, parseFloat(host.document.getElementById(context.TargetId)?.style.height) || 16);
    const estimated = Math.max(8, Math.min(210, height * 0.45 * length));
    const measured = start && Math.abs(y - start.y) < 3 ? x - start.x : 0;
    const width = measured > 0 && measured < estimated * 1.8 ? measured : estimated;
    const position = {width: width + 'px', height: height + 'px',
      left: Math.max(0, x - width) + 'px', top: Math.max(0, y - height) + 'px'};
    const marker = acquireMarker();
    Object.assign(marker.element.style, position, {backgroundColor: context.Api.isDarkMode ? '#76aaff' : '#438cf5'});
    const reducedMotion = host.matchMedia('(prefers-reduced-motion: reduce)').matches;
    marker.animation = marker.element.animate(reducedMotion ? [{opacity: 0.29}, {opacity: 0}] : [
      {opacity: 0.05}, {opacity: 0.31, offset: 0.14}, {opacity: 0.07, offset: 0.38},
      {opacity: 0.26, offset: 0.59}, {opacity: 0},
    ], {duration: reducedMotion ? 330 : 700, easing: 'linear'});
  }

  function onIdle() {
    idleTimer = undefined;
    if (!context || blocked || pending || word.length < idleMinLength) return;
    const remaining = idleDelay - (host.performance.now() - lastStroke);
    if (remaining > 3) {
      idleTimer = host.setTimeout(onIdle, remaining);
      return;
    }
    const match = inspect(word);
    if (!match?.text || match.needsContext || match.text.length !== word.length) return;
    try {
      const api = context.Api;
      if (canCorrect(api) && replaceWord(api, word, match.text)) {
        provisional = match;
        showCorrection(match.text.length, wordStart);
      }
    } catch (_) {
      disable();
    }
  }

  function resumeWord() {
    if (!provisional) return;
    const {text} = provisional;
    provisional = null;
    try {
      const api = context.Api;
      if (!canCorrect(api) || !replaceWord(api, text, word)) reset(true);
    } catch (_) {
      disable();
    }
  }

  function finishWord(space = '') {
    const previous = word;
    const start = wordStart;
    const earlier = pending;
    resetToken();
    pending = null;
    if (provisional) {
      language = activeLayout = provisional.language;
      provisional = null;
      return;
    }
    if (!previous) {
      if (!space) reset();
      return;
    }
    const incomingLayout = activeLayout;
    const incomingNativeCommon = nativeCommonLanguage;
    const match = inspect(previous, incomingLayout);
    debug('finish', {previous, space, match: match?.text ?? null, needsContext: match?.needsContext ?? null, inputText: typeof context?.Text === 'string' ? context.Text.slice(-40) : null});
    activeLayout = '';
    nativeCommonLanguage = '';
    if (!match) {
      language = '';
      return;
    }
    const replacement = match.text;
    if (match.neutral && !replacement && incomingLayout) {
      activeLayout = incomingLayout;
      return;
    }
    const nativeEvidence = match.preferWithNativeContext && match.language === incomingNativeCommon;
    if (match.needsContext && !nativeEvidence
        && match.language !== (match.requiresConversion ? incomingLayout : language)) {
      const preceding = earlier?.language === match.language && earlier.original.length <= 12 ? earlier : null;
      if (space) pending = {
        original: (preceding?.original || '') + previous + space,
        text: (preceding?.text || '') + replacement + space,
        language: match.language,
        requiresConversion: Boolean(preceding?.requiresConversion || match.requiresConversion),
        acceptNative: Boolean(match.preferWithNativeContext && language !== match.sourceLanguage
          && (!preceding || preceding.acceptNative)),
        start: preceding?.start || start,
      };
      language = '';
      return;
    }
    const repairEarlier = earlier?.language === match.language
      && (!earlier.requiresConversion || Boolean(replacement) || (earlier.acceptNative && match.common));
    language = replacement ? '' : match.language;
    nativeCommonLanguage = match.common ? match.language : '';
    if (!repairEarlier && !replacement) return;
    try {
      const api = context.Api;
      if (!canCorrect(api)) return;
      const repaired = repairEarlier
        && replaceWord(api, earlier.original + previous, earlier.text + (replacement || previous));
      if (repaired || (replacement && replaceWord(api, previous, replacement))) {
        language = activeLayout = match.language;
        showCorrection(repaired ? earlier.text.length + previous.length : replacement.length,
          repaired ? earlier.start : start);
      }
    } catch (_) {
      // Leave the separator to the editor even if its internal input API changed.
      disable();
    }
  }

  function onInput(event) {
    const char = event.data;
    const type = event.inputType || '';
    debug('event', {type, data: char, isTrusted: event.isTrusted});
    if (!event.isTrusted) return;
    if (event.isComposing || type.startsWith('insertComposition')) {
      reset(true);
      return;
    }
    if (type !== 'insertText') {
      // The editor reports its own autocorrect and list formatting as input events.
      // Only deletions and pasted content invalidate the word being typed.
      if (type.startsWith('delete') || type.startsWith('insertFrom')) reset(true);
      return;
    }
    if (!char || char.length !== 1) {
      reset(true);
      return;
    }
    if (separator.test(char)) {
      if (spaceHandled) {
        spaceHandled = false;
        return;
      }
      if (!word && pending) pending = null;
      finishWord(char);
    }
    else {
      if (checkEmptySlide) {
        checkEmptySlide = false;
        const document = context.Api.WordControl?.m_oLogicDocument;
        const slide = document?.Slides?.[document.CurPage];
        // Every typed letter in a document or a cell starts a fresh word buffer:
        // Backspace, Delete and arrow keys must not disable correction afterwards.
        if (!slide) blocked = false;
        else {
          const controller = document.GetCurrentController();
          const active = controller?.getTargetDocContent(false, false);
          const shape = controller?.selectedObjects.length === 1 ? controller.selectedObjects[0]
            : slide.getMatchingShape(host.AscFormat.phType_title, null);
          const paragraph = (active || shape?.getDocContent?.())?.GetCurrentParagraph();
          // A shortcut or navigation key may have just opened a fresh text target.
          // The captured input event precedes insertion of its first letter.
          blocked = !paragraph;
        }
      }
      debug('input', {char, blocked, word});
      if (blocked) return;
      spaceHandled = false;
      resumeWord();
      if (blocked || !context) return;
      if (word.length === maxLength) reset(true);
      else {
        if (!word) wordStart = caretLocation();
        word += char;
        if (word.length >= idleMinLength) {
          lastStroke = host.performance.now();
          if (idleTimer === undefined) idleTimer = host.setTimeout(onIdle, idleDelay);
        }
      }
    }
  }

  function onKeyDown(event) {
    spaceHandled = false;
    if (event.isTrusted && event.key === 'Enter' && event.ctrlKey && !event.isComposing) {
      finishWord();
      reset();
      return;
    }
    if (!event.isTrusted || event.ctrlKey || event.metaKey || event.altKey || event.isComposing) {
      reset(true);
      return;
    }
    if (event.key === ' ' && !event.shiftKey) {
      finishWord(' ');
      spaceHandled = true;
      return;
    }
    if (event.key === 'Enter' || event.key === 'Tab') {
      finishWord();
      reset();
      return;
    }
    switch (event.key) {
      case 'Backspace': case 'Delete': case 'Escape':
      case 'ArrowLeft': case 'ArrowRight': case 'ArrowUp': case 'ArrowDown':
      case 'Home': case 'End': case 'PageUp': case 'PageDown':
        reset(true);
    }
  }

  function onPointerOrBlur() {
    reset();
  }

  function onCompositionStart() {
    reset(true);
  }

  function render() {
    button?.setAttribute('aria-pressed', String(Boolean(context)));
    button?.classList.toggle('active', Boolean(context));
  }

  function disable() {
    if (context) {
      const area = context.HtmlArea;
      area.removeEventListener('input', onInput, true);
      area.removeEventListener('keydown', onKeyDown, true);
      area.removeEventListener('compositionstart', onCompositionStart, true);
      area.removeEventListener('blur', onPointerOrBlur);
      host.document.removeEventListener('pointerdown', onPointerOrBlur, true);
      context = null;
    }
    reset();
    for (const marker of markers) marker.animation?.cancel();
    render();
  }

  function inputContext() {
    const input = host.AscCommon?.g_inputContext;
    if (!input?.HtmlArea || typeof input.Api?.asc_correctEnterText !== 'function'
        || typeof input.Api.asc_IsFocus !== 'function' || input.Api.isViewMode) return null;
    return input;
  }

  function settingsStorageKey() {
    // Each editor keeps its own option: a flag set in Word must not start Cell or Slide.
    const type = window.Asc?.plugin?.info?.editorType;
    return settingsKey + ':' + (typeof type === 'string' && type ? type : 'unknown');
  }

  function preferred() {
    try {
      return window.localStorage.getItem(settingsStorageKey()) === 'true';
    } catch (_) {
      return false;
    }
  }

  function storePreferred(value) {
    try {
      window.localStorage.setItem(settingsStorageKey(), String(Boolean(value)));
    } catch (_) {
      // A blocked storage keeps the option session-only.
    }
  }

  function applyPreferred(value) {
    autoOff = true;
    storePreferred(value);
    if (value && !context) toggle();
  }

  function fallbackCheckbox(holder) {
    const doc = host.document;
    const label = doc.createElement('label');
    label.className = 'checkbox-indeterminate';
    const input = doc.createElement('input');
    input.type = 'checkbox';
    input.className = 'checkbox__native';
    const shape = doc.createElement('label');
    shape.className = 'checkbox__shape';
    const caption = doc.createElement('span');
    caption.textContent = settingsLabel;
    label.append(input, shape, caption);
    holder.append(label);
    input.checked = preferred();
    input.addEventListener('change', () => applyPreferred(input.checked));
  }

  function settingsViews() {
    const views = [];
    for (const name of ['DE', 'SS', 'PE', 'SE']) {
      const view = host[name]?.Views?.FileMenuPanels?.Settings?.prototype;
      if (view && typeof view.show === 'function') views.push(view);
    }
    return views;
  }

  function hookSettings() {
    for (const view of settingsViews()) {
      if (view.__r7LayoutOriginal) continue;
      const original = view.show;
      // The advanced options panel is built on first open, so the row is added there.
      view.show = function () {
        const result = original.apply(this, arguments);
        try {
          mountSettings();
        } catch (_) {
          // Keep the editor's own panel behaviour if the layout changed.
        }
        return result;
      };
      view.__r7LayoutOriginal = original;
      settingsHooks.push(view);
    }
    if (!settingsClick) {
      // A cell or slide can open the panel through another view; a click covers that path.
      settingsClick = () => host.setTimeout(() => {
        try {
          mountSettings();
        } catch (_) {
          // The panel keeps its own behaviour when the DOM is not ready yet.
        }
      }, 0);
      host.document.addEventListener('click', settingsClick, true);
    }
  }

  function mountSettings() {
    const doc = host.document;
    const table = doc.querySelector('#panel-settings tbody');
    if (!table || table.querySelector(`#${settingsId}`)) return;    const row = doc.createElement('tr');
    row.className = 'edit';
    const cell = doc.createElement('td');
    cell.colSpan = 2;
    const holder = doc.createElement('span');
    holder.id = settingsId;
    cell.append(holder);
    row.append(cell);
    // The editor fills this section between the autosave and the collaboration groups.
    const divider = table.querySelector('tr.editsave.divider-group');
    table.insertBefore(row, divider);
    settingsRow = row;
    const CheckBox = host.Common?.UI?.CheckBox;
    if (typeof CheckBox !== 'function') {
      fallbackCheckbox(holder);
      return;
    }
    try {
      const box = new CheckBox({el: holder, labelText: settingsLabel,
        dataHint: '2', dataHintDirection: 'left', dataHintOffset: 'small'});
      box.setValue(preferred());
      box.on('change', () => applyPreferred(box.getValue() === 'checked'));
    } catch (_) {
      holder.replaceChildren();
      fallbackCheckbox(holder);
    }
  }

  function startPreferred() {
    if (autoOff || context || autoTries >= autoAttempts) return;
    autoTries++;
    if (!preferred()) return;
    toggle();
    if (!context) host.setTimeout(startPreferred, autoRetry);
  }

  function toggle() {
    if (context) {
      disable();
      return;
    }
    context = inputContext();
    if (!context) return;
    const area = context.HtmlArea;
    reset(Boolean(context.Text && !/[ \u00a0]$/u.test(context.Text)));
    area.addEventListener('input', onInput, true);
    area.addEventListener('keydown', onKeyDown, true);
    area.addEventListener('compositionstart', onCompositionStart, true);
    area.addEventListener('blur', onPointerOrBlur);
    host.document.addEventListener('pointerdown', onPointerOrBlur, true);
    render();
  }

  function setButtonIcon(button) {
    button.innerHTML = `
      <span aria-hidden="true" class="r7-layout-card-stack">
        <style>
          #${buttonId} .r7-layout-card-stack {
            display: block;
            position: relative;
            isolation: isolate;
            width: 24px;
            height: 24px;
            margin: auto;
            pointer-events: none;
          }
          #${buttonId} .r7-layout-card {
            display: grid;
            place-items: center;
            box-sizing: border-box;
            position: absolute;
            left: 2px;
            top: 6px;
            width: 20px;
            height: 12px;
            border: 1px solid;
            border-radius: 3px;
            font: 700 8.5px/1 Arial, sans-serif;
          }
          #${buttonId} .r7-layout-card-en {
            z-index: 1;
            transform: translate(-1.7px, -4.7px) scale(.94);
            color: #272727;
            background: #f6f6f6;
            border-color: #858585;
          }
          #${buttonId} .r7-layout-card-ru {
            z-index: 2;
            transform: translate(1.7px, 4.7px);
            color: white;
            background: #414141;
            border-color: #a9a9a9;
          }
          @media (prefers-reduced-motion: no-preference) {
            #${buttonId}[aria-pressed="true"] .r7-layout-card {
              animation: r7LayoutCardOrbit 4s ease-in-out infinite;
            }
            #${buttonId}[aria-pressed="true"] .r7-layout-card-en { animation-delay: -2s; }
          }
          @keyframes r7LayoutCardOrbit {
            0%, 11%, 89%, 100% { z-index: 2; transform: translate(1.7px, 4.7px); }
            25% { z-index: 1; transform: translate(-3px, .8px) scale(.90); }
            39%, 61% { z-index: 1; transform: translate(-1.7px, -4.7px) scale(.94); }
            75% { z-index: 2; transform: translate(3px, -.8px) scale(.96); }
          }
        </style>
        <span class="r7-layout-card r7-layout-card-en">EN</span>
        <span class="r7-layout-card r7-layout-card-ru">RU</span>
      </span>`;
  }

  function mount() {
    const doc = host.document;
    const nextAnchor = doc.getElementById('left-btn-plugins');
    if (!nextAnchor || !inputContext()) return;
    if (!button?.isConnected || anchor !== nextAnchor) {
      button?.remove();
      anchor = nextAnchor;
      button = doc.createElement('button');
      button.id = buttonId;
      button.type = 'button';
      button.className = 'btn btn-category';
      button.title = 'Автоисправление раскладки (RU ↔ EN)';
      button.setAttribute('aria-label', button.title);
      setButtonIcon(button);
      // A mouse click on the toggle should keep the text caret in the editor.
      button.addEventListener('mousedown', event => event.preventDefault());
      button.addEventListener('click', () => {
        autoOff = true;
        toggle();
      });
      anchor.after(button);
      render();
    }
    mountSettings();
    observer.disconnect();
  }

  function dispose() {
    observer?.disconnect();
    disable();
    button?.remove();
    settingsRow?.remove();
    settingsRow = undefined;
    for (const view of settingsHooks) {
      view.show = view.__r7LayoutOriginal;
      delete view.__r7LayoutOriginal;
    }
    settingsHooks.length = 0;
    if (settingsClick) {
      host.document.removeEventListener('click', settingsClick, true);
      settingsClick = undefined;
    }
    for (const marker of markers) marker.element.remove();
    markers.length = 0;
    if (host?.[owner] === dispose) delete host[owner];
  }

  window.Asc.plugin.init = function () {
    try {
      host = window.parent;
      try {
        if (window.localStorage.getItem('r7-layout-switcher:debug') === '1') {
          trace = host.__r7LayoutTrace = [];
        }
      } catch (_) {
        trace = null;
      }
      host[owner]?.();
      host[owner] = dispose;
      observer = new host.MutationObserver(mount);
      observer.observe(host.document.body, {childList: true, subtree: true});
      mount();
      hookSettings();
      mountSettings();
      startPreferred();
    } catch (_) {
      observer?.disconnect();
    }
  };
  window.addEventListener('unload', dispose, {once: true});
})();
