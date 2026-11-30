import assert from 'node:assert/strict';
import {button, context, createEditor, typeSpace, waitFor} from './r7-test-session.mjs';

function percentile(values, fraction) {
  values.sort((left, right) => left - right);
  return values[Math.ceil(values.length * fraction) - 1].toFixed(3);
}

for (const ext of ['docx', 'xlsx', 'pptx']) {
  const editor = await createEditor(ext);
  const evaluate = expression => editor.evaluate(expression, 'frameEditor');
  async function type(text) {
    for (const char of text) await editor.call('Input.insertText', {text: char});
  }
  async function enter() {
    const key = {key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13};
    await editor.call('Input.dispatchKeyEvent', {...key, type: 'rawKeyDown'});
    await editor.call('Input.dispatchKeyEvent', {...key, type: 'keyUp'});
  }
  try {
    await editor.call('Page.bringToFront');
    if (ext === 'pptx') {
      await evaluate(`(() => {
        const doc = ${context}.Api.WordControl.m_oLogicDocument;
        const shape = doc.Slides[0].cSld.spTree[0];
        const controller = doc.GetCurrentController();
        controller.selectObject(shape, 0);
        controller.selection.textSelection = shape;
      })()`);
    }
    const getText = () => evaluate(`(() => {
      const api = ${context}.Api;
      if (api.wb) return api.wb.cellEditor.getText(0, 2000);
      const doc = api.WordControl.m_oLogicDocument;
      const content = doc.GetCurrentController?.().getTargetDocContent(false, false) ?? doc;
      return content.GetCurrentParagraph().GetText();
    })()`);
    // The auto-enable option persists between runs: start from a clean state.
    await editor.evaluate(`(() => {
      for (const kind of ${JSON.stringify(['word', 'cell', 'slide'])}) {
        localStorage.removeItem('r7-layout-switcher:auto-enable:' + kind);
      }
      localStorage.removeItem('r7-layout-switcher:auto-enable');
      return true;
    })()`, '66210DF1');
    if (await evaluate(`${button}.getAttribute('aria-pressed')`) === 'true') {
      await evaluate(`${button}.click()`);
    }
    assert.equal(await evaluate(`${button}.getAttribute('aria-pressed')`), 'false');
    await evaluate(`(() => {
      const area = ${context}.HtmlArea;
      const stats = window.switcherQa = {letters: [], spaces: []};
      let start = 0;
      area.focus();
      const animate = Element.prototype.animate;
      stats.pulses = 0;
      Element.prototype.animate = function (...args) {
        if (this.hasAttribute('data-r7-layout-pulse')) {
          stats.pulses++;
          stats.opacityFrames = args[0].map(frame => frame.opacity);
          stats.reducedMotion = matchMedia('(prefers-reduced-motion: reduce)').matches;
        }
        return animate.apply(this, args);
      };
      area.addEventListener('input', () => { start = performance.now(); }, true);
      ${button}.click();
      area.addEventListener('input', event => {
        stats[event.data === ' ' ? 'spaces' : 'letters'].push(performance.now() - start);
      }, true);
    })()`);
    assert.equal(await evaluate(`${button}.getAttribute('aria-pressed')`), 'true');
    await type('ьныуда');
    await waitFor(async () => (await getText()).trim() === 'myself');
    const indicator = await evaluate(`(() => {
      const marker = document.querySelector('[data-r7-layout-pulse]');
      const box = marker.getBoundingClientRect();
      return {x: box.x, y: box.y, width: box.width, opacity: Number(getComputedStyle(marker).opacity)};
    })()`);
    assert.ok(indicator.x > 40 && indicator.y > 140 && indicator.width >= 15 && indicator.opacity > 0, ext);
    await type(' ьныуда');
    await waitFor(async () => (await getText()).trim() === 'myself myself');
    await type('я ');
    assert.equal((await getText()).trim(), 'myself ьныудая', ext);
    const beforeNormal = await evaluate('switcherQa.pulses');
    await type('So i can fly myself. Орбиты двух лун известны ');
    assert.equal((await getText()).trim(), 'myself ьныудая So i can fly myself. Орбиты двух лун известны', ext);
    assert.equal(await evaluate('switcherQa.pulses'), beforeNormal);
    for (const token of ['ьныуда', 'myself.', 'ьныуда', 'ьныуда', 'ьныуда.']) {
      await type(token);
      await typeSpace(editor);
    }
    assert.ok((await getText()).trim().endsWith('myself myself. myself myself myself.'), ext);
    const contextCases = [
      ['We can иге it works ', 'We can but it works'],
      ['иге we can ', 'but we can'],
      ['иге ше цщклы ', 'but it works'],
      ['говорили об иге и о войне ', 'говорили об иге и о войне'],
      ['сруслыгь ыгитуе ', 'checksum subnet'],
    ];
    for (const [input, expectedText] of contextCases) {
      await evaluate(`${context}.HtmlArea.dispatchEvent(new Event('blur'))`);
      await type(input);
      const actual = (await getText()).trim();
      assert.ok(actual.endsWith(expectedText), ext + ' ' + input + ' → ' + actual);
    }
    await evaluate(`${context}.HtmlArea.dispatchEvent(new Event('blur'))`);
    const original = 'ш сфт Ыщ ш can fly myself Ыщ ш сфт адн ьныуда ghbdtn d vbh gj ltkf ' +
      'ghbdtn цщкдв hello ,skb file123 '.repeat(4);
    const expected = 'myself ьныудая So i can fly myself. Орбиты двух лун известны myself myself. myself myself myself. ' +
      contextCases.map(([, text]) => text).join(' ') +
      ' i can So i can fly myself So i can fly myself привет в мир по дела ' +
      'привет world hello были file123 '.repeat(4);
    await type(original);
    assert.equal((await getText()).trim(), expected.trim(), ext);
    const stats = await evaluate('window.switcherQa');
    assert.ok(stats.pulses > 0 && stats.pulses < stats.spaces.length, ext);
    assert.deepEqual(stats.opacityFrames, stats.reducedMotion ? [0.29, 0] : [0.05, 0.31, 0.07, 0.26, 0], ext);
    await evaluate(`${button}.click()`);
    assert.equal(await evaluate(`${button}.getAttribute('aria-pressed')`), 'false');
    await type('ghbdtn ');
    assert.ok((await getText()).trim().endsWith('ghbdtn'), ext);
    await evaluate(`${button}.click()`);
    await type('ghbdtn');
    await enter();
    const committed = await evaluate(`(() => {
      const api = ${context}.Api;
      if (api.wb) return api.wb.model.getWorksheet(0).getCell3(0, 0).getValue();
      const doc = api.WordControl.m_oLogicDocument;
      const content = doc.GetCurrentController?.().getTargetDocContent(false, false) ?? doc;
      return content.Content.map(item => item.GetText?.() ?? '').join(' ');
    })()`);
    assert.ok(committed.trim().endsWith('ghbdtn привет'), ext + ' Enter');
    if (ext === 'xlsx') {
      await type('="ghbdtn "');
      assert.equal(await getText(), '="ghbdtn "');
    }
    console.log(ext, 'PASS', 'letters p95:', percentile(stats.letters, 0.95), 'ms',
      'spaces p95:', percentile(stats.spaces, 0.95), 'ms');
  } finally {
    editor.close();
  }
}
