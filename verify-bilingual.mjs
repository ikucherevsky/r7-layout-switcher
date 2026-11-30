import assert from 'node:assert/strict';
import {mkdir, readFile, writeFile} from 'node:fs/promises';
import {resolve, join} from 'node:path';
import {setTimeout as sleep} from 'node:timers/promises';
import {button, context, createEditor, typeSpace} from './r7-test-session.mjs';
import manual from './technical-manual.mjs';

const layout = (process.argv[3] || 'RU').toUpperCase();
assert.ok(layout === 'RU' || layout === 'EN');
const source = process.argv[4] || '--auto';
const automatic = source === '--auto';
const expected = automatic ? manual : (await readFile(source, 'utf8'))
  .trim().split(/\r?\n/u).map(line => line.trim()).filter(Boolean);
const latin = "qwertyuiop[]asdfghjkl;'zxcvbnm,.`";
const russian = 'йцукенгшщзхъфывапролджэячсмитьбюё';
const latinShift = 'QWERTYUIOP{}ASDFGHJKL:"ZXCVBNM<>~';
const wrong = char => {
  const upper = char === char.toUpperCase();
  if (layout === 'EN') {
    const index = russian.indexOf(char.toLowerCase());
    return index < 0 ? char : (upper ? latinShift : latin)[index];
  }
  const index = latin.indexOf(char.toLowerCase());
  return !/[a-z]/iu.test(char) || index < 0 ? char : upper ? russian[index].toUpperCase() : russian[index];
};
const sent = expected.map(line => Array.from(line, wrong).join(''));
const words = text => text.trim().split(/\s+/u).filter(Boolean);
function countTransitions(lines) {
  const sequence = (lines.join(' ').match(/[a-z]+|[а-яё]+/giu) ?? [])
    .map(word => /^[a-z]/iu.test(word) ? 'en' : 'ru');
  return sequence.slice(1).filter((language, index) => language !== sequence[index]).length;
}

function mismatches(reference, typed, raw) {
  const a = words(reference), b = words(typed), input = words(raw);
  const distance = Array.from({length: a.length + 1}, () => new Uint16Array(b.length + 1));
  for (let i = a.length; i >= 0; i--) {
    for (let j = b.length; j >= 0; j--) {
      distance[i][j] = i === a.length ? b.length - j : j === b.length ? a.length - i
        : a[i] === b[j] ? distance[i + 1][j + 1]
          : 1 + Math.min(distance[i + 1][j], distance[i][j + 1], distance[i + 1][j + 1]);
    }
  }
  const errors = [];
  let i = 0, j = 0;
  while (i < a.length || j < b.length) {
    if (i < a.length && j < b.length && a[i] === b[j]) { i++; j++; continue; }
    const expectedWord = a[i], actual = b[j];
    const rawWord = input[i];
    if (i < a.length && j < b.length && distance[i][j] === 1 + distance[i + 1][j + 1]) {
      errors.push({word: i + 1, expected: expectedWord, typed: rawWord, actual,
        kind: rawWord === expectedWord ? 'искажён исходный текст'
          : rawWord === actual ? 'пропущена замена' : 'неточная замена'});
      i++; j++;
    } else if (i < a.length && distance[i][j] === 1 + distance[i + 1][j]) {
      errors.push({word: i + 1, expected: expectedWord, typed: rawWord, actual: '', kind: 'пропущено слово'});
      i++;
    } else {
      errors.push({word: i + 1, expected: '', actual, kind: 'добавлено слово'});
      j++;
    }
  }
  return errors;
}

const output = resolve(process.argv[2] || join(import.meta.dirname, 'qa-bilingual'));
await mkdir(output, {recursive: true});
const targetCpm = Number(process.env.R7_TYPING_CPM || 0);
assert.ok(Number.isFinite(targetCpm) && targetCpm >= 0);
const keepNativeCapitals = process.env.R7_NATIVE_CAPITALS === '1';
const editor = await createEditor('docx');
const evaluate = expression => editor.evaluate(expression, 'frameEditor');
const report = {status: 'running', layout, targetCpm, keepNativeCapitals, automaticPagination: automatic, typedCharacters: 0,
  expectedWords: words(expected.join(' ')).length, paragraphs: []};
let seed = 20261116;
const random = () => {
  seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
  return seed / 2 ** 32;
};
let due = performance.now();
let typingStarted = due;
const read = () => evaluate(`(() => {
  const controls = ${context}.Api.WordControl;
  const drawing = controls.m_oDrawingDocument;
  const document = controls.m_oLogicDocument;
  return {pageCount: drawing.m_lPagesCount, caretPage: drawing.m_lTargetPage, caretY: drawing.m_dTargetY,
    paragraphPages: document.Content.map(paragraph => (paragraph.Get_StartPage_Absolute?.() ?? 0) + 1),
    nativeReplacementActions: window.layoutNativeActions,
    visualCorrections: window.layoutCorpusPulses,
    paragraphs: controls.m_oLogicDocument.Content.map(paragraph =>
      (paragraph.GetText?.() ?? '').replaceAll('\\u00a0', ' ').trim())};
})()`);

async function reportProgress(completed) {
  const actual = await read();
  const lines = actual.paragraphs.filter(Boolean);
  report.pageCount = actual.pageCount;
  report.caretY = actual.caretY;
  report.nativeReplacementActions = actual.nativeReplacementActions;
  report.visualCorrections = actual.visualCorrections;
  report.elapsedSeconds = Number(((performance.now() - typingStarted) / 1000).toFixed(1));
  report.measuredCpm = Math.round(60 * report.typedCharacters / report.elapsedSeconds);
  report.paragraphs = expected.slice(0, completed).map((line, index) => ({
    page: actual.paragraphPages[index],
    paragraph: index + 1, expected: line, typed: sent[index], actual: lines[index] ?? '',
    errors: mismatches(line, lines[index] ?? '', sent[index]),
  }));
  report.errors = report.paragraphs.flatMap(({page, paragraph, errors}) =>
    errors.map(error => ({page, paragraph, ...error})));
  report.actualParagraphs = lines.length;
  await writeFile(join(output, 'report.json'), JSON.stringify(report, null, 2) + '\n');
  await writeFile(join(output, 'actual.txt'), lines.join('\n') + '\n');
  if (!automatic || completed % 8 === 0 || actual.pageCount >= 10) {
    console.log(`Страниц ${actual.pageCount}, абзацев ${completed}, знаков ${report.typedCharacters}, расхождений ${report.errors.length}`);
  }
  return actual;
}

async function enter() {
  const key = {key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13};
  await editor.call('Input.dispatchKeyEvent', {...key, type: 'rawKeyDown'});
  await editor.call('Input.dispatchKeyEvent', {...key, type: 'keyUp'});
}

try {
  await editor.call('Page.bringToFront');
  await evaluate(`(() => {
    const doc = ${context}.Api.WordControl.m_oLogicDocument;
    if (!${keepNativeCapitals}) doc.SetAutoCorrectTwoInitialCapitals(false);
    const area = ${context}.HtmlArea;
    area.focus();
    if (${automatic}) {
      window.layoutActionLog = [];
      window.layoutPosition = {paragraph: 0, offset: 0, inInput: 0};
      area.addEventListener('input', event => {
        if (!event.isTrusted || event.inputType !== 'insertText') return;
        window.layoutPosition.inInput = event.data?.length ?? 0;
        window.layoutPosition.offset += window.layoutPosition.inInput;
      }, true);
    }
    ${button}.click();
    if (${automatic}) area.addEventListener('input', () => { window.layoutPosition.inInput = 0; }, true);
    if (${button}.getAttribute('aria-pressed') !== 'true') throw Error('Автораскладка не включилась');
    window.layoutCorpusPulses = 0;
    window.layoutNativeActions = 0;
    const api = ${context}.Api;
    const correct = api.asc_correctEnterText;
    api.asc_correctEnterText = function (...args) {
      const result = correct.apply(this, args);
      if (result === true) {
        window.layoutNativeActions++;
        if (${automatic}) {
          const {paragraph, offset, inInput} = window.layoutPosition;
          window.layoutActionLog.push({paragraph, end: offset - inInput, before: args[0], after: args[1]});
        }
      }
      return result;
    };
    const animate = Element.prototype.animate;
    Element.prototype.animate = function (...args) {
      if (this.hasAttribute('data-r7-layout-pulse')) window.layoutCorpusPulses++;
      return animate.apply(this, args);
    };
  })()`);
  typingStarted = due = performance.now();
  let completed = 0;
  for (const [index, line] of sent.entries()) {
    if (automatic) await evaluate(`window.layoutPosition = {paragraph: ${index}, offset: 0, inInput: 0}; true`);
    if (automatic && !targetCpm) {
      const chars = Array.from(line);
      const space = {key: ' ', code: 'Space', text: ' ', unmodifiedText: ' ', windowsVirtualKeyCode: 32};
      // CDP preserves command order. Bound in-flight events while eliminating per-key round trips.
      for (let offset = 0; offset < chars.length; offset += 48) {
        const commands = chars.slice(offset, offset + 48).flatMap(char => char === ' '
          ? [editor.call('Input.dispatchKeyEvent', {...space, type: 'keyDown'}),
            editor.call('Input.dispatchKeyEvent', {...space, type: 'keyUp'})]
          : [editor.call('Input.insertText', {text: char})]);
        await Promise.all(commands);
      }
      report.typedCharacters += chars.length;
    } else {
      for (const char of line) {
        if (targetCpm) {
          due = Math.max(due, performance.now() - 35) + 60000 / targetCpm
            * (char === ' ' ? 1.22 : 0.65 + 0.62 * random()) + (/[.,:]/u.test(char) ? 85 : 0);
          await sleep(Math.max(0, due - performance.now()));
        }
        if (char === ' ') await typeSpace(editor);
        else await editor.call('Input.insertText', {text: char});
        report.typedCharacters++;
      }
    }
    await typeSpace(editor);
    completed = index + 1;
    const state = await reportProgress(completed);
    if (automatic && state.pageCount >= 10 && state.caretY >= 232) break;
    if (completed < sent.length) await enter();
  }
  const csv = value => '"' + String(value ?? '').replaceAll('"', '""') + '"';
  const columns = ['page', 'paragraph', 'word', 'kind', 'expected', 'typed', 'actual'];
  await writeFile(join(output, 'errors.csv'), '\ufeff' + [
    columns.join(';'), ...report.errors.map(error => columns.map(key => csv(error[key])).join(';')),
  ].join('\r\n') + '\r\n');
  if (automatic) assert.equal(report.pageCount, 10, 'Число страниц в Р7');
  assert.equal(report.actualParagraphs, completed, 'Число абзацев в Р7');
  const expectedCorrections = expected.slice(0, completed).reduce((count, line, index) => {
    const input = words(sent[index]);
    return count + words(line).filter((word, position) => word !== input[position]).length;
  }, 0);
  const correct = expectedCorrections - report.errors.filter(error =>
    error.expected && error.typed !== error.expected).length;
  const otherErrors = report.errors.filter(error => !error.expected || error.typed === error.expected).length;
  const wrongEdits = report.errors.filter(error => error.actual && error.actual !== error.typed).length;
  const performed = correct + wrongEdits;
  report.expectedWords = words(expected.slice(0, completed).join(' ')).length;
  report.layoutTransitions = countTransitions(expected.slice(0, completed));
  const requiredPerformed = correct + report.errors.filter(error =>
    error.expected && error.typed !== error.expected && error.actual && error.actual !== error.typed).length;
  report.score = {expectedCorrections, performed, requiredPerformed, correct,
    coverage: requiredPerformed / expectedCorrections, recall: correct / expectedCorrections,
    precision: performed ? correct / performed : 0, otherErrors};
  if (automatic) {
    const actions = await evaluate('window.layoutActionLog');
    const audited = actions.map(action => {
      const {paragraph, end, before, after} = action;
      const start = end - before.length;
      const target = start >= 0 ? expected[paragraph].slice(start, end) : '';
      const [from, to, goal] = [before, after, target].map(words);
      const changed = to.flatMap((word, index) => word === from[index] ? [] :
        [{word, expected: goal[index] ?? '', exact: word === goal[index]}]);
      return {...action, target, changed};
    });
    const edits = audited.flatMap(action => action.changed);
    const exact = edits.filter(edit => edit.exact).length;
    report.score.auditedEdits = edits.length;
    report.score.preciseEdits = exact;
    report.score.precision = edits.length ? exact / edits.length : 0;
    await writeFile(join(output, 'replacement-actions.json'), JSON.stringify(audited, null, 2) + '\n');
  }
  report.status = 'completed';
  await writeFile(join(output, 'report.json'), JSON.stringify(report, null, 2) + '\n');
  console.log(`Итог: ${report.measuredCpm} знаков/мин, ${correct}/${expectedCorrections}, ${otherErrors} иных ошибок. ${output}`);
  if (report.score.coverage < 0.99 || report.score.recall < 0.99 || report.score.precision < 0.99) process.exitCode = 1;
} catch (error) {
  report.status = 'failed';
  report.failure = error.message;
  await writeFile(join(output, 'report.json'), JSON.stringify(report, null, 2) + '\n');
  throw error;
} finally {
  editor.close();
}
