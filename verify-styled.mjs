import {mkdir, writeFile} from 'node:fs/promises';
import {join, resolve} from 'node:path';
import {buildBlocks, styles, wrongLayout} from './styled-corpus.mjs';
import {button, context, createEditor} from './r7-test-session.mjs';

const frame = 'frameEditor';
const pluginFrame = '66210DF1';
const pagesTarget = Number(process.env.STYLED_PAGES || 25);
const blockLimit = Number(process.env.STYLED_BLOCKS || 400);
const output = resolve(process.argv[2] || join(import.meta.dirname, 'qa-styled'));
const names = {contract: 'Договор банковского обслуживания', manual: 'Инструкция по настройке API', legal: 'Юридическое заключение'};

const words = text => text.trim().split(/\s+/u).filter(Boolean);
const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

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
    if (i < a.length && j < b.length && distance[i][j] === 1 + distance[i + 1][j + 1]) {
      errors.push({word: i + 1, expected: a[i], typed: input[i], actual: b[j],
        kind: input[i] === a[i] ? 'искажён исходный текст'
          : input[i] === b[j] ? 'пропущена замена' : 'неточная замена'});
      i++; j++;
    } else if (i < a.length && distance[i][j] === 1 + distance[i + 1][j]) {
      errors.push({word: i + 1, expected: a[i], typed: input[i], actual: '', kind: 'пропущено слово'});
      i++;
    } else {
      errors.push({word: i + 1, expected: '', actual: b[j], kind: 'добавлено слово'});
      j++;
    }
  }
  return errors;
}

// A list paragraph keeps its generated marker in the text: "1.\t…" or "·\t…".
const normalize = text => text
  .replaceAll('\u00a0', ' ')
  .replace(/^(\d+\.|·|•|–|-)\t/u, '')
  .replace(/\s+/gu, ' ')
  .trim();

// These bodies are serialized into the plugin frame by the editor bridge.
function createStructureBody() {
  const payload = Asc.scope.args;
  const doc = Api.GetDocument();
  const section = doc.GetFinalSection();
  const header = section.GetHeader('default', true);
  if (header) {
    const paragraph = Api.CreateParagraph();
    paragraph.AddText(payload.header);
    header.Push(paragraph);
  }
  const footer = section.GetFooter('default', true);
  if (footer) {
    const paragraph = Api.CreateParagraph();
    paragraph.AddText(payload.footer);
    footer.Push(paragraph);
  }
  return JSON.stringify({header: Boolean(header), footer: Boolean(footer)});
}

function addTablesBody() {
  const rowsList = Asc.scope.args;
  const doc = Api.GetDocument();
  for (const [index, rows] of rowsList.entries()) {
    let table = Api.CreateTable(rows.length, rows[0].length);
    if (!table) return 'ERR:таблица ' + index + ' не создана';
    // The editor build accepts rows and columns in either order.
    if (typeof table.GetRowsCount === 'function' && table.GetRowsCount() !== rows.length) {
      table = Api.CreateTable(rows[0].length, rows.length);
    }
    for (let row = 0; row < rows.length; row++) {
      for (let column = 0; column < rows[row].length; column++) {
        const cell = table.GetCell(row, column);
        if (!cell) return 'ERR:нет ячейки ' + index + '/' + row + '/' + column;
        const content = cell.GetContent();
        const target = content && typeof content.GetElement === 'function' ? content.GetElement(0) : null;
        if (!target) return 'ERR:нет абзаца ' + index + '/' + row + '/' + column + ' тип ' + (content ? Object.prototype.toString.call(content) : 'null');
        target.AddText(rows[row][column]);
      }
    }
    doc.Push(table);
  }
  return JSON.stringify({tables: rowsList.length});
}

function structureBody() {
  const doc = Api.GetDocument();
  const section = doc.GetFinalSection ? doc.GetFinalSection() : null;
  const readText = holder => {
    if (!holder) return '';
    try {
      if (typeof holder.GetAllParagraphs === 'function') {
        return holder.GetAllParagraphs().map(item => (item.GetText ? item.GetText() : '')).join('\n').trim();
      }
      if (typeof holder.GetText === 'function') return String(holder.GetText());
    } catch (error) {
      return 'ERR ' + error.message;
    }
    return '';
  };
  const header = section ? section.GetHeader('default') : null;
  const footer = section ? section.GetFooter('default') : null;
  const tables = typeof doc.GetAllTables === 'function' ? doc.GetAllTables() : [];
  return JSON.stringify({
    header: header ? readText(header) : null,
    footer: footer ? readText(footer) : null,
    tables: tables.map(table => ({
      rows: typeof table.GetRowsCount === 'function' ? table.GetRowsCount() : null,
      cells: (() => {
        try { return typeof table.GetRow === 'function' ? table.GetRow(0).GetCellsCount() : null; }
        catch (error) { return null; }
      })(),
    })),
  });
}

async function callPlugin(editor, body, args, isCalc) {
  const wrapped = `function () {
    try {
      return (${body.toString()}).call(this);
    } catch (error) {
      return 'ERR:' + (error && error.message ? error.message : String(error));
    }
  }`;
  await editor.evaluate(`(() => {
    Asc.scope.args = ${JSON.stringify(args ?? null)};
    window.__styledResult = null;
    window.Asc.plugin.callCommand((${wrapped}), false, ${Boolean(isCalc)}, value => {
      window.__styledResult = value;
    });
    return true;
  })()`, pluginFrame);
  for (let attempt = 0; attempt < 150; attempt++) {
    const value = await editor.evaluate('window.__styledResult', pluginFrame);
    if (value !== null && value !== undefined) {
      if (typeof value === 'string' && value.startsWith('ERR:')) throw new Error(value.slice(4));
      return value;
    }
    await sleep(100);
  }
  throw new Error('callCommand не вернул результат');
}

function stateOf(editor) {
  return editor.evaluate(`(() => {
    const controls = ${context}.Api.WordControl;
    const doc = controls.m_oLogicDocument;
    const drawing = controls.m_oDrawingDocument;
    return {
      pageCount: drawing.m_lPagesCount,
      paragraphs: doc.Content.map(item => ({
        page: (item.Get_StartPage_Absolute?.() ?? 0) + 1,
        kind: typeof item.GetText === 'function' ? 'paragraph' : 'other',
        text: typeof item.GetText === 'function' ? (item.GetText() ?? '') : '',
        number: item.GetNumPr ? Boolean(item.GetNumPr()) : false,
      })),
    };
  })()`, frame);
}

function runsOf(editor, index) {
  return editor.evaluate(`(() => {
    const doc = ${context}.Api.WordControl.m_oLogicDocument;
    const paragraph = doc.Content[${index}];
    if (!paragraph || typeof paragraph.GetElementsCount !== 'function') return [];
    const runs = [];
    for (let i = 0; i < paragraph.GetElementsCount(); i++) {
      const element = paragraph.GetElement(i);
      const properties = element.GetTextPr ? element.GetTextPr() : null;
      runs.push({
        text: element.GetText ? element.GetText() : '',
        bold: properties ? Boolean(properties.Bold) : false,
        italic: properties ? Boolean(properties.Italic) : false,
      });
    }
    return runs;
  })()`, frame);
}

async function typeWrong(editor, text) {
  const chars = Array.from(wrongLayout(text));
  const space = {key: ' ', code: 'Space', text: ' ', unmodifiedText: ' ', windowsVirtualKeyCode: 32};
  for (let offset = 0; offset < chars.length; offset += 48) {
    const commands = chars.slice(offset, offset + 48).flatMap(char => char === ' '
      ? [editor.call('Input.dispatchKeyEvent', {...space, type: 'keyDown'}),
        editor.call('Input.dispatchKeyEvent', {...space, type: 'keyUp'})]
      : [editor.call('Input.insertText', {text: char})]);
    await Promise.all(commands);
  }
}

async function typeRaw(editor, text) {
  for (const char of text) await editor.call('Input.insertText', {text: char});
}

async function press(editor, key, code, windowsVirtualKeyCode, modifiers = 0) {
  await editor.call('Input.dispatchKeyEvent', {key, code, windowsVirtualKeyCode, modifiers, type: 'rawKeyDown'});
  await editor.call('Input.dispatchKeyEvent', {key, code, windowsVirtualKeyCode, modifiers, type: 'keyUp'});
}

const enter = editor => press(editor, 'Enter', 'Enter', 13);
const backspace = editor => press(editor, 'Backspace', 'Backspace', 8);
const bold = editor => press(editor, 'b', 'KeyB', 66, 2);
const italic = editor => press(editor, 'i', 'KeyI', 73, 2);
const selectWordLeft = editor => press(editor, 'ArrowLeft', 'ArrowLeft', 37, 10);

async function enable(editor) {
  for (let attempt = 0; attempt < 24; attempt++) {
    const pressed = await editor.evaluate(`${button}.getAttribute('aria-pressed')`, frame);
    if (pressed === 'true') return;
    await editor.evaluate(`(() => {
      ${context}?.HtmlArea?.focus();
      ${button}?.click();
      return true;
    })()`, frame);
    await sleep(250);
  }
  throw new Error('Автораскладка не включилась');
}

async function runDocument(style) {
  const blocks = buildBlocks(style, blockLimit);
  const editor = await createEditor('docx');
  const expected = [];
  const typed = [];
  const formatted = [];
  const tables = [];
  const started = performance.now();
  let typedCharacters = 0;
  const evaluate = expression => editor.evaluate(expression, frame);
  try {
    await editor.call('Page.bringToFront');
    await evaluate(`(() => {
      const doc = ${context}.Api.WordControl.m_oLogicDocument;
      doc.SetAutoCorrectTwoInitialCapitals(false);
      ${context}.HtmlArea.focus();
      return true;
    })()`);
    await enable(editor);
    await callPlugin(editor, createStructureBody, {header: styles[style].header, footer: styles[style].footer}, true);

    for (const [index, block] of blocks.entries()) {
      if (block.kind !== 'table' && expected.length > 0) {
        const state = await stateOf(editor);
        if (state.pageCount >= pagesTarget) break;
      }
      if (block.kind === 'title' || block.kind === 'heading2') {
        await bold(editor);
        await typeWrong(editor, block.text);
        await bold(editor);
        await enter(editor);
        expected.push(block.text);
        typed.push(wrongLayout(block.text));
        formatted.push({index: expected.length - 1, kind: 'heading'});
        typedCharacters += block.text.length;
      } else if (block.kind === 'paragraph') {
        await typeWrong(editor, block.text);
        if (index % 5 === 0 && block.text.length > 24) {
          for (let count = 0; count < 4; count++) await backspace(editor);
          await typeWrong(editor, block.text.slice(-4));
        }
        if (index % 7 === 0) {
          await selectWordLeft(editor);
          await italic(editor);
          formatted.push({index: expected.length, kind: 'italic'});
        }
        await enter(editor);
        expected.push(block.text);
        typed.push(wrongLayout(block.text));
        typedCharacters += block.text.length;
      } else if (block.kind === 'numbered' || block.kind === 'bullet') {
        for (const [position, item] of block.items.entries()) {
          // The editor continues the list on Enter, so only the first item needs a marker.
          if (position === 0) await typeRaw(editor, block.kind === 'numbered' ? '1. ' : '* ');
          await typeWrong(editor, item);
          await enter(editor);
          expected.push(item);
          typed.push(wrongLayout(item));
          formatted.push({index: expected.length - 1, kind: 'list'});
          typedCharacters += item.length;
        }
        await enter(editor);
      } else if (block.kind === 'table') {
        tables.push(block.rows);
      }
    }

    await callPlugin(editor, addTablesBody, tables, true);
    const state = await stateOf(editor);
    const errors = [];
    state.paragraphs.forEach((paragraph, index) => {
      if (paragraph.kind !== 'paragraph' || index >= expected.length) return;
      for (const error of mismatches(normalize(expected[index]), normalize(paragraph.text), typed[index] ?? '')) {
        errors.push({page: paragraph.page, paragraph: index + 1, ...error});
      }
    });
    const formatting = {};
    for (const item of formatted) {
      const runs = await runsOf(editor, item.index);
      if (item.kind === 'heading') formatting[item.index] = {kind: 'heading', bold: runs.some(run => run.bold)};
      if (item.kind === 'italic') formatting[item.index] = {kind: 'italic', italic: runs.some(run => run.italic)};
      if (item.kind === 'list') formatting[item.index] = {kind: 'list', numbered: state.paragraphs[item.index]?.number ?? false};
    }
    const structure = JSON.parse(await callPlugin(editor, structureBody, null, false));
    const document = {
      style,
      name: names[style],
      status: 'completed',
      pages: state.pageCount,
      typedCharacters,
      elapsedSeconds: Number(((performance.now() - started) / 1000).toFixed(1)),
      expectedParagraphs: expected.length,
      actualParagraphs: state.paragraphs.filter(paragraph => paragraph.kind === 'paragraph').length,
      header: structure.header,
      footer: structure.footer,
      tables: {expected: tables.length, actual: structure.tables.length, details: structure.tables},
      formatting,
      errors,
      score: {
        expectedWords: words(expected.join(' ')).length,
        accuracy: 1 - errors.length / Math.max(1, words(expected.join(' ')).length),
      },
    };
    document.kindCounts = errors.reduce((counts, error) => {
      counts[error.kind] = (counts[error.kind] ?? 0) + 1;
      return counts;
    }, {});
    return {document, expected, actual: state.paragraphs.map(paragraph => paragraph.text), errors};
  } finally {
    editor.close();
  }
}

const csv = value => '"' + String(value ?? '').replaceAll('"', '""') + '"';

await mkdir(output, {recursive: true});
const summary = {status: 'completed', pagesTarget, startedAt: new Date().toISOString(), documents: []};
for (const style of ['contract', 'manual', 'legal']) {
  console.log(`\n=== ${names[style]} ===`);
  const {document, expected, actual, errors} = await runDocument(style);
  const directory = join(output, style);
  await mkdir(directory, {recursive: true});
  await writeFile(join(directory, 'report.json'), JSON.stringify({...document, expected, actual}, null, 2) + '\n');
  await writeFile(join(directory, 'actual.txt'), actual.filter(Boolean).join('\n') + '\n');
  const columns = ['page', 'paragraph', 'word', 'kind', 'expected', 'typed', 'actual'];
  await writeFile(join(directory, 'errors.csv'), '\ufeff' + [
    columns.join(';'), ...errors.map(error => columns.map(key => csv(error[key])).join(';')),
  ].join('\r\n') + '\r\n');
  summary.documents.push({
    style,
    name: document.name,
    pages: document.pages,
    paragraphs: document.expectedParagraphs,
    errors: errors.length,
    topKinds: document.kindCounts,
    accuracy: Number(document.score.accuracy.toFixed(4)),
    header: Boolean(document.header),
    footer: Boolean(document.footer),
    tables: document.tables,
  });
  console.log(`Страниц ${document.pages}, абзацев ${document.expectedParagraphs}, ` +
    `ошибок ${errors.length}, точность ${(document.score.accuracy * 100).toFixed(2)}%`);
  console.log(`Колонтитулы: верхний ${document.header ? 'есть' : 'нет'}, нижний ${document.footer ? 'есть' : 'нет'}; ` +
    `таблиц ${document.tables.actual}/${document.tables.expected}`);
  const kinds = Object.entries(document.kindCounts).map(([kind, count]) => `${kind}: ${count}`).join(', ');
  if (kinds) console.log('Ошибки: ' + kinds);
}
await writeFile(join(output, 'summary.json'), JSON.stringify(summary, null, 2) + '\n');
const lines = ['# Стилистический прогон автораскладки', '',
  `Цель: ${pagesTarget} стр. на документ. Начато: ${summary.startedAt}.`, '',
  '| Документ | Страниц | Абзацев | Ошибок | Точность | Колонтитулы | Таблиц |',
  '|---|---|---|---|---|---|---|'];
for (const item of summary.documents) {
  lines.push(`| ${item.name} | ${item.pages} | ${item.paragraphs} | ${item.errors} | ` +
    `${(item.accuracy * 100).toFixed(2)}% | ${item.header && item.footer ? 'есть' : 'нет'} | ${item.tables.actual} |`);
}
await writeFile(join(output, 'summary.md'), lines.join('\n') + '\n');
console.log(`\nОтчёт: ${output}`);
