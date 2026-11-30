import assert from 'node:assert/strict';
import {createEditor, waitFor} from './r7-test-session.mjs';

const pluginFrame = '66210DF1';
const row = "document.getElementById('r7-layout-switcher-auto-enable')";
const checkbox = "document.querySelector('#r7-layout-switcher-auto-enable input[type=checkbox]')";
const keyBase = 'r7-layout-switcher:auto-enable';
const settingsLabel = 'Включать автораскладку при открытии файла';
const kinds = ['word', 'cell', 'slide'];

const frame = (editor, expression) => editor.evaluate(expression, 'frameEditor');
const plugin = (editor, expression) => editor.evaluate(expression, pluginFrame);
const pressed = editor => frame(editor,
  `document.getElementById('left-btn-r7-layout-switcher').getAttribute('aria-pressed')`);
const checked = editor => frame(editor, `Boolean(${checkbox}.checked)`);
const stored = (editor, kind) => plugin(editor, `String(localStorage.getItem('${keyBase}:${kind}'))`);
const clearAll = editor => plugin(editor,
  `(() => { for (const kind of ${JSON.stringify(kinds)}) localStorage.removeItem('${keyBase}:' + kind); return 'cleared'; })()`);
const clickCheckbox = editor => frame(editor, `(${checkbox}.click(), true)`);

async function openSettings(editor) {
  await frame(editor, `(() => {
    const tab = Array.from(document.querySelectorAll('.ribtab'))
      .find(item => ['Файл', 'File'].includes(item.textContent.trim()));
    tab?.click();
    return Boolean(tab);
  })()`);
  await waitFor(() => frame(editor, `Boolean(document.getElementById('fm-btn-settings'))`));
  await frame(editor, `(document.getElementById('fm-btn-settings').click(), true)`);
  await waitFor(() => frame(editor, `Boolean(${row})`));
}

async function withEditor(ext, scenario) {
  const editor = await createEditor(ext);
  try {
    await scenario(editor);
  } finally {
    editor.close();
  }
}

const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

await withEditor('docx', async editor => {
  await clearAll(editor);
  console.log('docx: сброс сохранённых настроек — PASS');
});

await withEditor('docx', async editor => {
  assert.equal(await pressed(editor), 'false', 'в документе режим выключен по умолчанию');
  await openSettings(editor);
  assert.equal(await frame(editor, `${row}.textContent.trim()`), settingsLabel);
  assert.equal(await checked(editor), false, 'флажок снят по умолчанию');
  await clickCheckbox(editor);
  assert.equal(await stored(editor, 'word'), 'true', 'настройка сохранена для документов');
  assert.equal(await stored(editor, 'cell'), 'null', 'таблицы не затронуты');
  assert.equal(await stored(editor, 'slide'), 'null', 'презентации не затронуты');
  assert.equal(await pressed(editor), 'true', 'режим включается сразу');
  console.log('docx: опция в «Дополнительных параметрах» и сохранение — PASS');
});

await withEditor('xlsx', async editor => {
  await sleep(1500);
  assert.equal(await pressed(editor), 'false', 'в таблицах настройка документов не действует');
  await openSettings(editor);
  assert.equal(await checked(editor), false, 'в таблицах флажок снят');
  await clickCheckbox(editor);
  assert.equal(await stored(editor, 'cell'), 'true', 'настройка сохранена для таблиц');
  assert.equal(await stored(editor, 'word'), 'true', 'настройка документов сохранена');
  assert.equal(await pressed(editor), 'true');
  console.log('xlsx: отдельная настройка для таблиц — PASS');
});

await withEditor('pptx', async editor => {
  await sleep(1500);
  assert.equal(await pressed(editor), 'false', 'в презентациях настройка не включена');
  await openSettings(editor);
  assert.equal(await checked(editor), false, 'в презентациях флажок снят');
  assert.equal(await stored(editor, 'slide'), 'null');
  console.log('pptx: презентации не наследуют настройку — PASS');
});

await withEditor('docx', async editor => {
  await waitFor(async () => (await pressed(editor)) === 'true');
  await openSettings(editor);
  assert.equal(await checked(editor), true, 'флажок документов восстановлен');
  await clickCheckbox(editor);
  assert.equal(await stored(editor, 'word'), 'false', 'выключение сохранено для документов');
  assert.equal(await stored(editor, 'cell'), 'true', 'настройка таблиц не изменилась');
  console.log('docx: изменение настройки не влияет на другие редакторы — PASS');
});

await withEditor('docx', async editor => {
  await sleep(1500);
  assert.equal(await pressed(editor), 'false', 'после выключения документ стартует выключенным');
  await clearAll(editor);
  console.log('docx: выключенный режим не включается — PASS');
});
