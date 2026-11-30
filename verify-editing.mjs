import assert from 'node:assert/strict';
import {button, context, createEditor, typeSpace, waitFor} from './r7-test-session.mjs';

const frame = 'frameEditor';

function text(editor) {
  return editor.evaluate(`(() => {
    const api = ${context}.Api;
    if (api.wb) return api.wb.cellEditor.getText(0, 2000);
    const doc = api.WordControl.m_oLogicDocument;
    const content = doc.GetCurrentController?.().getTargetDocContent(false, false) ?? doc;
    return content.GetCurrentParagraph().GetText();
  })()`, frame);
}

async function type(editor, value) {
  for (const char of value) await editor.call('Input.insertText', {text: char});
}

async function press(editor, key, code, windowsVirtualKeyCode) {
  await editor.call('Input.dispatchKeyEvent', {key, code, windowsVirtualKeyCode, type: 'rawKeyDown'});
  await editor.call('Input.dispatchKeyEvent', {key, code, windowsVirtualKeyCode, type: 'keyUp'});
}

const backspace = editor => press(editor, 'Backspace', 'Backspace', 8);
const arrowLeft = editor => press(editor, 'ArrowLeft', 'ArrowLeft', 37);
const arrowRight = editor => press(editor, 'ArrowRight', 'ArrowRight', 39);

async function enable(editor) {
  for (let attempt = 0; attempt < 24; attempt++) {
    const pressed = await editor.evaluate(`${button}.getAttribute('aria-pressed')`, frame);
    if (pressed === 'true') return;
    await editor.evaluate(`(() => {
      ${context}?.HtmlArea?.focus();
      ${button}?.click();
      return true;
    })()`, frame);
    await new Promise(resolve => setTimeout(resolve, 250));
  }
  throw new Error('Автораскладка не включилась');
}

async function withEditor(ext, scenario) {
  const editor = await createEditor(ext);
  try {
    await editor.call('Page.bringToFront');
    await scenario(editor);
  } finally {
    editor.close();
  }
}

await withEditor('docx', async editor => {
  await enable(editor);
  await type(editor, 'Ctujlyz');
  await typeSpace(editor);
  await waitFor(async () => (await text(editor)).trim() === 'Сегодня');
  for (let count = 0; count < 9; count++) await backspace(editor);
  assert.equal((await text(editor)).trim(), '', 'строка удалена');
  await type(editor, 'Ctujlyz');
  await typeSpace(editor);
  await waitFor(async () => (await text(editor)).trim() === 'Сегодня');
  console.log('docx: удаление строки и повторный ввод — PASS');
});

await withEditor('docx', async editor => {
  await enable(editor);
  await type(editor, 'ghbdtn');
  await typeSpace(editor);
  await waitFor(async () => (await text(editor)).trim() === 'привет');
  await arrowLeft(editor);
  await arrowLeft(editor);
  await arrowRight(editor);
  await arrowRight(editor);
  await type(editor, 'd vbh');
  await typeSpace(editor);
  await waitFor(async () => (await text(editor)).trim().endsWith('привет в мир'));
  console.log('docx: навигация стрелками не блокирует замену — PASS');
});

await withEditor('xlsx', async editor => {
  await enable(editor);
  await type(editor, 'Ctujlyz');
  await typeSpace(editor);
  await waitFor(async () => (await text(editor)).trim() === 'Сегодня');
  for (let count = 0; count < 9; count++) await backspace(editor);
  assert.equal((await text(editor)).trim(), '');
  await type(editor, 'Ctujlyz');
  await typeSpace(editor);
  await waitFor(async () => (await text(editor)).trim() === 'Сегодня');
  console.log('xlsx: удаление текста в ячейке и повторный ввод — PASS');
});
