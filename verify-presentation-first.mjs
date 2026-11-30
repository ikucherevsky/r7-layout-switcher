import assert from 'node:assert/strict';
import {button, context, createEditor, typeSpace, waitFor} from './r7-test-session.mjs';

const editor = await createEditor('pptx');
const evaluate = expression => editor.evaluate(expression, 'frameEditor');
const document = context + '.Api.WordControl.m_oLogicDocument';
async function typeFirstWord() {
  for (const text of 'ghbdtn') await editor.call('Input.insertText', {text});
}
const titleText = index => evaluate(document + '.Slides[0].cSld.spTree[' + index
  + '].getDocContent().GetCurrentParagraph().GetText().trim()');

async function navigateLeft() {
  const key = {key: 'ArrowLeft', code: 'ArrowLeft', windowsVirtualKeyCode: 37};
  await editor.call('Input.dispatchKeyEvent', {...key, type: 'rawKeyDown'});
  await editor.call('Input.dispatchKeyEvent', {...key, type: 'keyUp'});
}

try {
  await editor.call('Page.bringToFront');
  await evaluate(`${context}.HtmlArea.focus(); ${button}.click();`);
  await navigateLeft();
  await typeFirstWord();
  await waitFor(async () => (await titleText(0)) === 'привет');

  await evaluate(`(() => {
    const doc = ${document};
    const shape = doc.Slides[0].cSld.spTree[1];
    const controller = doc.GetCurrentController();
    controller.resetSelection();
    controller.selectObject(shape, 0);
    controller.selection.textSelection = shape;
    ${context}.HtmlArea.focus();
  })()`);
  await navigateLeft();
  await typeFirstWord();
  await typeSpace(editor);
  assert.equal(await titleText(1), 'привет');
  console.log('pptx: первое слово в заголовке и пустом подзаголовке после навигации — PASS');
} finally {
  editor.close();
}
