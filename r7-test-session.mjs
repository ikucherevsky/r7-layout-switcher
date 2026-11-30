import assert from 'node:assert/strict';
import {connect, sleep} from './cdp.mjs';

const targets = () => fetch('http://127.0.0.1:9222/json/list').then(response => response.json());
export const button = "document.getElementById('left-btn-r7-layout-switcher')";
export const context = 'AscCommon.g_inputContext';

export async function typeSpace(editor) {
  const key = {key: ' ', code: 'Space', text: ' ', unmodifiedText: ' ', windowsVirtualKeyCode: 32};
  await editor.call('Input.dispatchKeyEvent', {...key, type: 'keyDown'});
  await editor.call('Input.dispatchKeyEvent', {...key, type: 'keyUp'});
}

export async function waitFor(check) {
  for (let attempt = 0; attempt < 40; attempt++) {
    const result = await check();
    if (result) return result;
    await sleep(250);
  }
  throw new Error('Синтетический файл или кнопка плагина не загрузились');
}

export async function createEditor(ext) {
  const before = await targets();
  const homeTarget = before.find(target => /\/Editors\/index.html/u.test(target.url));
  assert.ok(homeTarget, 'Нужен Р7 с параметром --remote-debugging-port=9222');
  const home = await connect(homeTarget.id);
  try {
    await home.evaluate(`[...document.querySelectorAll('a[action="new:${ext}"]')]
      .find(link => link.getBoundingClientRect().width).click()`);
  } finally {
    home.close();
  }
  const target = await waitFor(async () => (await targets()).find(item =>
    item.type === 'page' && !before.some(previous => previous.id === item.id)));
  return waitFor(async () => {
    const editor = await connect(target.id);
    if (editor.frames.some(frame => frame.name === 'frameEditor')
        && await editor.evaluate(`Boolean(${button}?.getBoundingClientRect().width)`, 'frameEditor')) {
      return editor;
    }
    editor.close();
    return null;
  });
}

