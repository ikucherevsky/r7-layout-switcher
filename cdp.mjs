import fs from 'node:fs';
export const sleep = ms => new Promise(r => setTimeout(r, ms));
export async function connect(targetId, port = 9222) {
  const targets = await (await fetch('http://127.0.0.1:'+port+'/json/list')).json();
  const target = targetId ? targets.find(t=>t.id===targetId) : targets.find(t => /R7.OFFICE Documents/i.test(t.title)) || targets.find(t => t.type === 'page');
  if (!target) throw Error('No R7 target');
  const ws = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { ws.onopen = resolve; ws.onerror = reject; });
  let id = 0; const pending = new Map(), events = [], contexts = [];
  ws.onmessage = e => {
    const m = JSON.parse(e.data);
    if (m.id) { const p = pending.get(m.id); if (p) { clearTimeout(p.timer); pending.delete(m.id); m.error ? p.reject(Error(JSON.stringify(m.error))) : p.resolve(m.result); } }
    else {
      events.push(m);
      if (m.method === 'Runtime.executionContextCreated') contexts.push(m.params.context);
      if (m.method === 'Runtime.executionContextDestroyed') { const i=contexts.findIndex(c=>c.id===m.params.executionContextId);if(i>=0)contexts.splice(i,1); }
      if (m.method === 'Runtime.executionContextsCleared') contexts.length=0;
    }
  };
  const call = (method, params = {}) => new Promise((resolve, reject) => {
    const n = ++id, timer = setTimeout(() => { pending.delete(n); reject(Error('CDP timeout: ' + method)); }, 15000);
    pending.set(n, { resolve, reject, timer }); ws.send(JSON.stringify({ id: n, method, params }));
  });
  await call('Runtime.enable'); await call('Page.enable'); await call('Log.enable'); await call('Network.enable'); await sleep(250);
  const frames = [];
  const tree = (await call('Page.getFrameTree')).frameTree;
  (function walk(n) { frames.push(n.frame); (n.childFrames || []).forEach(walk); })(tree);
  const evaluate = async (expression, filter = '') => {
    const frame = filter ? frames.find(f => (f.url + ' ' + f.name).includes(filter)) : frames[0];
    if (!frame) throw Error('Frame not found: ' + filter);
    const ctx = contexts.find(c => c.auxData?.frameId === frame.id && c.auxData?.isDefault);
    if (!ctx) throw Error('Context not found: ' + filter);
    const result = await call('Runtime.evaluate', { expression, contextId: ctx.id, returnByValue: true, awaitPromise: true });
    if (result.exceptionDetails) throw Error(JSON.stringify(result.exceptionDetails));
    return result.result.value;
  };
  return { target, call, evaluate, frames, contexts, events, close: () => ws.close() };
}
if (process.argv[1]?.endsWith('cdp.mjs')) {
  const c = await connect();
  try {
    if (process.argv[2] === 'eval') console.log(JSON.stringify(await c.evaluate(fs.readFileSync(process.argv[3], 'utf8'), process.argv[4] || ''), null, 2));
    else console.log(JSON.stringify({ target: c.target, frames: c.frames, contexts: c.contexts, body: await c.evaluate('document.body.innerText.slice(0,10000)') }, null, 2));
  } finally { c.close(); }
}
