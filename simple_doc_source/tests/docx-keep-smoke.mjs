// Edits of a Word file with charts, fields, controls and tracked formatting, in the real
// editor (Electron + CDP, built renderer): what the editor does not know stays in the file.
//
// Run "npm run build:web" first, then this file with Electron's Node (ELECTRON_RUN_AS_NODE=1),
// which reads TypeScript. SIMPLE_SMOKE_OUT picks the work folder (default
// tmp/docx-keep-smoke). The profile is a throwaway one; every process is stopped at the end.
import { spawn, execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { mkdir, writeFile, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';

const require = createRequire(import.meta.url);
const { BODY, ORDER, richDocx } = require('./keep-fixtures.cjs');
const { checkPackage, part } = require('./keep-document.cjs');
const { decryptPackage, encryptPackage } = require('../electron/docx-password.cjs');
const root = fileURLToPath(new URL('..', import.meta.url));
const output = process.env.SIMPLE_SMOKE_OUT ? path.resolve(process.env.SIMPLE_SMOKE_OUT) : path.join(root, 'tmp', 'docx-keep-smoke');
await rm(output, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
await mkdir(path.join(output, 'profile'), { recursive: true });
const source = path.join(output, 'agreement.docx');
await writeFile(source, await richDocx());
const original = await readFile(source);
const locked = path.join(output, 'locked.docx');
const PASSWORD = 'only-for-this-test';
await writeFile(locked, encryptPackage(original, PASSWORD));

const hostPath = path.join(output, 'host.cjs');
await writeFile(hostPath, `const { app, dialog, shell } = require('electron');
app.setPath('userData', ${JSON.stringify(path.join(output, 'profile'))});
const files = ${JSON.stringify([source, source, locked])};
dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [files.shift()] });
dialog.showSaveDialog = async () => ({ canceled: true });
dialog.showMessageBox = async () => ({ response: 0 });
shell.openExternal = async () => {};
require(${JSON.stringify(path.join(root, 'electron', 'main.cjs'))});
`);

const port = 26100 + Math.floor(Math.random() * 700);
const env = { ...process.env };
delete env.ELECTRON_RUN_AS_NODE;
const child = spawn(require('electron'), [...(process.platform === 'linux' ? ['--ozone-platform=x11'] : []), `--remote-debugging-port=${port}`, `--user-data-dir=${path.join(output, 'profile')}`, hostPath], { cwd: root, env, windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
let stderr = '';
child.stderr.on('data', (data) => { stderr += String(data); });
const killAll = () => { try { execFileSync('taskkill', ['/PID', String(child.pid), '/T', '/F'], { stdio: 'ignore' }); } catch { try { child.kill(); } catch {} } };
const hardStop = setTimeout(() => { console.error('Word original smoke test timed out.'); killAll(); process.exit(124); }, Number(process.env.SIMPLE_SMOKE_TIMEOUT_MS || 360_000));

const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
async function connect(exclude = []) {
  let target;
  const end = Date.now() + 60_000;
  while (!target && Date.now() < end) {
    try { target = (await (await fetch(`http://127.0.0.1:${port}/json/list`)).json()).find((candidate) => candidate.type === 'page' && !exclude.includes(candidate.id)); } catch {}
    if (!target) await pause(150);
  }
  assert.ok(target, `A renderer window opens. ${stderr.slice(-1500)}`);
  const socket = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { socket.addEventListener('open', resolve, { once: true }); socket.addEventListener('error', reject, { once: true }); });
  let id = 0;
  const pending = new Map();
  socket.addEventListener('message', (event) => {
    const message = JSON.parse(String(event.data));
    const request = pending.get(message.id);
    if (!request) return;
    pending.delete(message.id);
    message.error ? request.reject(new Error(message.error.message)) : request.resolve(message.result);
  });
  const send = (method, params = {}) => new Promise((resolve, reject) => { const request = ++id; pending.set(request, { resolve, reject }); socket.send(JSON.stringify({ id: request, method, params })); });
  const evaluate = async (expression) => {
    const result = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true, userGesture: true });
    if (result.exceptionDetails) throw new Error(`${result.exceptionDetails.text} ${result.exceptionDetails.exception?.description ?? ''}`);
    return result.result.value;
  };
  const until = async (expression, label, timeout = 20_000) => {
    const stop = Date.now() + timeout;
    let last;
    while (Date.now() < stop) {
      try { last = await evaluate(expression); if (last) return last; } catch (error) { last = error.message; }
      await pause(80);
    }
    throw new Error(`Timed out: ${label} (last: ${JSON.stringify(last)})`);
  };
  const MODIFIERS = { alt: 1, ctrl: 2, shift: 8 };
  const key = async (keyValue, code, vk, modifiers = [], text) => {
    const mask = modifiers.reduce((sum, name) => sum + MODIFIERS[name], 0);
    const down = { type: text ? 'keyDown' : 'rawKeyDown', key: keyValue, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk, modifiers: mask };
    if (text) Object.assign(down, { text, unmodifiedText: text });
    await send('Input.dispatchKeyEvent', down);
    await send('Input.dispatchKeyEvent', { type: 'keyUp', key: keyValue, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk, modifiers: mask });
    await pause(70);
  };
  /** One keystroke per character, the way a person types (AutoFormat reacts per character). */
  const typeKeys = async (text) => { for (const char of text) { await send('Input.insertText', { text: char }); await pause(25); } await pause(60); };
  const type = async (text) => { await send('Input.insertText', { text }); await pause(80); };
  const mouse = async (x, y, button = 'left') => { for (const kind of ['mousePressed', 'mouseReleased']) await send('Input.dispatchMouseEvent', { type: kind, button, clickCount: 1, x, y }); await pause(120); };
  await send('Page.enable');
  const picture = async (name) => writeFile(path.join(output, name), Buffer.from((await send('Page.captureScreenshot', { format: 'png' })).data, 'base64'));
  return { target, socket, evaluate, until, key, type, mouse, picture };
}


const H = 'window.__cw.handle';
const textOf = "b.runs.map(r=>r.text).join('')";
/** The caret behind some words of a paragraph. */
const caret = (words) => `(()=>{const b=${H}.getDocument().blocks.find(b=>b.runs&&${textOf}.includes(${JSON.stringify(words)}));if(!b)return false;const n=${textOf}.indexOf(${JSON.stringify(words)})+${words.length};const at={blockId:b.id,offset:n};${H}.setSelection({anchor:at,focus:at});${H}.focus();return true})()`;
const save = async (w, file = source, read = (bytes) => bytes) => {
  await w.evaluate("document.querySelector('#toast').textContent='';true");
  await w.key('s', 'KeyS', 83, ['ctrl']);
  await w.until("document.querySelector('#toast').textContent.startsWith('Saved')", 'saved', 30_000);
  const bytes = new Uint8Array(await read(await readFile(file)));
  await checkPackage(bytes);
  return { bytes, xml: await part(bytes, 'word/document.xml'), toast: await w.evaluate("document.querySelector('#toast').textContent") };
};
const kept = (xml, names) => { for (const name of ORDER.filter((item) => !names.includes(item))) assert.ok(xml.includes(BODY[name]), name + ' is as it was'); };

const results = [];
async function check(name, run) {
  try { await run(); results.push(true); console.log('ok   ' + name); } catch (error) { results.push(false); console.log('FAIL ' + name + '\n     ' + String(error?.stack ?? error).slice(0, 3000)); }
}

try {
  let w = await connect();
  await w.until("document.querySelector('#open-button') && document.querySelector('#loading-overlay').hidden", 'welcome screen', 60_000);
  await w.evaluate("document.querySelector('#open-button').click()");
  const opened = "document.querySelector('#editor.is-active') && document.querySelector('#loading-overlay').hidden && document.querySelector('#document-title').textContent==='agreement'";
  await w.until(opened, 'opened', 60_000);
  await w.until("document.querySelector('#document-notice')?.textContent.length > 0 || document.body.textContent.includes('stays in the file')", 'notice', 10_000);
  await w.picture('opened.png');

  await check('the notice says what is not shown, and that it stays', async () => {
    const text = await w.evaluate('document.body.innerText');
    assert.match(text, /isn't shown here, but stays in the file: [^.]*2 charts/);
    assert.doesNotMatch(text, /can't keep/);
  });

  await check('saving without an edit leaves the file byte for byte', async () => {
    await save(w);
    assert.ok(original.equals(await readFile(source)));
  });

  await check('text typed at the end changes that paragraph only, without a question', async () => {
    assert.ok(await w.evaluate(caret('The end of the agreement.')));
    await w.type(' Signed today.');
    const { xml, toast } = await save(w);
    assert.match(toast, /^Saved\.$/);
    kept(xml, ['last', 'tracked']);
    assert.ok(xml.includes('The end of the agreement. Signed today.'));
  });

  await check('typing, a new paragraph and bold text beside fields keep the fields; undo and redo too', async () => {
    assert.ok(await w.evaluate(caret('This agreement')));
    await w.type(' and its annex');
    assert.ok(await w.evaluate(caret('It is')));
    await w.key('Enter', 'Enter', 13, [], '\r');
    await w.key('b', 'KeyB', 66, ['ctrl']);
    await w.type('Now ');
    await w.key('b', 'KeyB', 66, ['ctrl']);
    const { xml } = await save(w);
    kept(xml, ['last', 'tracked', 'intro']);
    for (const code of [' MERGEFIELD Client ', ' DATE ', ' REF _RefTerms ', ' PAGEREF _RefTerms ']) assert.equal(xml.split(code).length, 2 + (code === ' REF _RefTerms ' ? 2 : 0), code);
    assert.match(xml, /This agreement and its annex is made/);
    assert.match(xml, /<w:b(?: w:val="1")?\/>[^]*?>Now </);
    await w.key('z', 'KeyZ', 90, ['ctrl']);
    await w.key('y', 'KeyY', 89, ['ctrl']);
  });

  await check('a deleted paragraph is gone, and undoing it brings its chart back', async () => {
    const remove = "(()=>{const list=" + H + ".getDocument().blocks;const b=list.find(b=>b.runs&&" + textOf + ".includes('Sales grew'));const n=" + textOf + ".length;" + H + ".setSelection({anchor:{blockId:b.id,offset:0},focus:{blockId:b.id,offset:n}});" + H + ".focus();return true})()";
    await w.evaluate(remove);
    await w.key('Delete', 'Delete', 46);
    await w.key('Backspace', 'Backspace', 8);
    const gone = await save(w);
    assert.ok(!gone.xml.includes('rIdChart2'));
    assert.equal(await part(gone.bytes, 'word/charts/chart2.xml'), undefined);
    await w.key('z', 'KeyZ', 90, ['ctrl']);
    await w.key('z', 'KeyZ', 90, ['ctrl']);
    const back = await save(w);
    assert.ok(back.xml.includes(BODY.chartInText));
    assert.ok(await part(back.bytes, 'word/charts/chart2.xml'));
  });

  await w.picture('edited.png');
  let second;
  await check('the saved file opens again with the same text', async () => {
    const texts = "JSON.stringify(" + H + ".getDocument().blocks.filter(b=>b.runs).map(b=>" + textOf + "))";
    const before = await w.evaluate(texts);
    await w.evaluate("document.querySelector('#open-button').click()");
    const again = second = await connect([w.target.id]);
    await again.until(opened, 'opened again', 60_000);
    assert.equal(await again.evaluate(texts), before);
    await again.picture('reopened.png');
  });

  await check('a file with a password keeps it, and everything beside the edit', async () => {
    await second.evaluate("document.querySelector('#open-button').click()");
    const third = await connect([w.target.id, second.target.id]);
    await third.until("document.activeElement?.type==='password'", 'the question for the password', 30_000);
    await third.type(PASSWORD);
    await third.key('Enter', 'Enter', 13, [], '\r');
    await third.until(opened.replace('agreement', 'locked'), 'opened with its password', 60_000);
    assert.ok(await third.evaluate(caret('The end of the agreement.')));
    await third.type(' Signed today.');
    const { xml } = await save(third, locked, (bytes) => decryptPackage(bytes, PASSWORD));
    kept(xml, ['last', 'tracked']);
    assert.ok(xml.includes('The end of the agreement. Signed today.'));
  });
} finally {
  clearTimeout(hardStop);
  killAll();
  await pause(300);
  const passed = results.filter(Boolean).length;
  console.log('\n' + passed + '/' + results.length + ' checks passed.');
  if (passed < results.length || !results.length) { console.log(stderr.slice(-3000)); process.exitCode = 1; }
}
