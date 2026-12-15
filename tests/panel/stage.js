// What the tests of the pane share: the helper built from its sources and started by a script
// (so that it opens nothing on screen), a library seeded from the starter set, Chrome without a
// window, and a stand for GitHub under the certificate this user already trusts for localhost.
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const net = require('node:net');
const https = require('node:https');
const crypto = require('node:crypto');
const { spawn, spawnSync } = require('node:child_process');
const { chrome, sleep } = require('./cdp.js');

const REPO = path.resolve(__dirname, '../..');
const SEED = path.join(REPO, 'word-panel/seed');
const SHOTS = path.join(REPO, 'release/word-panel/screenshots');
const TRUSTED = path.join(os.homedir(), 'Library/Application Support/LicenseBuilderPanelProbe');
const TOKEN = 'ghp_' + 't'.repeat(36);

const freePort = () => new Promise(resolve => { const server = net.createServer(); server.listen(0, '127.0.0.1', () => { const port = server.address().port; server.close(() => resolve(port)); }); });
const sha = body => crypto.createHash('sha1').update(`blob ${body.length}\u0000`).update(body).digest('hex');

// The helper, built once and built again when a source is newer than it is.
function helper() {
  if (process.env.LB_HELPER_BIN) return process.env.LB_HELPER_BIN;
  const sources = fs.readdirSync(path.join(REPO, 'word-panel/macos')).filter(name => name.endsWith('.swift')).map(name => path.join(REPO, 'word-panel/macos', name));
  const folder = path.join(os.tmpdir(), 'licensebuilder-helper-test');
  const binary = path.join(folder, 'LicenseBuilderHelper');
  const newest = Math.max(...sources.map(file => fs.statSync(file).mtimeMs));
  if (!fs.existsSync(binary) || fs.statSync(binary).mtimeMs < newest) {
    fs.mkdirSync(folder, { recursive: true });
    const built = spawnSync('/usr/bin/xcrun', ['swiftc', '-target', (process.arch === 'arm64' ? 'arm64' : 'x86_64') + '-apple-macosx15.0', '-module-cache-path', path.join(folder, 'modules'), ...sources, '-o', binary], { encoding: 'utf8', timeout: 1200000 });
    if (built.status !== 0) throw new Error('The helper does not build:\n' + built.stderr.slice(-2000));
  }
  return binary;
}

// GitHub as far as the helper can tell: a branch with files, under a token.
function github() {
  const files = new Map(), log = [];
  let origin = '';
  const answer = (request, response) => {
    const parts = request.url.split('?')[0].split('/').filter(Boolean).map(decodeURIComponent), body = [];
    request.on('data', chunk => body.push(chunk));
    request.on('end', () => {
      const data = Buffer.concat(body), json = (status, value) => { response.writeHead(status, { 'Content-Type': 'application/json' }); response.end(JSON.stringify(value)); };
      log.push({ method: request.method, path: decodeURIComponent(request.url), auth: request.headers.authorization || '' });
      if (request.headers.authorization !== 'Bearer ' + TOKEN) return json(401, { message: 'Bad credentials' });
      if (parts[3] === 'git' && parts[4] === 'trees') return json(200, { truncated: false, tree: [...files].map(([name, item]) => ({ path: name, type: 'blob', sha: item.sha })) });
      if (parts[3] === 'contents') {
        const name = parts.slice(4).join('/');
        if (request.method === 'GET') { response.writeHead(200, { 'Content-Type': 'application/octet-stream' }); return response.end((files.get(name) || {}).body || ''); }
        if (request.method === 'PUT') {
          const sent = JSON.parse(data.toString());
          if (sent.sha && (!files.has(name) || files.get(name).sha !== sent.sha)) return json(409, { message: 'sha mismatch' });
          const bytes = Buffer.from(sent.content, 'base64'), digest = sha(bytes);
          files.set(name, { sha: digest, body: bytes });
          return json(200, { content: { sha: digest } });
        }
        if (request.method === 'DELETE') {
          const sent = JSON.parse(data.toString());
          if (!files.has(name) || files.get(name).sha !== sent.sha) return json(409, { message: 'sha mismatch' });
          files.delete(name);
          response.writeHead(204); return response.end();
        }
      }
      json(404, { message: 'Not Found' });
    });
  };
  return {
    files, log,
    get origin() { return origin; },
    async listen() {
      const server = https.createServer({ key: fs.readFileSync(path.join(TRUSTED, 'key.pem')), cert: fs.readFileSync(path.join(TRUSTED, 'cert.pem')) }, answer);
      await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
      origin = 'https://localhost:' + server.address().port;
      return () => new Promise(resolve => server.close(resolve));
    },
  };
}

// Everything a test of the pane needs, for as long as it runs.
async function stage(t) {
  const binary = helper();
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'lb-panel-'));
  t.after(() => fs.rmSync(folder, { recursive: true, force: true }));
  const web = path.join(folder, 'web');
  fs.cpSync(path.join(REPO, 'word-panel/web'), web, { recursive: true });
  const fetched = spawnSync('python3', ['-I', path.join(REPO, 'word-panel/fetch-sdk.py'), path.join(web, 'vendor'), '--offline'], { encoding: 'utf8' });
  if (fetched.status !== 0) throw new Error(fetched.stderr || fetched.stdout);
  const state = path.join(folder, 'state');
  fs.mkdirSync(state);
  spawnSync(binary, ['--certificate', state]);

  let stand = null, closeStand = null;
  if (fs.existsSync(path.join(TRUSTED, 'cert.pem'))) { stand = github(); closeStand = await stand.listen(); t.after(closeStand); }
  const port = await freePort();
  const helperProcess = spawn(binary, ['--serve', web, state, path.join(folder, 'library'), String(port), stand ? stand.origin : 'https://api.github.com', SEED], { stdio: ['ignore', 'pipe', 'pipe'] });
  t.after(() => helperProcess.kill());
  await new Promise((resolve, reject) => {
    helperProcess.stdout.on('data', data => { if (String(data).startsWith('READY')) resolve(); });
    helperProcess.stderr.on('data', data => reject(new Error(String(data))));
  });
  const origin = 'https://localhost:' + port;

  const browser = await chrome(folder);
  t.after(browser.close);
  const { client, log } = browser;
  let wordImitated = true;
  const imitation = fs.readFileSync(path.join(__dirname, 'word-mock.js'), 'utf8');
  await client.send('Fetch.enable', { patterns: [{ urlPattern: '*/vendor/office.js' }, { urlPattern: '*/vendor/microsoftajax.js' }] });
  client.on('Fetch.requestPaused', async event => {
    const script = !wordImitated ? null : event.request.url.endsWith('/office.js') ? imitation : '"use strict";';
    if (script == null) return client.send('Fetch.continueRequest', { requestId: event.requestId });
    await client.send('Fetch.fulfillRequest', { requestId: event.requestId, responseCode: 200, responseHeaders: [{ name: 'Content-Type', value: 'text/javascript; charset=utf-8' }], body: Buffer.from(script).toString('base64') });
  });

  // ---- driving the page ----------------------------------------------------------------------------------------
  const evaluate = expression => client.evaluate(expression);
  const until = async (expression, what, timeout = 15000) => {
    for (let waited = 0; waited < timeout; waited += 50) { if (await evaluate(expression)) return; await sleep(50); }
    throw new Error('Timed out waiting for ' + (what || expression) + '\n' + JSON.stringify(await snapshot(), null, 1));
  };
  const run = command => evaluate(`LBPanel.selftest.run(${JSON.stringify(command)})`);
  const snapshot = () => run({ do: 'state' });
  // The pane is idle, or it has a dialog open for the user: that is where the next command goes.
  const idle = () => until('LBPanel.state.busy === 0 || document.getElementById("dialog").open', 'the pane to be idle');
  // A command a user carries out, waited for until the pane has dealt with it.
  const act = async command => { await run(command); await sleep(80); await idle(); };
  const select = where => evaluate(`__mockWord.select(${JSON.stringify(where)})`);
  const open = (file, url) => evaluate(`__mockWord.open(Uint8Array.from(atob(${JSON.stringify(Buffer.from(file).toString('base64'))}), char => char.charCodeAt(0)), ${JSON.stringify(url)})`);

  const page = async (options = {}) => {
    wordImitated = options.word !== false;
    await client.send('Emulation.setDeviceMetricsOverride', { width: options.width || 480, height: 760, deviceScaleFactor: 2, mobile: false });
    await client.send('Page.navigate', { url: origin + '/index.html' + (options.query || '') });
    await until('!!(window.LBPanel && LBPanel.state.status && document.querySelector("#view h1"))', 'the pane to load');
    await idle();
    await sleep(300);
  };

  const shoot = async (name, width, scheme = 'light') => {
    await client.send('Emulation.setDeviceMetricsOverride', { width, height: 760, deviceScaleFactor: 2, mobile: false });
    await client.send('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value: scheme }] });
    await sleep(200);
    const metrics = await evaluate(`({ scroll: document.documentElement.scrollWidth, inner: window.innerWidth,
      beyond: [...document.querySelectorAll('#view *, .top *, .foot *')].filter(node => { const box = node.getBoundingClientRect(); return box.width > 0 && box.right > window.innerWidth + 1; }).slice(0, 6).map(node => node.tagName.toLowerCase() + '.' + String(node.className).split(' ')[0]) })`);
    const picture = await client.send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: true });
    fs.mkdirSync(SHOTS, { recursive: true });
    fs.writeFileSync(path.join(SHOTS, `${name}-${width}-${scheme}.png`), Buffer.from(picture.data, 'base64'));
    return metrics;
  };

  return { folder, origin, library: path.join(folder, 'library'), stand, run, act, select, open, snapshot, until, idle, evaluate, page, shoot, log, client };
}

module.exports = { stage, helper, REPO, SEED, SHOTS, TOKEN, sleep, sha };
