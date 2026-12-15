// A client of the debugging protocol of Chrome, as much as the tests of the pane need: no
// dependency beyond the WebSocket Node ships with. Chrome is started by the test itself.
const { spawn } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const http = require('node:http');

function get(url) {
  return new Promise((resolve, reject) => {
    http.get(url, response => { let text = ''; response.on('data', chunk => { text += chunk; }); response.on('end', () => resolve(text)); }).on('error', reject);
  });
}
const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

class Client {
  static async connect(url) {
    const socket = new WebSocket(url);
    await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
    return new Client(socket);
  }

  constructor(socket) {
    this.socket = socket;
    this.id = 0;
    this.pending = new Map();
    this.listeners = new Map();
    socket.onmessage = event => this.receive(JSON.parse(event.data));
  }

  send(method, params = {}) {
    const id = ++this.id;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.socket.send(JSON.stringify({ id, method, params }));
    });
  }

  on(method, handler) { this.listeners.set(method, [...(this.listeners.get(method) || []), handler]); }

  receive(message) {
    if (message.id && this.pending.has(message.id)) {
      const waiting = this.pending.get(message.id);
      this.pending.delete(message.id);
      if (message.error) waiting.reject(new Error(message.error.message)); else waiting.resolve(message.result);
    }
    for (const handler of this.listeners.get(message.method) || []) handler(message.params);
  }

  // A value from the page, promises included.
  async evaluate(expression) {
    const reply = await this.send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (reply.exceptionDetails) throw new Error(reply.exceptionDetails.exception?.description || reply.exceptionDetails.text);
    return reply.result.value;
  }
}

// Chrome without a window, with its debugging port open, told apart by a folder of its own.
// It runs in a process group of its own, so that it is gone when the test is, however the test ends.
async function chrome(folder) {
  const profile = path.join(folder, 'chrome-profile');
  const child = spawn(process.env.LB_CHROME || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    ['--headless=new', '--remote-debugging-port=0', '--user-data-dir=' + profile, '--no-first-run', '--no-default-browser-check', '--disable-extensions', '--disable-sync',
      '--disable-background-networking', '--disable-component-update', '--ignore-certificate-errors', '--lang=ru-RU', 'about:blank'], { stdio: 'ignore', detached: true });
  const gone = () => { try { process.kill(-child.pid, 'SIGKILL'); } catch { child.kill('SIGKILL'); } };
  try {
    // The port is written once Chrome has it: the file comes first and its number a moment later.
    const portFile = path.join(profile, 'DevToolsActivePort');
    let port = '';
    for (let tries = 0; tries < 400 && !port; tries++) {
      if (fs.existsSync(portFile)) port = fs.readFileSync(portFile, 'utf8').split('\n')[0].trim();
      if (!port) await sleep(50);
    }
    if (!port) throw new Error('Chrome did not open its debugging port.');
    let page;
    for (let tries = 0; tries < 200 && !page; tries++) {
      page = (JSON.parse(await get(`http://127.0.0.1:${port}/json/list`)).find(target => target.type === 'page'));
      if (!page) await sleep(50);
    }
    if (!page) throw new Error('Chrome has no page to open the pane in.');
    const client = await Client.connect(page.webSocketDebuggerUrl);
    const log = { requests: [], failures: [], console: [], exceptions: [] };
    client.on('Network.requestWillBeSent', event => log.requests.push(event.request.url));
    client.on('Network.loadingFailed', event => log.failures.push(event.errorText));
    // What a script says in the console, with the script that said it.
    client.on('Runtime.consoleAPICalled', event => {
      if (event.type !== 'error' && event.type !== 'warning') return;
      const where = event.stackTrace && event.stackTrace.callFrames[0] ? event.stackTrace.callFrames[0].url : '';
      log.console.push({ type: event.type, text: event.args.map(arg => arg.value ?? arg.description).join(' '), where });
    });
    client.on('Runtime.exceptionThrown', event => log.exceptions.push(event.exceptionDetails.exception?.description || event.exceptionDetails.text));
    await client.send('Network.enable');
    await client.send('Page.enable');
    await client.send('Runtime.enable');
    const close = () => { client.socket.close(); gone(); };
    return { client, log, close, port };
  } catch (error) { gone(); throw error; }
}

module.exports = { chrome, sleep };
