import http from 'node:http';
import { randomBytes } from 'node:crypto';
import { readFileSync, writeFileSync, existsSync, unlinkSync, chmodSync, openSync, closeSync } from 'node:fs';
import { join } from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { ListToolsRequestSchema, CallToolRequestSchema } from '@modelcontextprotocol/sdk/types.js';
import { settings, root, validateCatalog } from './settings.mjs';
import { TokenSession, textResult } from './session-core.mjs';
const cfg = settings({ pin: false });
const socketPath = join(cfg.localDir, 'session.sock');
if (process.platform === 'darwin' && Buffer.byteLength(socketPath) > 103) {
  throw new Error('The local socket path is too long for macOS. Clone into a shorter path such as ~/src/microsoft365-mcp-wrapper or set MS365_CONFIG_FILE to a profile in a shorter private directory.');
}
const descriptorPath = join(cfg.localDir, 'session.json');
const lockPath = join(cfg.localDir, 'session-start.lock');
const self = fileURLToPath(import.meta.url);
const statusTool = { name: 'connection-status', description: 'Get Microsoft 365 connection status and the local page for replacing an expired or missing access token. Never request a bearer token in chat.', inputSchema: { type: 'object', properties: {}, additionalProperties: false }, annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false } };
function tools() {
  const all = JSON.parse(readFileSync(join(cfg.localDir, 'catalog.json'), 'utf8'));
  return [...validateCatalog(all, cfg), statusTool];
}
function rpc(path, value) {
  return new Promise((resolve, reject) => {
    const body = value === undefined ? null : JSON.stringify(value);
    const req = http.request({ socketPath, path, method: body === null ? 'GET' : 'POST', headers: body === null ? {} : { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(body) } }, res => {
      let data = '';
      res.on('data', chunk => { data += chunk; if (data.length > 50*1024*1024) req.destroy(new Error('Response too large. Narrow the query.')); });
      res.on('end', () => { try { resolve(JSON.parse(data)); } catch { reject(new Error('Invalid session response')); } });
    });
    req.setTimeout(90000, () => req.destroy(new Error('Microsoft 365 request timed out')));
    req.on('error', reject);
    req.end(body);
  });
}
const wait = ms => new Promise(resolve => setTimeout(resolve, ms));
async function ensureSession() {
  try { return await rpc('/status'); } catch {}
  let lock;
  try {
    lock = openSync(lockPath, 'wx', 0o600);
    writeFileSync(lock, String(process.pid));
  } catch (error) {
    if (error.code !== 'EEXIST') throw error;
    try {
      const pid = Number(readFileSync(lockPath, 'utf8'));
      try { process.kill(pid, 0); }
      catch (e) { if (e.code === 'ESRCH') { unlinkSync(lockPath); return ensureSession(); } }
    } catch {}
    for (let i=0; i<100; i++) { await wait(100); try { return await rpc('/status'); } catch {} }
    throw new Error('The Microsoft 365 session is still starting. Retry shortly.');
  }
  try {
    const logPath = join(cfg.localDir, 'session-daemon.log');
    const log = openSync(logPath, 'a', 0o600);
    chmodSync(logPath, 0o600);
    const child = spawn(process.execPath, [self, 'daemon'], { cwd: root, env: cfg.env, detached: true, stdio: ['ignore', log, log] });
    closeSync(log);
    child.unref();
    for (let i=0; i<100; i++) { await wait(100); try { return await rpc('/status'); } catch {} }
    throw new Error('The Microsoft 365 session did not start. Check the local session-daemon.log.');
  } finally { closeSync(lock); try { unlinkSync(lockPath); } catch {} }
}
async function createWorker(token) {
  const workerCfg = settings({ pin: false, tokenMode: true, token });
  const transport = new StdioClientTransport({ command: process.execPath, args: workerCfg.args, env: workerCfg.env, stderr: 'pipe' });
  const client = new Client({ name: 'microsoft365-token-session', version: '1.0.0' }, { capabilities: {} });
  try {
    await client.connect(transport);
    transport.stderr?.on('data', () => {});
    return { call: (name, args) => client.callTool({ name, arguments: args }), close: () => client.close() };
  } catch { await client.close().catch(() => {}); throw new Error('The Softeria worker could not start.'); }
}
const escape = value => String(value).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
async function body(req, max=262144) {
  let result='';
  for await (const chunk of req) { result+=chunk; if (result.length>max) throw new Error('Request too large'); }
  return result;
}
function sendJson(res, value, code=200) { res.writeHead(code, {'Content-Type':'application/json','Cache-Control':'no-store'}); res.end(JSON.stringify(value)); }
async function daemon() {
  tools();
  if (existsSync(socketPath)) {
    try { await rpc('/status'); return; } catch { unlinkSync(socketPath); }
  }
  const route=cfg.config.sessionPath || '/' + randomBytes(24).toString('hex');
  const port=cfg.config.sessionPort || 0;
  if (!/^\/[a-f0-9]{48}$/.test(route) || !Number.isInteger(port) || port<0 || port>65535) throw new Error('Invalid session entry address');
  const formKey=randomBytes(32).toString('hex');
  let origin;
  let session;
  let updating=false;
  function page(res, message='', code=200) {
    const status=session.status();
    const expiry=status.expiresAt ? new Date(status.expiresAt).toLocaleString('en-GB',{timeZone:cfg.config.timezone || 'UTC'}) : 'provided by Graph when the token expires';
    res.writeHead(code, {'Content-Type':'text/html; charset=utf-8','Cache-Control':'no-store','Referrer-Policy':'no-referrer','X-Content-Type-Options':'nosniff','Content-Security-Policy':"default-src 'none'; style-src 'unsafe-inline'; form-action 'self'; frame-ancestors 'none'"});
    res.end(`<!doctype html><meta charset="utf-8"><title>Microsoft 365 connection</title><style>body{max-width:760px;margin:40px auto;padding:24px;font:16px system-ui;line-height:1.5}input{display:block;width:95%;padding:12px}button{padding:12px;margin-top:16px}.status{padding:16px;background:#eef5f1;border-radius:8px}.message{padding:12px;background:#f3f4f6}</style><h1>Microsoft 365 connection</h1><div class="status"><strong>${status.connected ? 'Connected' : 'Token needed'}</strong><br>Account: ${escape(cfg.config.account)}<br>${cfg.writeTools.size ? 'Read access and Microsoft To Do writes (requires Tasks.ReadWrite)' : 'Read-only access'}${status.connected ? '<br>Token expiry: '+escape(expiry) : ''}</div>${message ? '<p class="message">'+escape(message)+'</p>' : ''}<p>Paste a Graph Explorer access token to ${status.connected ? 'replace the current token' : 'connect'}. The token stays in memory and remains available for MCP requests until it expires, is replaced, or this service stops.</p><form method="post" action="${route}" autocomplete="off"><input type="hidden" name="formKey" value="${formKey}"><label>Access token<input type="password" name="token" required autocomplete="off" spellcheck="false" maxlength="200000"></label><button type="submit">${status.connected ? 'Replace token' : 'Connect'}</button></form><p>Use this same page for future renewals. Keep bearer tokens out of chat. A machine/service restart requires a new token.</p>`);
  }
  const entry=http.createServer(async(req,res)=>{
    try {
      if (req.headers.host!==new URL(origin).host || req.url!==route) { res.writeHead(404); res.end('Not found'); return; }
      if (req.method==='GET') return page(res);
      if (req.method!=='POST' || !req.headers['content-type']?.startsWith('application/x-www-form-urlencoded')) return page(res,'Use the token form.',405);
      const submission=new URLSearchParams(await body(req));
      if (submission.get('formKey')!==formKey) return page(res,'Reload this page and try again.',403);
      if (updating) return page(res,'A token is being checked. Reload shortly.',409);
      updating=true;
      try {
        let token=submission.get('token') || '';
        submission.delete('token');
        await session.activate(token);
        token='';
        console.log(JSON.stringify({event:'token_replaced',at:new Date().toISOString()}));
        return page(res,'Connected. The token remains available for further MCP requests.');
      } catch(error) { return page(res,error.message,400); }
      finally { updating=false; }
    } catch { if (!res.headersSent) page(res,'The request could not be processed. Reload and try again.',400); else res.end(); }
  });
  await new Promise((resolve,reject)=>{ entry.once('error',reject); entry.listen(port,'127.0.0.1',resolve); });
  origin=`http://127.0.0.1:${entry.address().port}`;
  session=new TokenSession({account:cfg.config.account,tools:cfg.config.tools,writeTools:cfg.writeTools,createWorker,renewalUrl:origin+route});
  const control=http.createServer(async(req,res)=>{
    try {
      if (req.method==='GET' && req.url==='/status') return sendJson(res,session.status());
      if (req.method==='GET' && req.url==='/tools') return sendJson(res,{tools:tools()});
      if (req.method==='POST' && req.url==='/call') {
        const input=JSON.parse(await body(req,2*1024*1024));
        if (input.name==='connection-status') return sendJson(res,textResult(session.status()));
        return sendJson(res,await session.call(input.name,input.arguments || {}));
      }
      if (req.method==='POST' && req.url==='/stop') { sendJson(res,{stopped:true}); setImmediate(shutdown); return; }
      return sendJson(res,{error:'Not found'},404);
    } catch { return sendJson(res,textResult({error:'SESSION_ERROR',message:'The session could not process the request. Check connection-status and verify any attempted change in To Do before retrying.'},true)); }
  });
  await new Promise((resolve,reject)=>{ control.once('error',reject); control.listen(socketPath,resolve); });
  chmodSync(socketPath,0o600);
  writeFileSync(descriptorPath,JSON.stringify({pid:process.pid,socketPath,renewalUrl:origin+route,startedAt:new Date().toISOString()},null,2)+'\n',{mode:0o600});
  console.log(JSON.stringify({event:'session_started',renewalUrl:origin+route}));
  let stopping=false;
  async function shutdown() {
    if (stopping) return;
    stopping=true;
    await session.close();
    entry.closeAllConnections();
    control.closeAllConnections();
    await Promise.all([new Promise(r=>entry.close(r)),new Promise(r=>control.close(r))]);
    try { unlinkSync(socketPath); } catch {}
    try { unlinkSync(descriptorPath); } catch {}
  }
  process.on('SIGTERM',()=>void shutdown());
  process.on('SIGINT',()=>void shutdown());
}
async function stdio() {
  await ensureSession();
  const server=new Server({name:'microsoft365-manual-token',version:'1.0.0'},{capabilities:{tools:{}},instructions: (cfg.writeTools.size ? 'Read access and selected Microsoft To Do writes for the configured work account through Softeria MCP. To Do writes require delegated Tasks.ReadWrite. Verify an uncertain write before retrying. ' : 'Read-only access to the configured Microsoft 365 work account through Softeria MCP. ') + 'Use connection-status to check readiness. For TOKEN_REQUIRED or TOKEN_EXPIRED, direct the user to the local renewal page to supply a fresh Graph Explorer token. Never ask for a token in chat.'});
  server.setRequestHandler(ListToolsRequestSchema,()=>({tools:tools()}));
  server.setRequestHandler(CallToolRequestSchema,request=>rpc('/call',{name:request.params.name,arguments:request.params.arguments || {}}));
  await server.connect(new StdioServerTransport());
}
const [mode='status',...args]=process.argv.slice(2);
if (mode==='daemon') await daemon();
else if (mode==='stdio') await stdio();
else if (mode==='status' || mode==='start') console.log(JSON.stringify(await ensureSession(),null,2));
else if (mode==='stop') { try { console.log(JSON.stringify(await rpc('/stop',{}))); } catch { console.log('{"stopped":true}'); } }
else if (mode==='call') { await ensureSession(); console.log(JSON.stringify(await rpc('/call',{name:args[0],arguments:JSON.parse(args[1] || '{}')}),null,2)); }
else if (mode==='tools') { await ensureSession(); console.log(JSON.stringify(await rpc('/tools'),null,2)); }
else throw new Error('Usage: session.mjs start|status|stdio|tools|call <tool> [json]|stop');
