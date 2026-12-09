import http from 'node:http';
import { randomBytes } from 'node:crypto';
import { spawn } from 'node:child_process';
import { join } from 'node:path';
import { root } from './settings.mjs';
const route = process.env.MS365_TOKEN_ENTRY_PATH || '/' + randomBytes(24).toString('hex');
const port = Number(process.env.MS365_TOKEN_ENTRY_PORT || 0);
if (!/^\/[a-f0-9]{48}$/.test(route) || !Number.isInteger(port) || port < 0 || port > 65535) throw new Error('Invalid local entry endpoint.');
const formKey = randomBytes(32).toString('hex');
let origin;
let used = false;
let child;
const escape = text => String(text).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
function respond(res, status, html) {
  res.writeHead(status, {'Content-Type':'text/html; charset=utf-8','Cache-Control':'no-store','Referrer-Policy':'no-referrer','X-Content-Type-Options':'nosniff','Content-Security-Policy':"default-src 'none'; style-src 'unsafe-inline'; form-action 'self'; frame-ancestors 'none'"});
  res.end('<!doctype html><meta charset="utf-8"><title>Microsoft 365 read check</title><style>body{max-width:760px;margin:50px auto;padding:24px;font:16px system-ui}input{width:95%;padding:12px}button{padding:12px;margin-top:16px}pre{white-space:pre-wrap;overflow-wrap:anywhere}</style>'+html);
}
const listener = http.createServer(async (req,res) => {
  if (req.headers.host !== new URL(origin).host || req.url !== route) return respond(res,404,'Not found');
  if (req.method === 'GET' && !used) return respond(res,200,`<h1>Temporary Microsoft 365 read check</h1><p>Paste the access token copied from Graph Explorer. It stays in process memory and is passed to Softeria for one read-only check of your profile, an email body and your calendar.</p><p>This uses the token's existing permissions. It does not create a Softeria login or a refresh token.</p><form method="post" action="${route}" autocomplete="off"><input type="hidden" name="formKey" value="${formKey}"><label>Graph Explorer access token<input type="password" name="token" required autocomplete="off" spellcheck="false" maxlength="200000"></label><button type="submit">Run read-only checks</button></form>`);
  if (req.method !== 'POST' || used || !req.headers['content-type']?.startsWith('application/x-www-form-urlencoded')) return respond(res,403,'Request not accepted');
  let body = '';
  for await (const chunk of req) {
    body += chunk.toString();
    if (body.length > 262144) { req.destroy(); return; }
  }
  const submission = new URLSearchParams(body);
  if (submission.get('formKey') !== formKey) return respond(res,403,'This form has expired. Reload this page and try again.');
  let token = submission.get('token')?.trim().replace(/^Bearer\s+/i,'');
  body = '';
  if (!token || token.length < 32) return respond(res,400,'A complete access token is required. Reload the page and try again.');
  used = true;
  let output = '';
  let errors = '';
  const redact = value => value.replaceAll(token, '[redacted]').replace(/eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+/g,'[redacted token]');
  const env = { ...process.env, MS365_MCP_OAUTH_TOKEN: token };
  child = spawn(process.execPath, [join(root,'check.mjs'),'--live','--with-token'], {cwd:root,env,stdio:['ignore','pipe','pipe']});
  delete env.MS365_MCP_OAUTH_TOKEN;
  child.stdout.on('data', chunk => { output += chunk.toString(); });
  child.stderr.on('data', chunk => { errors += chunk.toString(); });
  const watchdog = setTimeout(() => child.kill('SIGTERM'),180000);
  const code = await new Promise(resolve => { child.on('error', () => resolve(1)); child.on('close', code => resolve(code ?? 1)); });
  clearTimeout(watchdog);
  const safeOutput = redact(output);
  const safeErrors = redact(errors).slice(-3000);
  token = '';
  output = '';
  errors = '';
  console.log(safeOutput);
  if (safeErrors) console.error(safeErrors);
  console.log(JSON.stringify({testComplete:true,exitCode:code}));
  respond(res,200,`<h1>${code === 0 ? 'Read checks completed' : 'Check results'}</h1><p>The temporary token has been released from the entry process. You can return to the chat.</p><pre>${escape(safeOutput || safeErrors)}</pre>`);
  listener.close();
  process.exitCode = code;
});
listener.listen(port,'127.0.0.1',() => {
  origin = `http://127.0.0.1:${listener.address().port}`;
  console.log(`LOCAL_TOKEN_ENTRY=${origin}${route}`);
});
const idleTimeout = setTimeout(() => { console.log('Local token entry timed out.'); listener.close(); },60*60*1000);
listener.on('close',() => clearTimeout(idleTimeout));
process.on('SIGTERM',() => { child?.kill('SIGTERM'); listener.close(); });
