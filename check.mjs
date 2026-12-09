import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { settings, root, validateCatalog } from './settings.mjs';
const live = process.argv.includes('--live');
const tokenMode = process.argv.includes('--with-token');
const sessionMode = process.argv.includes('--session');
const cfg = settings({ pin: live && !sessionMode, tokenMode });
const permissions = spawnSync(process.execPath, [...cfg.args, '--list-permissions'], { env: cfg.env, encoding: 'utf8', timeout: 30000 });
if (permissions.status !== 0) throw new Error(permissions.stderr || permissions.stdout);
const scopeReport = JSON.parse(permissions.stdout);
assert.equal(scopeReport.readOnly, cfg.writeTools.size === 0);
const covers = (allowed, requested) => allowed === requested || (allowed === 'Files.Read.All' && requested === 'Files.Read') || (allowed === 'Tasks.ReadWrite' && requested === 'Tasks.Read');
assert(scopeReport.effectivePermissions.every(requested => cfg.config.scopes.some(allowed => covers(allowed, requested))), 'A tool requests a scope outside the delegated scope allowlist.');
assert(cfg.config.scopes.every(allowed => scopeReport.effectivePermissions.some(requested => covers(allowed, requested))), 'A configured scope is unused.');
const transport = new StdioClientTransport({ command: process.execPath, args: sessionMode ? [join(root, 'session.mjs'), 'stdio'] : cfg.args, env: cfg.env, stderr: 'pipe' });
const client = new Client({ name: 'microsoft365-connection-check', version: '1.0.0' }, { capabilities: {} });
try {
  await client.connect(transport);
  const { tools } = await client.listTools();
  const exposed = validateCatalog(tools, cfg);
  writeFileSync(join(cfg.localDir, 'catalog.json'), JSON.stringify(exposed, null, 2) + '\n', { mode: 0o600 });
  console.log(JSON.stringify({ scopes: scopeReport.effectivePermissions, readOnly: scopeReport.readOnly, graphTools: exposed.map(t => t.name) }, null, 2));
  if (live) {
    async function call(name, args) {
      const result = await client.callTool({ name, arguments: args });
      if (result.isError) throw new Error(`${name}: ${result.content.filter(c=>c.type==='text').map(c=>c.text).join('\n')}`);
      if (result.structuredContent) return result.structuredContent;
      const value = result.content.find(c => c.type === 'text')?.text;
      return JSON.parse(value);
    }
    const user = await call('get-current-user', { select: 'id,displayName,mail,userPrincipalName' });
    const identity = user.userPrincipalName || user.mail;
    assert.equal(identity?.toLowerCase(), cfg.config.account.toLowerCase(), 'Unexpected signed-in account.');
    const report = { account: identity, authentication: sessionMode ? 'manual-token-session' : tokenMode ? 'temporary-bearer' : 'delegated-login', checks: {}, checkedAt: new Date().toISOString() };
    async function record(name, action) {
      try { report.checks[name] = { ok: true, ...await action() }; }
      catch (error) {
        let detail = String(error.message || error);
        const token = process.env.MS365_MCP_OAUTH_TOKEN;
        if (token) detail = detail.replaceAll(token, '[redacted]');
        report.checks[name] = { ok: false, error: detail.slice(0, 700) };
      }
    }
    await record('mail', async () => {
      const messages = await call('list-mail-messages', { top: 1, select: 'id,receivedDateTime', orderby: 'receivedDateTime desc' });
      const mail = messages.value?.[0];
      if (!mail) return { querySucceeded: true, messagesReturned: 0 };
      const message = await call('get-mail-message', { messageId: mail.id, select: 'id,body' });
      return { messagesReturned: 1, bodyReadSucceeded: Boolean(message.id), bodyCharacters: message.body?.content?.length ?? 0 };
    });
    await record('calendar', async () => {
      const start = new Date();
      const end = new Date(start.getTime() + 7*86400000);
      const events = await call('get-calendar-view', { startDateTime: start.toISOString(), endDateTime: end.toISOString(), top: 1, select: 'id,start,end' });
      if (!events.value?.length) return { querySucceeded: true, eventsReturned: 0 };
      const event = await call('get-calendar-event', { eventId: events.value[0].id, select: 'id,body,start,end' });
      return { querySucceeded: true, eventsReturned: 1, eventReadSucceeded: Boolean(event.id) };
    });
    if (cfg.config.tools.includes('list-todo-task-lists')) {
      await record('todo', async () => {
        const lists = await call('list-todo-task-lists', { top: 10, select: 'id,isOwner,wellknownListName' });
        const list = lists.value?.find(item => item.wellknownListName === 'defaultList') ?? lists.value?.find(item => item.isOwner);
        if (!list || !cfg.config.tools.includes('list-todo-tasks')) return { listsReturned: lists.value?.length ?? 0 };
        const tasks = await call('list-todo-tasks', { todoTaskListId: list.id, top: 1, select: 'id' });
        return { listsReturned: lists.value.length, tasksReturned: tasks.value?.length ?? 0 };
      });
    }
    writeFileSync(join(cfg.localDir, 'last-live-check.json'), JSON.stringify(report, null, 2) + '\n', { mode: 0o600 });
    console.log(JSON.stringify(report, null, 2));
    if (Object.values(report.checks).some(result => !result.ok)) process.exitCode = 1;
  }
} finally {
  await client.close();
}
