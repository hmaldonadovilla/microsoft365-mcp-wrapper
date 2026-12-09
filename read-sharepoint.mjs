import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { join } from 'node:path';
import { root } from './settings.mjs';
import { resultValue } from './session-core.mjs';

const [input, ...options] = process.argv.slice(2);
if (!input || options.some(value => value !== '--full')) throw new Error('Usage: run.sh read-sharepoint <SharePoint list-item URL> [--full]');
const url = new URL(input);
const marker = url.pathname.toLowerCase().indexOf('/lists/');
const itemId = [...url.searchParams].find(([key]) => key.toLowerCase() === 'id')?.[1];
if (url.protocol !== 'https:' || !url.hostname.endsWith('.sharepoint.com') || marker < 0 || !/^\d+$/.test(itemId || '')) throw new Error('Supply an HTTPS SharePoint list display-form URL with a numeric ID parameter.');
const sitePath = url.pathname.slice(0, marker).replace(/^\//, '');
const listSegment = url.pathname.slice(marker + 7).split('/')[0];
const listPath = decodeURIComponent(url.pathname.slice(0, marker) + '/Lists/' + listSegment).toLowerCase();
const client = new Client({ name: 'sharepoint-list-reader', version: '1.0.0' }, { capabilities: {} });
const transport = new StdioClientTransport({ command: process.execPath, args: [join(root, 'session.mjs'), 'stdio'], stderr: 'pipe' });
try {
  await client.connect(transport);
  async function call(name, args) {
    const result = await client.callTool({ name, arguments: args });
    if (result.isError) throw new Error(name + ': ' + result.content.filter(c => c.type === 'text').map(c => c.text).join('\n'));
    return resultValue(result);
  }
  const site = await call('get-sharepoint-site-by-path', { siteId: url.hostname, path: sitePath });
  let target;
  let next;
  for (let page = 0; page < 10 && !target; page++) {
    const result = await call('list-sharepoint-site-lists', { siteId: site.id, top: 100, select: 'id,name,displayName,webUrl', ...(next ? { skiptoken: next } : {}) });
    target = result.value?.find(list => {
      const path = list.webUrl ? decodeURIComponent(new URL(list.webUrl).pathname).replace(/\/$/, '').toLowerCase() : '';
      return path === listPath || list.name?.toLowerCase() === decodeURIComponent(listSegment).toLowerCase();
    });
    next = result['@odata.nextLink'];
    if (!next) break;
  }
  if (!target) throw new Error('The list was not found among the accessible site lists.');
  const item = await call('get-sharepoint-site-list-item', { siteId: site.id, listId: target.id, listItemId: itemId, expand: 'fields' });
  const fields = item.fields || {};
  console.log(JSON.stringify({ sourceUrl: input, siteName: site.displayName, listName: target.displayName, itemId: item.id, title: fields.Title, fieldsRead: Boolean(item.fields), fieldCount: Object.keys(fields).length, ...(options.includes('--full') ? { fields } : {}) }, null, 2));
} finally { await client.close(); }
