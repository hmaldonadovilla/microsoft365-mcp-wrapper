import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { join } from 'node:path';
import { writeFileSync } from 'node:fs';
import { root, settings } from './settings.mjs';
import { resultValue } from './session-core.mjs';

const url = new URL(process.argv[2] || '');
if (url.protocol !== 'https:' || !url.hostname.endsWith('.sharepoint.com')) throw new Error('Supply a SharePoint site URL.');
const marker = url.pathname.toLowerCase().indexOf('/lists/');
const sitePath = (marker >= 0 ? url.pathname.slice(0, marker) : url.pathname).replace(/^\//, '').replace(/\/$/, '');
const client = new Client({ name: 'sharepoint-file-content-check', version: '1.0.0' }, { capabilities: {} });
const report = { checkedAt: new Date().toISOString(), fileContentReadable: false };
try {
  await client.connect(new StdioClientTransport({ command: process.execPath, args: [join(root, 'session.mjs'), 'stdio'], stderr: 'pipe' }));
  async function call(name, args = {}) {
    const result = await client.callTool({ name, arguments: args });
    if (result.isError) throw new Error(name + ': ' + result.content.filter(c => c.type === 'text').map(c => c.text).join('\n').slice(0, 500));
    return resultValue(result);
  }
  const site = await call('get-sharepoint-site-by-path', { siteId: url.hostname, path: sitePath });
  const libraries = await call('list-sharepoint-site-drives', { siteId: site.id, top: 3, select: 'id,name,driveType' });
  report.sharePointLibraryMetadataReadable = true;
  report.librariesReturned = libraries.value?.length || 0;
  const drive = libraries.value?.find(item => item.name?.toLowerCase() === 'documents') || libraries.value?.[0];
  if (!drive) throw new Error('No accessible document library was found.');
  const rootItem = await call('get-drive-root-item', { driveId: drive.id, select: 'id,name,folder' });
  const queue = [{ id: rootItem.id, depth: 0 }];
  let inspectedFolders = 0;
  let file;
  while (queue.length && inspectedFolders < 8 && !file) {
    const current = queue.shift();
    const children = await call('list-folder-files', { driveId: drive.id, driveItemId: current.id, top: 5, select: 'id,name,file,folder,size' });
    inspectedFolders++;
    file = children.value?.find(item => item.file && item.size > 0);
    if (!file && current.depth < 2) for (const folder of children.value?.filter(item => item.folder) || []) queue.push({ id: folder.id, depth: current.depth + 1 });
  }
  report.foldersInspected = inspectedFolders;
  if (file) {
    const link = await call('get-download-url', { target: `/drives/${drive.id}/items/${file.id}/content` });
    const downloadUrl = link.downloadUrl || link.download_url || link.url;
    if (!downloadUrl) throw new Error('The content URL was not returned.');
    const parsed = new URL(downloadUrl);
    if (parsed.protocol !== 'https:' || !parsed.hostname.endsWith('.sharepoint.com')) throw new Error('Unexpected download host; no content request was made.');
    const controller = new AbortController();
    try {
      const response = await fetch(downloadUrl, { headers: { Range: 'bytes=0-127' }, signal: controller.signal });
      if (!response.ok) throw new Error('Content returned HTTP ' + response.status);
      const reader = response.body.getReader();
      let bytes = 0;
      while (bytes < 128) {
        const chunk = await reader.read();
        if (chunk.done) break;
        bytes += Math.min(chunk.value.length, 128 - bytes);
      }
      await reader.cancel();
      report.fileContentReadable = bytes > 0;
      report.sampleBytesRead = bytes;
      report.fileContentType = response.headers.get('content-type');
    } finally { controller.abort(); }
  }
  report.sessionRemainsConnected = (await call('connection-status')).connected;
  const { localDir } = settings({ pin: false });
  writeFileSync(join(localDir, 'last-file-content-check.json'), JSON.stringify(report, null, 2) + '\n', { mode: 0o600 });
  console.log(JSON.stringify(report, null, 2));
} finally { await client.close(); }
