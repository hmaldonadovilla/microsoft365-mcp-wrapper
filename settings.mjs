import { readFileSync, mkdirSync, chmodSync } from 'node:fs';
import { dirname, resolve, join } from 'node:path';
import { fileURLToPath } from 'node:url';
export const root = dirname(fileURLToPath(import.meta.url));
export const server = join(root, 'node_modules/@softeria/ms-365-mcp-server/dist/index.js');
const todoWrites = new Set(['create-todo-task-list', 'create-todo-task', 'update-todo-task']);
const readUtilities = new Set(['download-bytes', 'get-download-url']);

export function validateCatalog(tools, { config, writeTools }) {
  const byName = new Map(tools.map(tool => [tool.name, tool]));
  return config.tools.map(name => {
    const tool = byName.get(name);
    if (!tool) throw new Error(`The configured MCP tool ${name} is missing. Run run.sh check to rebuild the catalog.`);
    if (tool.annotations?.readOnlyHint !== !writeTools.has(name) || (!writeTools.has(name) && tool.annotations?.destructiveHint === true)) throw new Error(`Unexpected read/write annotation for ${name}.`);
    return tool;
  });
}

export function settings({ pin = true, tokenMode = false, token = null } = {}) {
  const configPath = resolve(process.env.MS365_CONFIG_FILE || join(root, '.local/config.json'));
  const config = JSON.parse(readFileSync(configPath, 'utf8'));
  if (!config.account || !config.account.includes('@')) throw new Error('Set account in the local configuration.');
  const allowedScopes = ['User.Read', 'Mail.Read', 'Calendars.Read', 'Sites.Read.All', 'Files.Read.All', 'Tasks.Read', 'Tasks.ReadWrite'];
  if (!Array.isArray(config.scopes) || config.scopes.some(s => !allowedScopes.includes(s))) throw new Error('Configure only the supported delegated read scopes and To Do task scopes.');
  if (!Array.isArray(config.tools) || !config.tools.length || new Set(config.tools).size !== config.tools.length || config.tools.some(s => !/^[a-z0-9-]+$/.test(s))) throw new Error('Configure an explicit list of unique tools.');
  const writeTools = new Set(config.tools.filter(name => todoWrites.has(name)));
  if (writeTools.size) {
    if (!config.scopes.includes('Tasks.ReadWrite')) throw new Error('To Do write tools require delegated Tasks.ReadWrite.');
    const endpoints = JSON.parse(readFileSync(join(dirname(server), 'endpoints.json'), 'utf8'));
    const readEndpoints = new Set(endpoints.filter(endpoint => endpoint.method === 'get' || endpoint.readOnly === true).map(endpoint => endpoint.toolName));
    if (config.tools.some(name => !writeTools.has(name) && !readUtilities.has(name) && !readEndpoints.has(name))) {
      throw new Error('This integration only allows writes that create To Do lists or create and update To Do tasks.');
    }
  }
  const authentication = config.authentication || 'device-code';
  if (!['device-code', 'browser'].includes(authentication)) throw new Error('authentication must be device-code or browser.');
  const localDir = dirname(configPath);
  mkdirSync(localDir, { recursive: true, mode: 0o700 });
  chmodSync(localDir, 0o700);
  const suppliedToken = tokenMode ? (token ?? process.env.MS365_MCP_OAUTH_TOKEN)?.trim() : null;
  if (tokenMode && !suppliedToken) throw new Error('Temporary token input is required.');
  const env = { ...process.env,
    MS365_MCP_TOKEN_CACHE_PATH: join(localDir, '.token-cache.json'),
    MS365_MCP_SELECTED_ACCOUNT_PATH: join(localDir, '.selected-account.json'),
    MS365_MCP_LOG_DIR: join(localDir, 'logs'),
    MS365_MCP_USE_KEYTAR: '0',
  };
  // Normal startup uses the isolated login; token tests opt in explicitly.
  for (const name of ['MS365_MCP_OAUTH_TOKEN','MS365_MCP_CLIENT_SECRET','MS365_MCP_CLIENT_CERTIFICATE_PATH','MS365_MCP_FEDERATED_TOKEN_FILE','MS365_MCP_MANAGED_IDENTITY','MS365_MCP_AUTH_CACHE_COMMAND','MS365_MCP_EXPECTED_USERNAME','MS365_MCP_EXPECTED_HOME_ACCOUNT_ID','MS365_MCP_CLIENT_ID','MS365_MCP_TENANT_ID','ENABLED_TOOLS_FILE','ENABLED_TOOLS','MS365_MCP_EXTRA_SCOPES']) delete env[name];
  if (tokenMode) env.MS365_MCP_OAUTH_TOKEN = suppliedToken;
  if (config.clientId) env.MS365_MCP_CLIENT_ID = config.clientId;
  if (config.tenantId) env.MS365_MCP_TENANT_ID = config.tenantId;
  const args = [server, '--org-mode', '--enabled-tools', `^(?:${config.tools.join('|')})$`, '--allowed-scopes', config.scopes.join(' ')];
  if (!writeTools.size) args.push('--read-only');
  if (authentication === 'browser' && !tokenMode) args.push('--auth-browser');
  if (pin && !tokenMode) args.push('--expected-username', config.account);
  return { config, args, env, localDir, writeTools };
}
