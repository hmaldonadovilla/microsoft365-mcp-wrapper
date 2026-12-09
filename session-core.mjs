export function textResult(value, isError = false) {
  return { content: [{ type: 'text', text: JSON.stringify(value) }], ...(isError ? { isError: true } : {}) };
}
export function resultValue(result) {
  if (result.structuredContent) return result.structuredContent;
  return JSON.parse(result.content.find(c => c.type === 'text')?.text || '{}');
}
export function expiryHint(token) {
  try {
    const payload = JSON.parse(Buffer.from(token.split('.')[1], 'base64url').toString());
    return Number.isFinite(payload.exp) ? payload.exp * 1000 : null;
  } catch { return null; }
}
function tokenFailure(result) {
  return result?.isError && /InvalidAuthenticationToken|token[^\n]{0,100}expired|expired[^\n]{0,50}token|\b401\b|unauthori[sz]ed/i.test(JSON.stringify(result));
}
export class TokenSession {
  constructor({ account, tools, writeTools = [], createWorker, renewalUrl, getExpiry = expiryHint, now = Date.now }) {
    Object.assign(this, { account, tools: new Set(tools), writeTools: new Set(writeTools), createWorker, renewalUrl, getExpiry, now });
    this.active = null;
    this.revision = 0;
    this.reason = 'token_required';
    this.timer = null;
  }
  status() {
    if (this.active?.expiresAt && this.active.expiresAt <= this.now()) void this.invalidate(this.active, 'token_expired');
    return { connected: Boolean(this.active), expectedAccount: this.account, authenticatedAccount: this.active?.account || null, authentication: 'manually-supplied-bearer', readOnly: this.writeTools.size === 0, expiresAt: this.active?.expiresAt ? new Date(this.active.expiresAt).toISOString() : null, reason: this.active ? null : this.reason, renewalUrl: this.renewalUrl, tokenStoredOnDisk: false };
  }
  async invalidate(worker, reason) {
    if (this.active !== worker) return;
    this.active = null;
    this.reason = reason;
    clearTimeout(this.timer);
    await worker.close().catch(() => {});
  }
  async activate(raw) {
    let token = raw.trim().replace(/^Bearer\s+/i, '');
    if (token.length < 32) throw new Error('A complete access token is required.');
    const revision = ++this.revision;
    let worker;
    try {
      worker = await this.createWorker(token);
      const profileResult = await worker.call('get-current-user', { select: 'id,mail,userPrincipalName' });
      if (profileResult.isError) throw new Error('Graph rejected this token while checking the signed-in account. Copy a fresh token with User.Read permission.');
      const profile = resultValue(profileResult);
      const account = profile.userPrincipalName || profile.mail;
      if (account?.toLowerCase() !== this.account.toLowerCase()) throw new Error('This token belongs to a different account. The current connection was not changed.');
      const expiresAt = this.getExpiry(token);
      if (expiresAt && expiresAt <= this.now()) throw new Error('This token has expired. Copy a fresh token from Graph Explorer.');
      if (revision !== this.revision) throw new Error('A newer token submission replaced this request.');
      const previous = this.active;
      Object.assign(worker, { account, expiresAt });
      this.active = worker;
      this.reason = null;
      clearTimeout(this.timer);
      if (expiresAt) {
        this.timer = setTimeout(() => void this.invalidate(worker, 'token_expired'), Math.min(2147483647, expiresAt - this.now()));
        this.timer.unref?.();
      }
      if (previous) await previous.close().catch(() => {});
      return this.status();
    } catch (error) {
      if (worker && worker !== this.active) await worker.close().catch(() => {});
      throw new Error(String(error.message || error).replaceAll(token, '[redacted]').slice(0, 500));
    } finally { token = ''; }
  }
  async call(name, args = {}) {
    if (!this.tools.has(name)) return textResult({ error: 'TOOL_NOT_ALLOWED', message: 'Only the configured Microsoft 365 tools are available.' }, true);
    const status = this.status();
    const worker = this.active;
    if (!worker) return textResult({ error: status.reason === 'token_expired' ? 'TOKEN_EXPIRED' : 'TOKEN_REQUIRED', message: 'Ask the user to supply a fresh Graph Explorer token through the local renewal page. Do not ask for the token in chat.', renewalUrl: this.renewalUrl }, true);
    try {
      const result = await worker.call(name, args);
      if (tokenFailure(result)) {
        if (this.active && this.active !== worker) {
          if (!this.writeTools.has(name)) return this.call(name, args);
          return textResult({ error: 'TOKEN_REPLACED', message: 'Graph rejected the previous token. A replacement is connected. Check the task or list before retrying the write.' }, true);
        }
        await this.invalidate(worker, 'token_expired');
        return textResult({ error: 'TOKEN_EXPIRED', message: 'Graph rejected the access token. Ask the user to replace it through the renewal page.', renewalUrl: this.renewalUrl }, true);
      }
      return result;
    } catch {
      return textResult({ error: 'UPSTREAM_UNAVAILABLE', message: 'The Softeria worker did not return a result. Check connection-status and verify any attempted change in To Do before retrying.' }, true);
    }
  }
  async close() {
    ++this.revision;
    if (this.active) await this.invalidate(this.active, 'token_required');
    clearTimeout(this.timer);
  }
}
