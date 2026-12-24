import type { Scope } from "./scopes";

export interface MsalTokenItem {
  resource: string;
  scope: string;
  token: string | null;
  expiresOn: number;
  scopes: string[];
  refreshError: string | null;
}

export interface MsalAcquireResult {
  activeHome: string | null;
  homeTenant: string | null;
  needsLogin: boolean;
  page: {
    url: string;
    visibility: string;
    plain: number;
    sealed: number;
    opened: number;
    refreshTokenCount: number;
  };
  results: MsalTokenItem[];
}

/**
 * Generates an async IIFE to evaluate inside the Teams web page via CDP `Runtime.evaluate`:
 * - Reads all MSAL entries from `localStorage`.
 * - Unseals AES-GCM + HKDF encrypted entries using the `msal.cache.encryption` cookie.
 * - Matches fresh `AccessToken` entries for each requested `(resource, scope)` or exchanges
 *   the account's `RefreshToken` at `https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token`.
 */
export function buildMsalAcquireExpression(params: {
  scopes: readonly Scope[];
  marginMs: number;
  forceRefresh: boolean;
  tenant?: string;
}): string {
  const payload = JSON.stringify({
    scopes: params.scopes.map((s) => ({ resource: s.resource, scope: s.name })),
    marginMs: params.marginMs,
    forceRefresh: params.forceRefresh,
    tenant: params.tenant ?? null,
  });

  return `(async ({ scopes, marginMs, forceRefresh, tenant }) => {
  const unsealEntries = async (sealed, memo) => {
    const opened = [];
    const cookie = document.cookie
      .split(';')
      .map((part) => part.trim())
      .find((part) => part.startsWith('msal.cache.encryption='));
    let sealing = null;
    try {
      sealing = cookie && JSON.parse(decodeURIComponent(cookie.slice(cookie.indexOf('=') + 1)));
    } catch {}
    if (!sealing || !sealing.key || !sealing.id || !sealed.length) return opened;
    const toBytes = (text) =>
      Uint8Array.from(
        atob(text.replace(/-/g, '+').replace(/_/g, '/').padEnd(Math.ceil(text.length / 4) * 4, '=')),
        (character) => character.charCodeAt(0),
      );
    const base = await crypto.subtle.importKey('raw', toBytes(sealing.key), 'HKDF', false, ['deriveKey']);
    for (const [key, entry] of sealed) {
      if (entry.id !== sealing.id) continue;
      if (!memo.has(entry.nonce)) {
        const contexts = [
          ...(String(key).match(/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/gi) || []),
          '',
        ];
        for (const context of new Set(contexts)) {
          try {
            const derived = await crypto.subtle.deriveKey(
              { name: 'HKDF', salt: toBytes(entry.nonce), hash: 'SHA-256', info: new TextEncoder().encode(context) },
              base,
              { name: 'AES-GCM', length: 256 },
              false,
              ['decrypt'],
            );
            const data = await crypto.subtle.decrypt(
              { name: 'AES-GCM', iv: new Uint8Array(12) },
              derived,
              toBytes(entry.data),
            );
            memo.set(entry.nonce, JSON.parse(new TextDecoder().decode(data)));
            break;
          } catch {}
        }
      }
      if (memo.has(entry.nonce)) opened.push([key, memo.get(entry.nonce)]);
    }
    return opened;
  };

  const fresh = (expires) => expires > Date.now() + marginMs;
  const normalize = (value) => value.toLowerCase().replace(/\\/\\/+(?=[^/]*$)/, '/');
  const covers = (value, name) => value === name || value === name + '.all';

  const teamsSignInReason = (activeAccount) => {
    const activeOid = activeAccount ? String(activeAccount).split('.')[0].toLowerCase() : null;
    for (let i = 0; i < localStorage.length; i++) {
      const key = localStorage.key(i) || '';
      const match = /^tmp\\.auth\\.v1\\.([^.]+)\\.UserAuthState\\.UserAuthState$/.exec(key);
      if (!match) continue;
      const keyId = match[1].toLowerCase();
      if (activeOid && keyId !== activeOid && keyId !== 'global') continue;
      const raw = localStorage.getItem(key) || '';
      try {
        const parsed = JSON.parse(raw);
        const item = parsed && typeof parsed === 'object' ? parsed.item || parsed : null;
        for (const field of ['state', 'reason']) {
          const val = item && typeof item[field] === 'string' ? item[field] : '';
          if (val === 'LoginError' || val === 'InteractionRequired') return val;
        }
      } catch {}
      if (raw.includes('"LoginError"')) return 'LoginError';
      if (raw.includes('"InteractionRequired"')) return 'InteractionRequired';
    }
    return null;
  };

  const entries = [];
  const sealed = [];
  let activeHome = null;
  let opened = 0;

  const take = (key, entry) => {
    if (key.endsWith('active-account-filters') && entry.homeAccountId) {
      activeHome = entry.homeAccountId;
    }
    if (typeof entry.secret === 'string') entries.push(entry);
  };

  for (let i = 0; i < localStorage.length; i++) {
    const key = localStorage.key(i);
    if (!key) continue;
    let entry;
    try {
      entry = JSON.parse(localStorage.getItem(key));
    } catch {
      continue;
    }
    if (!entry || typeof entry !== 'object') continue;
    if (entry.id && entry.nonce && entry.data) sealed.push([key, entry]);
    else take(key, entry);
  }

  const plain = entries.length;
  if (sealed.length) {
    const memo = (window.__teamsCliUnsealed = window.__teamsCliUnsealed || new Map());
    for (const [key, entry] of await unsealEntries(sealed, memo)) {
      take(key, entry);
      opened++;
    }
  }

  const ownAccount = (entry) => !activeHome || entry.homeAccountId === activeHome;
  const homeTenantOf = (entry) => (entry.homeAccountId || '').split('.')[1] || null;
  const inTenant = (entry) =>
    tenant ? entry.realm === tenant : !entry.realm || entry.realm === homeTenantOf(entry);

  const ownRefreshTokens = entries.filter(
    (entry) => entry.credentialType === 'RefreshToken' && ownAccount(entry),
  );
  const refreshTokens = ownRefreshTokens
    .filter((entry) => !entry.expiresOn || Number(entry.expiresOn) * 1000 > Date.now())
    .sort((a, b) => Number(b.lastUpdatedAt || 0) - Number(a.lastUpdatedAt || 0));

  const detectedHomeTenant =
    (activeHome && activeHome.split('.')[1]) ||
    (refreshTokens[0] && homeTenantOf(refreshTokens[0])) ||
    (entries[0] && homeTenantOf(entries[0])) ||
    null;

  const signInReason = teamsSignInReason(activeHome);

  const cache = (window.__teamsCliTokens = window.__teamsCliTokens || {});

  const acquireOne = async (resource, scope) => {
    const base = resource.replace(/\\/+$/, '');
    const wanted = (base + '/' + scope).toLowerCase();
    const short = scope.toLowerCase();
    const underResource = (name) => normalize(name).startsWith(base.toLowerCase() + '/');
    const grants = (grantedScopes) =>
      grantedScopes.some(
        (s) =>
          (scope === '.default' ? underResource(s) : covers(normalize(s), wanted)) ||
          (base === 'https://graph.microsoft.com' && covers(s.toLowerCase(), short)),
      );
    const cacheKey = [base, tenant || ''].join('|');

    let token = null;
    let expiresOn = 0;
    let grantedScopes = [];

    for (const entry of forceRefresh ? [] : entries) {
      if (entry.credentialType !== 'AccessToken' || (entry.tokenType && entry.tokenType !== 'Bearer')) {
        continue;
      }
      if (!ownAccount(entry) || !inTenant(entry)) continue;
      const expires = Number(entry.expiresOn) * 1000;
      const entryScopes = (entry.target || '').split(' ').filter(Boolean);
      if (!grants(entryScopes) || !fresh(expires) || expires <= expiresOn) continue;
      token = entry.secret;
      expiresOn = expires;
      grantedScopes = entryScopes;
    }

    const cached = cache[cacheKey];
    if (!token && !forceRefresh && cached && fresh(cached.expires)) {
      if (grants(cached.scopes)) {
        token = cached.token;
        expiresOn = cached.expires;
        grantedScopes = cached.scopes;
      } else {
        return { resource: base, scope, token: null, expiresOn: 0, scopes: cached.scopes, refreshError: 'the app is not granted ' + scope };
      }
    }

    let refreshError = null;
    if (!token && !refreshTokens.length && signInReason) {
      refreshError = 'interaction_required: Teams web asks to sign in again (' + signInReason + ')';
    }
    const refused = () => /invalid_grant|interaction_required/.test(refreshError || '');

    for (const refreshToken of token ? [] : refreshTokens) {
      const form = new URLSearchParams({
        client_id: refreshToken.clientId,
        grant_type: 'refresh_token',
        refresh_token: refreshToken.secret,
        scope: base + '/.default openid profile offline_access',
      });
      try {
        const response = await fetch(
          'https://login.microsoftonline.com/' +
            (tenant || homeTenantOf(refreshToken) || 'organizations') +
            '/oauth2/v2.0/token',
          { method: 'POST', body: form },
        );
        const answer = await response.json();
        if (!response.ok) {
          if (!refused()) {
            refreshError = [answer.error || 'HTTP ' + response.status, (answer.error_description || '').split(/\\r?\\n/)[0]]
              .filter(Boolean)
              .join(': ');
          }
          continue;
        }
        const respScopes = (answer.scope || '').split(' ').filter(Boolean);
        const exp = Date.now() + Number(answer.expires_in || 3600) * 1000;
        cache[cacheKey] = { token: answer.access_token, scopes: respScopes, expires: exp };
        if (grants(respScopes) || scope === '.default') {
          token = answer.access_token;
          expiresOn = exp;
          grantedScopes = respScopes;
          break;
        }
        if (!refused()) refreshError = 'the app is not granted ' + scope;
      } catch (error) {
        if (!refused()) refreshError = String(error);
      }
    }

    return { resource: base, scope, token, expiresOn, scopes: grantedScopes, refreshError };
  };

  const results = [];
  for (const item of scopes) {
    results.push(await acquireOne(item.resource, item.scope));
  }

  const needsLogin =
    Boolean(signInReason) ||
    results.some((r) => /invalid_grant|interaction_required/.test(r.refreshError || ''));

  return {
    activeHome,
    homeTenant: detectedHomeTenant,
    needsLogin,
    page: {
      url: location.href,
      visibility: document.visibilityState,
      plain,
      sealed: sealed.length,
      opened,
      refreshTokenCount: refreshTokens.length,
    },
    results,
  };
})(${payload})`;
}
