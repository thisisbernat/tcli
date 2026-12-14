import { existsSync, mkdirSync, readFileSync, writeFileSync, chmodSync, rmSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

export interface CachedToken {
  token: string;
  expiresAt: number; // epoch ms
  scopes: string[];
}

export interface CachedAuthz {
  skypeToken: string;
  expiresAt: number; // epoch ms
  region: string;
  chatServiceUrl?: string;
  trouterHost?: string;
}

export interface AccountMetadata {
  homeAccountId?: string;
  homeTenantId?: string;
  userId?: string;
  displayName?: string;
  email?: string;
}

export interface TokenStoreData {
  version: 1;
  account: AccountMetadata;
  authz?: Record<string, CachedAuthz>; // keyed by tenant or "home"
  tokens: Record<string, CachedToken>; // keyed by scopeKey(scope, tenant)
}

export interface JwtClaims {
  exp?: number;
  oid?: string;
  tid?: string;
  upn?: string;
  preferred_username?: string;
  unique_name?: string;
  name?: string;
  scp?: string;
  aud?: string;
}

export function decodeJwtClaims(token: string): JwtClaims | null {
  const parts = token.split(".");
  if (parts.length < 2 || !parts[1]) return null;
  try {
    const b64 = parts[1].replace(/-/g, "+").replace(/_/g, "/");
    const padded = b64.padEnd(Math.ceil(b64.length / 4) * 4, "=");
    const json = Buffer.from(padded, "base64").toString("utf8");
    return JSON.parse(json) as JwtClaims;
  } catch {
    return null;
  }
}

export function resolveConfigDir(override?: string): string {
  if (override) return override;
  if (process.env.TCLI_CONFIG_DIR) return process.env.TCLI_CONFIG_DIR;
  const xdg = process.env.XDG_CONFIG_HOME;
  if (xdg) return join(xdg, "tcli");
  return join(homedir(), ".config", "tcli");
}

export class TokenStore {
  readonly configDir: string;
  readonly profileDir: string;
  readonly tokensPath: string;
  private data: TokenStoreData;

  constructor(configDir?: string, profileDirOverride?: string) {
    this.configDir = resolveConfigDir(configDir);
    this.profileDir = profileDirOverride || join(this.configDir, "browser-profile");
    this.tokensPath = join(this.configDir, "tokens.json");
    this.data = this.load();
  }

  private load(): TokenStoreData {
    if (!existsSync(this.tokensPath)) {
      return { version: 1, account: {}, tokens: {}, authz: {} };
    }
    try {
      const raw = readFileSync(this.tokensPath, "utf8");
      const parsed = JSON.parse(raw) as Partial<TokenStoreData>;
      return {
        version: 1,
        account: parsed.account ?? {},
        authz: parsed.authz ?? {},
        tokens: parsed.tokens ?? {},
      };
    } catch {
      return { version: 1, account: {}, tokens: {}, authz: {} };
    }
  }

  save(): void {
    mkdirSync(this.configDir, { recursive: true, mode: 0o700 });
    writeFileSync(this.tokensPath, JSON.stringify(this.data, null, 2), { mode: 0o600 });
    if (process.platform !== "win32") {
      try {
        chmodSync(this.configDir, 0o700);
        chmodSync(this.tokensPath, 0o600);
      } catch {
        // ignore
      }
    }
  }

  getAccount(): AccountMetadata {
    return this.data.account;
  }

  updateAccount(patch: Partial<AccountMetadata>): void {
    this.data.account = { ...this.data.account, ...patch };
  }

  getToken(key: string, marginMs = 120_000): CachedToken | null {
    const entry = this.data.tokens[key];
    if (!entry) return null;
    if (entry.expiresAt <= Date.now() + marginMs) return null;
    return entry;
  }

  setToken(key: string, entry: CachedToken): void {
    this.data.tokens[key] = entry;
  }

  deleteToken(key: string): void {
    delete this.data.tokens[key];
  }

  getAllTokens(): Record<string, CachedToken> {
    return { ...this.data.tokens };
  }

  getAuthz(tenant?: string, marginMs = 60_000): CachedAuthz | null {
    const key = (tenant ?? "home").toLowerCase();
    const entry = this.data.authz?.[key];
    if (!entry) return null;
    if (entry.expiresAt <= Date.now() + marginMs) return null;
    return entry;
  }

  setAuthz(entry: CachedAuthz, tenant?: string): void {
    const key = (tenant ?? "home").toLowerCase();
    this.data.authz = this.data.authz ?? {};
    this.data.authz[key] = entry;
  }

  clearTokens(): void {
    this.data = { version: 1, account: {}, tokens: {}, authz: {} };
    if (existsSync(this.tokensPath)) {
      rmSync(this.tokensPath, { force: true });
    }
  }

  purgeProfile(): void {
    if (existsSync(this.profileDir)) {
      rmSync(this.profileDir, { recursive: true, force: true });
    }
  }

  hasProfile(): boolean {
    return existsSync(this.profileDir);
  }
}
