import { randomBytes, randomUUID } from "node:crypto";
import {
  chmodSync,
  closeSync,
  existsSync,
  lstatSync,
  mkdirSync,
  openSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from "node:fs";
import { homedir } from "node:os";
import { dirname, join, resolve } from "node:path";

export const PROFILE_MARKER_FILENAME = ".teams-cli-managed-profile";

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
  if (process.env.TEAMS_CLI_CONFIG_DIR) return process.env.TEAMS_CLI_CONFIG_DIR;
  const xdg = process.env.XDG_CONFIG_HOME;
  if (xdg) return join(xdg, "teams-cli");
  return join(homedir(), ".config", "teams-cli");
}

export interface FileLockOptions {
  timeoutMs?: number;
  staleMs?: number;
  pollMs?: number;
}

function isPidAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code;
    // EPERM means the process exists but belongs to another user.
    return code === "EPERM";
  }
}

function isStaleLock(lockPath: string, staleMs: number): boolean {
  try {
    const raw = readFileSync(lockPath, "utf8");
    const parsed = JSON.parse(raw) as { pid?: number; createdAt?: number };
    if (typeof parsed.pid === "number" && !isPidAlive(parsed.pid)) {
      return true;
    }
    if (typeof parsed.createdAt === "number" && Date.now() - parsed.createdAt > staleMs) {
      return true;
    }
    return false;
  } catch {
    try {
      const st = statSync(lockPath);
      return Date.now() - st.mtimeMs > staleMs;
    } catch {
      return false;
    }
  }
}

/**
 * Acquires an exclusive cross-process file lock using O_CREAT|O_EXCL (`wx`),
 * recovers stale locks from dead processes, and runs `fn` while holding the lock.
 */
export async function withFileLock<T>(
  lockPath: string,
  fn: () => Promise<T>,
  opts: FileLockOptions = {},
): Promise<T> {
  const timeoutMs = opts.timeoutMs ?? 60_000;
  const staleMs = opts.staleMs ?? 90_000;
  const pollMs = opts.pollMs ?? 100;
  const owner = randomUUID();
  const payload = JSON.stringify({ pid: process.pid, owner, createdAt: Date.now() });

  mkdirSync(dirname(lockPath), { recursive: true, mode: 0o700 });
  const deadline = Date.now() + timeoutMs;

  let acquired = false;
  while (Date.now() <= deadline) {
    try {
      const fd = openSync(lockPath, "wx", 0o600);
      try {
        writeFileSync(fd, payload, "utf8");
      } finally {
        closeSync(fd);
      }
      acquired = true;
      break;
    } catch (err) {
      const code = (err as NodeJS.ErrnoException).code;
      if (code !== "EEXIST") throw err;
      if (isStaleLock(lockPath, staleMs)) {
        let removed = false;
        try {
          unlinkSync(lockPath);
          removed = true;
        } catch {
          // another contender may have removed or replaced it
        }
        if (removed) {
          await Bun.sleep(Math.min(pollMs, 10));
          continue;
        }
      }
      await Bun.sleep(pollMs + Math.floor(Math.random() * 50));
    }
  }

  if (!acquired) {
    throw new Error(`Timed out waiting for lock ${lockPath}`);
  }

  try {
    return await fn();
  } finally {
    try {
      const current = readFileSync(lockPath, "utf8");
      const parsed = JSON.parse(current) as { owner?: string };
      if (parsed.owner === owner) {
        unlinkSync(lockPath);
      }
    } catch {
      // already removed or replaced
    }
  }
}

export function prepareProfileDir(profileDir: string, treatAsManaged = false): boolean {
  const markerPath = join(profileDir, PROFILE_MARKER_FILENAME);
  let shouldManage = treatAsManaged;

  if (!existsSync(profileDir)) {
    mkdirSync(profileDir, { recursive: true, mode: 0o700 });
    shouldManage = true;
  } else if (!shouldManage) {
    if (existsSync(markerPath)) {
      shouldManage = true;
    } else {
      try {
        shouldManage = readdirSync(profileDir).length === 0;
      } catch {
        shouldManage = false;
      }
    }
  }

  if (shouldManage) {
    if (process.platform !== "win32") {
      try {
        chmodSync(profileDir, 0o700);
      } catch {
        // ignore
      }
    }
    if (!existsSync(markerPath)) {
      try {
        writeFileSync(markerPath, "teams-cli-managed-browser-profile\n", { mode: 0o600 });
      } catch {
        // ignore
      }
    }
  }

  return shouldManage;
}

export class TokenStore {
  readonly configDir: string;
  readonly profileDir: string;
  readonly isDefaultProfile: boolean;
  readonly tokensPath: string;
  readonly refreshLockPath: string;
  private data: TokenStoreData;
  private dirtyAccount: Partial<AccountMetadata> = {};
  private dirtyTokens = new Set<string>();
  private deletedTokens = new Set<string>();
  private dirtyAuthz = new Set<string>();

  constructor(configDir?: string, profileDirOverride?: string) {
    this.configDir = resolveConfigDir(configDir);
    const defaultProfileDir = join(this.configDir, "browser-profile");
    this.profileDir = profileDirOverride || defaultProfileDir;
    this.isDefaultProfile = resolve(this.profileDir) === resolve(defaultProfileDir);
    this.tokensPath = join(this.configDir, "tokens.json");
    this.refreshLockPath = join(this.configDir, "refresh.lock");
    this.data = this.load();
  }

  reload(): void {
    this.data = this.load();
    this.dirtyAccount = {};
    this.dirtyTokens.clear();
    this.deletedTokens.clear();
    this.dirtyAuthz.clear();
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

    // Merge local mutations onto the latest on-disk state so concurrent writers
    // touching different keys do not clobber each other.
    const onDisk = this.load();
    const mergedAccount: AccountMetadata = { ...onDisk.account, ...this.dirtyAccount };
    const mergedTokens: Record<string, CachedToken> = { ...onDisk.tokens };
    for (const key of this.deletedTokens) {
      delete mergedTokens[key];
    }
    for (const key of this.dirtyTokens) {
      const val = this.data.tokens[key];
      if (val) mergedTokens[key] = val;
    }
    const mergedAuthz: Record<string, CachedAuthz> = { ...(onDisk.authz ?? {}) };
    for (const key of this.dirtyAuthz) {
      const val = this.data.authz?.[key];
      if (val) mergedAuthz[key] = val;
    }

    this.data = {
      version: 1,
      account: mergedAccount,
      authz: mergedAuthz,
      tokens: mergedTokens,
    };
    this.dirtyAccount = {};
    this.dirtyTokens.clear();
    this.deletedTokens.clear();
    this.dirtyAuthz.clear();

    const tmpPath = `${this.tokensPath}.tmp.${process.pid}.${randomBytes(6).toString("hex")}`;
    try {
      writeFileSync(tmpPath, JSON.stringify(this.data, null, 2), { mode: 0o600 });
      if (process.platform !== "win32") {
        try {
          chmodSync(this.configDir, 0o700);
          chmodSync(tmpPath, 0o600);
        } catch {
          // ignore
        }
      }
      renameSync(tmpPath, this.tokensPath);
    } catch (err) {
      try {
        if (existsSync(tmpPath)) unlinkSync(tmpPath);
      } catch {
        // ignore
      }
      throw err;
    }
  }

  getAccount(): AccountMetadata {
    return this.data.account;
  }

  updateAccount(patch: Partial<AccountMetadata>): void {
    this.data.account = { ...this.data.account, ...patch };
    this.dirtyAccount = { ...this.dirtyAccount, ...patch };
  }

  getToken(key: string, marginMs = 120_000): CachedToken | null {
    const entry = this.data.tokens[key];
    if (!entry) return null;
    if (entry.expiresAt <= Date.now() + marginMs) return null;
    return entry;
  }

  setToken(key: string, entry: CachedToken): void {
    this.data.tokens[key] = entry;
    this.dirtyTokens.add(key);
    this.deletedTokens.delete(key);
  }

  deleteToken(key: string): void {
    delete this.data.tokens[key];
    this.dirtyTokens.delete(key);
    this.deletedTokens.add(key);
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
    this.dirtyAuthz.add(key);
  }

  clearTokens(): void {
    this.data = { version: 1, account: {}, tokens: {}, authz: {} };
    this.dirtyAccount = {};
    this.dirtyTokens.clear();
    this.deletedTokens.clear();
    this.dirtyAuthz.clear();
    if (existsSync(this.tokensPath)) {
      rmSync(this.tokensPath, { force: true });
    }
  }

  isManagedProfile(): boolean {
    if (!existsSync(this.profileDir)) return false;
    try {
      const st = lstatSync(this.profileDir);
      if (st.isSymbolicLink() || !st.isDirectory()) return false;
    } catch {
      return false;
    }
    if (existsSync(join(this.profileDir, PROFILE_MARKER_FILENAME))) {
      return true;
    }
    return this.isDefaultProfile;
  }

  purgeProfile(): void {
    if (!existsSync(this.profileDir)) {
      return;
    }
    if (!this.isManagedProfile()) {
      throw new Error(
        `Refusing to delete browser profile directory "${this.profileDir}" because it was not created by teams-cli. ` +
          "Pass --keep-profile to only clear cached tokens, or remove the directory manually.",
      );
    }
    rmSync(this.profileDir, { recursive: true, force: true });
  }

  hasProfile(): boolean {
    return existsSync(this.profileDir);
  }
}
