export const GRAPH = "https://graph.microsoft.com";
export const IC3 = "https://ic3.teams.office.com";
export const CSA = "https://chatsvcagg.teams.microsoft.com";
export const SPACES = "https://api.spaces.skype.com";
export const SUBSTRATE = "https://substrate.office.com";
export const PRESENCE = "https://presence.teams.microsoft.com";

export interface Scope {
  resource: string;
  name: string;
}

export function scope(resource: string, name: string): Scope {
  return { resource: resource.replace(/\/+$/, ""), name };
}

export const SCOPES = {
  graphMe: scope(GRAPH, "User.ReadBasic.All"),
  graphTeams: scope(GRAPH, "Team.ReadBasic.All"),
  graphChannels: scope(GRAPH, "Channel.ReadBasic.All"),
  graphCalendars: scope(GRAPH, "Calendars.ReadWrite"),
  graphDefault: scope(GRAPH, ".default"),
  ic3: scope(IC3, "Teams.AccessAsUser.All"),
  csa: scope(CSA, "user_impersonation"),
  spacesAuthz: scope(SPACES, "authorization.readwrite"),
  spacesUser: scope(SPACES, "user_impersonation"),
  substrateSearch: scope(SUBSTRATE, "SubstrateSearch-Internal.ReadWrite"),
  presence: scope(PRESENCE, ".default"),
} as const;

export const CORE_PREFETCH_SCOPES: readonly Scope[] = [
  SCOPES.graphDefault,
  SCOPES.ic3,
  SCOPES.csa,
  SCOPES.spacesAuthz,
  SCOPES.substrateSearch,
];

export function scopeKey(s: Scope, tenant?: string): string {
  return `${s.resource.toLowerCase()}|${s.name.toLowerCase()}|${(tenant ?? "").toLowerCase()}`;
}

export function resolveScopeAlias(input: string): Scope {
  const lower = input.trim().toLowerCase();
  switch (lower) {
    case "graph":
      return SCOPES.graphDefault;
    case "ic3":
    case "chat":
    case "chatsvc":
      return SCOPES.ic3;
    case "csa":
      return SCOPES.csa;
    case "spaces":
    case "authz":
      return SCOPES.spacesAuthz;
    case "calendar":
      return SCOPES.spacesUser;
    case "substrate":
    case "search":
      return SCOPES.substrateSearch;
    case "presence":
      return SCOPES.presence;
    default: {
      if (input.startsWith("https://")) {
        const parsed = new URL(input);
        const pathScope = parsed.pathname.replace(/^\/+/, "");
        return scope(parsed.origin, pathScope || ".default");
      }
      throw new Error(
        `Unknown token resource "${input}". Use one of: graph, ic3, csa, spaces, calendar, substrate, presence, or an https:// resource URL.`,
      );
    }
  }
}

const TRUSTED_EXACT_HOSTS = new Set([
  "graph.microsoft.com",
  "teams.cloud.microsoft",
  "teams.microsoft.com",
  "substrate.office.com",
  "login.microsoftonline.com",
  "api.spaces.skype.com",
  "chatsvcagg.teams.microsoft.com",
  "ic3.teams.office.com",
  "presence.teams.microsoft.com",
]);

const TRUSTED_SUFFIXES = [
  ".teams.microsoft.com",
  ".teams.office.com",
  ".teams.cloud.microsoft",
  ".sharepoint.com",
  ".sharepoint-df.com",
  ".asyncgw.teams.microsoft.com",
  ".msg.teams.microsoft.com",
  ".trouter.teams.microsoft.com",
];

/**
 * Only send Microsoft Bearer/Skype credentials to trusted Microsoft origins.
 */
export function mayCarryCredentials(rawUrl: string): boolean {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl);
  } catch {
    return false;
  }
  if (parsed.protocol !== "https:") return false;
  if (parsed.username || parsed.password) return false;
  const host = parsed.hostname.toLowerCase();
  const normalized = host.endsWith(".mcas.ms") ? host.slice(0, -".mcas.ms".length) : host;
  if (TRUSTED_EXACT_HOSTS.has(normalized)) return true;
  return TRUSTED_SUFFIXES.some(
    (suffix) => normalized.length > suffix.length && normalized.endsWith(suffix),
  );
}
