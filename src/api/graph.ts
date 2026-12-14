import { GRAPH, SCOPES } from "../auth/scopes";
import type { TeamsSession } from "../auth/session";

export interface GraphUser {
  id: string;
  displayName?: string;
  mail?: string;
  userPrincipalName?: string;
  jobTitle?: string;
  department?: string;
}

export interface GraphTeam {
  id: string;
  displayName: string;
}

export interface GraphChannel {
  id: string;
  displayName: string;
  membershipType?: string;
}

export class GraphClient {
  constructor(private readonly session: TeamsSession) {}

  async me(): Promise<GraphUser> {
    const url = `${GRAPH}/v1.0/me?$select=id,displayName,mail,userPrincipalName`;
    const res = await this.session.request<GraphUser>(url, SCOPES.graphMe);
    if (res.body.id) {
      this.session.store.updateAccount({
        userId: res.body.id,
        displayName: res.body.displayName ?? undefined,
        email: res.body.mail || res.body.userPrincipalName || undefined,
      });
      this.session.store.save();
    }
    return res.body;
  }

  async joinedTeams(): Promise<GraphTeam[]> {
    const url = `${GRAPH}/v1.0/me/joinedTeams?$select=id,displayName`;
    const res = await this.session.request<{ value?: GraphTeam[] }>(url, SCOPES.graphTeams);
    return res.body.value ?? [];
  }

  async teamChannels(teamId: string): Promise<GraphChannel[]> {
    const url = `${GRAPH}/v1.0/teams/${encodeURIComponent(teamId)}/channels?$select=id,displayName,membershipType`;
    const res = await this.session.request<{ value?: GraphChannel[] }>(url, SCOPES.graphChannels);
    return res.body.value ?? [];
  }

  async searchPeople(query: string, top = 10): Promise<GraphUser[]> {
    const term = query.replaceAll('"', "").trim();
    if (!term) return [];
    const search = encodeURIComponent(
      `"displayName:${term}" OR "mail:${term}" OR "userPrincipalName:${term}"`,
    );
    const url = `${GRAPH}/v1.0/users?$search=${search}&$select=id,displayName,mail,userPrincipalName,jobTitle,department&$top=${top}`;
    const res = await this.session.request<{ value?: GraphUser[] }>(url, SCOPES.graphMe, {
      headers: { ConsistencyLevel: "eventual" },
    });
    return res.body.value ?? [];
  }

  async userByAddress(address: string): Promise<GraphUser | null> {
    const escaped = address.replaceAll("'", "''");
    const filter = encodeURIComponent(`mail eq '${escaped}' or userPrincipalName eq '${escaped}'`);
    const url = `${GRAPH}/v1.0/users?$filter=${filter}&$select=id,displayName,mail,userPrincipalName`;
    try {
      const res = await this.session.request<{ value?: GraphUser[] }>(url, SCOPES.graphMe);
      return res.body.value?.[0] ?? null;
    } catch {
      return null;
    }
  }
}
