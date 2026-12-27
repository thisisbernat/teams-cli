import { GRAPH, SCOPES } from "../auth/scopes";
import { TeamsApiError, type TeamsSession } from "../auth/session";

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

const USER_ID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;

export function isUserId(value: string): boolean {
  return USER_ID.test(value);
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

  async userById(id: string): Promise<GraphUser | null> {
    const url = `${GRAPH}/v1.0/users/${encodeURIComponent(id)}?$select=id,displayName,mail,userPrincipalName`;
    try {
      return (await this.session.request<GraphUser>(url, SCOPES.graphMe)).body;
    } catch (err) {
      if (err instanceof TeamsApiError && err.status === 404) return null;
      throw err;
    }
  }

  async userByAddress(address: string): Promise<GraphUser | null> {
    return (await this.usersByAddress(address))[0] ?? null;
  }

  /** Can match several people: one person's mail may be another's sign-in name. */
  async usersByAddress(address: string): Promise<GraphUser[]> {
    const escaped = address.replaceAll("'", "''");
    const filter = encodeURIComponent(`mail eq '${escaped}' or userPrincipalName eq '${escaped}'`);
    const url = `${GRAPH}/v1.0/users?$filter=${filter}&$select=id,displayName,mail,userPrincipalName`;
    const res = await this.session.request<{ value?: GraphUser[] }>(url, SCOPES.graphMe);
    return res.body.value ?? [];
  }
}
