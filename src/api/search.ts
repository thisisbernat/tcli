import { randomUUID } from "node:crypto";
import { SCOPES, SUBSTRATE } from "../auth/scopes";
import type { TeamsSession } from "../auth/session";
import { GraphClient } from "./graph";

const NOT_SOFT_DELETED = "NOT (isClientSoftDeleted:TRUE)";
const SENDER_MRI_FIELD =
  "Extension_SkypeSpaces_ConversationPost_Extension_FromSkypeInternalId_String";
const THREAD_TYPE_FIELD =
  "Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String";

const MESSAGE_FIELDS = [
  SENDER_MRI_FIELD,
  "Extension_SkypeSpaces_ConversationPost_Extension_FileData_String",
  THREAD_TYPE_FIELD,
  "Extension_SkypeSpaces_ConversationPost_Extension_SkypeGroupId_String",
  "Extension_SkypeSpaces_ConversationPost_Extension_SenderTenantId_String",
  "Extension_SkypeSpaces_ConversationPost_Extension_ParentMessageId_String",
  "Extension_SkypeSpaces_ConversationPost_Extension_ImageSrc_String",
  "Extension_SkypeSpaces_ConversationPost_Extension_AmsReferences_StringArray",
];

const PEOPLE_FIELDS = [
  "Id",
  "MRI",
  "DisplayName",
  "EmailAddresses",
  "PeopleType",
  "PeopleSubtype",
  "Phones",
  "UserPrincipalName",
  "GivenName",
  "Surname",
  "CompanyName",
  "JobTitle",
  "ImAddress",
  "ExternalDirectoryObjectId",
  "Department",
  "OfficeLocation",
  "HomeTenantName",
  "MTOLabel",
];

export type SearchScope = "messages" | "all" | "people" | "chats" | "channels" | "files";

export interface SearchOptions {
  query: string;
  scope?: SearchScope;
  inChat?: string;
  fromMri?: string;
  mentionsMe?: boolean;
  hasAttachment?: boolean;
  limit?: number;
  offset?: number;
}

export interface SearchMessageHit {
  conversation_id: string;
  message_id: string;
  root_message_id?: string;
  time?: string;
  sender?: string;
  sender_email?: string;
  sender_mri?: string;
  snippet: string;
  thread_type?: string;
  is_read?: boolean;
  is_mentioned: boolean;
  has_attachments: boolean;
}

export interface SearchPersonHit {
  user_id?: string;
  mri?: string;
  display_name: string;
  emails: string[];
  upn?: string;
  job_title?: string;
  department?: string;
}

export interface SearchChatHit {
  thread_id: string;
  name?: string;
  thread_type?: string;
  last_message_at?: string;
  members: string[];
}

export interface SearchChannelHit {
  thread_id: string;
  name: string;
  team_name?: string;
  team_id?: string;
  channel_type?: string;
}

export interface SearchFileHit {
  name: string;
  extension?: string;
  size?: number;
  url?: string;
  author?: string;
  modified_at?: string;
}

export interface SearchResults {
  query: string;
  scope: SearchScope;
  messages: { total: number; more: boolean; items: SearchMessageHit[] };
  people: { total: number; more: boolean; items: SearchPersonHit[] };
  chats: { total: number; more: boolean; items: SearchChatHit[] };
  channels: { total: number; more: boolean; items: SearchChannelHit[] };
  files: { total: number; more: boolean; items: SearchFileHit[] };
}

export function buildMessageKql(opts: {
  text: string;
  userId: string;
  inChat?: string;
  fromMri?: string;
  mentionsMe?: boolean;
  hasAttachment?: boolean;
}): string {
  const clauses = [NOT_SOFT_DELETED];
  if (opts.inChat) {
    clauses.push(`clientthreadid:${opts.inChat} AND NOT (${THREAD_TYPE_FIELD}:(topic OR space))`);
  }
  if (opts.mentionsMe && opts.userId) {
    clauses.push(`mentions:${opts.userId.replaceAll("-", "")}`);
  }
  if (opts.hasAttachment) {
    clauses.push("hasattachment:yes");
  }
  if (opts.fromMri) {
    const mri = opts.fromMri.includes(":") ? opts.fromMri : `8:orgid:${opts.fromMri}`;
    clauses.push(`(${SENDER_MRI_FIELD}:${mri})`);
  }
  const text = opts.text.trim();
  if (text) clauses.push(text);
  return clauses.join(" AND ");
}

function peopleFilter() {
  const anyTerm = (field: string, values: string[]) => ({
    Or: values.map((v) => ({ Term: { [field]: v } })),
  });
  return {
    And: [
      anyTerm("PeopleType", ["Person", "Other"]),
      anyTerm("PeopleSubtype", [
        "OrganizationUser",
        "MTOUser",
        "PersonalContact",
        "Guest",
        "ImplicitContact",
        "ChatImplicitContact",
        "OrganizationContact",
        "Unknown",
      ]),
      anyTerm("Flags", ["NonHidden"]),
    ],
  };
}

function stripHighlightTags(text: string): string {
  return text.replace(/<\/?c0>/gi, "").replace(/<\/?ddd\/?>/gi, "…").trim();
}

export class SearchClient {
  private readonly graph: GraphClient;

  constructor(private readonly session: TeamsSession) {
    this.graph = new GraphClient(session);
  }

  private async ensureIdentity(): Promise<{ userId: string; tenantId: string }> {
    let acc = this.session.store.getAccount();
    if (!acc.userId) {
      await this.graph.me();
      acc = this.session.store.getAccount();
    }
    if (!acc.userId || !acc.homeTenantId) {
      throw new Error("Could not determine user id and tenant id for Substrate search. Run `teams auth login`.");
    }
    return {
      userId: acc.userId,
      tenantId: this.session.tenant || acc.homeTenantId,
    };
  }

  async search(opts: SearchOptions): Promise<SearchResults> {
    const scope: SearchScope = opts.scope ?? "messages";
    const size = Math.max(1, Math.min(opts.limit ?? 20, 100));
    const from = Math.max(0, opts.offset ?? 0);
    const { userId, tenantId } = await this.ensureIdentity();

    const cvid = randomUUID();
    const logicalId = randomUUID();
    const plainQuery = { queryString: opts.query, displayQueryString: opts.query };

    const msgQueryString = buildMessageKql({
      text: opts.query,
      userId,
      inChat: opts.inChat,
      fromMri: opts.fromMri,
      mentionsMe: opts.mentionsMe,
      hasAttachment: opts.hasAttachment,
    });

    const msgEntity = (entitySize: number, topResultsCount: number) => ({
      entityType: "Message",
      contentSources: ["Teams"],
      propertySet: "Optimized",
      fields: MESSAGE_FIELDS,
      query: { queryString: msgQueryString, displayQueryString: opts.query },
      from,
      size: entitySize,
      ...(topResultsCount > 0 ? { topResultsCount } : {}),
    });

    const peopleEntity = (entityFrom: number, entitySize: number) => ({
      entityType: "People",
      contentSources: ["Exchange"],
      Fields: PEOPLE_FIELDS,
      Filter: peopleFilter(),
      query: plainQuery,
      from: entityFrom,
      size: entitySize,
    });

    const fileEntity = (entityFrom: number, entitySize: number) => ({
      entityType: "File",
      contentSources: ["OneDriveBusiness", "Exchange"],
      query: plainQuery,
      from: entityFrom,
      size: entitySize,
    });

    const plainEntity = (entityType: string, entityFrom: number, entitySize: number) => ({
      entityType,
      contentSources: ["Teams"],
      query: plainQuery,
      from: entityFrom,
      size: entitySize,
    });

    const entityRequests =
      scope === "all"
        ? [
            msgEntity(Math.min(size, 10), 3),
            fileEntity(0, 5),
            peopleEntity(0, 8),
            plainEntity("Chat", 0, 5),
            plainEntity("TeamsChannel", 0, 5),
          ]
        : scope === "messages"
          ? [msgEntity(size, from === 0 ? Math.min(5, size) : 0)]
          : scope === "people"
            ? [peopleEntity(from, size)]
            : scope === "chats"
              ? [plainEntity("Chat", from, size)]
              : scope === "channels"
                ? [plainEntity("TeamsChannel", from, size)]
                : [fileEntity(from, size)];

    const queryType = opts.inChat
      ? "ContextualTypeahead"
      : scope.charAt(0).toUpperCase() + scope.slice(1);

    const body = {
      EntityRequests: entityRequests,
      QueryAlterationOptions: {
        EnableAlteration: true,
        EnableSuggestion: true,
        SupportedRecourseDisplayTypes: ["Suggestion"],
      },
      scenario: {
        Name: "powerbar",
        Dimensions: [
          { DimensionName: "QueryType", DimensionValue: queryType },
          { DimensionName: "FormFactor", DimensionValue: "general.web.reactSearch" },
        ],
      },
      cvid,
      logicalId,
      timezone: Intl.DateTimeFormat().resolvedOptions().timeZone || "UTC",
    };

    const res = await this.session.request<Record<string, unknown>>(
      `${SUBSTRATE}/searchservice/api/v2/query`,
      SCOPES.substrateSearch,
      {
        method: "POST",
        idempotent: true,
        body,
        headers: {
          "x-client-version": "1",
          "X-ClientType": "MicrosoftTeams",
          "X-ClientScenario": "TeamsSearch",
          "client-request-id": randomUUID(),
          "client-session-id": cvid,
          "x-anchormailbox": `Oid:${userId}@${tenantId}`,
          "x-routingparameter-sessionkey": `OID:${userId}@${tenantId}`,
        },
      },
    );

    return parseSubstrateQueryResults(opts.query, scope, res.body);
  }
}

export function parseSubstrateQueryResults(
  query: string,
  scope: SearchScope,
  body: Record<string, unknown>,
): SearchResults {
  const results: SearchResults = {
    query,
    scope,
    messages: { total: 0, more: false, items: [] },
    people: { total: 0, more: false, items: [] },
    chats: { total: 0, more: false, items: [] },
    channels: { total: 0, more: false, items: [] },
    files: { total: 0, more: false, items: [] },
  };

  const entitySets = (body?.EntitySets as Array<Record<string, unknown>> | undefined) ?? [];
  for (const es of entitySets) {
    const entityType = String(es.EntityType ?? "");
    const resultSets = (es.ResultSets as Array<Record<string, unknown>> | undefined) ?? [];
    for (const rs of resultSets) {
      const total = Number(rs.Total ?? 0);
      const more = Boolean(rs.MoreResultsAvailable);
      const rows = (rs.Results as Array<Record<string, unknown>> | undefined) ?? [];

      if (entityType === "Message") {
        results.messages.total = Math.max(results.messages.total, total);
        results.messages.more ||= more;
        for (const r of rows) {
          const src = (r.Source ?? {}) as Record<string, unknown>;
          const ext = (src.Extensions ?? {}) as Record<string, unknown>;
          const convId = asStr(src.ClientThreadId);
          const msgId = asStr(src.InternetMessageId);
          if (!convId || !msgId) continue;
          const fromObj = (src.From ?? src.Sender ?? {}) as Record<string, unknown>;
          const emailObj = (fromObj.EmailAddress ?? {}) as Record<string, unknown>;
          const rawHighlight = asStr(r.HitHighlightedSummary);
          const preview = asStr(src.Preview) ?? "";
          const metadata = Array.isArray(src.Metadata) ? (src.Metadata as string[]) : [];
          const clientConvId = asStr(src.ClientConversationId);
          const rootFromConv = clientConvId?.includes(";messageid=")
            ? clientConvId.split(";messageid=")[1]
            : undefined;
          const rootMessageId =
            asStr(src.ParentMessageId) ||
            asStr(ext.SkypeSpaces_ConversationPost_Extension_ParentMessageId) ||
            rootFromConv;

          results.messages.items.push({
            conversation_id: convId,
            message_id: msgId,
            ...(rootMessageId ? { root_message_id: rootMessageId } : {}),
            ...(asStr(src.DateTimeSent) ? { time: asStr(src.DateTimeSent) } : {}),
            ...(asStr(emailObj.Name) ? { sender: asStr(emailObj.Name) } : {}),
            ...(asStr(emailObj.Address) ? { sender_email: asStr(emailObj.Address) } : {}),
            ...(asStr(fromObj.MRI) ||
            asStr(ext.SkypeSpaces_ConversationPost_Extension_FromSkypeInternalId)
              ? {
                  sender_mri:
                    asStr(fromObj.MRI) ||
                    asStr(ext.SkypeSpaces_ConversationPost_Extension_FromSkypeInternalId),
                }
              : {}),
            snippet: rawHighlight ? stripHighlightTags(rawHighlight) : preview,
            ...(asStr(src.ThreadType) || asStr(ext.SkypeSpaces_ConversationPost_Extension_ThreadType)
              ? {
                  thread_type:
                    asStr(src.ThreadType) ||
                    asStr(ext.SkypeSpaces_ConversationPost_Extension_ThreadType),
                }
              : {}),
            ...(Array.isArray(src.Metadata) ? { is_read: metadata.includes("IsRead") } : {}),
            is_mentioned: Boolean(
              (src.MentionsPreview as Record<string, unknown> | undefined)?.IsMentioned,
            ),
            has_attachments: Boolean(src.HasAttachments),
          });
        }
      } else if (entityType === "People") {
        results.people.total = Math.max(results.people.total, total);
        results.people.more ||= more;
        for (const r of rows) {
          const src = (r.Source ?? {}) as Record<string, unknown>;
          const displayName = asStr(src.DisplayName);
          if (!displayName) continue;
          const mri = asStr(src.MRI);
          const userId =
            asStr(src.ExternalDirectoryObjectId) ||
            (mri?.startsWith("8:orgid:") ? mri.slice("8:orgid:".length) : undefined);
          results.people.items.push({
            ...(userId ? { user_id: userId } : {}),
            ...(mri ? { mri } : {}),
            display_name: displayName,
            emails: Array.isArray(src.EmailAddresses)
              ? (src.EmailAddresses as unknown[]).filter((x): x is string => typeof x === "string")
              : [],
            ...(asStr(src.UserPrincipalName) ? { upn: asStr(src.UserPrincipalName) } : {}),
            ...(asStr(src.JobTitle) ? { job_title: asStr(src.JobTitle) } : {}),
            ...(asStr(src.Department) ? { department: asStr(src.Department) } : {}),
          });
        }
      } else if (entityType === "Chat") {
        results.chats.total = Math.max(results.chats.total, total);
        results.chats.more ||= more;
        for (const r of rows) {
          const src = (r.Source ?? {}) as Record<string, unknown>;
          const threadId = asStr(src.ThreadId);
          if (!threadId) continue;
          const members = Array.isArray(src.ChatMembers)
            ? (src.ChatMembers as Array<Record<string, unknown>>)
                .map((m) => asStr(m.DisplayName))
                .filter((x): x is string => Boolean(x))
            : [];
          results.chats.items.push({
            thread_id: threadId,
            ...(asStr(src.Name) ? { name: asStr(src.Name) } : {}),
            ...(asStr(src.ThreadType) ? { thread_type: asStr(src.ThreadType) } : {}),
            ...(asStr(src.LastMessageTime) ? { last_message_at: asStr(src.LastMessageTime) } : {}),
            members,
          });
        }
      } else if (entityType === "TeamsChannel" || entityType === "Channel") {
        results.channels.total = Math.max(results.channels.total, total);
        results.channels.more ||= more;
        for (const r of rows) {
          const src = (r.Source ?? {}) as Record<string, unknown>;
          const threadId = asStr(src.ThreadId);
          const name = asStr(src.Name);
          if (!threadId || !name) continue;
          results.channels.items.push({
            thread_id: threadId,
            name,
            ...(asStr(src.TeamName) ? { team_name: asStr(src.TeamName) } : {}),
            ...(asStr(src.GroupId) ? { team_id: asStr(src.GroupId) } : {}),
            ...(asStr(src.ChannelType) ? { channel_type: asStr(src.ChannelType) } : {}),
          });
        }
      } else if (entityType === "File") {
        results.files.total = Math.max(results.files.total, total);
        results.files.more ||= more;
        for (const r of rows) {
          const src = (r.Source ?? {}) as Record<string, unknown>;
          const name = asStr(src.FileName) || asStr(src.Filename) || asStr(src.Title);
          if (!name) continue;
          const sizeVal = Number(src.FileSize ?? src.Size);
          results.files.items.push({
            name,
            ...(asStr(src.FileExtension) ? { extension: asStr(src.FileExtension) } : {}),
            ...(Number.isFinite(sizeVal) && sizeVal > 0 ? { size: sizeVal } : {}),
            ...(asStr(src.AccessUrl) || asStr(src.Path)
              ? { url: asStr(src.AccessUrl) || asStr(src.Path) }
              : {}),
            ...(asStr(src.Author) ? { author: asStr(src.Author) } : {}),
            ...(asStr(src.DateModified) || asStr(src.LastModifiedTime)
              ? { modified_at: asStr(src.DateModified) || asStr(src.LastModifiedTime) }
              : {}),
          });
        }
      }
    }
  }

  return results;
}

function asStr(value: unknown): string | undefined {
  return typeof value === "string" && value.trim().length > 0 ? value : undefined;
}
