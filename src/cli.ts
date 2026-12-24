#!/usr/bin/env bun
import { readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { Argument, Command, CommanderError } from "commander";
import pkg from "../package.json" with { type: "json" };
import { CalendarClient } from "./api/calendar";
import { ChatsClient } from "./api/chats";
import { GraphClient } from "./api/graph";
import { PresenceClient, PRESENCE_STATES, type PresenceState } from "./api/presence";
import { watchEvents } from "./api/realtime";
import { SearchClient, type SearchScope } from "./api/search";
import { TranscriptsClient } from "./api/transcripts";
import { loginOnHost, receiveLogin, receiveLoginCheck } from "./auth/remote-login";
import { resolveScopeAlias } from "./auth/scopes";
import { AuthRequiredError, TeamsApiError, TeamsSession } from "./auth/session";
import {
  hasJsonFlagInArgv,
  parseIntOption,
  parsePresenceState,
  parseRecentKinds,
  parseSearchScope,
  parseSshHost,
  type RecentKind,
} from "./cli-options";
import {
  formatAvailability,
  formatChannels,
  formatChats,
  formatLocalTime,
  formatMeetings,
  formatMessages,
  formatPresence,
  formatRecentMessages,
  formatSearchResults,
  formatTranscript,
  formatWatchEvent,
  parseSinceOrDate,
  printJson,
  sanitizeInlineText,
  style,
} from "./format";

interface GlobalOptions {
  json?: boolean;
  tenant?: string;
  endpoint?: string;
  browser?: string;
  profile?: string;
  verbose?: boolean;
}

function makeSession(cmd: Command): { session: TeamsSession; opts: GlobalOptions } {
  const opts = cmd.optsWithGlobals<GlobalOptions>();
  const session = new TeamsSession({
    endpoint: opts.endpoint,
    browserPath: opts.browser,
    profileDir: opts.profile,
    tenant: opts.tenant,
    verbose: opts.verbose,
  });
  return { session, opts };
}

function collectList(value: string, previous: string[]): string[] {
  return [...previous, value];
}

function parseMentionArg(raw: string): { userId: string; name: string } {
  // Format: "<userId>:<Display Name>" (note: MRI may contain colons like 8:orgid:<guid>:<Name>)
  const idx = raw.lastIndexOf(":");
  if (idx <= 0 || idx === raw.length - 1) {
    throw new Error(
      `Invalid --mention "${raw}". Expected "<user_id>:<Display Name>", e.g. "00000000-0000-0000-0000-000000000000:Jane Doe".`,
    );
  }
  return {
    userId: raw.slice(0, idx).trim(),
    name: raw.slice(idx + 1).trim(),
  };
}

async function readStdinText(): Promise<string> {
  const chunks: Buffer[] = [];
  for await (const chunk of process.stdin) {
    chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
  }
  return Buffer.concat(chunks).toString("utf8");
}

const program = new Command();

program
  .name("teams")
  .description("Microsoft Teams CLI powered by Teams web MSAL tokens")
  .version(pkg.version)
  .option("--json", "Output machine-readable JSON")
  .option("--tenant <id>", "Target tenant ID (for guest organizations)")
  .option("--endpoint <url>", "Connect to an existing browser CDP endpoint (e.g. http://127.0.0.1:9222)")
  .option("--browser <path>", "Path to Chromium-based browser executable")
  .option("--profile <dir>", "Override browser profile directory")
  .option("-v, --verbose", "Print debug logs to stderr");

// ─── auth ─────────────────────────────────────────────────────────────────────

const authCmd = program.command("auth").description("Manage Microsoft Teams web authentication");

authCmd
  .command("login")
  .description("Sign in to Microsoft Teams via browser and cache MSAL session")
  .option("--timeout <seconds>", "Sign-in timeout in seconds (min 15)", parseIntOption(15), 300)
  .option("--host <ssh-host>", "Sign in teams-cli on another machine over SSH, using a browser window on this one", parseSshHost)
  .option("--host-teams <path>", "With --host: path to teams on that machine, if it isn't on its PATH")
  .action(async function (
    this: Command,
    cmdOpts: { timeout: number; host?: string; hostTeams?: string },
  ) {
    const { session, opts } = makeSession(this);
    const timeoutMs = cmdOpts.timeout * 1000;
    if (cmdOpts.host) {
      if (opts.endpoint || opts.profile || opts.tenant) {
        throw new Error("--host can't be combined with --endpoint, --profile or --tenant.");
      }
      const remote = await loginOnHost({
        host: cmdOpts.host,
        hostTeams: cmdOpts.hostTeams,
        browserPath: session.browserPath,
        timeoutMs,
        onStatus: (msg) => {
          if (!opts.json) console.error(msg);
        },
      });
      if (opts.json) {
        printJson({ signed_in: true, host: cmdOpts.host, ...remote });
      } else {
        const who = sanitizeInlineText(remote.account.displayName || remote.account.email || "account");
        console.log(style.green(`Signed in on ${cmdOpts.host} as ${style.bold(who)}`));
        console.log(`  config:  ${sanitizeInlineText(remote.config_dir)}`);
        console.log(`  expires: ${formatLocalTime(remote.session_expires_at)}`);
      }
      return;
    }
    if (cmdOpts.hostTeams) {
      throw new Error("--host-teams only works together with --host.");
    }
    const result = await session.login({
      timeoutMs,
      onStatus: (msg) => {
        if (!opts.json) console.error(msg);
      },
    });
    if (opts.json) {
      printJson({
        signed_in: true,
        account: result.account,
        region: result.authz?.region ?? null,
        trouter_host: result.authz?.trouterHost ?? null,
        tokens_cached: result.tokenCount,
      });
    } else {
      const who = sanitizeInlineText(
        result.account.displayName || result.account.email || result.account.homeAccountId || "account",
      );
      console.log(style.green(`Signed in as ${style.bold(who)}`));
      if (result.account.homeTenantId) {
        console.log(`  tenant: ${result.account.homeTenantId}`);
      }
      if (result.authz?.region) {
        console.log(`  region: ${result.authz.region}`);
      }
      console.log(`  cached: ${result.tokenCount} token scopes in ${session.store.tokensPath}`);
    }
  });

// The other machine's half of `auth login --host`, which runs it over SSH.
authCmd
  .command("receive-login", { hidden: true })
  .description("Store a Microsoft sign-in sent on stdin by `teams auth login --host`")
  .option("--check", "Only report whether this machine can receive a sign-in")
  .action(async function (this: Command, cmdOpts: { check?: boolean }) {
    const { opts } = makeSession(this);
    // One line, so the sender can tell it from anything a shell profile prints.
    const result = cmdOpts.check
      ? receiveLoginCheck({ browserPath: opts.browser })
      : await receiveLogin(await readStdinText(), { browserPath: opts.browser });
    console.log(JSON.stringify(result));
  });

authCmd
  .command("status")
  .description("Show authentication status and cached token health")
  .action(async function (this: Command) {
    const { session, opts } = makeSession(this);
    const account = session.store.getAccount();
    const hasProfile = session.store.hasProfile();
    const tokens = session.store.getAllTokens();
    const now = Date.now();
    const tokenSummary = Object.entries(tokens).map(([key, entry]) => ({
      scope: key,
      expires_at: new Date(entry.expiresAt).toISOString(),
      valid: entry.expiresAt > now + 120_000,
    }));
    const authz = session.store.getAuthz(session.tenant, 0);

    if (opts.json) {
      printJson({
        has_profile: hasProfile,
        profile_dir: session.store.profileDir,
        tokens_path: session.store.tokensPath,
        account,
        region: authz?.region ?? null,
        trouter_host: authz?.trouterHost ?? null,
        tokens: tokenSummary,
      });
      return;
    }

    console.log(`${style.bold("Profile:")} ${hasProfile ? style.green("present") : style.yellow("not initialized")} (${session.store.profileDir})`);
    if (account.displayName || account.email) {
      const name = sanitizeInlineText(account.displayName ?? "");
      const email = account.email ? ` <${sanitizeInlineText(account.email)}>` : "";
      console.log(`${style.bold("Account:")} ${name}${email}`);
    }
    if (account.homeTenantId) {
      console.log(`${style.bold("Tenant:")}  ${account.homeTenantId}`);
    }
    if (authz?.region) {
      console.log(`${style.bold("Region:")}  ${authz.region}${authz.trouterHost ? ` (${authz.trouterHost})` : ""}`);
    }
    if (tokenSummary.length === 0) {
      console.log(style.dim("No cached access tokens. Run `teams auth login`."));
    } else {
      console.log(style.bold("Cached tokens:"));
      for (const t of tokenSummary) {
        const badge = t.valid ? style.green("valid") : style.yellow("expired");
        console.log(`  ${badge}  ${t.scope}  ${style.dim(`exp ${formatLocalTime(t.expires_at)}`)}`);
      }
    }
  });

authCmd
  .command("token")
  .description("Print a fresh Bearer token for a Microsoft resource (graph, ic3, csa, spaces, calendar, substrate, presence, or https:// URL)")
  .argument("[resource]", "Token resource alias or URL", "graph")
  .option("--force-refresh", "Force refresh from MSAL refresh token")
  .action(async function (
    this: Command,
    resource: string,
    cmdOpts: { forceRefresh?: boolean },
  ) {
    const { session, opts } = makeSession(this);
    const scope = resolveScopeAlias(resource);
    const token = await session.getToken(scope, { forceRefresh: cmdOpts.forceRefresh });
    if (opts.json) {
      printJson({ resource: scope.resource, scope: scope.name, token });
    } else {
      console.log(token);
    }
  });

authCmd
  .command("logout")
  .description("Sign out by clearing cached tokens and deleting the saved browser profile")
  .option("--keep-profile", "Only clear cached tokens and keep the saved browser sign-in profile")
  .option("--purge-profile", "Also delete the saved browser sign-in profile (default)")
  .action(async function (
    this: Command,
    cmdOpts: { keepProfile?: boolean; purgeProfile?: boolean },
  ) {
    if (cmdOpts.keepProfile && cmdOpts.purgeProfile) {
      throw new Error("Cannot pass both --keep-profile and --purge-profile.");
    }
    const { session, opts } = makeSession(this);
    const shouldPurge = cmdOpts.purgeProfile ? true : !cmdOpts.keepProfile;
    if (shouldPurge) {
      session.store.purgeProfile();
    }
    session.store.clearTokens();
    if (opts.json) {
      printJson({ logged_out: true, purged_profile: shouldPurge });
    } else {
      console.log(
        shouldPurge
          ? "Signed out: cleared cached tokens and deleted browser profile."
          : "Cleared cached tokens (kept browser profile; next command will re-authenticate silently).",
      );
    }
  });

// ─── me ───────────────────────────────────────────────────────────────────────

program
  .command("me")
  .description("Show the currently signed-in Microsoft Teams user")
  .action(async function (this: Command) {
    const { session, opts } = makeSession(this);
    const me = await new GraphClient(session).me();
    if (opts.json) {
      printJson(me);
    } else {
      console.log(
        `${style.bold(sanitizeInlineText(me.displayName || "(no name)"))} ${style.dim(`(${sanitizeInlineText(me.id)})`)}`,
      );
      if (me.mail || me.userPrincipalName) {
        console.log(`  ${sanitizeInlineText(me.mail || me.userPrincipalName || "")}`);
      }
    }
  });

// ─── presence ─────────────────────────────────────────────────────────────────

const presenceCmd = program
  .command("presence")
  .description("Show, set or clear your own Teams presence and status message");

presenceCmd
  .command("get", { isDefault: true })
  .description("Show your current presence and status message")
  .action(async function (this: Command) {
    const { session, opts } = makeSession(this);
    const presence = await new PresenceClient(session).get();
    if (opts.json) {
      printJson(presence);
    } else {
      console.log(formatPresence(presence));
    }
  });

presenceCmd
  .command("set")
  .description("Set your presence state, your status message, or both")
  .argument("[state]", `Presence state: ${PRESENCE_STATES.join(", ")}`, parsePresenceState)
  .option("-m, --message <text>", "Status message shown next to your name")
  .option("--expires <when>", "When to drop what you set: a duration (30m, 2h, 1d) or ISO 8601 time")
  .action(async function (
    this: Command,
    state: PresenceState | undefined,
    cmdOpts: { message?: string; expires?: string },
  ) {
    const { session, opts } = makeSession(this);
    const client = new PresenceClient(session);
    await client.set({
      state,
      message: cmdOpts.message,
      expiresAt: cmdOpts.expires ? parseSinceOrDate(cmdOpts.expires, "future") : undefined,
    });
    const presence = await client.get();
    if (opts.json) {
      printJson(presence);
    } else {
      console.log(formatPresence(presence));
    }
  });

presenceCmd
  .command("clear")
  .description("Return your state to automatic and remove your status message")
  .addArgument(new Argument("[what]", "Clear only this part").choices(["state", "message"]))
  .action(async function (this: Command, what?: "state" | "message") {
    const { session, opts } = makeSession(this);
    const client = new PresenceClient(session);
    if (what !== "message") await client.clearState();
    if (what !== "state") await client.clearMessage();
    const presence = await client.get();
    if (opts.json) {
      printJson(presence);
    } else {
      console.log(formatPresence(presence));
    }
  });

// ─── chats & channels ─────────────────────────────────────────────────────────

program
  .command("chats")
  .description("List Teams chats (1:1, group, and meeting chats), newest activity first")
  .option("-l, --limit <n>", "Maximum number of chats (1-200)", parseIntOption(1, 200), 50)
  .option("--unread", "Only show unread chats")
  .action(async function (this: Command, cmdOpts: { limit: number; unread?: boolean }) {
    const { session, opts } = makeSession(this);
    const chats = await new ChatsClient(session).listChats({
      limit: cmdOpts.limit,
      unreadOnly: cmdOpts.unread,
    });
    if (opts.json) {
      printJson({ chats });
    } else {
      console.log(formatChats(chats));
    }
  });

program
  .command("channels")
  .description("List joined Teams channels")
  .option("--team <name-or-id>", "Filter by team name substring or team id")
  .action(async function (this: Command, cmdOpts: { team?: string }) {
    const { session, opts } = makeSession(this);
    const channels = await new ChatsClient(session).listChannels({
      teamFilter: cmdOpts.team,
    });
    if (opts.json) {
      printJson({ channels });
    } else {
      console.log(formatChannels(channels));
    }
  });

// ─── read & recent ────────────────────────────────────────────────────────────

program
  .command("read")
  .description("Read messages from a chat or channel, oldest first")
  .argument("<conversation-id>", "Chat or channel conversation ID")
  .option("-l, --limit <n>", "Number of messages to return (1-200)", parseIntOption(1, 200), 30)
  .option("--before <message-id>", "Return only messages older than this message ID")
  .option("--thread <root-id>", "Read one channel thread (root message ID)")
  .action(async function (
    this: Command,
    conversationId: string,
    cmdOpts: { limit: number; before?: string; thread?: string },
  ) {
    const { session, opts } = makeSession(this);
    const result = await new ChatsClient(session).readMessages({
      conversationId,
      limit: cmdOpts.limit,
      beforeMessageId: cmdOpts.before,
      threadRootId: cmdOpts.thread,
    });
    if (opts.json) {
      printJson(result);
    } else {
      console.log(formatMessages(result.messages));
    }
  });

program
  .command("recent")
  .description("Show newest messages across chats, channels, and meetings")
  .option("--since <time>", "ISO 8601 timestamp or relative duration (e.g. 24h, 7d, 30m)", "24h")
  .option("-l, --limit <n>", "Number of messages to return (1-200)", parseIntOption(1, 200), 50)
  .option("--unread", "Only include unread conversations")
  .option("--kind <kinds>", "Comma-separated kinds: chat,channel,meeting", parseRecentKinds)
  .option("--cursor <cursor>", "Pagination cursor from a previous call")
  .action(async function (
    this: Command,
    cmdOpts: { since: string; limit: number; unread?: boolean; kind?: RecentKind[]; cursor?: string },
  ) {
    const { session, opts } = makeSession(this);
    const result = await new ChatsClient(session).recentMessages({
      since: cmdOpts.cursor ? undefined : parseSinceOrDate(cmdOpts.since, "past"),
      limit: cmdOpts.limit,
      unreadOnly: cmdOpts.unread,
      kinds: cmdOpts.kind,
      cursor: cmdOpts.cursor,
    });
    if (opts.json) {
      printJson(result);
    } else {
      console.log(
        formatRecentMessages(
          result.messages,
          result.next_cursor,
          result.truncated,
          result.truncation,
          result.failed_conversations,
        ),
      );
    }
  });

// ─── search ───────────────────────────────────────────────────────────────────

program
  .command("search")
  .description("Search Teams messages, people, chats, channels, and files via Substrate Search")
  .argument("<query>", "Search query text")
  .option(
    "-s, --scope <scope>",
    "Search scope: messages, all, people, chats, channels, files",
    parseSearchScope,
    "messages",
  )
  .option("--in <conversation-id>", "Restrict message search to one chat/conversation ID")
  .option("--from <user-id-or-mri>", "Filter messages by sender user ID or MRI")
  .option("--mentions-me", "Only messages mentioning you")
  .option("--has-attachment", "Only messages with attachments")
  .option("-l, --limit <n>", "Maximum results (1-100)", parseIntOption(1, 100), 20)
  .option("--offset <n>", "Result offset for pagination", parseIntOption(0), 0)
  .action(async function (
    this: Command,
    query: string,
    cmdOpts: {
      scope: SearchScope;
      in?: string;
      from?: string;
      mentionsMe?: boolean;
      hasAttachment?: boolean;
      limit: number;
      offset: number;
    },
  ) {
    const { session, opts } = makeSession(this);
    const result = await new SearchClient(session).search({
      query,
      scope: cmdOpts.scope,
      inChat: cmdOpts.in,
      fromMri: cmdOpts.from,
      mentionsMe: cmdOpts.mentionsMe,
      hasAttachment: cmdOpts.hasAttachment,
      limit: cmdOpts.limit,
      offset: cmdOpts.offset,
    });
    if (opts.json) {
      printJson(result);
    } else {
      console.log(formatSearchResults(result));
    }
  });

// ─── send & edit & react & image ──────────────────────────────────────────────

async function resolveMessageText(textArg: string | undefined): Promise<string> {
  if (textArg && textArg !== "-") return textArg;
  if (process.stdin.isTTY && !textArg) {
    throw new Error("Provide message text as an argument or pipe it via stdin.");
  }
  return readStdinText();
}

program
  .command("send")
  .description("Send a Markdown message to a chat or channel (pass '-' or pipe stdin to read message text)")
  .argument("<conversation-id>", "Target chat or channel conversation ID")
  .argument("[text]", "Message text (Markdown supported; omit or pass '-' to read stdin)")
  .option("--reply-to <message-id>", "Reply to a message (channel thread reply or chat quote-reply)")
  .option("--subject <title>", "Subject for a new channel post")
  .option("--mention <user_id:Name>", "Explicit @mention (repeatable)", collectList, [])
  .option("--image <path>", "Attach an inline image file (png/jpeg/gif/webp, max 4 MB, repeatable up to 4)", collectList, [])
  .option("--dry-run", "Render HTML & resolve mentions without sending")
  .action(async function (
    this: Command,
    conversationId: string,
    textArg: string | undefined,
    cmdOpts: {
      replyTo?: string;
      subject?: string;
      mention: string[];
      image: string[];
      dryRun?: boolean;
    },
  ) {
    const { session, opts } = makeSession(this);
    const text = await resolveMessageText(textArg);

    const mentions = cmdOpts.mention.map(parseMentionArg);
    const images = cmdOpts.image.map((filePath) => ({
      bytes: new Uint8Array(readFileSync(filePath)),
      filename: basename(filePath),
    }));

    const result = await new ChatsClient(session).sendMessage({
      conversationId,
      text,
      replyToMessageId: cmdOpts.replyTo,
      subject: cmdOpts.subject,
      mentions,
      images,
      dryRun: cmdOpts.dryRun,
    });

    if (opts.json) {
      printJson(result);
    } else if (result.dry_run) {
      console.log(style.yellow("Dry run (not sent):"));
      console.log(`  target: ${result.conversation_id}`);
      console.log(`  html:   ${result.html}`);
      if (result.mentions.length > 0) {
        console.log(`  mentions: ${result.mentions.map((m) => `@${sanitizeInlineText(m.name)} (${sanitizeInlineText(m.user_id)})`).join(", ")}`);
      }
      if (result.images && result.images.length > 0) {
        console.log(
          `  images: ${result.images.map((img) => `${sanitizeInlineText(img.filename)} (${img.mime_type}, ${img.bytes} bytes)`).join(", ")}`,
        );
      }
      if (result.not_mentioned && result.not_mentioned.length > 0) {
        console.log(
          style.yellow(
            `  not mentioned (not found in message text): ${result.not_mentioned.map(sanitizeInlineText).join(", ")}`,
          ),
        );
      }
    } else {
      console.log(
        `${style.green("Sent")} ${style.cyan(result.conversation_id)}` +
          (result.message_id ? ` ${style.dim(`#${result.message_id}`)}` : ""),
      );
      if (result.not_mentioned && result.not_mentioned.length > 0) {
        console.error(
          style.yellow(
            `warning: explicit --mention not found in message text: ${result.not_mentioned.map(sanitizeInlineText).join(", ")}`,
          ),
        );
      }
    }
  });

program
  .command("edit")
  .description("Replace the text of one of your own messages (pass '-' or pipe stdin to read message text)")
  .argument("<conversation-id>", "Chat or channel conversation ID")
  .argument("<message-id>", "ID of your message to edit")
  .argument("[text]", "New message text (Markdown supported; omit or pass '-' to read stdin)")
  .option("--thread <root-id>", "Channel thread root message ID (when editing a channel reply)")
  .option("--mention <user_id:Name>", "Explicit @mention (repeatable)", collectList, [])
  .option("--dry-run", "Render HTML & resolve mentions without editing")
  .action(async function (
    this: Command,
    conversationId: string,
    messageId: string,
    textArg: string | undefined,
    cmdOpts: { thread?: string; mention: string[]; dryRun?: boolean },
  ) {
    const { session, opts } = makeSession(this);
    const result = await new ChatsClient(session).editMessage({
      conversationId,
      messageId,
      text: await resolveMessageText(textArg),
      threadRootId: cmdOpts.thread,
      mentions: cmdOpts.mention.map(parseMentionArg),
      dryRun: cmdOpts.dryRun,
    });

    if (opts.json) {
      printJson(result);
      return;
    }
    if (result.dry_run) {
      console.log(style.yellow("Dry run (not edited):"));
      console.log(`  target:   ${result.conversation_id} #${result.message_id}`);
      console.log(`  previous: ${sanitizeInlineText(result.previous_text)}`);
      console.log(`  html:     ${result.html}`);
      if (result.mentions.length > 0) {
        console.log(`  mentions: ${result.mentions.map((m) => `@${sanitizeInlineText(m.name)} (${sanitizeInlineText(m.user_id)})`).join(", ")}`);
      }
    } else {
      console.log(
        `${style.green("Edited")} ${style.cyan(result.conversation_id)} ${style.dim(`#${result.message_id}`)}`,
      );
    }
    if (result.not_mentioned && result.not_mentioned.length > 0) {
      console.error(
        style.yellow(
          `warning: explicit --mention not found in message text: ${result.not_mentioned.map(sanitizeInlineText).join(", ")}`,
        ),
      );
    }
  });

program
  .command("react")
  .description("Add or remove an emoji reaction on a message")
  .argument("<conversation-id>", "Chat or channel conversation ID")
  .argument("<message-id>", "Message ID to react to")
  .argument("<emoji>", "Emoji (e.g. 👍, ❤️, 🎉) or Teams emotion key (e.g. like, heart)")
  .option("--remove", "Remove the reaction instead of adding it")
  .option("--thread <root-id>", "Channel thread root message ID (when reacting to a channel reply)")
  .action(async function (
    this: Command,
    conversationId: string,
    messageId: string,
    emoji: string,
    cmdOpts: { remove?: boolean; thread?: string },
  ) {
    const { session, opts } = makeSession(this);
    const client = new ChatsClient(session);
    if (cmdOpts.remove) {
      const res = await client.removeReaction({
        conversationId,
        messageId,
        emoji,
        threadRootId: cmdOpts.thread,
      });
      if (opts.json) printJson(res);
      else console.log(`Removed reaction ${emoji} (${res.removed_keys.join(", ")}) from #${messageId}`);
    } else {
      const res = await client.addReaction({
        conversationId,
        messageId,
        emoji,
        threadRootId: cmdOpts.thread,
      });
      if (opts.json) printJson(res);
      else console.log(`Reacted with ${emoji} (${res.key}) on #${messageId}`);
    }
  });

program
  .command("image")
  .description("Download an inline image, GIF, or sticker from a message")
  .argument("<conversation-id>", "Chat or channel conversation ID")
  .argument("<message-id>", "Message ID containing the image")
  .argument("<image-id>", "image_id from `teams read` or `teams recent`")
  .option("-o, --output <path>", "Write image bytes to file")
  .option("--thread <root-id>", "Channel thread root message ID")
  .action(async function (
    this: Command,
    conversationId: string,
    messageId: string,
    imageId: string,
    cmdOpts: { output?: string; thread?: string },
  ) {
    const { session, opts } = makeSession(this);
    const img = await new ChatsClient(session).getMessageImage({
      conversationId,
      messageId,
      imageId,
      threadRootId: cmdOpts.thread,
    });

    if (cmdOpts.output) {
      writeFileSync(cmdOpts.output, img.bytes);
      if (opts.json) {
        printJson({
          image_id: img.image_id,
          kind: img.kind,
          content_type: img.contentType,
          bytes: img.bytes.byteLength,
          path: cmdOpts.output,
        });
      } else {
        console.log(`Saved ${img.bytes.byteLength} bytes (${img.contentType}) to ${cmdOpts.output}`);
      }
      return;
    }

    if (opts.json) {
      printJson({
        image_id: img.image_id,
        kind: img.kind,
        ...(img.alt ? { alt: img.alt } : {}),
        content_type: img.contentType,
        bytes: img.bytes.byteLength,
        data_base64: Buffer.from(img.bytes).toString("base64"),
      });
    } else {
      const ext = img.contentType.split("/")[1]?.split(";")[0] || "bin";
      const defaultPath = `${imageId.replace(/[^A-Za-z0-9._-]/g, "_")}.${ext}`;
      writeFileSync(defaultPath, img.bytes);
      console.log(`Saved ${img.bytes.byteLength} bytes (${img.contentType}) to ${defaultPath}`);
    }
  });

// ─── watch (realtime Trouter) ─────────────────────────────────────────────────

program
  .command("watch")
  .description("Stream realtime Teams events (messages, edits, typing, presence) over Trouter")
  .option("--conversation <id>", "Only emit events for one conversation ID")
  .option("--timeout <seconds>", "Stop after this many seconds", parseIntOption(1))
  .option("--once", "Exit after the first matching event")
  .option("--raw", "Include raw Trouter payload (with --json)")
  .action(async function (
    this: Command,
    cmdOpts: { conversation?: string; timeout?: number; once?: boolean; raw?: boolean },
  ) {
    const { session, opts } = makeSession(this);
    const ac = new AbortController();
    const onSig = () => ac.abort();
    process.once("SIGINT", onSig);
    process.once("SIGTERM", onSig);

    try {
      await watchEvents(session, {
        conversationId: cmdOpts.conversation,
        timeoutSeconds: cmdOpts.timeout,
        once: cmdOpts.once,
        includeRaw: cmdOpts.raw,
        signal: ac.signal,
        onStatus: (msg) => {
          if (!opts.json) console.error(style.dim(msg));
        },
        onEvent: (ev) => {
          if (opts.json) {
            console.log(JSON.stringify(ev));
          } else {
            console.log(formatWatchEvent(ev));
          }
        },
      });
    } finally {
      process.off("SIGINT", onSig);
      process.off("SIGTERM", onSig);
    }
  });

// ─── calendar: meetings, availability, create-meeting, transcript ─────────────

program
  .command("meetings")
  .description("List Teams/Outlook calendar meetings in a time window")
  .option("--start <iso>", "Window start (ISO 8601; defaults to start of today UTC)")
  .option("--end <iso>", "Window end (ISO 8601; defaults to start + --days)")
  .option("--days <n>", "Number of days from start when --end is omitted (1-62)", parseIntOption(1, 62), 7)
  .action(async function (
    this: Command,
    cmdOpts: { start?: string; end?: string; days: number },
  ) {
    const { session, opts } = makeSession(this);
    const start = cmdOpts.start ? parseSinceOrDate(cmdOpts.start, "future") : undefined;
    let end: Date | undefined;
    if (cmdOpts.end) {
      end = parseSinceOrDate(cmdOpts.end, "future");
    } else {
      const days = cmdOpts.days;
      const base =
        start ??
        new Date(
          Date.UTC(
            new Date().getUTCFullYear(),
            new Date().getUTCMonth(),
            new Date().getUTCDate(),
            0,
            0,
            0,
          ),
        );
      end = new Date(base.getTime() + days * 86_400_000);
    }

    const meetings = await new CalendarClient(session).listMeetings({ start, end });
    if (opts.json) {
      printJson({ meetings });
    } else {
      console.log(formatMeetings(meetings));
    }
  });

program
  .command("availability")
  .description("Check free/busy availability for one or more email addresses")
  .argument("<emails...>", "Attendee email addresses (up to 20)")
  .requiredOption("--start <iso>", "Window start (ISO 8601)")
  .requiredOption("--end <iso>", "Window end (ISO 8601, at most 14 days after start)")
  .action(async function (
    this: Command,
    emails: string[],
    cmdOpts: { start: string; end: string },
  ) {
    const { session, opts } = makeSession(this);
    const people = await new CalendarClient(session).findAvailability({
      attendees: emails,
      start: parseSinceOrDate(cmdOpts.start, "future"),
      end: parseSinceOrDate(cmdOpts.end, "future"),
    });
    if (opts.json) {
      printJson({ people });
    } else {
      console.log(formatAvailability(people));
    }
  });

program
  .command("create-meeting")
  .description("Create a Microsoft Teams meeting in your calendar and invite attendees")
  .requiredOption("--subject <title>", "Meeting title")
  .requiredOption("--start <iso>", "Start time (ISO 8601)")
  .requiredOption("--end <iso>", "End time (ISO 8601)")
  .requiredOption("--attendee <email>", "Attendee email address (repeatable)", collectList, [])
  .option("--description <text>", "Agenda or description")
  .option("--dry-run", "Show meeting payload without creating")
  .action(async function (
    this: Command,
    cmdOpts: {
      subject: string;
      start: string;
      end: string;
      attendee: string[];
      description?: string;
      dryRun?: boolean;
    },
  ) {
    const { session, opts } = makeSession(this);
    const result = await new CalendarClient(session).createMeeting({
      subject: cmdOpts.subject,
      start: parseSinceOrDate(cmdOpts.start, "future"),
      end: parseSinceOrDate(cmdOpts.end, "future"),
      attendees: cmdOpts.attendee,
      description: cmdOpts.description,
      dryRun: cmdOpts.dryRun,
    });
    if (opts.json) {
      printJson(result);
    } else if (result.dry_run) {
      console.log(style.yellow("Dry run (meeting not created):"));
      printJson(result.payload);
    } else {
      console.log(style.green("Meeting created."));
      if (result.id) console.log(`  id:   ${result.id}`);
      if (result.join_url) console.log(`  join: ${result.join_url}`);
    }
  });

program
  .command("transcript")
  .description("Fetch the recording transcript of a meeting by its meeting_chat_id")
  .argument("<meeting-chat-id>", "Meeting chat ID (from `teams meetings` or `teams chats`)")
  .action(async function (this: Command, meetingChatId: string) {
    const { session, opts } = makeSession(this);
    const transcript = await new TranscriptsClient(session).getTranscript(meetingChatId);
    if (opts.json) {
      printJson(transcript);
    } else {
      console.log(formatTranscript(transcript));
    }
  });

// ─── main ─────────────────────────────────────────────────────────────────────

function collectValueTakingFlags(cmd: Command, out = new Set<string>()): Set<string> {
  for (const opt of cmd.options) {
    if (opt.required || opt.optional) {
      if (opt.short) out.add(opt.short);
      if (opt.long) out.add(opt.long);
    }
  }
  for (const sub of cmd.commands) {
    collectValueTakingFlags(sub, out);
  }
  return out;
}

function configureCommandTree(cmd: Command, isJson: boolean): void {
  cmd.exitOverride();
  cmd.configureOutput({
    outputError: () => {},
    ...(isJson ? { writeErr: () => {} } : {}),
  });
  for (const sub of cmd.commands) {
    configureCommandTree(sub, isJson);
  }
}

async function main(): Promise<void> {
  const valueFlags = collectValueTakingFlags(program);
  const preParseJson = hasJsonFlagInArgv(process.argv.slice(2), valueFlags);
  configureCommandTree(program, preParseJson);

  try {
    await program.parseAsync(process.argv);
  } catch (err) {
    if (err instanceof CommanderError) {
      if (err.exitCode === 0) {
        return;
      }
      const isJson = Boolean(program.opts<GlobalOptions>().json) || preParseJson;
      if (err.code === "commander.help") {
        if (isJson) {
          console.error(
            JSON.stringify({
              error: "invalid_arguments",
              message: "No command specified. Run with --help for usage.",
            }),
          );
        }
        process.exit(err.exitCode || 1);
      }
      const cleanMessage = err.message.replace(/^error:\s*/i, "");
      if (isJson) {
        console.error(JSON.stringify({ error: "invalid_arguments", message: cleanMessage }));
      } else {
        console.error(`${style.red("error:")} ${cleanMessage}`);
      }
      process.exit(err.exitCode || 1);
    }

    const isJson = Boolean(program.opts<GlobalOptions>().json);
    const message = err instanceof Error ? err.message : String(err);
    const code =
      err instanceof AuthRequiredError
        ? "auth_required"
        : err instanceof TeamsApiError
          ? `http_${err.status}`
          : "error";

    if (isJson) {
      console.error(JSON.stringify({ error: code, message }));
    } else {
      console.error(`${style.red("error:")} ${message}`);
    }
    process.exit(1);
  }
}

await main();
