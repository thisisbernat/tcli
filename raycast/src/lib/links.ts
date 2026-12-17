const TEAMS_WEB = "https://teams.microsoft.com";

export function chatLink(conversationId: string): string {
  return `${TEAMS_WEB}/l/chat/${encodeURIComponent(conversationId)}/0`;
}

export function messageLink(opts: {
  conversationId: string;
  messageId: string;
  isChannel: boolean;
  rootMessageId?: string;
}): string {
  const base = `${TEAMS_WEB}/l/message/${encodeURIComponent(opts.conversationId)}/${encodeURIComponent(opts.messageId)}`;
  if (opts.isChannel) {
    return `${base}?parentMessageId=${encodeURIComponent(opts.rootMessageId ?? opts.messageId)}`;
  }
  return `${base}?context=${encodeURIComponent(JSON.stringify({ contextType: "chat" }))}`;
}

/** Links in messages and invitations come from other people, so only web ones are opened. */
export function isWebLink(url: string): boolean {
  return /^https:\/\//i.test(url);
}

/** Turns a Teams web deep link into one the desktop app opens without a browser tab in between. */
export function desktopLink(url: string): string {
  return url.startsWith(`${TEAMS_WEB}/l/`) ? `msteams:${url.slice(TEAMS_WEB.length)}` : url;
}
