import { Action, ActionPanel, Icon, Keyboard, List } from "@raycast/api";
import { usePromise } from "@raycast/utils";
import { useState } from "react";
import { chatLink, isWebLink, messageLink } from "../lib/links";
import { readMessages } from "../lib/teams";
import { escapeMarkdown, messageMarkdown, messageSummary } from "../lib/text";
import { shortDateTime } from "../lib/time";
import { ComposeForm } from "./compose-form";
import { ErrorView } from "./error-view";
import { OpenInTeams } from "./open-in-teams";

const PAGE = 30;
const MAX_MESSAGES = 200;

export interface ConversationTarget {
  id: string;
  name: string;
  isChannel: boolean;
  /** Limits a channel to one thread. */
  threadRootId?: string;
  /** Starts at this message instead of the newest one. */
  upTo?: string;
}

export function Conversation({ target }: { target: ConversationTarget }) {
  const [limit, setLimit] = useState(PAGE);
  const { data, error, isLoading, revalidate } = usePromise(
    (max: number) =>
      readMessages({
        conversationId: target.id,
        threadRootId: target.threadRootId,
        // `--before` leaves out the message itself, and IDs are millisecond timestamps.
        before: target.upTo ? String(Number(target.upTo) + 1) : undefined,
        limit: max,
      }),
    [limit],
  );
  const canLoadMore = data !== undefined && data.length >= limit && limit < MAX_MESSAGES;

  return (
    <List
      isLoading={isLoading}
      isShowingDetail={Boolean(data?.length)}
      navigationTitle={target.name}
      searchBarPlaceholder={`Filter messages in ${target.name}`}
    >
      {error && !data ? <ErrorView error={error} onRetry={revalidate} /> : null}
      {data?.length === 0 ? <List.EmptyView icon={Icon.Bubble} title="No Messages" /> : null}
      {data?.map((message) => {
        const summary = messageSummary(message);
        const root = message.thread_root_id ?? target.threadRootId ?? message.message_id;
        return (
          <List.Item
            key={message.message_id}
            title={message.sender ?? "System"}
            subtitle={summary}
            keywords={summary.split(" ")}
            accessories={[{ text: shortDateTime(message.time) }]}
            detail={
              <List.Item.Detail
                markdown={`**${escapeMarkdown(message.sender ?? "System")}** · ${shortDateTime(message.time)}${message.edited_at ? " · edited" : ""}\n\n${messageMarkdown(message)}`}
              />
            }
            actions={
              <ActionPanel>
                <Action.Push
                  title={target.isChannel ? "Reply in Thread" : "Write Message"}
                  icon={Icon.Pencil}
                  target={
                    <ComposeForm
                      conversationId={target.id}
                      conversationName={target.name}
                      replyTo={
                        target.isChannel
                          ? { messageId: root, sender: message.sender, text: summary }
                          : undefined
                      }
                      onSent={revalidate}
                    />
                  }
                />
                {!target.isChannel && (
                  <Action.Push
                    title="Reply with Quote"
                    icon={Icon.Reply}
                    shortcut={{ modifiers: ["cmd", "opt"], key: "r" }}
                    target={
                      <ComposeForm
                        conversationId={target.id}
                        conversationName={target.name}
                        replyTo={{
                          messageId: message.message_id,
                          sender: message.sender,
                          text: summary,
                        }}
                        onSent={revalidate}
                      />
                    }
                  />
                )}
                <OpenInTeams
                  url={messageLink({
                    conversationId: target.id,
                    messageId: message.message_id,
                    isChannel: target.isChannel,
                    rootMessageId: root,
                  })}
                  shortcut={Keyboard.Shortcut.Common.Open}
                />
                <Action.CopyToClipboard
                  title="Copy Message"
                  content={message.text}
                  shortcut={Keyboard.Shortcut.Common.Copy}
                />
                {message.files
                  ?.filter((file) => isWebLink(file.link))
                  .map((file) => (
                    <Action.OpenInBrowser
                      key={file.link}
                      title={`Open ${file.name}`}
                      icon={Icon.Paperclip}
                      url={file.link}
                    />
                  ))}
                {canLoadMore && (
                  <Action
                    title="Load Older Messages"
                    icon={Icon.Clock}
                    shortcut={{ modifiers: ["cmd"], key: "l" }}
                    onAction={() => setLimit((n) => Math.min(n + 50, MAX_MESSAGES))}
                  />
                )}
                <Action
                  title="Refresh"
                  icon={Icon.ArrowClockwise}
                  shortcut={Keyboard.Shortcut.Common.Refresh}
                  onAction={revalidate}
                />
                {!target.isChannel && (
                  <Action.CopyToClipboard title="Copy Chat Link" content={chatLink(target.id)} />
                )}
              </ActionPanel>
            }
          />
        );
      })}
    </List>
  );
}
