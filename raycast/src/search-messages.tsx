import { Action, ActionPanel, Icon, List, Keyboard } from "@raycast/api";
import { useCachedPromise, usePromise } from "@raycast/utils";
import { useMemo, useRef, useState } from "react";
import { Conversation } from "./components/conversation";
import { ErrorView } from "./components/error-view";
import { OpenInTeams } from "./components/open-in-teams";
import { messageLink } from "./lib/links";
import { listChannels, listChats, searchMessages } from "./lib/teams";
import { oneLine } from "./lib/text";
import { shortDateTime } from "./lib/time";
import type { SearchHit } from "./lib/types";

const MIN_QUERY = 2;
const silent = { onError: () => {} };

/** Search hits carry only a conversation ID, so names come from the chat and channel lists. */
function useConversationNames(): Map<string, string> {
  const chats = useCachedPromise(listChats, [], silent);
  const channels = useCachedPromise(listChannels, [], silent);
  return useMemo(
    () =>
      new Map([
        ...(chats.data ?? []).map((chat) => [chat.id, chat.title] as const),
        ...(channels.data ?? []).map((c) => [c.id, `${c.team} / ${c.channel}`] as const),
      ]),
    [chats.data, channels.data],
  );
}

function isChannelHit(hit: SearchHit): boolean {
  return hit.thread_type === "space" || hit.thread_type === "topic";
}

export default function Command() {
  const [searchText, setSearchText] = useState("");
  const query = searchText.trim();
  const ready = query.length >= MIN_QUERY;
  const names = useConversationNames();
  const abortable = useRef<AbortController>(null);
  const { data, error, isLoading, revalidate } = usePromise(
    (text: string) => searchMessages(text, abortable.current?.signal),
    [query],
    { execute: ready, abortable },
  );
  const hits = ready ? data : undefined;

  return (
    <List
      isLoading={ready && isLoading}
      onSearchTextChange={setSearchText}
      searchBarPlaceholder="Search messages in all chats and channels"
      throttle
    >
      {ready && error ? (
        <ErrorView error={error} onRetry={revalidate} />
      ) : (
        <List.EmptyView
          icon={Icon.MagnifyingGlass}
          title={!ready ? "Search Teams Messages" : isLoading ? "Searching…" : "No Messages Found"}
        />
      )}
      {!error &&
        hits?.map((hit) => {
          const isChannel = isChannelHit(hit);
          const name =
            names.get(hit.conversation_id) ??
            (isChannel ? "Channel" : hit.thread_type === "meeting" ? "Meeting chat" : "Chat");
          const url = messageLink({
            conversationId: hit.conversation_id,
            messageId: hit.message_id,
            isChannel,
            rootMessageId: hit.root_message_id,
          });
          return (
            <List.Item
              key={`${hit.conversation_id}/${hit.message_id}`}
              title={oneLine(hit.snippet) || "(no text)"}
              subtitle={hit.sender}
              icon={isChannel ? Icon.Hashtag : Icon.Bubble}
              accessories={[
                { tag: name.length > 40 ? `${name.slice(0, 39)}…` : name, tooltip: name },
                ...(hit.time ? [{ text: shortDateTime(hit.time) }] : []),
              ]}
              actions={
                <ActionPanel>
                  <Action.Push
                    title={isChannel ? "Read Thread" : "Read up to This Message"}
                    icon={Icon.Bubble}
                    target={
                      <Conversation
                        target={{
                          id: hit.conversation_id,
                          name,
                          isChannel,
                          ...(isChannel
                            ? { threadRootId: hit.root_message_id ?? hit.message_id }
                            : { upTo: hit.message_id }),
                        }}
                      />
                    }
                  />
                  <OpenInTeams url={url} />
                  <Action.CopyToClipboard
                    title="Copy Message Link"
                    content={url}
                    shortcut={Keyboard.Shortcut.Common.Copy}
                  />
                </ActionPanel>
              }
            />
          );
        })}
    </List>
  );
}
