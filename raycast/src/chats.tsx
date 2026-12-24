import { Action, ActionPanel, Color, Icon, Keyboard, List } from "@raycast/api";
import { useCachedPromise } from "@raycast/utils";
import { ComposeForm } from "./components/compose-form";
import { Conversation } from "./components/conversation";
import { ErrorView } from "./components/error-view";
import { OpenInTeams } from "./components/open-in-teams";
import { chatLink } from "./lib/links";
import { listChats } from "./lib/teams";
import { oneLine } from "./lib/text";
import { shortDateTime } from "./lib/time";
import type { Chat } from "./lib/types";

const KIND_ICONS: Record<string, Icon> = {
  oneOnOne: Icon.Person,
  group: Icon.TwoPeople,
  meeting: Icon.Calendar,
  notes: Icon.Document,
};

function ChatItem({ chat, onRefresh }: { chat: Chat; onRefresh: () => void }) {
  return (
    <List.Item
      title={chat.title}
      subtitle={oneLine(chat.last_message_preview ?? "")}
      icon={{
        source: KIND_ICONS[chat.kind] ?? Icon.Bubble,
        tintColor: chat.unread ? Color.Purple : Color.SecondaryText,
      }}
      accessories={chat.last_message_at ? [{ text: shortDateTime(chat.last_message_at) }] : []}
      actions={
        <ActionPanel>
          <Action.Push
            title="Read Messages"
            icon={Icon.Bubble}
            target={<Conversation target={{ id: chat.id, name: chat.title, isChannel: false }} />}
          />
          <OpenInTeams url={chatLink(chat.id)} />
          <Action.Push
            title="Write Message"
            icon={Icon.Pencil}
            shortcut={Keyboard.Shortcut.Common.New}
            target={
              <ComposeForm
                conversationId={chat.id}
                conversationName={chat.title}
                onSent={onRefresh}
              />
            }
          />
          <Action.CopyToClipboard
            title="Copy Chat Link"
            content={chatLink(chat.id)}
            shortcut={Keyboard.Shortcut.Common.Copy}
          />
          <Action
            title="Refresh"
            icon={Icon.ArrowClockwise}
            shortcut={Keyboard.Shortcut.Common.Refresh}
            onAction={onRefresh}
          />
        </ActionPanel>
      }
    />
  );
}

export default function Command() {
  const { data, error, isLoading, revalidate } = useCachedPromise(listChats);
  const unread = data?.filter((chat) => chat.unread) ?? [];
  const read = data?.filter((chat) => !chat.unread) ?? [];

  return (
    <List isLoading={isLoading} searchBarPlaceholder="Filter your 100 most recent chats">
      {error && !data ? <ErrorView error={error} onRetry={revalidate} /> : null}
      <List.Section title="Unread">
        {unread.map((chat) => (
          <ChatItem key={chat.id} chat={chat} onRefresh={revalidate} />
        ))}
      </List.Section>
      <List.Section title="Recent">
        {read.map((chat) => (
          <ChatItem key={chat.id} chat={chat} onRefresh={revalidate} />
        ))}
      </List.Section>
    </List>
  );
}
