import { Action, ActionPanel, Color, Icon, Keyboard, List } from "@raycast/api";
import { useCachedPromise } from "@raycast/utils";
import { Conversation } from "./components/conversation";
import { ErrorView } from "./components/error-view";
import { OpenInTeams } from "./components/open-in-teams";
import { chatLink, isWebLink } from "./lib/links";
import { listMeetings } from "./lib/teams";
import { clockTime, groupMeetings, todayWindow } from "./lib/time";
import type { Meeting } from "./lib/types";

function MeetingItem({
  meeting,
  color,
  onRefresh,
}: {
  meeting: Meeting;
  color: Color;
  onRefresh: () => void;
}) {
  const time = meeting.all_day
    ? "All day"
    : `${clockTime(meeting.start)} – ${clockTime(meeting.end)}`;
  const joinUrl = meeting.join_url && isWebLink(meeting.join_url) ? meeting.join_url : undefined;
  return (
    <List.Item
      title={meeting.title}
      subtitle={meeting.organizer}
      icon={{ source: joinUrl ? Icon.Video : Icon.Calendar, tintColor: color }}
      accessories={[
        ...(meeting.response && meeting.response !== "Accepted" && meeting.response !== "Organizer"
          ? [{ tag: meeting.response }]
          : []),
        { text: time },
      ]}
      actions={
        <ActionPanel>
          {joinUrl && <OpenInTeams title="Join Meeting" url={joinUrl} />}
          {meeting.meeting_chat_id && (
            <>
              <Action.Push
                title="Read Meeting Chat"
                icon={Icon.Bubble}
                target={
                  <Conversation
                    target={{
                      id: meeting.meeting_chat_id,
                      name: meeting.title,
                      isChannel: false,
                    }}
                  />
                }
              />
              <OpenInTeams
                title="Open Chat in Teams"
                url={chatLink(meeting.meeting_chat_id)}
                shortcut={Keyboard.Shortcut.Common.Open}
              />
            </>
          )}
          {joinUrl && (
            <Action.CopyToClipboard
              title="Copy Join Link"
              content={joinUrl}
              shortcut={Keyboard.Shortcut.Common.Copy}
            />
          )}
          {meeting.location && (
            <Action.CopyToClipboard title="Copy Location" content={meeting.location} />
          )}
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
  // The window is part of the cache key, so yesterday's meetings never show as today's.
  const { start, end } = todayWindow();
  const { data, error, isLoading, revalidate } = useCachedPromise(listMeetings, [start, end]);
  const groups = groupMeetings(data ?? []);
  const sections = [
    { title: "Now", meetings: groups.now, color: Color.Green },
    { title: "Upcoming", meetings: groups.upcoming, color: Color.Purple },
    { title: "All Day", meetings: groups.allDay, color: Color.Blue },
    { title: "Earlier", meetings: groups.earlier, color: Color.SecondaryText },
  ];

  return (
    <List isLoading={isLoading} searchBarPlaceholder="Filter today's meetings">
      {error && !data ? (
        <ErrorView error={error} onRetry={revalidate} />
      ) : (
        <List.EmptyView
          icon={Icon.Calendar}
          title={isLoading ? "Loading Meetings…" : "No Meetings Today"}
        />
      )}
      {sections.map((section) => (
        <List.Section key={section.title} title={section.title}>
          {section.meetings.map((meeting) => (
            <MeetingItem
              key={meeting.id}
              meeting={meeting}
              color={section.color}
              onRefresh={revalidate}
            />
          ))}
        </List.Section>
      ))}
    </List>
  );
}
