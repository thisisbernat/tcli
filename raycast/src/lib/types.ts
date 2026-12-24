/**
 * The parts of teams-cli's `--json` output this extension reads.
 * `tests/raycast.test.ts` in the repo root checks them against the CLI's own types.
 */

export interface Chat {
  id: string;
  title: string;
  kind: string;
  last_message_at?: string;
  last_message_preview?: string;
  unread: boolean;
}

export interface Channel {
  id: string;
  team: string;
  channel: string;
}

export interface Message {
  message_id: string;
  sender?: string;
  time: string;
  edited_at?: string;
  text: string;
  subject?: string;
  thread_root_id?: string;
  images?: { image_id: string }[];
  reactions?: { emoji: string; count: number }[];
  files?: { name: string; link: string }[];
  quote?: { sender?: string; text: string };
  cards?: string[];
}

export interface SearchHit {
  conversation_id: string;
  message_id: string;
  root_message_id?: string;
  time?: string;
  sender?: string;
  snippet: string;
  thread_type?: string;
}

export interface Meeting {
  id: string;
  title: string;
  start: string;
  end: string;
  all_day: boolean;
  organizer?: string;
  location?: string;
  join_url?: string;
  meeting_chat_id?: string;
  response?: string;
}

export interface Presence {
  availability: string;
  activity: string;
  manual_state?: { availability: string; expires_at?: string };
  status_message?: { text: string; expires_at?: string };
  out_of_office: boolean;
}
