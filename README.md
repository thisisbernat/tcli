# teams-cli

Microsoft Teams CLI built with TypeScript on Bun. No Azure app registration or tenant admin approval required — `teams` uses the Teams web app MSAL token mechanism.

> **Unofficial**, not affiliated with Microsoft. Uses the same web APIs as the Teams web app (`teams.cloud.microsoft`).

## How authentication works

1. `teams auth login` opens a Chromium browser window with an isolated profile (`~/.config/teams-cli/browser-profile/`) on `https://teams.cloud.microsoft/`.
2. Once signed in, `teams` extends the `msal.cache.encryption` session cookie to 90 days via CDP so restarts keep the AES-GCM cache key.
3. An in-page script reads MSAL entries from `localStorage` (unsealing AES-GCM + HKDF encrypted entries using the cookie), refreshes tokens via `login.microsoftonline.com/{tenant}/oauth2/v2.0/token`, and caches short-lived Bearer tokens locally (`~/.config/teams-cli/tokens.json`, `0600`).
4. Subsequent CLI commands call Teams APIs directly (Graph, IC3 chatsvc, CSA, Spaces, Substrate search, AMS, SharePoint, Trouter WebSocket) with zero browser startup. When a token expires, `teams` refreshes it silently in headless Chromium (or connects to an already-running browser via `--endpoint`).

## Install

Requires a Chromium-based browser (Chrome, Edge, Brave, Chromium, Vivaldi, or Arc).

### Homebrew (macOS & Linux)

```bash
brew install thisisbernat/tap/teams-cli
```

### From source (Bun)

Requires [Bun](https://bun.sh):

```bash
bun install
bun run install:local   # compiles standalone binary to ~/.local/bin/teams
```

Or run directly during development:

```bash
bun run src/cli.ts --help
```

## Usage

Every command supports `--json` for scripts and coding agents, plus `--tenant <id>` (guest orgs), `--endpoint <url>` (connect to an existing Chrome debug port), `--browser <path>`, `--profile <dir>`, and `-v/--verbose`.

### Authentication & Identity

```bash
teams auth login                       # Sign in via browser window
teams auth login --host my-server      # Sign in another machine over SSH (see below)
teams auth status                      # Check session & token cache health
teams auth token [graph|ic3|csa|spaces|calendar|substrate|presence]
teams auth logout [--keep-profile]     # Sign out (clear tokens & browser profile)
teams me                               # Show current user
```

#### Signing in a machine without a screen

`teams auth login --host <ssh-host>` signs in `teams` on another machine, such as a server, using a browser window on the one you run it from:

```bash
teams auth login --host me@my-server
```

Sign in to Microsoft in the window and answer **Yes** to "Stay signed in?". The other machine needs a Chromium-based browser, which runs headless there, and a version of `teams` with this feature. Both are checked before the window opens. If `teams` is installed somewhere unusual there, pass its path with `--host-teams <path>`.

- The window uses a temporary profile, so this is a new Microsoft session. The machine you run it from keeps its own.
- Only that session's Microsoft login cookies are sent, through SSH's standard input. They give access to your account, so use this only with machines you trust.
- The other machine replaces its current session only after the new one works. From then on it renews its own tokens, until Microsoft's sign-in expires (the command prints the date).

### Presence

```bash
teams presence                                # Show your presence and status message
teams presence set busy                       # available, busy, dnd, brb, away or offline
teams presence set dnd --message "Heads down" --expires 2h
teams presence set --message "In Lisbon this week"
teams presence clear [state|message]          # Back to automatic, and remove the message
```

### Chats, Channels & Messages

```bash
teams chats [--limit 50] [--unread]
teams channels [--team "Engineering"]
teams read <conversation-id> [--limit 30] [--before <msg-id>] [--thread <root-id>]
teams recent [--since 24h] [--limit 50] [--unread] [--kind chat,channel,meeting] [--cursor <c>]
teams search "release checklist" [--scope messages|all|people|chats|channels|files] [--in <conv-id>] [--from <user-id>] [--mentions-me] [--has-attachment] [--offset 0]
```

### Sending, Editing, Reacting & Media

```bash
teams send <conversation-id> "Deploy **done** 🚀"
echo "Multiline update" | teams send <conversation-id>
teams send <channel-id> "Notes" --subject "Weekly Sync"
teams send <channel-id> "Sounds good!" --reply-to <root-msg-id>
teams send <chat-id> "Hey @Jane Doe" --mention "<user-id>:Jane Doe" --image ./chart.png
teams send <chat-id> "Preview only" --dry-run

teams edit <conversation-id> <message-id> "Deploy **rolled back**" [--thread <root-id>] [--dry-run]

teams react <conversation-id> <message-id> "👍" [--thread <root-id>]
teams react <conversation-id> <message-id> "👍" --remove [--thread <root-id>]

teams image <conversation-id> <message-id> <image-id> [-o ./photo.png] [--thread <root-id>]
```

> `teams edit` works only on your own messages. It replaces the text and keeps the quoted reply, files, subject and images (moved after the text).

> When `-o/--output` is omitted on `teams image`, text mode writes `<image-id>.<ext>` into the current working directory, while `--json` returns base64 inline.

### Realtime Events

```bash
teams watch                                   # Stream live Teams events over Trouter
teams watch --conversation <id> --json        # NDJSON stream for one conversation
teams watch --once --timeout 30 --json --raw  # Wait for one event (include raw Trouter payload)
```

### Calendar, Availability & Transcripts

```bash
teams meetings [--days 7] [--start 2026-12-15T00:00:00Z] [--end 2026-12-22T00:00:00Z]
teams availability alice@example.com bob@example.com --start 2026-12-15T08:00:00Z --end 2026-12-15T18:00:00Z
teams create-meeting --subject "Release Review" --start 2026-12-15T10:00:00Z --end 2026-12-15T10:30:00Z --attendee alice@example.com --description "Go/no-go"
teams transcript <meeting-chat-id>
```

### Agent skill

[`skills/teams/SKILL.md`](skills/teams/SKILL.md) teaches a coding agent to drive `teams`: finding IDs, paging, error codes, and confirming before it sends anything. To use it with Claude Code, link it into your skills folder:

```bash
ln -s "$PWD/skills/teams" ~/.claude/skills/teams
```

### Raycast extension

[`raycast/`](raycast) is a Raycast extension for macOS that runs `teams` underneath: **Set Presence**, **Chats**, **Search Messages** and **Today's Meetings**. It isn't in the Raycast Store. With `teams` installed and signed in, load it from a checkout:

```bash
cd raycast
npm ci
npm run dev   # loads it into Raycast; stop it with Ctrl+C and the extension stays
```

After pulling changes to it, run `npm run dev` again.

### Environment Variables

- `TEAMS_CLI_CONFIG_DIR`: Override config directory (default: `$XDG_CONFIG_HOME/teams-cli` or `~/.config/teams-cli`).
- `TEAMS_CLI_ENDPOINT`: Default CDP endpoint URL (equivalent to `--endpoint`).
- `TEAMS_CLI_BROWSER`: Path or binary name of the Chromium browser (equivalent to `--browser`).
- `TEAMS_CLI_TENANT`: Default target tenant ID (equivalent to `--tenant`).

## License

[MIT](LICENSE)
