# tcli

Microsoft Teams CLI built with TypeScript on Bun. No Azure app registration or tenant admin approval required — `tcli` uses the Teams web app MSAL token mechanism.

> **Unofficial**, not affiliated with Microsoft. Uses the same web APIs as the Teams web app (`teams.cloud.microsoft`).

## How authentication works

1. `tcli auth login` opens a Chromium browser window with an isolated profile (`~/.config/tcli/browser-profile/`) on `https://teams.cloud.microsoft/`.
2. Once signed in, `tcli` extends the `msal.cache.encryption` session cookie to 90 days via CDP so restarts keep the AES-GCM cache key.
3. An in-page script reads MSAL entries from `localStorage` (unsealing AES-GCM + HKDF encrypted entries using the cookie), refreshes tokens via `login.microsoftonline.com/{tenant}/oauth2/v2.0/token`, and caches short-lived Bearer tokens locally (`~/.config/tcli/tokens.json`, `0600`).
4. Subsequent CLI commands call Teams APIs directly (Graph, IC3 chatsvc, CSA, Spaces, Substrate search, AMS, SharePoint, Trouter WebSocket) with zero browser startup. When a token expires, `tcli` refreshes it silently in headless Chromium (or connects to an already-running browser via `--endpoint`).

## Install

Requires a Chromium-based browser (Chrome, Edge, Brave, Chromium, Vivaldi, or Arc).

### Homebrew (macOS & Linux)

```bash
brew install thisisbernat/tap/tcli
```

### From source (Bun)

Requires [Bun](https://bun.sh):

```bash
bun install
bun run install:local   # compiles standalone binary to ~/.local/bin/tcli
```

Or run directly during development:

```bash
bun run src/cli.ts --help
```

## Usage

Every command supports `--json` for scripts and coding agents, plus `--tenant <id>` (guest orgs), `--endpoint <url>` (connect to an existing Chrome debug port), `--browser <path>`, `--profile <dir>`, and `-v/--verbose`.

### Authentication & Identity

```bash
tcli auth login                       # Sign in via browser window
tcli auth status                      # Check session & token cache health
tcli auth token [graph|ic3|csa|spaces|calendar|substrate|presence]
tcli auth logout [--keep-profile]     # Sign out (clear tokens & browser profile)
tcli me                               # Show current user
```

### Chats, Channels & Messages

```bash
tcli chats [--limit 50] [--unread]
tcli channels [--team "Engineering"]
tcli read <conversation-id> [--limit 30] [--before <msg-id>] [--thread <root-id>]
tcli recent [--since 24h] [--limit 50] [--unread] [--kind chat,channel,meeting] [--cursor <c>]
tcli search "release checklist" [--scope messages|all|people|chats|channels|files] [--in <conv-id>] [--from <user-id>] [--mentions-me] [--has-attachment]
```

### Sending, Reacting & Media

```bash
tcli send <conversation-id> "Deploy **done** 🚀"
echo "Multiline update" | tcli send <conversation-id>
tcli send <channel-id> "Notes" --subject "Weekly Sync"
tcli send <channel-id> "Sounds good!" --reply-to <root-msg-id>
tcli send <chat-id> "Hey @Jane Doe" --mention "<user-id>:Jane Doe" --image ./chart.png
tcli send <chat-id> "Preview only" --dry-run

tcli react <conversation-id> <message-id> "👍"
tcli react <conversation-id> <message-id> "👍" --remove

tcli image <conversation-id> <message-id> <image-id> -o ./photo.png
```

### Realtime Events

```bash
tcli watch                                   # Stream live Teams events over Trouter
tcli watch --conversation <id> --json        # NDJSON stream for one conversation
tcli watch --once --timeout 30 --json        # Wait for one event
```

### Calendar, Availability & Transcripts

```bash
tcli meetings [--days 7] [--start 2026-12-15T00:00:00Z] [--end 2026-12-22T00:00:00Z]
tcli availability alice@example.com bob@example.com --start 2026-12-15T08:00:00Z --end 2026-12-15T18:00:00Z
tcli create-meeting --subject "Release Review" --start 2026-12-15T10:00:00Z --end 2026-12-15T10:30:00Z --attendee alice@example.com --description "Go/no-go"
tcli transcript <meeting-chat-id>
```

## License

[MIT](LICENSE)
