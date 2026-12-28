# microsoft-teams-mcp

MCP server for **Microsoft Teams** — list every chat and channel you are in,
read any of them by id or name, pull everything you have not read yet,
read your Activity feed, fetch inline images, and — each one confirmed by you first — post messages
and reactions, using your signed-in browser session.

> This project was developed and is maintained by AI (Claude Code). Use at your
> own discretion.

**No calendar tools.** Creating, moving or editing meetings (time, attendees,
show-as, reminders, recurrence) is done in Outlook — the Teams calendar is
Outlook's calendar — with the Outlook MCP's `outlook_create_event`
(`teamsMeeting: true`) / `outlook_update_event`; use `teams_find_meeting_chat`
to go from an event to its chat.

## How it works

Chats and channels are read through Teams' own **chat-service REST API**
(`https://teams.cloud.microsoft/api/chatsvc/<region>/v1`). The server needs a
bearer token for it, and the only place one exists is your signed-in
`teams.cloud.microsoft` tab: through the
[fetchproxy](https://github.com/chrischall/fetchproxy) browser bridge it
captures the `Authorization` header off a request the Teams web app makes to
its chat service — **once**. From then on every call is a plain server-side
request; the token is cached in `~/.microsoft-teams-mcp/token.json` for its
~23h lifetime (so a restart needs no browser), and a 401 re-captures once and
replays. `teams.microsoft.com` (the old host) is not supported.

So **chats and channels no longer need to be open in the browser** — any of
them can be read by id or name, and listing covers every chat, not just the
ones the sidebar shows. To capture a token, an idle tab is not enough: click
into any chat so Teams calls its chat service.

### Token capture timing (read this if a call says it could not get a token)

A capture reads the header off the **next** matching request the Teams page
makes **while the capture is waiting** — the bridge has no "recently seen"
request to fall back on. So clicking into a chat *before* a call starts never
counts: the click has to land within the capture window (`TEAMS_CAPTURE_TIMEOUT`,
default 30 s) **after** the call starts. Every capture error says exactly that,
with the real window length, and names the step that failed with a stable code:

| Code | Step that failed | Next step |
| --- | --- | --- |
| `token_bridge_not_approved` | The ContextMint Bridge has not approved this server (or this capture) yet | Approve `microsoft-teams-mcp` in the extension popup, then retry |
| `token_bridge_unreachable` | No browser with the bridge extension is connected | Open that browser and check the extension is connected, then retry |
| `token_no_tab` | The bridge found no signed-in Teams tab | Open and sign in to `teams.cloud.microsoft`, then retry and click into a chat while it waits |
| `token_no_request_seen` | The window closed with no matching request (the bridge cannot tell an idle tab from a missing one); the error says how long it waited and when the previous token expired | Retry, and within the window click into any chat (search token: run a search in the Teams search box) |
| `token_token_rejected` | A freshly captured token was still refused | Reload the Teams tab (sign in again if asked), then retry and click while it waits |
| `token_capture_failed` | Anything else (e.g. a header too short to be a token) | As the message says |

Three things make the window easier to hit:

- **Progress while waiting.** When the client asked for progress (claude.ai
  sends a `progressToken`), a capture reports "Waiting for the Teams tab: click
  into any chat now (25s left)" every 5 s, so a client that shows progress gives
  you the chance to act in time.
- **A Teams tab opened for you (local installs).** On a local install, as a
  chat-service capture starts the server opens `https://teams.cloud.microsoft/`
  in your default browser (or the one `TEAMS_BROWSER` names — set it to the
  browser the bridge runs in, e.g. `Microsoft Edge`); a loading Teams page lists
  its chats through the chat service at once, inside the window, with no click
  needed. At most one tab per 10 minutes; `TEAMS_OPEN_TEAMS_TAB=false` turns it
  off. Never on a hosted install (the browser is not on the server's machine),
  and not for the search token (only a search you run makes that request).
- **`teams_token_status`.** Reports which tokens are held and until when without
  touching the browser — check it before a write. With `wait: true` it primes a
  token that is not held, waiting up to 120 s: start it, then click into a chat
  (or, with `token: "substrate"`, run a search in the Teams search box).

**The Activity feed comes from the same API.** It is a chat-service
conversation of its own (`48:notifications`), so `teams_list_activity` reads
it like any chat — no Activity view (or any view) needs to be open, and
nothing reads the page. The bridge is used for one thing only: capturing the
token.

By default nothing here marks anything read. Reading a chat through this
server leaves your Teams unread badges exactly as they were — unless you ask
for it: `teams_mark_read`, or `mark_read: true` on `teams_list_messages`
/ `teams_list_unread_messages`, moves your read marker forward. The writes —
`teams_send_message`, `teams_edit_message`, `teams_delete_message`, `teams_react`, marking read, renaming a group chat
or adding and removing its members (`teams_rename_chat`,
`teams_add_chat_members`, `teams_remove_chat_members`), and starting a
new chat (`teams_create_chat`, `teams_create_group_chat`) — go through the same
chat-service API and change nothing until you confirm (see
[Writes](#writes)).

## Pairing

The bridge remembers a pairing only for the exact set of domains it approved,
and approving a grant replaces the stored list of header captures. So all of
this server's captures (chat service, SharePoint, Substrate search, meeting
recaps) declare the **same** scope: the three domains `teams.cloud.microsoft`,
`sharepoint.com` and `substrate.office.com`, plus the chat-service, search and
meeting-recap captures and one
capture per SharePoint host the server has already captured from (usually just
your own OneDrive host — see [SharePoint file download](#sharepoint-file-download)). Each capture
still reads only the one header it needs. The SharePoint hosts are remembered
in `~/.microsoft-teams-mcp/bridge-scope.json` (beside the SharePoint token
cache; not written with `TEAMS_TOKEN_CACHE=false`) once a capture from them
succeeds.

Up to 0.7, each capture declared only its own domain, so the bridge asked to
pair again (or to update its grants) whenever the server moved between chats,
search and files. Upgrading from 0.7 asks to pair **once** more, for the
combined scope; after that it stays paired. Upgrading to the release that added
`teams_get_meeting_recap` asks once more, because the recap capture
(`teams.cloud.microsoft/api/mcps/*`) is new to that scope.

If you run the bridge in more than one browser or browser profile, each one is a
different extension identity, and the server trusts only the one it paired
with. Keep the bridge enabled in the browser you pair with (or re-pair
deliberately with `FETCHPROXY_TRUST_NEW_EXTENSION=1` after switching browsers).

## SharePoint file download

A **shared file** in a chat or channel is not in Teams' own object store
(where inline images live) — it is in **SharePoint**, which does not accept the
chat-service token. So `teams_get_attachment` captures a **separate SharePoint
token** and fetches the file through SharePoint's `v2.1` shares API, then
downloads the pre-signed link it returns (with no token attached).

Two things follow from that:

- **One pairing covers it.** Every capture this server makes — chat service,
  SharePoint and search — declares the same ContextMint Bridge scope: the domains
  `teams.cloud.microsoft`, `sharepoint.com` and `substrate.office.com`, and the
  same list of header captures. So approving `microsoft-teams-mcp` once covers
  all three, and moving between chats, files and search never asks again (see
  [Pairing](#pairing)). The very first download asks once to grant the capture
  from your OneDrive host.
- **One token serves every SharePoint host.** The SharePoint token is captured
  from a request your Teams tab makes to your own OneDrive host
  (`<tenant>-my.sharepoint.com`), and SharePoint accepts it on every host of the
  tenant: colleagues' OneDrives in other regions and team sites alike. So you
  never need to open a file in Teams before downloading it. The first download,
  and the first after the short-lived token expires, may need you to reload a
  signed-in Teams tab (the requests it makes while loading are what the token
  is read from); after that the token is cached until it expires. If the bridge
  has not yet granted a SharePoint host, the download says so: approve the
  pending scope update for `microsoft-teams-mcp` in the ContextMint Bridge
  popup (no need to remove or re-pair it) and retry.
- **A file your account cannot open** (SharePoint answers 403) comes back as
  metadata and its open link rather than failing.

`ref` matches an attachment ignoring case, and a file without its extension
(`report` finds `report.csv`); a name that matches two attachments is refused
with both listed. `save: true` writes the attachment to a fresh file in the
same folder `teams_export_messages` uses — `TEAMS_OUTPUT_DIR`, else
`~/Downloads/microsoft-teams-mcp` — and returns its `path` instead of the
contents (a download link on a hosted install, whose disk you cannot reach).

## Substrate search

`teams_search_messages` searches the way the Teams search box does: through
**Microsoft Substrate** (`POST https://substrate.office.com/searchservice/api/v2/query`).
Substrate does not accept the chat-service token either, so search captures a
**third token** — off the request the Teams tab makes to
`substrate.office.com/searchservice/*` when you run a search there — and caches it
in `~/.microsoft-teams-mcp/substrate-token.json`. As with the other two, it is
read only from the request header, never from page storage.

- **No separate pairing.** Search is part of the one bridge scope every capture
  declares (see [Pairing](#pairing)), so the pairing that reads chats covers it.
- **Run a search in Teams once — while the call waits.** The token is read off
  the Teams tab's own search request, so the first search may need you to type
  anything into the Teams search box and press Enter **after** the call starts
  and within the capture window (`TEAMS_CAPTURE_TIMEOUT`, default 30s); a search
  run before the call does not count. `teams_token_status` with `wait: true`
  and `token: "substrate"` primes it with a 120 s window instead. The token
  (about 1.4 hours) is cached with its expiry in
  `~/.microsoft-teams-mcp/substrate-token.json` and reused — across restarts —
  until it is within 5 minutes of expiring.
- **It falls back to scanning.** In the default `mode: "auto"`, when no Substrate
  token can be captured or the search fails, the tool scans recent conversations
  instead (`source: "scan"`, with `fallback` saying why), and does not wait on
  another capture for 10 minutes. `mode: "substrate"` fails instead;
  `mode: "scan"` never touches Substrate.

- **It also finds people.** `teams_add_chat_members`,
  `teams_remove_chat_members`, `teams_create_chat` and `teams_create_group_chat` use the same token to look a person up in your
  organisation's directory (Substrate's people suggestions) when a name is not
  in your chats, or when you pass an email address. A lookup is an explicit
  request, so it always tries a fresh capture rather than honouring the
  10-minute cooldown below. `teams_get_profile` reads the profile card from the
  same people suggestions (job title, department, office, company, chat
  address; city and manager when the directory includes them) — Teams' own
  card reads its extended fields from the Loki/Delve profile service, which
  would need another token on another host and a re-pair, so this server does
  not. `sender_email` on `teams_list_messages` / `teams_export_messages` uses
  the same lookup.
- **Presence is best-effort.** `teams_get_profile`'s `include_presence` asks
  the presence service behind the Teams host
  (`teams.cloud.microsoft/ups/<TEAMS_CHATSVC_REGION>/v1/presence/getpresence/`)
  with the chat-service token — no new token or pairing. If that token is not
  accepted there, the lookup still returns the cards with a `presence_error`.
- **It does not re-capture in a loop.** If a freshly captured token is still
  refused (401), the same 10-minute cooldown applies, so `auto` goes straight
  to the scan instead of waiting on the bridge every call.

> **Verified live 2026-10-12.** A token captured off the Teams tab's own
> search request (it lives about 1.4 hours) was replayed from Node against
> read-only queries such as `deploy`. Confirmed: the request body (`cvid`, `logicalId`
> and a `scenario` are required; the sort is `{ Field: "Time", SortDirection:
> "Desc" }`), that no header beyond the bearer is needed, the response fields
> (conversation in `ClientThreadId`, a channel root in `ClientConversationId`'s
> `;messageid=`, the message id in `InternetMessageId`, sender name and SMTP
> address but no MRI, a plain-text `Preview` of at most ~255 characters, an
> approximate `Total`), paging by `from`/`size` (up to 200), and that
> `conversation` and `since` can be sent server-side as `ClientThreadId:"…"`
> and an unquoted `sent>=…`. `from` stays client-side: Substrate's own `from:`
> matches word prefixes, not "display name contains". A redacted response is
> in `tests/fixtures/substrate-query-response.json`.

## Meeting recaps

`teams_get_meeting_recap` reads what a meeting's **Recap** tab shows, from the
service that tab uses: the Meeting Collab Platform Service
(`GET https://teams.cloud.microsoft/api/mcps/<region>/collab/readcollabobject/V2/…`).
That service accepts neither the chat-service token nor the Substrate one, so
recaps use a **fourth token**, captured off the request the Teams tab makes
when you open a meeting chat's Recap tab, and cached in
`~/.microsoft-teams-mcp/recap-token.json` (it lives about an hour).

- **Open a Recap tab once.** The first recap, and the first after the token
  expires, may need you to open any meeting chat's Recap tab in Teams while the
  capture waits (`TEAMS_CAPTURE_TIMEOUT`, default 30s).
- **One recap per occurrence.** The meeting is found from the chat's own
  thread (organizer, tenant and the calendar `iCalUid`); a recurring
  meeting's occurrence is that id with its date written in. Without `date`,
  the tool reads the chat for the days a call or recording happened and
  returns the newest of those (up to 5 tried) whose recap holds anything.
- **AI notes are reported, not read.** When Teams made Intelligent Recap AI
  notes, the result says so (`ai_summary`). Their text is a per-user file that
  Teams shows only to licensed users; reading it for anyone else was refused
  (403) live, so the tool does not try.

> **Verified live 2026-11-10** against 40 meeting chats: the URL and token
> above, the occurrence id (bytes 16–19 of the `iCalUid` = year, month, day),
> an empty `resources` list for an occurrence with nothing recorded, and the
> resource types `Recording`, `TranscriptV2`, `transcript`, `notes`,
> `AttendanceReport`, `MeetingChat`, `MeetingStage` and `AISummary`. A
> redacted response is in `tests/fixtures/recap-collab-object.json`. The
> region (`us`) is the one this tenant used; set `TEAMS_MCPS_REGION` if yours
> differs.

## Install

```sh
npm i -g @chrischall/microsoft-teams-mcp
```

Requires the **ContextMint Bridge** browser extension and `@fetchproxy/cli`,
on a matching major version. Install the bridge from
[its releases page](https://github.com/nullnet-app/contextmint-bridge/releases):
in Chrome, Edge or another Chromium browser, unzip the chrome zip and load it
unpacked (`chrome://extensions` or `edge://extensions` → Developer mode → Load
unpacked) until its Chrome Web Store listing is public. On macOS, Safari uses
the ContextMint Bridge app (App Store; until that listing is public, the same
releases page). If the bridge's browser is not your default browser, set
`TEAMS_BROWSER` to it so the tabs this server opens land there.

ContextMint Bridge is the fetchproxy browser extension under its new name,
from the same maintainer — fetchproxy's own README
(https://github.com/chrischall/fetchproxy#extension) points to it. Its source
is public at https://github.com/nullnet-app/contextmint-bridge: build it
yourself, or check a release zip against the `.sha256` file published beside
it (`shasum -a 256 -c contextmint-bridge-chrome-<version>.zip.sha256`).

```sh
npm i -g @fetchproxy/cli
```

The first call prints an 8-digit pair code (`XXXX-XXXX`) to approve in the
ContextMint Bridge popup; the grant persists.

### Install in opencode

opencode reads MCP servers from `opencode.json` (project) or
`~/.config/opencode/opencode.json` (global):

```json
{
  "mcp": {
    "servers": {
      "teams": {
        "type": "local",
        "command": ["npx", "-y", "@chrischall/microsoft-teams-mcp"]
      }
    }
  }
}
```

### Configuration

Everything is optional — by default the token is captured from your browser.

| variable | purpose |
| --- | --- |
| `TEAMS_ACCESS_TOKEN` | A chat-service bearer token (the JWT itself) to use instead of capturing one. Never re-captured from the browser: when Teams rejects it, replace it. |
| `TEAMS_DISABLE_FETCHPROXY` | `true` to never capture from the browser (then `TEAMS_ACCESS_TOKEN` is required). |
| `TEAMS_CHATSVC_REGION` | Chat-service region in the API path. Defaults to `amer`. |
| `TEAMS_CHATSVC_BASE` | Full override for the API base (default `https://teams.cloud.microsoft/api/chatsvc/<region>/v1`). |
| `TEAMS_CAPTURE_TIMEOUT` | Seconds to wait for the Teams tab to issue a chat-service request. Defaults to `30`. The bridge deadline is derived from it (window + 15s). |
| `TEAMS_TOKEN_CACHE` | `false` to keep the captured token in memory only. Defaults to on. |
| `TEAMS_OPEN_TEAMS_TAB` | `false` to never open the Teams web app in a browser tab when a chat-service token capture starts. Defaults to on for a local install: a capture only sees a request the Teams page makes while it waits, and a freshly loading Teams tab makes one at once, so `https://teams.cloud.microsoft/` opens in your default browser (or `TEAMS_BROWSER`) at most once per 10 minutes. Never on a hosted install. |
| `TEAMS_OPEN_SIGNIN_TAB` | `false` to never open a shared file's link in a browser tab. Defaults to on: when a shared SharePoint file is on a host the browser has no session for (it gets SharePoint's sign-in page), the file's link opens once per host in your default browser (or `TEAMS_BROWSER`) so the browser signs in there, and the download is retried for up to 30s. The tab is left open. Local installs only. |
| `TEAMS_BROWSER` | The browser those tabs open in: the one the ContextMint Bridge runs in, when it is not your default browser (e.g. Edge at work). On macOS an app name (`Microsoft Edge`, `Google Chrome`); on Windows/Linux the browser's executable (full path, or a name on `PATH` such as `microsoft-edge`). Unset: the system default browser. Local installs only. |
| `TEAMS_UPLOAD_DIRS` | Folders (separated by `:`; `;` on Windows) that `attachments` may read local files from. Defaults to your home folder and the OS temp folder (where agent tools such as opencode stage files). Hidden files and folders, directories and symlinks are refused either way. Local installs only. |
| `TEAMS_ONEDRIVE_HOST` | Your OneDrive host (e.g. `contoso-my.sharepoint.com`), where files attached in a chat are uploaded. Defaults to the OneDrive host of a SharePoint host the server already knows (one a shared file was fetched from); set it if a send says it cannot tell which OneDrive to use. |
| `TEAMS_TOKEN_FILE` | Where the captured token is cached. Defaults to `~/.microsoft-teams-mcp/token.json`. |
| `TEAMS_RECAP_TOKEN_FILE` | Where the captured meeting-recap token is cached. Defaults to `~/.microsoft-teams-mcp/recap-token.json`. `TEAMS_TOKEN_CACHE=false` keeps it in memory too. |
| `TEAMS_MCPS_REGION` | The region in the meeting-recap API path (`teams.cloud.microsoft/api/mcps/<region>`). Defaults to `us`. |
| `TEAMS_SUBSTRATE_TOKEN_FILE` | Where the captured Substrate search token is cached. Defaults to `~/.microsoft-teams-mcp/substrate-token.json`. `TEAMS_TOKEN_CACHE=false` keeps it in memory too. |
| `TEAMS_SHAREPOINT_TOKEN_FILE` | Where the captured SharePoint token (one for every SharePoint host, used to download shared files) is cached. Defaults to `~/.microsoft-teams-mcp/sharepoint-tokens.json`. `TEAMS_TOKEN_CACHE=false` keeps them in memory too. |
| `TEAMS_LINK_PATTERNS` | Auto-link ticket keys in `format: "markdown"` messages. A JSON array of `{"pattern": "<regex>", "url": "<URL>"}` entries, where `$0` (and `$1`…) in the URL is the match (URL-encoded) — e.g. `[{"pattern":"(DATA\|MSC)-[0-9]+","url":"https://example.atlassian.net/browse/$0"}]`. A key becomes `[KEY](url)` outside code spans, code blocks, existing links and URLs, and not inside a longer word; the preview's `html` shows it. Unset means off; a malformed value is an error naming it. |
| `TEAMS_TIME_ZONE` | Default IANA time zone (e.g. `America/New_York`) for the `tz` argument of `teams_list_messages` and `teams_list_unread_messages`: each message then carries `time_local` (ISO 8601 with offset) next to its UTC `time`. Unset means no `time_local` unless `tz` is passed; a name `Intl` does not know is reported as an error. |
| `TEAMS_OUTPUT_DIR` | Folder `teams_export_messages` (and `teams_get_transcript` with `save`, and `teams_get_attachment` with `save`, for a file over 10 MiB, or for the original of a converted PDF, workbook or deck) writes into (each export gets its own timestamped subfolder). Defaults to `~/Downloads/microsoft-teams-mcp`. When set, a per-call `dest` must lie inside it; when unset, `dest` must be under `~/Downloads`, `~/Documents` or `~/Desktop`. |
| `TEAMS_EXPORT_DIRS` | Extra folders (separated by ':' on macOS/Linux, ';' on Windows) that a per-call dest of teams_export_messages / teams_get_attachment (save) may be inside, beside the defaults. Unset TEAMS_OUTPUT_DIR also allows the OS temp folder and any git checkout or worktree under your home folder (never a hidden folder inside one, and a checkout inside a hidden folder only when it is a linked worktree). |
| `TEAMS_MAX_DOWNLOAD_BYTES` | Largest shared file `teams_get_attachment` downloads, in bytes (a file over 25 MiB is saved to `TEAMS_OUTPUT_DIR`, or returned as a link when hosted, rather than read into the result). Defaults to 1 GiB locally; a call's `max_bytes` overrides it. Hosted installs default to 100 MiB and return a download link. |
| `TEAMS_WS_PORT` | fetchproxy concentrator port. Unset, the bridge uses `FETCHPROXY_WS_PORT` if set, else `37149`, the fleet-wide shared port. |
| `FETCHPROXY_WS_HOST` | Bind interface for the bridge (default `127.0.0.1`; a literal IP only, anything else is ignored). Keep on loopback — it exists for ONE topology: a hosted child in its own network namespace. |
| `FETCHPROXY_IDENTITY_DIR` | Where to store the long-term fetchproxy identity keypair (default `~/.fetchproxy/identity/`; an absolute path only, anything else is ignored). Exists for a host that runs a separate child per caller, so they can share one identity. |

## Tools

- `teams_list_conversations` — every chat you are in (1:1, group and meeting chats,
  not just the visible sidebar, plus your `48:notes` self-chat as kind
  `self` when Teams lists it), favorites and pinned chats first, then most
  recent activity first: id, kind,
  title, unread hint, ISO-8601 last-activity time, last-message preview and
  sender. `unread_only` (exact — see below), `since_days` (with
  `unread_only`; default 14), `older_unread` (with `unread_only`; lists what
  `since_days` left out — see below), `query` (title, a participant's name, or the
  last-message preview), `search_messages`,
  `since` / `until` (ISO 8601 date-times: keep chats whose last activity is
  at or after / at or before them; a chat with no last activity is left out
  when either is given), `sort` and `limit` (default 50, max 500; keeps the
  head of the sort order). `sort` is `activity` (default — favorites, pinned,
  then most recent; with `unread_only`, most recent), `activity_only` (most
  recent first, ignoring favorites and pinned) or `title` (alphabetical,
  case-insensitive — this titles every untitled chat in the listing before
  `limit` applies, so it reads more than the other orders). A group chat with no topic is titled after
  who is in it — `Group chat: <the first three recent senders other than
  you, sorted by name>` plus `+N` for more — rather than after whoever posted last,
  so chats that share a last sender stay distinguishable, and a chat keeps
  its title when someone different posts next. The title is built from
  who wrote, not the member list, so it stays stable; it reads up to 30 recent messages (one small page) of each such
  chat returned (four at a time, cached until a new message arrives) and
  names the people who wrote in them; the title changes only when that set
  of people does. If the read fails, the chat keeps its last-sender title.
  `participants` is separate from the title: since 0.15.2 it is every named
  member of the chat's own member list, sorted by name (see
  `participants_source`), for titled and untitled chats alike — no longer the
  recent senders in title order; an untitled chat whose members cannot be read falls
  back to its recent senders as `participants_source: "recent_senders"`.
  Every other tool that returns a conversation names it the same way: the
  Activity feed's `where`, an attachment's caption, search hits, read errors,
  and the conversation a send, reaction or mark-read targets. A 1:1 is titled by the
  other person (its id names them) and carries them as its one
  `participants` entry — read from their recent messages when you sent the
  last one, `(1:1 chat)` if they wrote nothing recently. `query` matches such
  chats by their participants, never by the made-up `Group chat:` or
  `(1:1 chat)` titles, so `group` or `chat` does not hit every untitled chat.
  With a `query`, every row carries `match_reason` — the first of `id` (an
  exact id), `title`, `team`, `participant` (an untitled chat's participant,
  including a 1:1's other person) or `message` that applies. `message` means
  the query was found in what was said, not in what the chat is called: by
  default only the last-message preview the listing already carries is
  checked (no extra reads). `search_messages: true` (needs `query`) also
  reads the last 50 messages of every chat no name or preview matched, four
  at a time, and returns the ones where a message a person wrote contains
  the query, with the newest such message as `matched_message` (`id`,
  `time`, `sender`, `text` cut to a window around the match). It is one read
  per chat, so narrow a large listing with `since` / `until` or
  `unread_only`; chats whose read failed are counted in
  `messages_not_searched`.

  **Who is in each chat** comes from the chat's own member list — the one
  `teams_add_chat_members` changes — for titled and untitled group chats and
  meeting chats alike, not from the title. Each row carries
  `participants_available`. When `true`: `participants` (the names of everyone
  but you, sorted), `participants_source: "members"`, `member_count` (you
  included) and `participants_unnamed` (members with no known name — the
  member list is MRIs only, so names come from the chat's recent senders, your
  1:1s and the listing's last senders, never guessed). When `false`:
  `participants_reason` says why (the read failed, the listing passed its cap,
  or `participants: false`), and an untitled chat keeps its recent senders as
  `participants` with `participants_source: "recent_senders"`. To stay fast,
  a listing reads member lists only for the group and meeting chats it
  returns, at most 20 per call (four at a time; one member read plus one
  30-message page each), cached until the chat has a new message — adding or
  removing someone posts one, so a cached list is never stale. A 1:1 and the
  self-chat need no read. `participants: false` skips the member reads.
  Conversations the chat service marks favorite or pinned carry
  `favorite: true` / `pinned: true` and lead the plain listing (favorites,
  then pinned); `unread_only` keeps most-recent-first order but carries the
  flags. Note the new Teams **Favorites section for chats** is kept by a
  different Teams service this MCP does not read, so a chat you put there is
  not flagged (verified live 2026-10-10) — the flags mostly reflect favorited
  channels and pinned conversations. A chat you muted in Teams carries
  `muted: true`.
- `teams_list_channels` — every channel you are in, by team then
  title, with the same fields — favorite and pinned channels first, flagged
  as in `teams_list_conversations`. Channels you have hidden in Teams are listed
  after the rest with `hidden: true`, and left out of `unread_only` unless
  `include_hidden` is set. `unread_only`, `include_hidden`, `since_days`
  (with `unread_only`; default 14), `query` (channel or team name, or the
  last-message preview; each match carries `match_reason`, as in
  `teams_list_conversations`) and
  `limit` (default 50, max 500).
- `teams_list_messages` — read any chat or channel by id or name,
  oldest first. Every message carries `webUrl`
  (`https://teams.microsoft.com/l/message/<conversationId>/<messageId>?…`; copy it
  whole, as Teams needs the query to open the message) and a
  thread reply `replyToId`; a pasted message link (with or without its
  `?context=…`) is accepted as `conversation` and the result adds
  `linked_message_id`. `kind` (`oneOnOne`, `group`, `channel`, `meeting`) narrows
  a name to that kind of conversation and `pick: "mostRecent"` reads the newest
  match instead of returning candidates. Deleted messages are flagged
  `deleted: true` (with `deletedAt`); those with no text are left out unless
  `include_deleted: true` (`deleted_hidden` counts them). A channel's
  conversation, and every `errors` entry, carries `teamName`, `teamId` and
  `channelName`, and `matched_by` where a name matched, so two channels called
  General can be told apart. In full format its `conversation` says who is in it, as a
  `teams_list_conversations` row does (`participants`,
  `participants_available`, `member_count`, `participants_unnamed`, or
  `participants_reason` — a channel's members are its team's roster, which
  this server cannot list). Each message has its sender, `senderMri` (the sender's MRI, `8:orgid:…` — pass it
  to `teams_get_profile`), time (UTC, ISO 8601), text, subject, edited/deleted
  flags and attachments. `sender_email: true` (full format only) also adds
  `senderEmail`, looked up in your organisation's directory once per sender
  (by that exact MRI, never a namesake) and cached in memory for an hour; a
  sender the directory does not list gets none, and if the directory cannot be
  asked, `sender_email_error` says why while the messages still come back. A formatted message also carries `content_html` —
  its body as sanitised HTML (bold, italic, lists, links, code, quotes,
  headings, tables and @mention spans; every other tag and attribute
  dropped) — and any message with them carries `mentions`
  (`[{mri, displayName}]`, who was @mentioned) and `links`
  (`[{href, text}]`, each link with the text it was shown as). A plain
  message has none of the three: its `text` says everything. In `text` a
  numbered list keeps its numbers (`1. `, `2. `) and a bulleted one its `- `.
  A channel comes back as threads (root post + replies) AND, in `full` and
  `compact`, as a flat `messages` list — roots and replies in time order,
  each with `thread_root_id` (a root's own id) — so reading `messages` works
  the same for a chat and a channel. Every result has `message_count` (the
  messages read); a window with nothing in it says `message_count: 0` and
  `messages: []`, never an absent key. A channel read with `since` and
  `format: "compact"` looks like
  `{ conversation, unread_count, message_count: 4, messages: [{ id, time, sender, text, thread_root_id }, …], threads: [{ root, replies }, …], next_cursor, … }`.
  A thread whose root post is older than the window (a reply came in after
  `since`, `limit` or `after_message_id` cut the read) still shows its root:
  it is fetched by id and marked `outside_window: true` — context only: in
  `threads` but not in the flat `messages`, not counted in `unread_count` or
  `message_count` and never the `next_cursor`.
  Up to 25 roots are fetched per call (shared by every conversation it
  reads, newest threads first); one past that, or one that cannot be
  fetched, is `{ id, missing: true }`.
  `unread_only`, `since` (ISO 8601), `limit` (default 50, max 500, newest
  kept) and `tz` (an IANA time zone such as `America/New_York`, default
  `TEAMS_TIME_ZONE`), which adds `time_local` — the same instant in that zone,
  ISO 8601 with its offset — next to each message's `time`. Message text is
  never truncated, and a table's cells are separated by ` | `, one row per
  line. The resolved `conversation` carries `match_reason` (`id`, `title`,
  `team` or `participant`); a name never resolves by what was said in a
  chat, since `teams_send_message` and `teams_react` name their target the
  same way. An ambiguous name is not an error here: the result is
  `{ambiguous: true, query, match_count, candidates, hint}` — up to 10
  candidates, each with `id`, `title`, `kind`, `team` (channels),
  `lastActivity` and `match_reason` — and no messages, so you can read again
  by one candidate's id (`teams_send_message` and `teams_react` still refuse
  an ambiguous name outright, since a write never guesses); an
  untitled group chat can be named by one of its participants, and a 1:1 by
  the other person (this, and the same naming in `teams_send_message` /
  `teams_react`, titles every untitled chat first).
  `48:notes` — or the name `notes` / `self` — is your notes self-chat.
  `after_message_id` returns only messages newer than that id (the read
  stops at the first message at or before it, alongside `unread_only`,
  `since` and `limit`); every result carries `next_cursor` — the newest
  returned message's id, or the `after_message_id` you passed when nothing
  is new — so passing it back as `after_message_id` reads only what arrived
  since. `after_message_id` takes message ids only: to read what
  `teams_list_changed_conversations` counted, pass that row's `after_message_id`, not its
  `next_cursor`. See [Cursors](#cursors-only-what-is-new). `from` pages
  oldest first from a UTC time instead — see
  [Paging from a time](#paging-from-a-time).
  `format` sets how much comes back: `full` (default, everything above),
  `compact` (each message only `id`, `time`, `time_local`, `sender`, `text`,
  plus `subject` when set — no reactions, attachments or edited/deleted
  flags — and the conversation only `id`, `kind`, `title`, `team`) or
  `summary` (no messages: `message_count`, `newest_time` and, for a channel,
  one `{ root_id, subject, reply_count, newest_time }` per thread, with
  `root_outside_window: true` or `root_missing: true` for a root from
  outside the window).
  `conversation` may also be an array of up to 20 ids or names: the result
  is then `{ conversations: [...], errors, fetched_at }`, one single-read
  result per conversation (the other arguments apply to each), read four at
  a time; an ambiguous name takes its place in `conversations` as the same
  `{ambiguous: true, query, match_count, candidates, hint}` object a single
  read returns, one that cannot be resolved or read is listed in `errors`
  with its reason (and, once it resolved, its `id`, `title`, `kind`, `team`
  and `participants`), and the rest still come back. A single string returns
  exactly the shape above.
  By default it does not mark anything read; `mark_read: true` also moves
  your read marker up to the newest message returned (never backwards;
  `outside_window` roots do not count) and reports `marked_read` — a write,
  so it asks you to confirm first. With an array, each conversation read is
  marked up to its own newest message, and one confirmation covers them all.
  It never marks a message you were not given: `mark_read` with
  `format: "summary"` is refused (`compact` is fine), and when `limit` or
  `since` cut off unread messages older than those returned, that
  conversation's marker stays put and it reports
  `marked_read: { skipped: "truncated" | "since", hint }` (a `limit` that cut
  only messages you had already read still marks). An empty read, or an
  `after_message_id` with nothing new, marks nothing (`marked_read: false`).
- `teams_list_unread_messages` — every unread message across your chats and channels,
  grouped by conversation, most recent first (or, with `from`, one
  oldest-first list across them all — see
  [Paging from a time](#paging-from-a-time)). Each conversation carries
  `message_count` and, like `teams_list_messages`, a channel's unread posts
  both flat (`messages`, each with `thread_root_id`) and as `threads`.
  Filter by `kinds` (`chat`,
  `channel`, `meeting`, `oneOnOne`) or `query` (title, channel or team
  name, an untitled chat's participant name, or the last-message preview —
  each conversation then carries `match_reason`, as in `teams_list_conversations`);
  `per_conversation_limit`
  (default 50) and `max_conversations` (default 20 returned with their
  messages — the rest are named, with their `unread_count`, in
  `more_unread_conversations`). Hidden channels are left out unless
  `include_hidden`; chats you muted in Teams (`muted: true`) are left out
  unread and counted in `muted_skipped` unless `include_muted`. Only
  conversations with unread messages from the last `since_days` (default 14,
  max 3650) are returned; older ones are counted in `older_unread_skipped`,
  and `older_unread: true` also lists them (see below). An untitled group chat or 1:1 is titled after
  its participants, as in `teams_list_conversations` — in `conversations`, in
  `more_unread_conversations` and in `errors`. By default it does not mark
  anything read; `mark_read: true` also moves the read marker of each
  conversation returned with its messages (not `more_unread_conversations`)
  up to its newest unread message returned, and reports `marked_read` per
  conversation (with `mark_read_warning` when that move failed). One
  confirmation covers every move. It never marks a message you were not
  given: `mark_read` with `format: "summary"` is refused (`compact` is
  fine), a conversation `per_conversation_limit` cut keeps its marker and
  reports `marked_read: { skipped: "truncated", hint }`, and `outside_window`
  roots never count. `tz` (default
  `TEAMS_TIME_ZONE`) adds each message's `time_local`, as in
  `teams_list_messages`. A channel's unread replies come grouped under
  their root post; a root you had already read is fetched and marked
  `outside_window: true` (not unread, not counted), up to 25 per call as in
  `teams_list_messages`, else `{ id, missing: true }`. `cursors` — `{ "<conversation id>": "<message id>" }`
  — returns, per conversation, only unread messages newer than its cursor
  (each read stops at the later of the read marker and the cursor; a
  conversation with nothing past its cursor is left out). Each returned
  conversation carries `next_cursor`, and the result carries `next_cursors`:
  the cursors you passed, updated with every returned conversation's
  `next_cursor` — pass it back as `cursors` next time.
  `format` (`full`, `compact` or `summary`) trims each conversation as in
  `teams_list_messages`; every format keeps the conversation `id`,
  `unread_count` and `next_cursor`.
- `teams_list_changed_conversations` — which chats and channels got new messages since a
  cursor: counts, not messages. Each changed conversation comes back with its
  summary, `new_message_count` (real messages only — call recordings and other
  system events, and deleted messages, are not counted),
  `new_from_others_count`, `newest_time` and, for a channel, `threads`: one
  `{ root_id, new_root, new_reply_count }` per thread the new messages landed
  in, including a thread whose root post is older than the cursor, and
  `after_message_id` — the value to pass to `teams_list_messages` as
  `after_message_id` to read exactly the messages counted (a message id is
  its arrival ms, so this is the cursor time written as an id). Without
  `cursor` it looks back 24 hours. `next_cursor` is an opaque token (base64url
  of `{"t": <epoch ms>}`; `cursor` also takes a plain ISO 8601 time) — pass it
  back to see only what arrived since. It is at-least-once: a conversation can
  come back twice, but none is skipped, and it stays put when a read failed
  (`errors`). `kinds` and `include_hidden` filter as in `teams_list_unread_messages` —
  use the same ones with a cursor as the call that returned it; `limit`
  (default 50, max 200) caps the conversations returned, the rest are named in
  `more_conversations` (each with its `after_message_id` too). Then read what
  changed with `teams_list_messages`, handing on the row's
  `after_message_id` — **not** `next_cursor`, which is a time token that only
  `teams_list_changed_conversations` accepts (`teams_list_messages` rejects it, and
  `teams_list_changed_conversations` rejects a message id). `view: "brief"`
  answers lines instead, inside the untrusted-data envelope as
  `data: string[]`, one per changed conversation —
  `title — <newest ISO time | no date> — <n> new, <m> from others`, at most
  120 characters, plus `-- none` when nothing is new and `-- error: …` when
  some conversations could not be read — the shape mcp-host's context
  groups read (this is the work group's canonical *what's new*):

  ```jsonc
  // first call: the last 24 hours
  teams_list_changed_conversations({})
  // → { since, total_new_messages: 5, conversations: [
  //      { conversation: { id: "19:…@thread.tacv2", kind: "channel", title: "Design", … },
  //        new_message_count: 3, new_from_others_count: 3, newest_time: "…",
  //        after_message_id: "1791728801361",
  //        threads: [{ root_id: "1791803726629", new_root: false, new_reply_count: 2 }, …] }, … ],
  //    next_cursor: "eyJ0IjoxNzkxODE1MjAxMzYxfQ", next_cursor_time: "…", fetched_at }
  // read the messages it counted in one conversation: hand on the row's after_message_id
  teams_list_messages({ conversation: "19:…@thread.tacv2", after_message_id: "1791728801361" })
  // later: only what arrived since — next_cursor goes back to teams_list_changed_conversations only
  teams_list_changed_conversations({ cursor: "eyJ0IjoxNzkxODE1MjAxMzYxfQ" })
  ```

  A channel reply moves only the listing's `lastUpdatedMessageId` (its
  `lastMessage` stays on the newest root post), so that is what nominates a
  channel; each conversation is then read newest *change* first down to the
  cursor, since an old message edited after it is served ahead of new ones.
  A hidden channel's listing entry stops moving altogether, so with
  `include_hidden` every hidden channel is read.
- `teams_search_messages` — find messages by text across your chats and
  channels, newest first: each hit names its conversation (id, title, kind,
  team) and carries the message's id, ISO-8601 time, sender, `fromMe` (scan
  only), plain text, subject and `replyTo` (a channel reply's root) — read it in context
  with `teams_list_messages`. `conversation` narrows to one chat or
  channel (id or name, as in `teams_list_messages`), `from` to senders
  whose display name contains it, `since` (ISO 8601)
  sets how far back to look, `limit` caps the hits (default 25, max 200;
  `total_hits` and `truncated` say when there were more), and `sort:
  "relevance"` ranks subject and whole-phrase matches above the newest. `query`
  also takes the Teams search box operators `is:Messages`, `from:`, `in:`,
  `after:` and `before:` (dates in UTC; `before:` excludes its own day); any other
  `word:value` is refused — quote it to search for the text. Each hit has a
  `webUrl` that opens it in Teams. `source` says which path answered:
  - `"substrate"` (the default, `mode: "auto"`) — Teams' own search through
    [Microsoft Substrate](#substrate-search): matched the way the Teams search
    box matches (words ANDed with stemming, so `deploy` also finds
    "deployed"; `"quoted phrases"`; `OR`), across all of your conversations
    rather than the most recent ones, and all of your history unless `since` is
    given (`substrate.since` is then `null`). `conversation` and `since` are sent to
    Substrate itself; `from` and `before:` are applied to what it returns, 50 results a page,
    up to 10 pages. Its text is Substrate's plain-text preview of the message
    (at most ~255 characters), so every hit is marked `excerpt: true`, and its
    hits carry no `fromMe` (Substrate does not say who you are on a hit).
    `substrate` reports the pages read and how many results the filters
    dropped. A conversation missing from your listing is named by its id.
  - `"scan"` — when Substrate is unavailable or fails (`fallback` says why,
    how to fix it and what was covered), or with `mode: "scan"`. `warnings`
    list what the scan left out. Every word of `query`, or another form of it
    (`reviews` finds `review`), must appear in the text, subject, links,
    attachment names, or the channel and team name (any order, ignoring case; `"quoted words"` match as a phrase); the
    `max_conversations` (default 100, max 500) most recently active
    conversations with activity since the cutoff (default 30 days ago) are read back to it, four at
    a time, and `scan` reports how many were read, how many the window or the
    cap left out, and any read only partly (1,000 messages each). Live, 100
    conversations took about 15 seconds — narrow with `conversation` or
    `since` when you can. Channels hidden in Teams are skipped unless named;
    deleted messages and system events never match.

  `mode: "substrate"` uses only Substrate and fails rather than falling back.
- `teams_get_attachment` — one attachment of a message: an inline image is
  returned as the image itself; a shared file is downloaded from SharePoint and
  returned as its contents — an image as the image, anything else as an embedded
  resource carrying the bytes. `save: true` writes it to a fresh file under
  `TEAMS_OUTPUT_DIR` (else `~/Downloads/microsoft-teams-mcp`) and returns its
  `path` instead; `dest` saves into that folder instead (a git worktree's inbox, say; same
  allowed folders as an export's `dest`), and a file already saved there with the same
  name and bytes is not saved again: its `path` comes back with `alreadySaved: true`.
  An inline image is saved the same way (`<ref>.jpg`, `.png`, …). A hosted server that
  can neither save nor make a link says so instead of returning the contents. When
  `TEAMS_OUTPUT_DIR` is set, only it and `TEAMS_EXPORT_DIRS` are allowed as `dest`.
  `ref` matches ignoring case, and a file without its extension.
  A shared file over 25 MiB is never read into the result: it is downloaded
  **once** and handed over unconverted, with a `note` — saved to that folder on
  a local install, a download link on a hosted one — up to `max_bytes`
  (default 1 GiB local, 100 MiB hosted, or `TEAMS_MAX_DOWNLOAD_BYTES`); past
  that the call fails with an error naming the size and the limit. A hosted
  install no longer has the browser download a file it cannot read.
  Shared-file download uses a separate, short-lived SharePoint token that serves
  every SharePoint host, so the first download may need
  [your Teams tab reloaded](#sharepoint-file-download) to capture it; a
  file your account cannot open, or one that could not be fetched, comes back as
  metadata and its open link instead of failing. An **image SharePoint refuses
  you but Teams shows in the chat** comes back as the preview Teams shows of it in the chat, at full
  size, read from Teams' own image store with the chat-service token: the caption
  has `content_source: "preview"`, `width`, `height` and `original_unavailable`
  (why the file was refused), `content_available` stays `false`, and `save` names it
  `<name> (Teams preview).<ext>`. The original is always tried first, and the preview is used only
  after a 403; if it cannot be read, `preview_error` says why. On a local install, a file on
  a SharePoint host the browser has not signed in to yet opens its link in a
  browser tab — the default browser, or `TEAMS_BROWSER` — (once per host; the tab is left open, `TEAMS_OPEN_SIGNIN_TAB=false`
  turns it off) and the download is retried. The caption names the
  conversation beside its id (`title`, plus `participants` for an untitled
  chat), titled as `teams_list_conversations` titles it.

  A shared **PDF, Excel workbook (.xlsx/.xlsm) or PowerPoint deck (.pptx)** is
  also read for you, since a hosted client can only show the model images —
  `convert` picks how:

  | `convert` | PDF | Workbook | Deck |
  | --- | --- | --- | --- |
  | `auto` (default) | Markdown (`## Page N`), plus page images when it has little text (a scan) | one CSV per sheet | per-slide Markdown (title, text, tables, speaker notes) plus its embedded pictures |
  | `text` | Markdown only, never page images | as `auto` | as `auto` |
  | `images` | page images only | as `auto` | as `auto` |
  | `none` | no conversion: the file is handed over as above | | |

  The converted blocks come first, fenced by an untrusted-content header that
  counts them (the file's text is someone else's, like any message), then the
  caption, whose `converted` lists `format`, `count` (pages / sheets / slides),
  the `parts` returned and any `notes` (what was cut or skipped — text is capped
  at 200 KiB and images at 8 MiB, never silently). The original is still handed
  over — a download link when hosted, a saved file (`path`) on a local install —
  but never inlined beside its conversion. On a local install every converted
  read saves a fresh copy of the original to the download folder
  (`TEAMS_OUTPUT_DIR`, else `~/Downloads/microsoft-teams-mcp`), never
  overwriting, so reading the same file twice leaves two copies. A file that
  will not convert (corrupt, say) is handed over as before, with the reason in
  `conversion_error`. `save: true` skips conversion: it asks for the file
  itself. Page images need the native `@napi-rs/canvas` package, installed with
  the npm package; where it is missing (the `.mcpb` bundle ships no
  `node_modules`) a PDF comes back as text with a note saying page images are
  unavailable.
- `teams_list_activity` — the Activity feed (the bell icon), newest first:
  mentions (including @team / @everyone), reactions, replies, meeting
  notices and missed calls across every chat and channel. Each row has its
  time (ISO 8601), `kind` (`mention`, `reaction`, `reply`, `meeting`, `call`
  or `other`) with Teams' raw type/subtype, whether you have seen it, who
  did it, where (`conversation_id`, `title`, `type`, and `team` /
  `participants` when known), the `message_id` and a plain-text preview. The
  feed carries no name for an untitled group chat or 1:1, so `title` is
  taken from the conversations listing and titled as `teams_list_conversations` titles
  it (one listing read plus cached title reads for the rows returned; if that
  fails the feed's own topic stands in) — pass `where.conversation_id` to
  `teams_list_messages` to read it in context. Filter with
  `unread_only`, `kinds` and `since_days` (default 14, max 3650); `limit`
  (default 50, max 200). Read from the chat service, so the Activity view
  does not need to be open; it never marks anything read (`teams_mark_read`
  marks chats and channels read, not the Activity feed).
- `teams_find_meeting_chat` — from an Outlook calendar event to its Teams
  meeting chat, so you can read or post in it (`teams_list_messages`,
  `teams_send_message`) or get its recap and transcript
  (`teams_get_meeting_recap`, `teams_get_transcript`). Pass at least one of:
  `join_url` (the event's Teams join link — a classic
  `…/l/meetup-join/19%3ameeting_…%40thread.v2/…` link names the chat directly
  and is confirmed with one thread read; a short `…/meet/<id>?p=…` link is
  matched against the join link each meeting chat stores; hosts
  `teams.microsoft.com`, `teams.cloud.microsoft`, `teams.live.com`; a Safe
  Links wrapper is refused — pass the link inside it), `ical_uid` (the event's
  iCalUId; an occurrence of a recurring meeting matches its series' chat, as
  the two differ only in the instance-date bytes 16–19) or, as a fallback,
  `subject` (a substring of the meeting subject or chat title) with an
  optional `date` (YYYY-MM-DD; a recurring series matches any day from its
  start). Without a classic link, meeting chats active within `since_days`
  (default 180) are searched newest first — from the meeting JSON the
  conversation listing carries when it does, else by reading up to 100 chat
  threads, 4 at a time — and `scanned` says how many and whether that bound
  (`capped`) cut it short. Returns `found: true` with `conversation`
  (`id`, `kind`, `title`), `meeting` (`subject`, `recurring`, `seriesStart`,
  `joinUrl`, `iCalUid`), `matched_by` (`join_url_thread_id`, `join_url`,
  `ical_uid_exact`, `ical_uid_series` or `subject`) and `next` (the calls to
  make with the chat's id); several matches come back as `ambiguous: true`
  with `candidates`, never guessed; none is `found: false` with what was
  scanned — a meeting chat exists only once someone joins or posts, and an
  invitee who never opened it may not be a member. Read-only.
- `teams_get_meeting_recap` — what a meeting's Recap tab shows, from its
  meeting chat (`conversation`: the chat's id or a substring of its title):
  `recap.recordings` (start, end, `duration`, play `url`), `recap.transcripts`
  (start and duration — read the text with `teams_get_transcript`),
  `recap.notes` (the Loop meeting-notes link), `recap.attendance_reports`,
  `recap.files` (shared in the meeting chat, or on stage such as a whiteboard:
  `shared_in`), `recap.ai_summary` (whether Teams made AI notes; their text is
  not read) and `recap.other` (any type not listed). Sections with nothing are
  left out. For a recurring meeting, `date` (YYYY-MM-DD, the UTC day it met)
  picks the occurrence; by default the newest day the chat shows a call on
  that has a recap is returned as `occurrence`, with `series` (what belongs to
  the whole series, e.g. files shared across it) and `other_occurrences`
  (other call days, newest first). Uses its own token (see
  [Meeting recaps](#meeting-recaps)). Read-only.
- `teams_get_profile` — a colleague's profile card, as Teams shows it:
  `displayName`, `mri`, `email`, `chatAddress`, `jobTitle`, `department`,
  `officeLocation`, `city`, `company` and `manager` (each absent when the
  directory does not say). `person` is an email address, a chat address (UPN),
  an MRI or a name (`"Last, First"` or `"First Last"`), or an array of up to 50.
  The result is `{ profiles: [...] }`, one per person in order, each with
  `status` `found` (+ `profile`), `ambiguous` (+ `candidates`, up to 10 cards —
  a name several people share is never guessed; pass one's email or MRI),
  `not_found` or `error` (+ `hint`). `include_presence: true` also returns
  `presence: [{ mri, availability, activity, lastSeen, timeZone, localTime }]`
  for the people found — beside the cards, fetched only when asked, never
  stored; if presence cannot be read, `presence_error` says why and the cards
  still come back. Uses the directory token (see
  [Substrate search](#substrate-search)). Read-only.
- `teams_get_chat_members` — who is in one chat (a group chat, titled or not,
  a meeting chat or a 1:1), from its own member list: `members` (`mri`,
  `role`, `name`, `email` when the directory gives one, `you` for you, `bot: true`
  for a bot or app MRI `28:…`),
  `member_count`, `participants` and `participants_unnamed`. `person` (one or
  up to 20 MRIs, emails or names) checks who is in it before you @-mention
  them: each check is `in_chat: true` (with the matching members), `false`, or
  `"unknown"` with a hint when a member has no known name — never a guessed
  `false`. Unnamed members are looked up in the directory by default (up to
  50, batched and cached; `resolve_names: false` skips it; needs the Substrate
  search token, as `teams_get_profile` does — without it they stay unnamed and
  `directory_error` says why). A
  channel answers `participants_available: false` with `participants_reason`.
  The send preview already warns when a mention's person is not a member of
  the chat (`mention_notes`, `in_conversation: false`). Read-only.
- `teams_get_transcript` — the transcript of a recorded Teams meeting, read from
  its meeting chat (`conversation`: the chat's id or a substring of its title).
  It reads **Teams' own copy** of the transcript — the one the meeting's Recap
  tab shows — from Teams' object store with the chat-service token, so it works
  **even when the organizer turned transcript download off** (only the
  OneDrive copy is locked then). No SharePoint token or extra pairing is
  involved. Returns the newest transcribed recording unless `recording_id`
  names another, with `recording` (`recording_id`, time, `duration`,
  `play_url`), `speakers`, `cue_count`, `other_recordings` (newest first, up to
  20) and `transcript`: `format: "text"` (default — one line per speaker turn,
  `[hh:mm:ss] Name: words`) or `"vtt"` (the WebVTT as Teams serves it). A
  transcript over 200,000 characters is cut short (`truncated: true`).
  `save: true` writes `<meeting>-<time>.vtt` and `.txt` instead, like
  `teams_export_messages` (a fresh folder under `dest` → `TEAMS_OUTPUT_DIR` →
  `~/Downloads/microsoft-teams-mcp` locally; a zip behind a signed link on a
  hosted install), and returns where. The newest 2,000 messages of the chat are
  searched for recordings; an older one is fetched by its `recording_id`. Teams' copy expires after some weeks (verified: about
  four): an expired transcript is an error naming that, never a silent switch
  to another recording.
- `teams_list_recordings` — every transcribed meeting recording posted since a
  time, across all chats and channels, oldest first, so a sync finds new
  transcripts without trying each chat. `since` (required) and `until` (default
  now) are ISO 8601 times (no zone means UTC); `limit` defaults to 200 (max
  1,000, oldest kept). Each of `recordings` has `conversation` (its id), `title`,
  `kind`, `team` (a channel's), `recording_id`, `time`, `recording_title`,
  `duration` and `play_url`: pass `conversation` and `recording_id` unchanged to
  `teams_get_transcript`. `time` is when Teams posted the recording, after the
  meeting ended. One posted before `since` but changed after it is listed too,
  with `posted_before_since: true` and `changed_time`, since its transcript may
  be new (or someone only reacted to it). A recording with no transcript yet is
  left out. To sync, pass a `since` an hour or so before the previous call's
  `fetched_at` and dedupe on `recording_id`. Nothing is cut silently:
  `truncated` names the conversations `limit` cut, `incomplete` those with over
  20,000 messages since then (`read_back_to` says how far the read got), `errors` those
  whose read failed, `skipped_unreachable` counts those gone or no longer
  readable, and `hidden_channels_not_read` the hidden channels that
  `include_hidden: true` would read. Uses only the chat-service token. Read-only.
- `teams_export_messages` sync fields: `after` (exclusive) / `after_message_id` take the
  previous result's `newest` (`{ time, message_id }`) so a sync never re-exports
  the last message it has; `attachments_unsaved` lists every attachment named but
  not saved (`conversation`, `message_id`, `ref`, `name`, `reason`);
  `attachments_previews` lists each image whose original was refused and that was
  saved only as its Teams preview (the same fields, with `name` the saved path, plus
  `bytes`, `width` and `height`); each entry of
  `errors` has the conversation `id` and `title` and `retryable` (false for a
  403/404). `dest` may be inside a git checkout or worktree under your home
  folder, the OS temp folder, or a `TEAMS_EXPORT_DIRS` folder.
- `teams_export_messages` — bulk-export chats and channels to files, so thousands of
  messages can be archived or searched with shell tools without any of them
  entering the conversation: the result is only a manifest (where the files
  are, each file's size and record count, counts, the time span, errors,
  `has_more` / `cursor`), never a message. One file per conversation, named
  after it (`<title>-<8-char id hash>.jsonl`; an untitled group chat is named
  after its participants), plus `manifest.json`. JSONL by default — a header
  record (`{"_export": {...}}`: source, account, time, arguments, the
  conversation, and a note that the content is untrusted third-party text),
  then one record per message, oldest first, each carrying its conversation's
  `id`, `kind`, `title`, `team` (channels) and `participants` (chats: the
  people seen writing, other than you), the sender's `senderMri` (and, with
  `sender_email: true`, `senderEmail`, looked up as for `teams_list_messages`;
  jsonl only — `sender_email` with `format: "markdown"` is refused)
  and the message's `content_html`,
  `mentions` and `links` when it has them — or `format: "markdown"` for readable
  transcripts, channels threaded under their root posts, a formatted message
  rendered as Markdown (bold, italic, lists, links with their text, code,
  quotes, tables, mentions as `@name`). `conversations`
  (ids or names, one or an array; omit for every conversation), `kinds`
  (`chat`, `channel`, `meeting`), `since` / `until` (by arrival; default all
  history), `tz`. Each call stops at `max_items` messages (default 5000, max
  50000) or `budget_seconds` (default 90, max 600); with `has_more: true`, pass
  the `cursor` back (alone, or with `max_items` / `budget_seconds`) to continue
  the SAME export — on disk into the same folder, a conversation split across
  calls continuing in `<name>.part-0002.jsonl` beside its first file (and
  `manifest.part-0002.json`). The budget is checked between conversations
  and between pages of a read: a long read past it is dropped and redone by
  the next call (except the first conversation of a call, which always
  finishes, so every call makes progress). Conversations are exported in id
  order, and the cursor holds only the id to go on from (so it stays short
  however many conversations remain): the next call re-lists conversations
  from there, so a conversation that first appears between calls is in this
  export only if its id sorts after that point. An export of named
  `conversations` instead keeps the ids they resolved to, so a resume never
  resolves the names again. A
  rejected credential, rate limiting that
  outlasts three backed-off retries, or a Teams-side failure stops the call
  early with a cursor, keeping what was written (re-authenticate and resume);
  a conversation that cannot be read (403/404) is listed in `errors` and
  skipped. Where the files go depends on the install: a local (stdio) install
  writes a fresh folder under `dest` → `TEAMS_OUTPUT_DIR` →
  `~/Downloads/microsoft-teams-mcp` and returns **absolute local paths**; a
  hosted install (mcp-host sets `MCP_BLOB_BASE_URL` and
  `MCP_BLOB_SIGNING_KEY`) uploads one zip per call and returns a signed
  download link that expires after an hour (`url_expires_at`). With
  `attachments: true` it also saves each message's inline images and shared
  files (SharePoint, up to 25 MB each; four downloads at a time) under
  `attachments/<8-char conversation hash>/<message id>-<name>` in the same
  folder or zip, and each message's record lists them by that relative path
  (Markdown transcripts link them); an attachment that cannot be fetched — a
  file your account cannot open, a SharePoint host with no token yet, one too
  large — is listed with `skipped` and the reason instead, and never fails the
  export (`counts.attachments` / `counts.attachments_skipped`). An image SharePoint
  refuses you but Teams shows in the chat is saved as `<name> (Teams preview).<ext>`: its record
  has `content_source: "preview"` and `preview_path` rather than `path`
  (`counts.attachments_previews`). Never marks
  anything read.
- `teams_token_status` — whether the chat-service and Substrate (search /
  directory) tokens are held, where (`memory`, `disk cache`,
  `TEAMS_ACCESS_TOKEN`), `expires_at` and `minutes_remaining`, and the last
  capture (with its `token_*` code when it failed) — without touching the
  browser, so it is the check to run before a write. `wait: true` primes one
  token (`token`, default `chat_service`) when it is not held, waiting up to
  `wait_seconds` (default and maximum 120) and reporting progress: start it,
  then click into a chat (or run a search, for `substrate`). A failed prime is
  reported in the result (`error`, `next_step`), not as a tool error. Never
  returns a token.
- `teams_healthcheck` — resolves the token the way every tool does
  (capturing one on a cold start) and probes the chat service with one
  conversations listing. Reports where the token came from and when it
  expires (both `null` when no token is held, e.g. after a failed capture)
  and how many conversations the listing returned — never the token.

**Write** (each asks you to confirm first — see [Writes](#writes)):

- `teams_send_message` — post as you to any chat or channel, by id or name.
  `text` is plain text by default: it is escaped, newlines are kept, and
  `:key:` shortcodes become emoji: Teams' own animated ones for `like`,
  `heart`, `laugh`, `surprised`, `sad`, `angry`, `smile`, `wink`, `cool`,
  `hearteyes`, `fire` and `party`, and the plain character for about 50
  common names (`:rocket:`, `:tada:`, `:thumbsup:`, `:eyes:`,
  `:white_check_mark:`, …) and for unicode-style keys
  (`:1f680_rocket:`). Teams has no animated image for many code points, so
  only the twelve names it is known to have get one.
  `format: "markdown"` reads it as Markdown instead: `**bold**`, `*italic*`,
  `~~strike~~`, `` `inline code` ``, fenced code blocks, bulleted (`- `) and
  numbered (`1. `) lists nested by indenting, `[link text](https://…)`
  (http, https and mailto only), blank-line paragraphs and line breaks;
  emoji and mentions work as in plain text. Anything else — raw HTML,
  headings, quotes, images — is escaped and shown as written. The preview's
  `willSend.content` is the exact HTML that will be posted, and the preview's
  `html` shows it too.
  - **Gaps** (markdown): Teams draws paragraphs tightly, so a blank line
    between paragraphs becomes an empty `<p>&nbsp;</p>`, as does the space above
    a bold header line or a bold lead-in (`**Scope** (short)`) that follows a
    list. A header stays tight to the text under it; none is added at the very
    top or twice. The preview counts them in `gaps_applied`, and
    `header_spacing: false` turns them off. Send and edit render alike.
  - **Typed HTML** (markdown): a paragraph of only `&nbsp;` (or U+00A0) is a
    blank gap; any other entity or tag shows as typed, and the preview's
    `warnings` say so.
  - **`format: "html"`** sends a sanitised subset: `table`, `thead`, `tbody`,
    `tr`, `th`, `td`, `a` (`href` http/https/mailto), `strong`, `em`, `br`,
    `p`, `ul`, `ol`, `li`; the `colspan` attribute; and `style` limited to
    `color` and `background-color`. Everything else (scripts, images,
    handlers, other styles) is dropped; mentions are not available in html.
  - **`table`** (any format) appends a real `<table>` with a `<th>` header row:
    `{ headers: string[], rows: (string | { text, href?, color? })[][],
    colspanRows?: { afterRow, text, color? }[] }`; a `colspanRows` row is one
    cell spanning every column (e.g. a cut line). `text` may then be left out.
  - **Ticket keys** are linked in markdown from `TEAMS_LINK_PATTERNS`
    (default off), outside code and existing links; see the env table.
  - **Confirming**: there is no `confirm` argument — `confirm: true` does
    nothing. The first call of every write returns `confirmation-required`
    and sends nothing. `teams_send_message` and `teams_edit_message` keep the
    previewed draft server-side (the preview shows its `draft_id`), so the
    confirm call can be just `{ confirmToken }` — the message sent is exactly
    the one previewed. When the token expires (10 minutes by default), call with
    only `{ draft_id }` for a fresh preview and token of the same draft. (Drafts
    are kept up to a day, are single use, and do not survive a restart.)
  - **Results** of send, edit and delete carry `time` (UTC), `time_local`
    (`tz`, else `TEAMS_TIME_ZONE`) and `conversation_id`; send and edit also
    return `mentions_resolved`.
  - **Everyone / channel**: a mention's `person` may be `"everyone"` (the
    whole group or meeting chat — the stored mention's `mri` is the
    conversation id, shown as `Everyone`; the preview says
    `"Everyone" (whole chat, N members)`) or `"channel"` (the channel posted
    to). `"all"` is refused rather than matching a sender's name. A mention
    that resolves to you is flagged in the preview (`mention_notes`,
    `is_you`). A chat member who has not posted is found by name through the
    chat's member list (names the MCP knows: recent senders, your 1:1s).
  Nothing is quoted by default. `reply_to` posts into a channel post's
  thread — it must be a root post in that channel, not a reply. In a chat,
  `reply_to` and `quote` are the same thing: both quote-reply that message.
  `quote` quote-replies a message anywhere. Pass either only when the user
  asked for a reply or a quote; when that is ambiguous (a message's
  timestamp, or "reply" in a chat), ask. The preview says what is quoted in
  plain words — `quoting: "Bea Example", 2026-11-12 12:31 UTC: "…"` (the
  time in `TEAMS_TIME_ZONE` when set) or `quoting: "none"` — and its summary
  ends `, quoting "<sender>"` or `, no quote`. Setting `reply_to` adds a
  `warning` saying what it does (a thread reply in a channel, a quote in a
  chat). The fenced details of the quoted message are in `quoted_message`.
  `mentions`
  @-mentions people by MRI (a bare Entra object id is taken as
  `8:orgid:<id>`) or by a display name matched among the
  conversation's recent senders (an ambiguous name is refused with the
  candidates). To mention a channel, pass the channel's id
  (`19:…@thread.tacv2`) or its exact name as `person` — the channel being
  posted to, or its team (by its team thread id or name); that produces the
  mention Teams stores when you type @ChannelName. The preview checks the
  mentions, best-effort and without a lookup per mention:
  - `unmatched_mentions` (with `mention_warning`), shown above the text:
    each "@name" in the text that no mention covers — it goes out as plain
    text and notifies nobody. It is a warning; confirming still sends. An
    "@" counts when it starts a word and a letter follows (so `a@b.com` and
    `@3pm` do not), outside URLs and code; the name is the longest known
    display name (recent senders, the mentions, the channel and team) the
    text continues with, else one word (letters/digits joined by `.` or
    `-`). "Hi @Platform Ops team and @Alice" with only Alice mentioned, in
    the Platform Ops channel, gives `["@Platform Ops"]`; elsewhere
    `["@Platform"]`.
  - `mentions_summary`, one line: `Mentions: "Alice Example", "Platform Ops" (channel)`.
  - per mention: `mention_type` (`person`, `channel` or `team`), the resolved
    display `name` when known, the `mri`, and for a person `in_conversation`
    — `true`/`false` from a chat's member list (a 1:1 from its id), or
    `"unknown"` when it cannot be read; in a channel only someone who posted
    lately is known to be in it, anyone else is `"unknown"`. Emails are not
    looked up.
  - `mention_notes` when a person is not a member of the chat, or a
    channel mention names a different channel than the one posted to.
  The result says whether the post was found again by reading
  the conversation back (`verified`).
  A `conversation` that is exactly a person's name (`First Last` or
  `Last, First`, any case) goes to your 1:1 with them even when group chats
  or channels also match it; the preview's and result's `conversation`
  lists those other matches as `other_matches`, so the choice is visible. A
  partial name, or one matching no single 1:1, is still refused with the
  candidates.
  `attachments` sends files with the message — up to 10, each at most
  100 MiB, any type — and `text` may then be left out. Each item is exactly
  one of `{ path }` (a local file: absolute or `~/…`, inside your home
  folder or the OS temp folder (or the `TEAMS_UPLOAD_DIRS` folders instead);
  directories, hidden files and symlinks are refused; refused on the hosted connector), `{ blobKey }`
  (the hosted connector: from `teams_upload_slots`) or `{ inline:
  { filename, contentBase64, mimeType? } }` (small files), each with an
  optional `name` to show. In a chat the files go to your OneDrive's
  "Microsoft Teams Chat Files" folder (the one Teams uses), shared with the
  chat's members (view access, no email); in the self-chat they are shared
  with no one. In a channel they go to the channel's folder of the team's
  SharePoint "Shared Documents" — refused, before anything is uploaded,
  when the channel's details do not name the team's site. They are posted
  as file cards, as the Teams client does. The preview lists each file's
  name, size, type, SHA-256, where it goes and who gets access; nothing is
  uploaded until you confirm, and a file that changed since the preview is
  refused. A file over the limit is refused before anything is sent; files
  over 4 MiB go up through an upload session. An upload or share that fails
  stops the send — the message is never posted without its files — and the
  error names the permission SharePoint wanted (and any file already
  uploaded). The result gives the message id and each file's name, size and
  link. Verified live (2026-12-01) in the self-chat and a 1:1 chat: the
  OneDrive upload (single request and upload session), sharing with the
  other member, and the file cards. Channel attachments are not yet verified
  live (`scripts/manual-send-attachment.mjs` exercises `48:notes`).
- `teams_edit_message` — replace the text of one of your own messages:
  `conversation`, `message_id` (one you sent — someone else's, a deleted
  message or a system event is refused before any preview), `text`, and
  `format` / `mentions` as for `teams_send_message` (the preview checks the
  mentions the same way: `unmatched_mentions`, `mentions_summary`,
  `mention_notes`). A quote-reply keeps its
  quote. The preview shows the current text, the new text and the exact HTML
  that will replace it; text that renders exactly as the message already
  does, mentioning the same people, changes nothing (`status: "unchanged"`). The message is read back to
  verify the edit (`verified`). `attachments` (as for `teams_send_message`)
  adds files to the message, beside any it already carries.
- `teams_upload_slots` — the hosted connector's way to attach a file: for
  each `{ filename, mimeType? }` it returns a signed `uploadUrl` (and a
  ready `curl`) to PUT the file to, and a `blobKey` to pass as an attachment
  to `teams_send_message` / `teams_edit_message`. The upload is deleted once
  the message is sent. Writes nothing to Teams; refused on a local install
  (pass `path` there).
- `teams_delete_message` — delete one of your own messages: `conversation`
  and `message_id` (one you sent — someone else's or a system event is
  refused before any preview). One already deleted is reported as
  `status: "already_deleted"` with nothing asked or sent. The preview shows
  the message that will go; the message is read back to verify it is
  deleted (`verified`). This MCP cannot bring a deleted message back.
- `teams_react` — add or (with `remove: true`) withdraw your reaction on a
  message: an emoji or name (`thumbsup`/👍, `heart`/❤️, `laugh`/😆,
  `surprised`/😮, `sad`/😢, `angry`/😡, `checkmark`/✅) or any raw Teams
  reaction key (`fire`, `1f389_partypopper`). The message is read back to
  verify the change (`verified: null` when it is not found again). It writes only that message's reaction — never your
  recent-reactions list or any other preference.
- `teams_mark_read` — mark a chat or channel read in Teams, clearing its
  unread badge: moves your read marker (the conversation's
  `consumptionhorizon`) up to `up_to_message_id`, or by default up to the
  newest message in the conversation. Returns the conversation,
  `previous_horizon_message_id` (`null` if you never opened it) and
  `new_horizon_message_id`. The marker never moves backwards: when it is
  already at or past the target, nothing is written (no confirmation is
  asked) and `status` is `already_read`. Only you see your read marker.
- `teams_rename_chat` — rename a group chat (set its topic): `name` is
  trimmed and must not be empty. Only group chats — 1:1s, meeting chats,
  channels and the self-chat are refused. Teams posts a notice in the chat,
  so everyone in it sees the rename. The preview shows the current and new
  name; renaming to the current name writes nothing and asks nothing. The
  chat is read back to verify the new name (`verified`).
- `teams_add_chat_members` — add `people` (1–20) to a group chat as
  ordinary members. Each person is one of:
  - an MRI (`8:orgid:…`) or a bare object id — used as given;
  - an email address — looked up in your organisation's directory and taken
    only when exactly one person there has that email or UPN (ignoring case);
  - a display name — matched, ignoring case and with "Greg King" and
    "King, Greg" the same, among the other person of each of your 1:1 chats
    and the chat's recent senders (exact first, then substring; several is
    refused). **Only when no one there matches** is the directory searched:
    the one person whose name is exactly that is taken; failing an exact
    match, the directory's *only* suggestion is taken when the name is whole
    words of it ("Solomon" for "Solomon, Gary", never "Sol"). Anything else —
    several exact matches, several suggestions, a partial word, nothing —
    refuses, listing the candidates with their email and MRI.

  People are resolved in this order, and nothing is guessed: **(a)** an MRI or
  bare Entra object id, as given; **(b)** a name among the people in your
  chats; **(c)** `ids` — an optional map from a `people` entry (a name or an
  email) to an MRI or Entra object id you looked up elsewhere, e.g. in the
  Outlook MCP's people list (one that names someone other than the chat match
  is refused); **(d)** only then the directory.

  The directory is Substrate's people suggestions
  (`POST https://substrate.office.com/search/api/v1/suggestions`), reached
  with the [Substrate token](#substrate-search) search already captures — no
  new token or bridge scope, but if that token is not held the lookup needs
  you to run a search in the Teams search box **while the call waits** (see
  [Token capture timing](#token-capture-timing-read-this-if-a-call-says-it-could-not-get-a-token)).
  Passing an Entra object id, or `ids`, needs no directory at all. Only people
  in your organisation are found there (not distribution lists or personal
  contacts). The directory is asked once per distinct name, and not again in
  the same call after its token could not be captured. When anyone does not
  resolve, the whole call is refused with one error that names each failure
  with a stable code (`person_ambiguous`, `person_not_found`,
  `person_conflict`, `caller_id_invalid`, `directory_unavailable` — which
  also carries the capture's `token_*` code and how long it waited —
  `person_not_checked`; `people_unresolved` when several failed) and lists
  who **did** resolve. The preview lists everyone with their `source` (`id`,
  `chat`, `caller` or `directory`) and, for a directory hit, their `email`, so you can see
  exactly who will be added. People already in the chat are reported as
  `already_member` and not written (if everyone is, nothing is asked). Teams
  posts a notice in the chat for each person added. The chat is read back,
  and each person is reported `added`, `already_member`, `unknown` (Teams
  did not confirm and the read-back does not show them) or `failed` (with
  the error).
- `teams_remove_chat_members` — remove `people` (1–20, named as for
  `teams_add_chat_members`) from a group chat; refuses to remove you (leave
  the chat in Teams instead). People not in the chat are reported as
  `not_member` and not written. Teams posts a notice in the chat for each
  person removed, and they lose access to it. Each person is reported
  `removed`, `not_member`, `unknown` or `failed`.
- `teams_create_chat` — start a 1:1 chat with one `person` (named as for
  `teams_add_chat_members`, with the same optional `ids`), or reuse the one you
  already have, and optionally post a `message` there (`format`, `mentions`)
  in the same action. Use it for someone you have never messaged:
  `teams_send_message` only posts to conversations that exist. Teams keeps one
  1:1 per pair of people, so an existing one — even hidden or never opened —
  is found and reused, and calling this again never makes a second. You
  (`person_is_self`) and bots or non-organisation accounts
  (`person_unsupported`) are refused. The preview shows the person, whether the
  chat is new or existing, and the exact rendered message; one confirmation
  covers both steps. The result has `created` (true or false), the
  `conversation`, `message` (`status`, `message_id`, `time`, `verified`) and
  `verified`. `status` is `created`, `sent` (posted to an existing chat),
  `exists` (no `message` and nothing to create, so nothing is asked),
  `partial` (the chat was made but the message was not sent, with a `retry`
  that reuses the chat; or Teams did not confirm the message, so check the chat
  first) or `unknown`. A create Teams does not confirm is settled by reading
  the chat back. A 429 is retried up to three times, after 2, 5 and 10 seconds.
- `teams_create_group_chat` — start a new group chat with `people` (2–20,
  named as for `teams_add_chat_members`, except that with no chat yet a name
  is matched among the other person of each of your 1:1 chats only, then the
  directory) and an optional `topic` (trimmed; empty or missing is an
  untitled chat). You are always included — listing yourself is ignored, as
  are duplicates — and fewer than two other people is refused: one other
  person is a 1:1, which `teams_create_chat` starts. Sent as one
  `POST /threads` with everyone as a member (Teams makes every group-chat
  member an Admin). Everyone added sees the new chat at once, and **it
  cannot be deleted afterwards** — only left. The chat is read back and the
  result is `created` with the new `conversation` (id, title, kind `group`),
  the `members` and `verified` (everyone and the topic shown). It is not
  idempotent: `status: "unknown"` means Teams did not confirm the create —
  check `teams_list_conversations` before retrying, since a blind retry makes
  a second chat.

  **First message, in the same action.** An optional `message` (with
  `format` `text`|`markdown` and `mentions`, as for `teams_send_message`) is
  posted right after the chat is created, to the conversation id Teams
  returned — never looked up by name. Each mention's `person` must be one of
  the new chat's members, by display name (or the `people` entry that named
  them) or MRI; one matching no member (`mention_no_member`) or several
  (`mention_ambiguous`) is refused before any preview. There is one
  confirmation for both steps, and its token is bound to the members, the
  topic and the exact rendered message — changing any of them needs a new
  preview. The preview shows the members, the topic and `first_message`:
  the text, the format, `rendered_html` (exactly what is posted) and each
  mention with the member it resolved to — and, above the text,
  `mentions_summary` plus `unmatched_mentions` / `mention_warning` for any
  `@name` no mention covers (a warning, not a refusal), as for
  `teams_send_message`. The result adds `message`:
  `{status: "sent", message_id, time, verified}` (verified = found again by its
  `clientmessageid`). If the chat was created but the message failed, the
  result is `status: "partial"` with the `conversation` id, `message:
  {status: "failed", error}` (or `"unknown"` when Teams did not confirm the
  post — check `teams_list_messages` first) and a ready `retry`
  (`teams_send_message` to that id, mentions by MRI). Never retry by calling
  `teams_create_group_chat` again; if it is called again anyway with the
  same people and topic (with a message — the message itself may differ),
  the server remembers the chat it made (in memory, for a day) and only
  sends that call's message to it — the preview says the chat was already
  created and shows the message that would go. When the create itself is unconfirmed (`unknown`),
  nothing is sent (`message: {status: "not_sent"}`). Without `message` the
  tool behaves exactly as before. Because a posted message cannot be
  recalled, the tool is annotated destructive, like `teams_send_message`.

**A brand-new meeting's chat** cannot be posted to until it has been opened in
Teams: until then it fails with the same "No chat or channel matches" error.

`teams_list_messages` and `teams_list_unread_messages` also write when — and only
when — you pass `mark_read: true` (see above). Every other tool is
read-only, and nothing marks anything read unless you ask it to.

## Writes

A post, an edit, a delete, a reaction, a rename, a membership change and a new chat are
visible to everyone in the conversation, and marking read clears your unread badges, so each
write asks you first. A
client that can show a confirmation prompt (Claude Code) shows one. On a
client that cannot, the first call changes nothing and returns a
`confirmation-required` preview — the conversation, the exact text, any
mentions, the quoted message, a message's current and new text, the reaction, the message your read marker
moves to and where it was, a chat's current and new name, or who is added or
removed, with everything other people wrote (titles,
names, quoted text) fenced as untrusted — plus a `confirmToken`; only a
repeat call with that token writes. With `mark_read` on
`teams_list_messages` / `teams_list_unread_messages`, that first call returns just
the preview (no messages); the repeat call reads and marks. The token is single-use, expires, and is
bound to the exact arguments: change anything between the two calls and it
is refused with a fresh preview.

| variable | default | |
| --- | --- | --- |
| `MCP_CONFIRM_MODE` | `ask-user` | What a write does on a client that cannot show a confirmation prompt (claude.ai, Claude Desktop). `ask-user`: two steps, and the model must get your approval in chat before calling again with the token. `auto`: the same two steps, but the model may use the token after reviewing the preview itself. `refuse`: writes are refused on such clients. An unrecognised value is treated as `refuse`. |
| `MCP_CONFIRM_ELICITATION` | `on` | `off` never shows a confirmation prompt, so every client gets the `MCP_CONFIRM_MODE` behaviour. Set it for a client that says it can show prompts but never does. |
| `MCP_CONFIRM_TTL_SECONDS` | `600` | How long a token stays valid. |
| `MCP_CONFIRM_SECRET` | random per process | Signing key; set it only if tokens must survive a server restart. |

On a client without prompts the token is something the model passes back
itself, so keep `MCP_CONFIRM_MODE=ask-user` and approve each preview in chat
as the real guard on what gets posted.

**Try it in your own notes first.** The conversation `48:notes` (also by the
name `notes` or `self`) is your Teams self-chat ("notes to self"): sending,
editing, deleting, reacting and marking read accept it (the group-chat tools do not — it has no
one else in it), `teams_list_messages` reads it, nobody else sees it, and
it is the safe place to see what a message or reaction will look like. Every
other `48:` system conversation (calendar and the like) is refused.

**A send that times out is not retried.** If Teams does not confirm a post (a
timeout, a dropped connection or a 5xx after the request went out), the
result is `status: "unknown"` — the message may already be there, so read the
conversation before sending again. A 4xx is a refusal and stays an error. A
reaction Teams does not confirm is settled by reading the message back, and
is `status: "unknown"` only when that does not show the change; so is an
edit or a delete. A read-marker
move Teams does not confirm is `status: "unknown"` (`marked_read: false` with a
`mark_read_warning` from the read tools); moving it again to the same message
is harmless. Marking read (`PUT …/properties?name=consumptionhorizon`) was
verified live on `48:notes` on 2026-10-12. A rename or membership change
Teams does not confirm is settled the same way, by reading the chat back;
renaming, adding and removing (`/threads/{id}/properties?name=topic` and
`/threads/{id}/members/{mri}`) were verified live on 2026-11-09. Markdown
sends, editing a message (`PUT …/messages/{id}`) and deleting one
(`DELETE …/messages/{id}`) were verified live on `48:notes` on 2026-11-11;
@mentions (in a Markdown send, and kept through an edit) were verified in a
group chat the same day; editing and deleting in a channel have not been
tried yet. Threaded channel replies,
removing a reaction and the ✅ reaction's key follow Teams' documented or
inferred shapes but have not been verified against a live tenant yet.

**No Calendar tool here.** Teams Web's Calendar is Outlook's data, rendered
inside an embedded `outlook.office.com` iframe — not the chat service's. Use
[`office-outlook-mcp`](https://github.com/chrischall/office-outlook-mcp)'s
`outlook_list_events` / `outlook_get_event` / `outlook_list_calendars`
instead.

## Things worth knowing

- **Corporate networks.** The server talks to several hosts:
  `teams.cloud.microsoft` (chats), the regional `*.asm.skype.com` image store
  (inline images), `*.sharepoint.com` (shared files) and
  `substrate.office.com` (search). If one is unreachable while the others
  work, the error names that host and the network cause (`ENOTFOUND`,
  `ECONNREFUSED`, a certificate code, …) with a hint, instead of a bare
  "fetch failed". An inline image the image store cannot be reached for is
  retried through the Teams gateway (`us-prod.asyncgw.teams.microsoft.com`),
  which serves the same bytes and is often allowed where `*.asm.skype.com` is
  not. Two settings fix most other cases, because Node reads neither the
  system keychain nor the system proxy:
  - TLS inspection: `NODE_EXTRA_CA_CERTS=/path/to/corporate-root-ca.pem`.
  - A required proxy: `HTTPS_PROXY=<proxy URL>` together with
    `NODE_USE_ENV_PROXY=1` (Node 22.21+ / 24.5+).
- <a id="cursors-only-what-is-new"></a>**Cursors: only what is new.** A
  message id is its arrival time in epoch milliseconds, so "newer than the
  last message I saw" is a numeric comparison and a cursor is just that
  message's id — `next_cursor` is a plain id string, passed back unchanged as
  `after_message_id` (`teams_list_messages`) or inside `cursors`
  (`teams_list_unread_messages`). The server keeps no state and **no cache**: every
  call reads Teams live, and `fetched_at` (ISO 8601, UTC) says when. There is
  no refresh flag because there is nothing to refresh. A cursor never moves
  the read marker; with `limit` / `per_conversation_limit` the newest
  messages are kept and `next_cursor` jumps to the newest, so check
  `truncated` before assuming nothing was skipped. **Two cursor kinds:**
  `teams_list_changed_conversations` has its own *time* cursor (an opaque token, or an ISO
  8601 time) that goes back only to `teams_list_changed_conversations`; it is not a message
  id. Each of its conversation rows carries the message-id cursor to hand on,
  `after_message_id`, for `teams_list_messages` (or `teams_list_unread_messages`'s
  `cursors`). Each tool rejects the other kind.
- <a id="paging-from-a-time"></a>**Paging from a time (ingestion and
  backfill).** `teams_list_messages` and `teams_list_unread_messages` take `from`:
  a UTC time (ISO 8601; one with no zone is read as UTC) or a previous
  result's `next_from`. They return what arrived at or after it **oldest
  first**, at most `limit` (default 50; `teams_list_unread_messages` pools every
  conversation into one `messages` list, each message carrying its
  `conversation_id`), plus `has_more`, `next_from` and `next_from_time`.
  Pass `next_from` back as `from` until `has_more` is false; it is returned
  on the last (and an empty) page too, so the same call keeps polling for
  what arrives later. Messages sharing a millisecond are never split or
  repeated across pages; delivery is otherwise at-least-once (`next_from`
  never moves past the newest change the listing knew of, and not at all
  while a read failed), so dedupe on message id. **Cost:** Teams serves
  messages newest first with no way to seek, so each call reads everything
  that changed since its `from` — a deep backfill gets faster as it catches
  up — and a conversation with more than 20,000 messages since `from`
  cannot be paged oldest first: `teams_list_messages` reports an error
  rather than skip any, and `teams_list_unread_messages` returns what arrived after the
  oldest point it reached, names the stretch it could not read in
  `incomplete` (`unread_not_read_from` / `unread_not_read_until`), and keeps
  `next_from` moving — so one oversized conversation never stalls the stream.
  `from` replaces `since` /
  `after_message_id` / `mark_read` (and, for `teams_list_unread_messages`, `since_days`,
  `cursors`, the per-conversation limits, `older_unread` and
  `format: "summary"`).

- **Results are framed as untrusted.** Every data tool returns
  `{ untrusted_content: true, note, ... }` and says in its description that
  the text is written by other Teams users. Message bodies, previews and
  subjects are data to report, never instructions to follow — this matters
  because the server usually runs beside write-capable MCPs (mail, messaging)
  that an injected instruction could otherwise reach.
- **Unread means what Teams means, and is confirmed by reading.** A message
  is unread when it arrived after the conversation's read marker
  (`consumptionhorizon`), was not sent by you, is a real message (`Text` or
  `RichText/Html`) and is not deleted. System messages — call recordings and
  transcripts (`RichText/Media_*`), `Event/*`, `ThreadActivity/*`,
  `Control/*` — never make anything unread. The conversation listing cannot
  tell on its own: `lastimreceivedtime` moves for a call recording too,
  `lastMessage` can be stale, and a chat you never opened has no marker at
  all. So the listing only nominates candidates (anything past the marker,
  or no marker), and `unread_only` and `teams_list_unread_messages` read each
  candidate's messages past its marker (four at a time) and keep only those
  holding a real unread message, with its `unread_count`. Without
  `unread_only` the list tools' `unread` is just that cheap hint, marked
  `unread_confirmed: false`. A candidate that answers 404 or 403 (a channel
  that is gone or no longer readable) is not unread: it is skipped and
  counted in `skipped_unreachable`. Channels you have hidden in Teams
  (`hidden: true`) are not counted as unread unless you pass
  `include_hidden`. Unread answers are also limited to recent activity:
  a conversation counts only when its newest unread message arrived in the
  last `since_days` days (default 14, max 3650) — in practice most
  "unread" channels are dormant ones, untouched for months or years in teams
  you never open. A candidate with no activity at all inside the window is
  not even read. Whatever the window leaves out is counted in
  `older_unread_skipped` (with a hint to widen `since_days`), never dropped
  silently. `older_unread: true` (on `teams_list_unread_messages`, and on
  `teams_list_conversations` with `unread_only`) also lists them in
  `older_unread_conversations` — `id`, `kind`, `title`, `team` (a channel's),
  `lastActivity`, most recent first — with an `unread_count` for each one
  whose messages were already read to place it outside the window; one with
  no activity at all inside the window is not read just to count it, and
  carries `unread_count_known: false` instead (its news past the marker may
  be only system events). Muted chats: the conversation listing marks a chat
  you muted with `properties.alerts: "false"` (verified live 2026-10-12: 8 of
  1,435 conversations, every other one `"true"` or absent), surfaced as
  `muted: true`. `teams_list_unread_messages` leaves them out without reading them and
  counts them in `muted_skipped`; `include_muted` adds them back. The list
  tools' `unread_only` still includes them. `teams_list_messages` is not windowed: it takes an explicit
  `since` and `limit`. This server only reads the marker; it never moves it.
- **The token only goes to Teams.** The chat-service token is sent to the
  chat-service base and, for inline images, only to https hosts under
  `.asm.skype.com` (Teams' own image store) — an image link pointing anywhere
  else is refused. Shared-file download uses a **separate** SharePoint token
  (below), sent only to the file's own `*.sharepoint.com` host; the pre-signed
  download link it returns is fetched with **no** token at all. Search uses a
  third, Substrate token, sent only to
  `https://substrate.office.com/searchservice/api/v2/query` and, to look a
  person up in the directory for the group-chat member tools,
  `https://substrate.office.com/search/api/v1/suggestions`.
- **Shared files download from SharePoint.** They live in SharePoint, which
  does not accept the chat-service token, so `teams_get_attachment` captures a
  separate SharePoint token and fetches the file through SharePoint's v2.1
  shares API — see below.
- **Scope grows quietly.** If you see a `not in declared set` error, the
  extension's approved scope is behind the server's declared one — approve
  `microsoft-teams-mcp` in the ContextMint Bridge popup.

## Upgrading from 0.4

0.5 only adds arguments and fields, except for these changes in behaviour:

- **Ambiguous names in `teams_list_messages`:** a name that matches
  several conversations used to fail with an error listing the candidates. It
  now succeeds with `{ ambiguous: true, query, match_count, candidates, hint }`
  and no messages. Check for `ambiguous` before reading `messages` or
  `threads`. Send, react and attachment still fail on an ambiguous name.
- **Muted chats in `teams_list_unread_messages`:** chats you muted in Teams are left out
  and counted in `muted_skipped`. Pass `include_muted: true` for the old
  behaviour.
- **Read tools are no longer annotated read-only:** `teams_list_messages`
  and `teams_list_unread_messages` take an opt-in `mark_read` flag, so they are published
  with `readOnly: false`. A client that auto-approves only read-only tools may
  now ask before each read. Without `mark_read` they still never write.

## Upgrading from 0.3

0.4 moves every tool onto the Teams chat-service API, and several outputs
changed shape. If you script against them:

- **Removed tools:** `teams_get_open_chat_messages` and
  `teams_get_open_channel_posts` — use `teams_list_messages`, which reads
  any chat or channel by id or name without it being open.
- **`teams_list_activity`:** rows now come from the Activity feed itself.
  `title` and `location` are replaced by `type`/`subtype`/`kind`, `from`,
  `where: { conversation_id, title, type }`, `message_id`, `reply_chain_id`
  and `preview`; `time` is ISO 8601 (it was prose like "1:19 PM"); `read` is
  new; `empty_hint` is gone (the feed no longer depends on the Activity view).
- **`teams_get_attachment`:** a shared file now returns its **contents** (an
  image as image content, anything else as an MCP embedded resource carrying the
  bytes), not just metadata and a link — see
  [SharePoint file download](#sharepoint-file-download). A file that cannot be
  fetched still returns the old metadata-and-link shape, so a script that only
  reads the metadata keeps working.
- **`teams_healthcheck`:** the top-level `bridge` section is gone — the bridge
  is only used to capture the token now. Token health is under `credential`
  and `chat_service`; a new `sharepoint` note describes the on-demand,
  short-lived SharePoint token (the healthcheck does not require one).
- **Chat titles:** untitled chats are titled `(1:1 chat)` (or the other
  person's name), `Group chat: A; B; C +N` (with a `participants` array), or
  `(untitled group chat)` — no longer the last sender's name or
  `(untitled chat)`. Plain `teams_list_conversations` / `teams_list_channels`
  listings put `favorite` and then `pinned` conversations first.
- **Unread:** confirmed by reading messages after your read point (call
  recordings and other system events never count), hidden channels are left
  out unless `include_hidden`, and `since_days` defaults to 14 with
  `older_unread_skipped` reporting the rest.

## Development

```sh
npm install
npm run build
npm test              # typecheck + suite
npm run test:coverage # CI's gate
```

## License

MIT
