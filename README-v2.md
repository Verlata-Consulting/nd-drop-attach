# ND Drop v2 – automatic drop-to-attach test

## Files (upload the whole `v2` folder into your existing repo → `nd-drop-test/v2/`)
| File | Purpose |
|---|---|
| `manifest-v2.xml` | Sideload this (already points to https://ve1ance.github.io/nd-drop-test/v2). Not needed on GitHub. |
| `launchevent.js` | Background handlers + shared logic (classic Outlook loads this file directly) |
| `commands.html` | Background runtime page for new Outlook / Outlook on the web |
| `taskpane.html` | Settings (host + test token), manual checks, log viewer |
| `drag-nd.html` | Drag source: enter real dummy doc IDs → drag the embedded marker image |

Icons are reused from the repo root. The token is **never** stored in GitHub – only pasted into the pane at runtime.

## Flow
Drop marker image → Outlook stores it as inline attachment → `OnMessageAttachmentsChanged` fires (no pane needed) →
handler reads IDs from `alt="ND:…"` → downloads each doc → attaches → removes marker from body + inline attachment → status bar message.
`OnNewMessageCompose` only logs a line (proves the background runtime runs in that client).

## Test sequence (each client: classic, new, web)
1. Sideload `manifest-v2.xml` (after IT enables My Custom Apps). Remove v1 if installed.
2. New email → open **ND Drop v2** from the ribbon → enter API host (same as Step 9) + token → Save. Close the pane.
3. Open a new email (pane closed). Open the pane once to check the log shows `EVENT OnNewMessageCompose fired`. Close the pane.
4. Open `https://ve1ance.github.io/nd-drop-test/v2/drag-nd.html`, enter 1 dummy doc ID, drag onto the email body. Wait ~5 s.
5. Expected: status bar message, real attachment appears, placeholder image disappears.
6. Repeat with 2 doc IDs, then in a **reply** and an **inline reply** (reading pane).
7. Open the pane → **Copy log** → send it.

If nothing happens automatically: open the pane and click **Process this email now** (manual path) – tells us whether the
problem is the event trigger or the processing itself. If classic Outlook logs "missing host/token", re-save with
"Also save to roaming settings" ticked.

## Known unknowns (this test answers them)
- Does OnMessageAttachmentsChanged fire for an inline image dropped from Chrome, per client?
- Can classic Outlook's background runtime read the saved token and call the ND API?
- Handler time limit with larger/multiple files.
- Body rewrite side effects (formatting, signatures, Japanese text).
