---
name: outlook-mail
description: Use this skill whenever the user asks you to read, search, or summarise an email from Outlook (classic) on this Windows machine. Triggers on phrases like "幫我看信", "查看信件", "幫我去 outlook 看這封信", "outlook 那封 X 信件", "看一下信箱關於 X 的信", "check my outlook for X", "read the email about X", "summarise the thread about X". The skill drives Outlook (classic) via the COM automation interface from PowerShell — there is no need to open the Outlook window, ask for credentials, or use a browser/Graph API.
---

# Outlook (classic) Mail Reader Skill

Read mail from the user's local Outlook (classic) profile by spawning a PowerShell COM session against `Outlook.Application`. The user does **not** want a browser-based or web-Outlook flow — desktop Outlook is already signed in, so COM is the fastest path.

## When to invoke

Any time the user says something equivalent to "看一下 outlook 這封 / 那串信件" — by subject keyword, by ticket number, by sender, by date range, etc. Default to **searching the Inbox first**, sorted newest-first; only branch to other folders (Sent Items, Drafts, Archive) if the inbox search misses or the user explicitly asks.

## Folder constants (Outlook MAPI `GetDefaultFolder`)

| ID  | Folder         |
|-----|----------------|
| 3   | Deleted Items  |
| 4   | Outbox         |
| 5   | Sent Items     |
| 6   | **Inbox** (default) |
| 9   | Calendar       |
| 16  | Drafts         |

## Standard workflow

### Step 1 — Search by subject / sender / keyword

Use one PowerShell call. Sort by `[ReceivedTime]` descending so the newest match comes first. Always pull `Subject / SenderName / SenderEmailAddress / ReceivedTime / To / CC / Body` — that is what the user usually wants to see.

```powershell
$outlook = New-Object -ComObject Outlook.Application
$ns = $outlook.GetNamespace("MAPI")
$inbox = $ns.GetDefaultFolder(6)
$items = $inbox.Items
$items.Sort("[ReceivedTime]", $true)
$found = $items | Where-Object { $_.Subject -like "*KEYWORD*" } | Select-Object -First 5
foreach ($mail in $found) {
    Write-Output "===== MAIL ====="
    Write-Output "Subject: $($mail.Subject)"
    Write-Output "From: $($mail.SenderName) <$($mail.SenderEmailAddress)>"
    Write-Output "Received: $($mail.ReceivedTime)"
    Write-Output "To: $($mail.To)"
    Write-Output "CC: $($mail.CC)"
    Write-Output "----- BODY -----"
    Write-Output $mail.Body
    Write-Output "===== END ====="
}
```

Replace `*KEYWORD*` with the user-supplied subject substring (ticket number, project code, sender domain, etc.).

**Variants:**

- **By sender:** `Where-Object { $_.SenderName -like "*Kayne*" -or $_.SenderEmailAddress -like "*gevernova.com*" }`
- **By date:** `$items.Restrict("[ReceivedTime] >= '04/20/2026'")` before the Where-Object
- **Other folder:** swap `GetDefaultFolder(6)` for the ID above, or for a named subfolder use `$inbox.Folders.Item("Subfolder Name")`

### Step 2 — Handle large output

Long reply chains overflow the tool window. The harness auto-persists oversized output to `~/.claude/projects/<project-id>/<session-id>/tool-results/<id>.txt` and shows a 2KB preview. When that happens:

1. Note the saved path from the tool response.
2. Re-read it with the `Read` tool using a forward-slash absolute path (the persisted-output preview shows backslashes on Windows — convert before passing to `Read`).
3. If the file is still > 25K tokens, pass `limit: 300` to grab the latest reply + enough quoted history to summarise.

### Step 3 — Summarise back to the user

Walk the chain in **chronological order** (oldest → newest), not the order COM gave you. For each turn surface: date, sender, one-line gist. Then call out:

- The **latest message** (sender, timestamp, full short body if it fits)
- Whether the thread is **resolved / pending action / waiting on user**
- Any concrete next step the user should take, or explicitly say "no action needed — already closed" if it is

Keep the summary tight. The user just wants the gist, not a transcript.

## Gotchas

- **Encoding:** PowerShell here is fine with UTF-8 Chinese text in subjects/bodies, but if you see mojibake, set `$OutputEncoding = [System.Text.Encoding]::UTF8` before the COM calls.
- **HTMLBody vs Body:** prefer `.Body` (plain text) — `.HTMLBody` is rarely needed and is much larger.
- **Locked store / Outlook not running:** `New-Object -ComObject Outlook.Application` will silently start Outlook if it isn't running. If COM throws "operation failed", the user's Outlook is probably mid-launch; wait a few seconds and retry once.
- **Multiple matches:** if `$found` has > 1 item, show subjects + dates first, then ask which one to expand — unless the user clearly wants all of them (e.g. "整串討論").
- **Replies / forwards:** the latest mail's `.Body` already contains the full quoted history Outlook stitched together. Usually you do NOT need to read each prior message separately — just parse the quoted blocks in the latest body.
- **Don't mark as read:** reading via COM does **not** flip the unread flag (good — we're snooping, not handling). Avoid calling `.Display()`, `.Save()`, or `.UnRead = $false`.

## Out of scope

- Sending / replying to mail (the user has not asked for this; if they do, confirm before invoking `.Reply()` / `.Send()` because it's externally visible).
- Web Outlook / Graph API / OAuth flows — the user is on classic desktop Outlook; don't pivot away from COM.
- Calendar / contacts — separate folders, separate workflow.
