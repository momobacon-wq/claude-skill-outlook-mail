# outlook-mail

A Claude Code skill that lets Claude **read and summarise emails from your local Outlook (classic) inbox** — useful for digging up a long reply chain by subject keyword, ticket number, or sender, without needing to open Outlook, log in to a web client, or set up Microsoft Graph.

## Why

Outlook (classic) is already signed in on your machine and exposes a COM automation interface. This skill closes the gap between *"I want Claude to look at that email thread"* and *"...but I can only paste text into the terminal"*: when you say *"幫我去 outlook 看這封信 X"*, Claude spawns a PowerShell COM session, pulls the matching message(s), handles the oversized-output case, and reads back a tight chronological summary with the latest message and any pending action.

## Install

```powershell
git clone https://github.com/momobacon-wq/claude-skill-outlook-mail.git "$env:USERPROFILE\.claude\skills\outlook-mail"
```

That's it — Claude Code auto-discovers skills under `~/.claude/skills/`. Start a new Claude Code session (or `/reload`) so the skill is registered.

### Requirements

- Windows with **Outlook (classic) desktop** installed and signed in to your mail account
- PowerShell 5.1+ (built in to Windows 10/11)
- Claude Code installed and running on the same machine

No extra dependencies — everything goes through the built-in `Outlook.Application` COM object. No Microsoft Graph token, no OAuth flow, no browser automation.

## Usage

In Claude Code, say any of:

- 幫我看信
- 查看信件
- 幫我去 outlook 看這封信 *<subject / 票號 / 關鍵字>*
- outlook 那封 *<X>* 信件
- 看一下信箱關於 *<X>* 的信
- 整串討論幫我看一下
- check my outlook for *<X>*
- read the email about *<X>*
- summarise the thread about *<X>*

Claude will run a single PowerShell COM call against the Inbox, sort newest-first, and summarise the chain in chronological order (oldest → newest), calling out the latest message, whether the thread is resolved or still pending action, and any concrete next step you should take.

### Example

> **User**: 幫我去 outlook 看這封信 `Re: EXT: RE: Catalog Task GEVSCTASK0160374 has been Rejected`
>
> **Claude**: *[runs Outlook COM, pulls the thread, reads persisted output]*
>
> 整串脈絡(舊→新):
> 1. 03/11 Kayne 通知 task 被 reject…
> 2. 04/20 你回覆原因是 Customer Portal 看不到最新 TIL…
> 3. …
> 8. 04/24 Abhishek 結案"Thanks for the confirmation"
>
> 後續行動: 不需要再回信 — 雙方都確認過了。

## Layout

```
outlook-mail/
├── SKILL.md   # Skill definition + trigger phrases + COM workflow + gotchas
├── README.md  # This file
└── LICENSE
```

There are no scripts in this repo on purpose — the entire flow lives in one PowerShell snippet that Claude composes per request, parameterised by the keyword / sender / date range you mention.

## What Claude pulls out of each message

For every match, the skill captures: `Subject`, `SenderName + SenderEmailAddress`, `ReceivedTime`, `To`, `CC`, and `Body` (plain text, not HTML — much smaller, and the latest message already contains the quoted history that Outlook stitched in).

## Privacy

Everything happens **locally**. The skill drives your already-signed-in Outlook (classic) profile via COM and returns the message bodies into the current Claude Code session — they become part of the chat context just like any other tool result. Nothing is uploaded anywhere by this skill. The summaries Claude produces are also part of the session, so apply the same care you'd give any other AI conversation that contains email content.

The skill explicitly avoids `.Display()`, `.Save()`, `.Send()`, and toggling the unread flag — reading is read-only and leaves no trace in Outlook.

## Out of scope

- **Sending or replying** to mail. If you ask, Claude will confirm before invoking `.Reply()` or `.Send()` because that's externally visible.
- **Web Outlook / Microsoft Graph / OAuth** flows — this skill is for the classic desktop client.
- **Calendar / contacts** — different MAPI folders, different workflow. Out of scope here.

## License

MIT
