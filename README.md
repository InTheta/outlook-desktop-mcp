# Outlook Desktop MCP

A local stdio MCP server for **New Outlook for Windows**. It uses Windows UI Automation against the signed-in olk.exe session. It does not use Graph, read tokens, start a network listener, or require a separate mailbox login. Outlook can still sync data to providers. Your MCP host may pass tool results to a model.

Experimental. English interface, Windows PowerShell 5.1, Python 3.13 and an interactive unlocked Windows desktop. Tested with an ISO date display and 12-hour clock. Screen readers, layouts, locale, policies, provider differences and Outlook updates can change what works.

## Install

Clone into a local directory. From that directory in PowerShell run

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest test_offline
```

For Codex, register the absolute paths and restart the client.

```powershell
codex mcp add outlook-desktop -- (Resolve-Path .\.venv\Scripts\python.exe).Path (Resolve-Path .\server.py).Path
```

For another stdio client, use the environment's python.exe as command and the absolute path of server.py as its only argument. Open Outlook and show the Mail folder pane. Keep it in the foreground and avoid concurrent input.

## Workflows

- Discover windows and mailboxes with `outlook_windows` and `outlook_mailboxes`. Use the exact mailbox ID. All Accounts is a combined view. Expand with `outlook_folders` and restore with `outlook_collapse`.
- `outlook_messages` selects an exact unique folder. Match each returned summary with its corresponding row ID. `outlook_page` scrolls. `outlook_search` uses Current mailbox and exits search. Results are limited to rendered rows and can overlap or lag. `outlook_visible` reads accessible screen text.
- `outlook_read` selects a row. This may change read state. Only expanded, rendered plain text is available. Hidden content, inline images and complete MIME data are outside the contract. `outlook_change_message` acts on the selected row and can affect a whole conversation. Archive and move depend on the available ribbon and menu items. Permanent deletion is unsupported. Verify the outcome in Outlook. A timeout is ambiguous.
- Select the individual Inbox before `outlook_compose`. Check the returned sender. `outlook_draft_recipient` adds one To address. The legacy `outlook_draft` uses mailto and the default account only. Avoid sensitive URI contents.
- To edit, activate the draft inline or in its pop-out. Keep the main Mail window and mailbox sidebar open in the same Outlook process. Pass the editor window handle, mailbox ID and exact subject to `outlook_edit_draft`. Inspect first and check the returned body, especially for duplicate subjects. `replaceBody` replaces the whole body with plain text and can remove formatting. Inspect again to verify. Reopen from Drafts to confirm persistence because the saved indicator may refer to an earlier autosave. Attachment removal requires the exact label. For discard, use the inline editor with its Discard button.
- Stage regular files explicitly in `~/Downloads/Outlook-MCP` before `outlook_attach`. Use exact attachment labels for `outlook_download`. Downloads get random names and are never launched. Treat all files and messages as untrusted. The Outlook file picker may warn that a site can see changes to a saved file. Use fresh copies outside the exchange folder for editing.
- `outlook_view` switches to Calendar. `outlook_calendar` returns account headings and rendered events. `outlook_new_appointment` prepares a same-day, private, free appointment without reminders. `outlook_open_appointment` requires an editable item. Use `outlook_appointment` with the returned editor handle. Adding an attachment can persist a calendar item immediately, even if the editor later offers Discard changes. Check the calendar before retrying or assuming a new event was discarded. Saving and deletion are separate operations. Re-read the calendar to confirm. No invitations, attendee edits, cancellations or recurrence management.

## Safety and testing

There is no send tool. Review and send manually in Outlook. Only connect a trusted MCP client. Require human approval for writes in the host. Selecting, uploading, editing and deleting can change synced data. UI controls can change between checks. Inspect unexpected dialogs and never retry a write blindly.

Offline tests do not drive Outlook. Live tests create real synced test data, including drafts and calendar entries. Use a disposable profile only. In the correct Outlook view run live_mail.py or live_calendar.py with the --use-disposable-profile flag. The flag is an acknowledgement. It cannot detect which profile is open. The calendar test assumes today is visible and tests 22:00 local time. Interruptions can leave test items behind. Never run live scripts against someone else's account.

MIT licensed. Independent project, unaffiliated with Microsoft.
