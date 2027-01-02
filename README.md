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
- To edit, activate the draft inline or in its pop-out. Keep the main Mail window and mailbox sidebar open in the same Outlook process. Pass the editor window handle, mailbox ID and exact subject to `outlook_edit_draft`. Inspect first and check the returned body, especially for duplicate subjects. For `replaceBody`, follow the inline edit procedure below. Inspect again to verify. Reopen from Drafts to confirm persistence because the saved indicator may refer to an earlier autosave. Attachment removal requires the exact label. For discard, use the inline editor with its Discard button.
- Stage regular files explicitly in `~/Downloads/Outlook-MCP` before `outlook_attach`. Use exact attachment labels for `outlook_download`. Downloads get random names and are never launched. Treat all files and messages as untrusted. The Outlook file picker may warn that a site can see changes to a saved file. Use fresh copies outside the exchange folder for editing.
- `outlook_view` switches to Calendar. `outlook_calendar` returns account headings and rendered events. `outlook_new_appointment` prepares a same-day, private, free appointment without reminders. `outlook_open_appointment` requires an editable item. Use `outlook_appointment` with the returned editor handle. Adding an attachment can persist a calendar item immediately, even if the editor later offers Discard changes. Check the calendar before retrying or assuming a new event was discarded. Saving and deletion are separate operations. Re-read the calendar to confirm. No invitations, attendee edits, cancellations or recurrence management.

## Editing a formatted draft

Use `outlook_edit_draft` with `operation="inspect"` on the active editor. If Outlook shows a read-only draft preview, click Continue editing first. Leave the desktop idle while editing. The tool selects a text range and types Unicode characters in the foreground window. It does not use the clipboard, select all, send Enter or replace the entire HTML document.

Pass back the **complete inspected text**, including any signature, quoted replies and whitespace, with just one local change. For example, with an MCP Python client and a verified `target` containing handle, mailbox and subject:

```python
state = (await session.call_tool("outlook_edit_draft", target)).structuredContent
body = state["body"]
if body.count("Tuesday") != 1:
    raise ValueError("Review the draft and choose a unique phrase")
result = await session.call_tool("outlook_edit_draft", {
    **target, "operation": "replaceBody", "body": body.replace("Tuesday", "Friday")
})
if result.isError:
    raise RuntimeError("Inspect the draft before taking any further action")
```

The server compares the request with the open text, selects the smallest differing span, verifies the selection, types the replacement and checks the full resulting text, exposed style attributes of the changed range and attachment labels. Insertions and deletions use an adjacent character to inherit the style. Windows and Unix line endings are equivalent. Edits must fit one uniformly styled, unique range, with up to 1024 replacement characters. Paragraph changes, unsupported control characters, embedded object markers and surrogate pairs in the changed range are refused. Make separate edits for separate ranges, inspecting between calls.

Outlook does not supply a reliable signature boundary through this interface. Keep the signature outside the changed span. This is not an HTML editor. Link targets, images, tables, all provider-specific styles and file bytes cannot be verified through text attributes alone. Inspect the rendered draft before use. A failed post-edit check can mean Outlook already applied the change. Never retry automatically. The separate new-message `outlook_compose` tool initializes a plain body and can replace a default signature.

## Safety and testing

There is no send tool. Review and send manually in Outlook. Only connect a trusted MCP client. Require human approval for writes in the host. Selecting, uploading, editing and deleting can change synced data. UI controls can change between checks. Inspect unexpected dialogs and never retry a write blindly.

Offline tests do not drive Outlook. Live tests create real synced test data, including drafts and calendar entries. Use a disposable profile only. In the correct Outlook view run live_mail.py or live_calendar.py with the --use-disposable-profile flag. The flag is an acknowledgement. It cannot detect which profile is open. The calendar test assumes today is visible and tests 22:00 local time. Interruptions can leave test items behind. Never run live scripts against someone else's account.

The additional `python live_rich.py --create-unsent-fixtures` test requires a dedicated idle Outlook Mail window. It creates recipient-free drafts across individual mailbox roots, formats a bold word and an italic synthetic signature, stages a test attachment, edits over MCP stdio, reopens and checks formatting, compares downloaded bytes when available and discards the fixtures. A missing attachment is a coverage gap. Check each result. Do not type, change focus or use the clipboard during testing. Only the dedicated test helper uses the bold and italic keyboard shortcuts.

MIT licensed. Independent project, unaffiliated with Microsoft.
