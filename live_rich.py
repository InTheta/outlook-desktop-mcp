import asyncio, json, subprocess, sys, uuid
import win32api
from pathlib import Path
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


async def wait_for_idle(seconds=5):
    for _ in range(120):
        idle_ms = (win32api.GetTickCount() - win32api.GetLastInputInfo()) % 2**32
        if idle_ms >= seconds * 1000:
            return
        await asyncio.sleep(1)
    raise RuntimeError("Desktop in use")


async def run():
    server = StdioServerParameters(command=sys.executable, args=[str(Path(__file__).with_name("server.py"))])
    async with stdio_client(server) as (r, w), ClientSession(r, w) as session:
        await session.initialize()

        async def call(tool, **args):
            if tool in ("compose", "attach", "download") or args.get("operation"):
                await wait_for_idle()
            result = await session.call_tool("outlook_" + tool, args)
            if result.isError:
                raise RuntimeError(tool, result.content[0].text[:80])
            data = result.structuredContent or json.loads(result.content[0].text)
            return data.get("result", data) if isinstance(data, dict) else data

        (h,) = [x["handle"] for x in await call("windows") if x["title"].endswith(" - Outlook")]
        boxes = [b for b in (await call("mailboxes", handle=h))["mailboxes"] if b["account"] != "All Accounts"]
        root = Path.home() / "Downloads" / "Outlook-MCP"
        root.mkdir(exist_ok=True)
        missing = []
        for i, box in enumerate(boxes):
            token = uuid.uuid4().hex[:8]
            subject = "MCP rich test " + token
            path = root / ("mcp-" + token + ".txt")
            payload = ("MCP fixture " + token).encode()
            target = dict(handle=h, mailbox=box["mailbox"])
            draft = dict(**target, subject=subject)
            old = "Before Target after\nFixture signature"
            new = old.replace("Target", "Updated")

            def style(mode):
                subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-File",
                                str(Path(__file__).with_name("fixture_style.ps1")), str(h), subject, mode],
                               check=True, timeout=80)

            async def reopen(mode):
                style(mode)
                if mode == "close":
                    await call("messages", **target)
                await asyncio.sleep(1.5)
                for attempt in range(4):
                    rows = await call("messages", **target, folder="Drafts", contains=subject)
                    if rows["row_ids"]:
                        break
                    await asyncio.sleep(1)
                (row,) = rows["row_ids"]
                await call("read", **target, folder="Drafts", row=row)
                style("activate")
                return await call("edit_draft", **draft)

            print(i, "start", flush=True)
            await call("messages", **target)
            state = await call("compose", **draft, body=old)
            assert state["body"].strip() == old and not state["attachments"]
            await wait_for_idle()
            style("style")
            with path.open("xb") as f:
                f.write(payload)
            uploaded = (await call("attach", handle=h, kind="draft", identity=box["mailbox"],
                               title=subject, filename=path.name))["visible"]
            if not uploaded:
                print(i, "upload unavailable", flush=True)
            await asyncio.sleep(2)
            state = await reopen("baseline")
            assert state["body"].strip() == old and state["from"].casefold() == box["account"].casefold()
            labels = state["attachments"]
            assert not labels or (len(labels) == 1 and labels[0].startswith(path.name + " "))
            style("original")
            print(i, "baseline", flush=True)
            changed = await call("edit_draft", **draft, operation="replaceBody", body=state["body"].replace("Target", "Updated"))
            assert changed["body"].strip() == new and changed["attachments"] == labels
            await asyncio.sleep(3)
            saved = await reopen("close")
            assert saved["body"].strip() == new and saved["attachments"] == labels
            style("verify")
            if labels:
                download = await call("download", handle=h, kind="draft", identity=box["mailbox"],
                                      title_or_row=subject, attachment=labels[0])
                copy = Path(download["path"])
                assert copy.parent == root and copy.read_bytes() == path.read_bytes() == payload
                copy.unlink()
            else:
                missing.append(i)
            final = await call("edit_draft", **draft)
            assert final["body"].strip() == new
            assert len(final["attachments"]) == len(labels)
            if labels:
                assert final["attachments"][0].startswith(path.name + " ")
            result = await call("edit_draft", **draft, operation="discard")
            if not result["closed"]:
                remaining = await call("messages", **target, folder="Drafts", contains=subject)
                assert not remaining["row_ids"]
            assert path.read_bytes() == payload
            path.unlink()
            if not box["expanded"]:
                await call("collapse", **target)
            print(i, "reopened bold italic discard OK", "bytes OK" if labels else "NO ATTACHMENT", flush=True)

        if missing:
            raise RuntimeError("Missing attachment coverage", missing)


if __name__ == "__main__":
    if sys.argv[1:] != ["--create-unsent-fixtures"] or not __debug__:
        raise SystemExit("Requires --create-unsent-fixtures and enabled assertions")
    asyncio.run(run())
