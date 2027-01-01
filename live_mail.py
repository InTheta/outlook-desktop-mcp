import asyncio, json, sys, uuid, hashlib
from pathlib import Path
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


async def test():
    server = StdioServerParameters(
        command=sys.executable, args=[str(Path(__file__).with_name("server.py"))]
    )
    async with stdio_client(server) as (r, w), ClientSession(r, w) as s:
        await s.initialize()
        names = [t.name for t in (await s.list_tools()).tools]
        print("tools", len(names), flush=True)
        assert not any("send" in n for n in names)

        async def call(tool, **args):
            result = await s.call_tool("outlook_" + tool, args)
            if result.isError:
                raise RuntimeError(tool)
            data = result.structuredContent or json.loads(result.content[0].text)
            return data.get("result", data) if isinstance(data, dict) else data

        windows = await call("windows")
        (h,) = [x["handle"] for x in windows if x["title"].endswith(" - Outlook")]
        boxes = (await call("mailboxes", handle=h))["mailboxes"]
        root = Path.home() / "Downloads" / "Outlook-MCP"
        root.mkdir(exist_ok=True)
        path = root / ("roundtrip-" + uuid.uuid4().hex[:10] + ".txt")
        with path.open("xb") as out:
            out.write(b"Temporary test file. No recipients.\n")
        failed = []
        for i, b in enumerate(boxes):
            if b["account"] == "All Accounts":
                continue
            m = b["mailbox"]
            args = dict(handle=h, mailbox=m)
            subject = "Desktop MCP test " + uuid.uuid4().hex[:12]
            draft = dict(**args, subject=subject)
            verified = False
            stage = "folder"
            try:
                rows = await call("messages", **args)
                assert len(rows["row_ids"]) == len(rows["items"])
                stage = "compose"
                d = await call("compose", **draft, body="Unsent test only")
                assert (
                    d["from"].casefold() == b["account"].casefold()
                    and d["body"].strip() == "Unsent test only"
                )
                verified = True
                stage = "reject mismatched draft"
                for mismatch in ({"subject": subject + " wrong"}, {"mailbox": m + "_wrong"}):
                    result = await s.call_tool(
                        "outlook_edit_draft",
                        {**draft, **mismatch, "operation": "replaceBody", "body": "Unexpected edit"},
                    )
                    assert result.isError
                    unchanged = await call("edit_draft", **draft)
                    assert unchanged["body"].strip() == "Unsent test only"
                stage = "edit"
                revised = "Revised unsent test\r\nSecond line — £"
                d = await call(
                    "edit_draft",
                    **draft,
                    operation="replaceBody",
                    body=revised,
                )
                for state in (d, await call("edit_draft", **draft)):
                    assert state["body"].strip().splitlines() == revised.splitlines()
                stage = "attach"
                up = await call(
                    "attach",
                    handle=h,
                    kind="draft",
                    identity=m,
                    title=subject,
                    filename=path.name,
                )
                assert up["visible"]
                stage = "download"
                d = await call("edit_draft", **draft)
                (att,) = d["attachments"]
                down = await call(
                    "download",
                    handle=h,
                    kind="draft",
                    identity=m,
                    title_or_row=subject,
                    attachment=att,
                )
                copy = Path(down["path"])
                assert copy.parent == root and copy.read_bytes() == path.read_bytes()
                copy.unlink()
                stage = "remove"
                (att,) = (await call("edit_draft", **draft))["attachments"]
                assert not (
                    await call(
                        "edit_draft",
                        **draft,
                        operation="removeAttachment",
                        attachment=att
                    )
                )["attachments"]
                print(i, "ok", d["savedIndicator"], flush=True)
            except Exception:
                failed.append(i)
                print(i, stage, "failed", flush=True)
                if not verified:
                    raise
            finally:
                if verified:
                    assert (await call("edit_draft", **draft, operation="discard"))[
                        "closed"
                    ]
                if not b["expanded"]:
                    await call("collapse", **args)
        path.unlink()
        if failed:
            raise RuntimeError("Incomplete attachment round trips")


if __name__ == "__main__":
    if sys.argv[1:] != ["--use-disposable-profile"]:
        raise SystemExit(
            "This writes synced test items. Use a disposable profile and --use-disposable-profile."
        )
    asyncio.run(test())
