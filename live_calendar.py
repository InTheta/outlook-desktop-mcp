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
        import datetime

        day = datetime.date.today().isoformat()
        view = await call("calendar", handle=h)
        print("account headings", len(view["accounts"]))
        for i, account in enumerate(view["accounts"]):
            title = "Desktop MCP test " + uuid.uuid4().hex[:12]
            stage = "create"
            try:
                e = await call(
                    "new_appointment",
                    handle=h,
                    account=account,
                    title=title,
                    start=day + "T22:00",
                    end=day + "T22:30",
                    body="Temporary appointment only",
                )
                assert (
                    e["title"] == title
                    and e["body"].strip() == "Temporary appointment only"
                )
                stage = "save"
                await call(
                    "appointment",
                    handle=e["handle"],
                    title=title,
                    account=account,
                    operation="save",
                )

                async def events():
                    return [
                        v
                        for v in (await call("calendar", handle=h))["events"]
                        if title in v
                    ]

                async def reopen():
                    for attempt in range(4):
                        labels = await events()
                        if labels:
                            break
                        await asyncio.sleep(1)
                    (label,) = labels
                    return await call(
                        "open_appointment",
                        handle=h,
                        account=account,
                        title=title,
                        event=label,
                    )

                stage = "open"
                e = await reopen()
                assert e["body"].strip() == "Temporary appointment only"
                stage = "edit"
                revised = title + " revised"
                await call(
                    "appointment",
                    handle=e["handle"],
                    title=title,
                    account=account,
                    operation="edit",
                    new_title=revised,
                    body="Revised test",
                )
                title = revised
                await call(
                    "appointment",
                    handle=e["handle"],
                    title=title,
                    account=account,
                    operation="save",
                )
                stage = "reopen"
                e = await reopen()
                assert e["body"].strip() == "Revised test"
                stage = "delete"
                await call(
                    "appointment",
                    handle=e["handle"],
                    title=title,
                    account=account,
                    operation="delete",
                )
                await asyncio.sleep(1.5)
                assert not await events()
                print(i + 1, "event roundtrip ok", flush=True)
            except Exception:
                print(i + 1, stage, "failed", flush=True)
                raise


if __name__ == "__main__":
    if sys.argv[1:] != ["--use-disposable-profile"]:
        raise SystemExit(
            "This writes synced test items. Use a disposable profile and --use-disposable-profile."
        )
    asyncio.run(test())
