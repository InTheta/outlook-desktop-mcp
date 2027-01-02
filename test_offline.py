import subprocess, unittest, tempfile
from pathlib import Path
from unittest.mock import patch
import server


class ContractTests(unittest.TestCase):
    def test_rich_edit_plan(self):
        subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-File",
             str(Path(__file__).with_name("test_rich.ps1"))],
            check=True, timeout=15,
        )

    def test_no_plain_text_fallback(self):
        source = Path(__file__).with_name("desktop.ps1").read_text()
        edit = source.split("elseif($req.action -eq 'changeDraft'){")[1].split("}elseif")[0]
        self.assertIn("Assert-Draft", edit)
        self.assertIn("Edit-Span", edit)
        self.assertNotIn("Set-Value", edit)
        rich = Path(__file__).with_name("rich.ps1").read_text()
        for unsafe in ("SendWait(", ".SetValue(", "Set-Value ", "Clipboard"):
            self.assertNotIn(unsafe, rich)

    def test_edit_draft(self):
        target = (123, "primaryMailboxRoot_test", "Exact subject")
        body = "First\r\nSecond — £"
        with patch("server.desktop") as desktop:
            with self.assertRaises(ValueError):
                server.outlook_edit_draft(*target, operation="replaceBody")
            desktop.assert_not_called()
            server.outlook_edit_draft(*target, operation="replaceBody", body=body)
            desktop.assert_called_once_with(
                123, "changeDraft", target[1], subject=target[2], body=body, attachment=""
            )
            server.outlook_edit_draft(*target)
            self.assertEqual(desktop.call_args.args[1], "draftInfo")

    def test_registry(self):
        tools = server.app._tool_manager.list_tools()
        self.assertTrue(
            {"outlook_compose", "outlook_attach", "outlook_calendar", "outlook_read", "outlook_edit_draft"}
            <= {t.name for t in tools}
        )
        self.assertFalse(any("send" in t.name for t in tools))

    def test_appointment_times(self):
        day = "2030-01-08T"
        self.assertEqual(
            server.schedule(day + "00:30", day + "12:30"),
            {
                "Start date": "2030-01-08",
                "Start time": "12:30 AM",
                "End time": "12:30 PM",
            },
        )
        for end in [day + "00:00", day + "00:30", "2030-01-09T02:00"]:
            with self.assertRaises(ValueError):
                server.schedule(day + "00:30", end)

    def test_file_boundary(self):
        with tempfile.TemporaryDirectory() as base, patch(
            "server.exchange", return_value=Path(base)
        ):
            p = Path(base) / "test file.txt"
            p.write_bytes(b"test")
            self.assertEqual(server.input_file(p.name), p)
            for name in [
                "../test",
                "..",
                "NUL.txt",
                "a:b",
                "C:\\test",
                "\\\\remote\\test",
                "file*",
                "bad?name",
            ]:
                with self.assertRaises(ValueError):
                    server.input_file(name)
            link = Path(base) / "another"
            link.hardlink_to(p)
            with self.assertRaises(ValueError):
                server.input_file(p.name)

    def test_invalid_requests(self):
        with patch("server.desktop") as driver:
            for address in [
                "test@example.invalid\nBcc: t@example.invalid",
                "a{ENTER}@example.org",
                "a;b@example.org",
            ]:
                with self.assertRaises(ValueError):
                    server.outlook_draft_recipient(1, "account", "subject", address)
            with self.assertRaises(ValueError):
                server.outlook_change_message(
                    1, "account", "Inbox", "row", "move", "Always move to Other inbox"
                )
            with self.assertRaises(ValueError):
                server.outlook_edit_draft(1, "account", "subject", "replaceBody")
            driver.assert_not_called()

    def test_mutex(self):
        with server.desktop_session(), server.desktop_session():
            pass

    def test_calendar_no_send(self):
        source = Path(__file__).with_name("desktop.ps1").read_text()
        self.assertNotIn("Click (Button 'Send", source)
        self.assertIn("Assert-Solo", source)
        self.assertIn("Are you sure you want to delete this event?", source)
        self.assertNotIn("{ENTER}", source.upper())
