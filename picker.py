import os, time, ctypes
from pathlib import Path
import win32gui as gui


def picker(owner, operation, path):
    saving = operation == "save"
    titles = (
        ("Save As", "Save as", "Warning: this site can see edits you make")
        if saving
        else ("Open",)
    )
    for _ in range(50):
        windows = []

        def check(h, _):
            if (
                gui.GetWindow(h, 4) == owner
                and gui.GetClassName(h) == "#32770"
                and gui.GetWindowText(h) in titles
                and gui.IsWindowVisible(h)
            ):
                windows.append(h)

        gui.EnumWindows(check, None)
        if len(windows) == 1:
            break
        time.sleep(0.1)
    else:
        raise RuntimeError("Expected one Outlook file dialog")
    d = windows[0]
    time.sleep(0.3)
    edits = []

    def child(h, _):
        if (
            gui.GetClassName(h) == "Edit"
            and gui.GetDlgCtrlID(h) in (1148, 1001)
            and gui.IsWindowVisible(h)
        ):
            edits.append(h)

    gui.EnumChildWindows(d, child, None)
    button = gui.GetDlgItem(d, 1)
    if len(edits) != 1 or gui.GetWindowText(button).replace("&", "") != (
        "Save" if saving else "Open"
    ):
        raise RuntimeError("Unexpected file picker")
    if saving and os.path.lexists(path):
        raise FileExistsError("Refusing to overwrite")
    if not gui.SendMessage(edits[0], 12, 0, str(path)):
        raise RuntimeError("File name rejected")
    time.sleep(0.25)
    value = ctypes.create_unicode_buffer(32768)
    gui.SendMessage(edits[0], 13, len(value), ctypes.addressof(value))
    if value.value != str(path) or (saving and os.path.lexists(path)):
        raise RuntimeError("File picker value changed")
    if gui.GetWindow(d, 4) != owner or gui.GetWindowText(d) not in titles:
        raise RuntimeError("Dialog changed")
    gui.PostMessage(button, 245, 0, 0)
    for _ in range(60):
        time.sleep(0.15)
        if not gui.IsWindow(d) and (not saving or path.is_file()):
            return
    raise RuntimeError("File action uncertain. Inspect Outlook before retrying.")
