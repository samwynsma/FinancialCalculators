import app_help
from gui_menu import schedule_menu_help


class FakeRoot:
    def __init__(self):
        self.idle_callbacks = []

    def after_idle(self, callback, *args):
        self.idle_callbacks.append((callback, args))


def test_menu_help_is_scheduled_after_button_callback(monkeypatch):
    root = FakeRoot()
    calls = []
    monkeypatch.setattr(
        app_help, "get_help", lambda category, index: calls.append((category, index))
    )

    schedule_menu_help(root, 3)

    assert calls == []
    assert len(root.idle_callbacks) == 1
    callback, args = root.idle_callbacks[0]
    callback(*args)

    assert calls == [("Menu", 3)]
