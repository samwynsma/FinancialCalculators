import app_help
from apr_dpr_calc import AppreciateDepreciateCalculator


class FakeWindow:
    def __init__(self):
        self.destroyed = False

    def destroy(self):
        self.destroyed = True


def test_on_close_turns_help_off(monkeypatch):
    calculator = AppreciateDepreciateCalculator()
    calculator.window = FakeWindow()
    monkeypatch.setattr(app_help, "is_help_mode", True)

    calculator.on_close()

    assert app_help.is_help_mode is False
    assert calculator.window.destroyed is True
