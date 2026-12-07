"""Keep the bot Chrome window minimized while the bots run.

The bots still use a normal (headed) Chrome; only its window is minimized so it
does not pop up on the desktop. Click Chrome on the taskbar to watch a run.
Set RUPEEBIZ_SHOW_CHROME=1 to keep the window on screen instead.
"""
import os


def _set_window_state(page, state):
    if os.getenv("RUPEEBIZ_SHOW_CHROME", "").strip() == "1":
        return
    try:
        session = page.context.new_cdp_session(page)
        try:
            window = session.send("Browser.getWindowForTarget")
            session.send("Browser.setWindowBounds",
                         {"windowId": window["windowId"], "bounds": {"windowState": state}})
        finally:
            session.detach()
    except Exception as error:  # never stop a run because of the window
        print(f"Could not set the Chrome window to {state}: {error}")


def minimize_window(page):
    """Minimize the Chrome window that holds this page."""
    _set_window_state(page, "minimized")


def show_window(page):
    """Bring the window back (used only when you must type something, e.g. an OTP)."""
    _set_window_state(page, "normal")
