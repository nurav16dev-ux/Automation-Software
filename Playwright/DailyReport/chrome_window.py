"""Keep the bot Chrome window minimized while the bots run.

The bots still use a normal (headed) Chrome; only its window is minimized so it
does not pop up on the desktop. Click Chrome on the taskbar to watch a run.
Set RUPEEBIZ_SHOW_CHROME=1 to keep the window on screen instead.
"""
import os

# Shown in front of every bot tab's title while a run uses it, so the Chrome
# window on the taskbar reads "BOT RUNNING" and nobody closes or uses it.
RUNNING_MARK = "\U0001F534 BOT RUNNING \u2013 "
_MARK_SCRIPT = """(() => {
  const mark = %s;
  const keep = () => {
    if (window.__rbUnmarked) return;
    if (!document.title.startsWith(mark)) document.title = mark + document.title;
  };
  const watch = () => {
    keep();
    const head = document.querySelector("head") || document.documentElement;
    if (head) new MutationObserver(keep).observe(head, {subtree: true, childList: true, characterData: true});
  };
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", watch);
  else watch();
})();"""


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


def mark_running(page):
    """Put "BOT RUNNING" in front of this tab's title for as long as the bot uses it."""
    if getattr(page, "_rb_marked", False):
        return
    try:
        import json
        script = _MARK_SCRIPT % json.dumps(RUNNING_MARK)
        page.add_init_script(script)  # every page this tab opens
        page.evaluate(script)          # and the page already open
        page._rb_marked = True
    except Exception as error:  # never stop a run because of the title
        print(f"Could not mark the Chrome tab as running: {error}")


def unmark_running(page):
    """Take the mark off a tab the bot leaves open after the run."""
    try:
        page.evaluate("mark => { window.__rbUnmarked = true;"
                      " if (document.title.startsWith(mark)) document.title = document.title.slice(mark.length); }",
                      RUNNING_MARK)
    except Exception:
        pass


def minimize_window(page):
    """Minimize the Chrome window that holds this page, and mark it as in use."""
    mark_running(page)
    _set_window_state(page, "minimized")


def show_window(page):
    """Bring the window back (used only when you must type something, e.g. an OTP)."""
    _set_window_state(page, "normal")
