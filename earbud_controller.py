"""
AutoPPT - Earbud Controller
Listens for Bluetooth earbud button presses and controls PowerPoint slides.

Single Click  → Next Slide
Double Click  → Previous Slide

Logs every raw key event with precise timestamps for diagnostics.
Writes real-time status to earbud_status.json so the web dashboard stays in sync.
"""

import time
import threading
import json
import os
import sys
from datetime import datetime
from collections import deque

# Try to import required libraries
try:
    from pynput import keyboard as pynput_keyboard
    PYNPUT_OK = True
except ImportError:
    PYNPUT_OK = False

try:
    import win32com.client
    import pythoncom
    WIN32_OK = True
except ImportError:
    WIN32_OK = False

# ─── Configuration ────────────────────────────────────────────────────────────
DOUBLE_CLICK_THRESHOLD = 0.65   # Max gap (seconds) between presses to register as double click
DEBOUNCE_TIME          = 0.08   # Ignore rapid re-fires within this window (earbud bounce)
LOG_FILE   = os.path.join(os.path.dirname(os.path.abspath(__file__)), "key_log.txt")
STATUS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "earbud_status.json")

# ─── Keys to Watch ────────────────────────────────────────────────────────────
# Bluetooth earbuds typically send media HID events.
if PYNPUT_OK:
    WATCHED_KEYS = {
        "media_play_pause":   pynput_keyboard.Key.media_play_pause,
        "media_next":         pynput_keyboard.Key.media_next,
        "media_previous":     pynput_keyboard.Key.media_previous,
        "media_volume_up":    pynput_keyboard.Key.media_volume_up,
        "media_volume_down":  pynput_keyboard.Key.media_volume_down,
    }
else:
    WATCHED_KEYS = {}

# ─── State ────────────────────────────────────────────────────────────────────
click_times       = []           # Timestamps of recent Play/Pause presses
click_timer       = None         # Timer that fires after double-click window
action_lock       = threading.Lock()
total_next        = 0
total_prev        = 0
last_action       = "—"
last_action_time  = ""
running           = True
session_start     = datetime.now().isoformat()

# Track recent events for the dashboard (ring buffer)
recent_events     = deque(maxlen=200)

# Debounce tracking
_last_press_time  = {}  # key_name → last timestamp


# ─── Logging ──────────────────────────────────────────────────────────────────
def log_key(key_name: str, action: str = "", extra: dict = None):
    """Log a key event to console, file, and in-memory buffer."""
    global last_action, last_action_time

    now     = datetime.now()
    ts      = now.strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
    ts_ms   = int(now.timestamp() * 1000)

    entry = f"[{ts}]  KEY: {key_name:<35}  ACTION: {action}"
    print(entry)

    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(entry + "\n")

    event = {
        "timestamp": ts,
        "timestamp_ms": ts_ms,
        "key": key_name,
        "action": action,
    }
    if extra:
        event.update(extra)
    recent_events.append(event)

    if action:
        last_action = action
        last_action_time = ts
    save_status()


def save_status():
    """Write current state to JSON so the web server can read it."""
    data = {
        "running":          running,
        "last_action":      last_action,
        "last_action_time": last_action_time,
        "total_next":       total_next,
        "total_prev":       total_prev,
        "session_start":    session_start,
        "double_click_ms":  int(DOUBLE_CLICK_THRESHOLD * 1000),
        "debounce_ms":      int(DEBOUNCE_TIME * 1000),
        "timestamp":        datetime.now().isoformat(),
        "recent_events":    list(recent_events)[-30:]  # Last 30 events
    }
    try:
        with open(STATUS_FILE, "w") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass  # Don't crash on file contention


# ─── PowerPoint Control ──────────────────────────────────────────────────────
def get_ppt():
    """Get the active PowerPoint COM object."""
    if not WIN32_OK:
        return None
    try:
        pythoncom.CoInitialize()
        return win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception:
        return None


def do_next():
    """Advance one slide."""
    global total_next
    total_next += 1
    print("  ▶ ACTION: NEXT SLIDE")
    ppt = get_ppt()
    if ppt and ppt.SlideShowWindows.Count > 0:
        try:
            ppt.SlideShowWindows(1).View.Next()
            log_key("⏩ earbud single click", "NEXT SLIDE ✓", {"type": "next", "success": True})
        except Exception as e:
            log_key("⏩ earbud single click", f"NEXT SLIDE — Error: {e}", {"type": "next", "success": False})
    else:
        log_key("⏩ earbud single click", "NEXT SLIDE (no slideshow)", {"type": "next", "success": False})


def do_previous():
    """Go back one slide."""
    global total_prev
    total_prev += 1
    print("  ◀ ACTION: PREVIOUS SLIDE")
    ppt = get_ppt()
    if ppt and ppt.SlideShowWindows.Count > 0:
        try:
            ppt.SlideShowWindows(1).View.Previous()
            log_key("⏪ earbud double click", "PREVIOUS SLIDE ✓", {"type": "prev", "success": True})
        except Exception as e:
            log_key("⏪ earbud double click", f"PREVIOUS SLIDE — Error: {e}", {"type": "prev", "success": False})
    else:
        log_key("⏪ earbud double click", "PREVIOUS SLIDE (no slideshow)", {"type": "prev", "success": False})


# ─── Click Detection Logic ───────────────────────────────────────────────────
def fire_click_action():
    """Called when the double-click window expires. Decides single vs double."""
    global click_times, click_timer
    with action_lock:
        count = len(click_times)

        # Calculate click interval for precision logging
        intervals = []
        if count >= 2:
            for i in range(1, len(click_times)):
                intervals.append(round((click_times[i] - click_times[i - 1]) * 1000, 1))

        click_times = []
        click_timer = None

    if count == 1:
        do_next()
    elif count >= 2:
        if intervals:
            log_key(
                f"(click intervals: {intervals}ms)",
                f"Double click detected — gap {intervals[0]}ms"
            )
        do_previous()


def handle_main_button_press(key_name: str):
    """Handle the primary earbud button with click-counting & debounce."""
    global click_times, click_timer

    now = time.time()

    # Debounce: ignore presses that arrive faster than physics allows
    if key_name in _last_press_time:
        delta = now - _last_press_time[key_name]
        if delta < DEBOUNCE_TIME:
            log_key(key_name, f"(debounced — {round(delta*1000, 1)}ms)")
            return
    _last_press_time[key_name] = now

    log_key(key_name, "", {"raw_press": True, "press_epoch_ms": int(now * 1000)})

    with action_lock:
        click_times.append(now)

        # Reset timer on each new press
        if click_timer is not None:
            click_timer.cancel()

        click_timer = threading.Timer(DOUBLE_CLICK_THRESHOLD, fire_click_action)
        click_timer.daemon = True
        click_timer.start()


# ─── Key Listener ─────────────────────────────────────────────────────────────
def on_key_press(key):
    """Called for every key press. Filters for earbud-relevant keys."""
    try:
        # ── Your earbud sends media_next on DOUBLE-CLICK ──
        # So we map it to PREVIOUS slide
        if key == WATCHED_KEYS.get("media_next"):
            log_key("media_next (earbud double-click)", "PREVIOUS SLIDE via track key")
            do_previous()
            return

        # ── media_previous key → NEXT slide (triple-click on some earbuds) ──
        if key == WATCHED_KEYS.get("media_previous"):
            log_key("media_previous", "NEXT SLIDE via track key")
            do_next()
            return

        # ── Play/Pause → primary single-click button → NEXT slide ──
        # Also handles click-counting in case earbud doesn't send media_next
        if key == WATCHED_KEYS.get("media_play_pause"):
            handle_main_button_press("media_play_pause")
            return

        # Volume keys — log only
        if key == WATCHED_KEYS.get("media_volume_up"):
            log_key("media_volume_up", "volume up (logged)")
            return
        if key == WATCHED_KEYS.get("media_volume_down"):
            log_key("media_volume_down", "volume down (logged)")
            return

        # Other special keys — log for discovery
        if hasattr(key, "name") and key.name:
            log_key(f"special:{key.name}")

    except Exception as e:
        print(f"  Error in key handler: {e}")


# ─── Main ─────────────────────────────────────────────────────────────────────
def main():
    global running

    banner = r"""
╔══════════════════════════════════════════════════════════╗
║          AutoPPT  —  Earbud Slide Controller            ║
╠══════════════════════════════════════════════════════════╣
║                                                          ║
║   🎧  Single Click (Play/Pause) →  Next Slide  ▶        ║
║   🎧🎧 Double Click (Play/Pause) →  Prev Slide  ◀        ║
║   ⏭  Next Track key             →  Next Slide  ▶        ║
║   ⏮  Prev Track key             →  Prev Slide  ◀        ║
║                                                          ║
╚══════════════════════════════════════════════════════════╝"""
    print(banner)
    print(f"\n  pynput available  : {PYNPUT_OK}")
    print(f"  win32com available: {WIN32_OK}")
    print(f"  Log file          : {LOG_FILE}")
    print(f"  Double-click gap  : {DOUBLE_CLICK_THRESHOLD}s  ({int(DOUBLE_CLICK_THRESHOLD*1000)}ms)")
    print(f"  Debounce time     : {DEBOUNCE_TIME}s  ({int(DEBOUNCE_TIME*1000)}ms)")
    print(f"\n  Press Ctrl+C to stop.\n")

    if not PYNPUT_OK:
        print("\n  ERROR: pynput is not installed.")
        print("  Run: pip install pynput")
        sys.exit(1)

    # Session header in log
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(f"\n{'='*65}\n")
        f.write(f"  Session started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"  Double-click threshold: {int(DOUBLE_CLICK_THRESHOLD*1000)}ms\n")
        f.write(f"  Debounce: {int(DEBOUNCE_TIME*1000)}ms\n")
        f.write(f"{'='*65}\n")

    save_status()

    with pynput_keyboard.Listener(on_press=on_key_press) as listener:
        try:
            listener.join()
        except KeyboardInterrupt:
            running = False
            print("\n  Stopped.")
            save_status()


if __name__ == "__main__":
    main()
