"""
AutoPPT - PowerPoint Remote Controller Backend
Controls PowerPoint slides via HTTP API using win32com.
Serves the web dashboard and earbud key log / status.
"""

from flask import Flask, jsonify, send_from_directory, request
from flask_cors import CORS
import os
import json
import time

app = Flask(__name__, static_folder=".")
CORS(app)

BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
LOG_FILE    = os.path.join(BASE_DIR, "key_log.txt")
STATUS_FILE = os.path.join(BASE_DIR, "earbud_status.json")

# Try to import win32com for PowerPoint control
try:
    import win32com.client
    import pythoncom
    PPT_AVAILABLE = True
except ImportError:
    PPT_AVAILABLE = False
    print("WARNING: win32com not available. Running in DEMO mode.")

# ─── Demo state (for when PPT isn't available) ───────────────────────────────
demo_state = {"current_slide": 1, "total_slides": 10}


def get_ppt_app():
    if not PPT_AVAILABLE:
        return None
    try:
        pythoncom.CoInitialize()
        ppt = win32com.client.GetActiveObject("PowerPoint.Application")
        return ppt
    except Exception:
        return None


# ═══════════════════════════════════════════════════════════════════════════════
#   STATIC
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/")
def index():
    return send_from_directory(".", "index.html")


# ═══════════════════════════════════════════════════════════════════════════════
#   STATUS
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/status")
def status():
    if not PPT_AVAILABLE:
        return jsonify({
            "connected": False, "demo_mode": True,
            "message": "win32com not installed – running in Demo Mode",
            "current_slide": demo_state["current_slide"],
            "total_slides":  demo_state["total_slides"],
            "presentation_name": "Demo Presentation.pptx"
        })
    ppt = get_ppt_app()
    if not ppt:
        return jsonify({
            "connected": False, "demo_mode": False,
            "message": "PowerPoint is not running. Please open a presentation.",
            "current_slide": 0, "total_slides": 0, "presentation_name": ""
        })
    try:
        if ppt.SlideShowWindows.Count == 0:
            pres = ppt.ActivePresentation
            return jsonify({
                "connected": True, "slideshow_active": False, "demo_mode": False,
                "message": "Presentation open but not in slideshow mode. Press F5.",
                "current_slide": 1, "total_slides": pres.Slides.Count,
                "presentation_name": os.path.basename(pres.FullName)
            })
        ssw     = ppt.SlideShowWindows(1)
        view    = ssw.View
        current = view.CurrentShowPosition
        total   = ppt.ActivePresentation.Slides.Count
        name    = os.path.basename(ppt.ActivePresentation.FullName)
        return jsonify({
            "connected": True, "slideshow_active": True, "demo_mode": False,
            "message": "Slideshow running",
            "current_slide": current, "total_slides": total, "presentation_name": name
        })
    except Exception as e:
        return jsonify({
            "connected": False, "demo_mode": False, "message": f"Error: {str(e)}",
            "current_slide": 0, "total_slides": 0, "presentation_name": ""
        })


# ═══════════════════════════════════════════════════════════════════════════════
#   SLIDE CONTROLS
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/next", methods=["POST"])
def next_slide():
    if not PPT_AVAILABLE:
        demo_state["current_slide"] = min(demo_state["current_slide"] + 1, demo_state["total_slides"])
        return jsonify({"success": True, "action": "next", "demo_mode": True,
                        "current_slide": demo_state["current_slide"]})
    ppt = get_ppt_app()
    if not ppt:
        return jsonify({"success": False, "message": "PowerPoint not running"})
    try:
        if ppt.SlideShowWindows.Count > 0:
            ppt.SlideShowWindows(1).View.Next()
            pos = ppt.SlideShowWindows(1).View.CurrentShowPosition
            return jsonify({"success": True, "action": "next", "current_slide": pos})
        return jsonify({"success": False, "message": "No active slideshow. Start the presentation (F5)."})
    except Exception as e:
        return jsonify({"success": False, "message": str(e)})


@app.route("/api/previous", methods=["POST"])
def previous_slide():
    if not PPT_AVAILABLE:
        demo_state["current_slide"] = max(demo_state["current_slide"] - 1, 1)
        return jsonify({"success": True, "action": "previous", "demo_mode": True,
                        "current_slide": demo_state["current_slide"]})
    ppt = get_ppt_app()
    if not ppt:
        return jsonify({"success": False, "message": "PowerPoint not running"})
    try:
        if ppt.SlideShowWindows.Count > 0:
            ppt.SlideShowWindows(1).View.Previous()
            pos = ppt.SlideShowWindows(1).View.CurrentShowPosition
            return jsonify({"success": True, "action": "previous", "current_slide": pos})
        return jsonify({"success": False, "message": "No active slideshow."})
    except Exception as e:
        return jsonify({"success": False, "message": str(e)})


@app.route("/api/goto/<int:slide_num>", methods=["POST"])
def goto_slide(slide_num):
    if not PPT_AVAILABLE:
        if 1 <= slide_num <= demo_state["total_slides"]:
            demo_state["current_slide"] = slide_num
            return jsonify({"success": True, "action": "goto", "slide": slide_num, "demo_mode": True})
        return jsonify({"success": False, "message": f"Out of range (1–{demo_state['total_slides']})"})
    ppt = get_ppt_app()
    if not ppt:
        return jsonify({"success": False, "message": "PowerPoint not running"})
    try:
        if ppt.SlideShowWindows.Count > 0:
            total = ppt.ActivePresentation.Slides.Count
            if 1 <= slide_num <= total:
                ppt.SlideShowWindows(1).View.GotoSlide(slide_num)
                return jsonify({"success": True, "action": "goto", "slide": slide_num})
            return jsonify({"success": False, "message": f"Slide {slide_num} out of range (1–{total})"})
        return jsonify({"success": False, "message": "No active slideshow"})
    except Exception as e:
        return jsonify({"success": False, "message": str(e)})


@app.route("/api/start", methods=["POST"])
def start_slideshow():
    if not PPT_AVAILABLE:
        return jsonify({"success": True, "action": "start", "demo_mode": True})
    ppt = get_ppt_app()
    if not ppt:
        return jsonify({"success": False, "message": "PowerPoint not running"})
    try:
        ppt.ActivePresentation.SlideShowSettings.Run()
        return jsonify({"success": True, "action": "start"})
    except Exception as e:
        return jsonify({"success": False, "message": str(e)})


@app.route("/api/end", methods=["POST"])
def end_slideshow():
    if not PPT_AVAILABLE:
        return jsonify({"success": True, "action": "end", "demo_mode": True})
    ppt = get_ppt_app()
    if not ppt:
        return jsonify({"success": False, "message": "PowerPoint not running"})
    try:
        if ppt.SlideShowWindows.Count > 0:
            ppt.SlideShowWindows(1).View.Exit()
            return jsonify({"success": True, "action": "end"})
        return jsonify({"success": False, "message": "No active slideshow"})
    except Exception as e:
        return jsonify({"success": False, "message": str(e)})


# ═══════════════════════════════════════════════════════════════════════════════
#   EARBUD LOG & STATUS
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/keylog")
def keylog():
    """Return last N lines of the key log."""
    n = request.args.get("lines", 60, type=int)
    if not os.path.exists(LOG_FILE):
        return jsonify({"lines": [], "total": 0})
    with open(LOG_FILE, "r", encoding="utf-8") as f:
        all_lines = f.readlines()
    recent = [l.rstrip() for l in all_lines[-n:] if l.strip()]
    return jsonify({"lines": recent, "total": len(all_lines)})


@app.route("/api/earbud_status")
def earbud_status():
    """Return earbud controller status (read from status JSON file)."""
    if not os.path.exists(STATUS_FILE):
        return jsonify({
            "running": False, "last_action": "—",
            "total_next": 0, "total_prev": 0,
            "recent_events": []
        })
    try:
        with open(STATUS_FILE, "r") as f:
            data = json.load(f)
        return jsonify(data)
    except (json.JSONDecodeError, IOError):
        return jsonify({
            "running": False, "last_action": "—",
            "total_next": 0, "total_prev": 0,
            "recent_events": []
        })


@app.route("/api/keylog/clear", methods=["POST"])
def clear_keylog():
    """Clear the key log file."""
    try:
        open(LOG_FILE, "w").close()
    except Exception:
        pass
    return jsonify({"success": True})


# ═══════════════════════════════════════════════════════════════════════════════
#   MAIN
# ═══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    print(r"""
╔══════════════════════════════════════════════════════════╗
║          AutoPPT  —  Web Server                         ║
╠══════════════════════════════════════════════════════════╣
║  Open http://localhost:5000 in your browser              ║
║  Run earbud_controller.py in a separate terminal         ║
╚══════════════════════════════════════════════════════════╝""")
    print(f"  win32com available : {PPT_AVAILABLE}")
    print(f"  Serving on         : http://0.0.0.0:5000")
    print()
    app.run(host="0.0.0.0", port=5000, debug=False)
