# PowerPoint to HTML & SCORM 2004 Studio - Web Server (Single Source of Truth: b2b_converter/engine.py)
import base64
import json
import os
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
from flask import Flask, request, jsonify, Response, send_from_directory, send_file

APP_VERSION = "1.0.0"
GITHUB_REPO = "Cinderfox/Scorm-Convertor"

if getattr(sys, 'frozen', False):
    WORKSPACE_DIR = getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))
    RUNTIME_DIR = os.path.dirname(sys.executable)
else:
    WORKSPACE_DIR = os.path.dirname(os.path.abspath(__file__))
    RUNTIME_DIR = WORKSPACE_DIR

if WORKSPACE_DIR not in sys.path:
    sys.path.insert(0, WORKSPACE_DIR)

try:
    from engine import convert_b2b_pptx, build_b2b_scorm_zip_package, generate_b2b_html
except ImportError:
    from .engine import convert_b2b_pptx, build_b2b_scorm_zip_package, generate_b2b_html

PUBLIC_DIR = os.path.join(WORKSPACE_DIR, 'public')
app = Flask(__name__, static_folder=PUBLIC_DIR, static_url_path='')

PORT = int(os.environ.get("PORT", 8095))
if os.environ.get("VERCEL"):
    OUTPUT_DIR = os.path.join(tempfile.gettempdir(), "html_output")
else:
    OUTPUT_DIR = os.path.join(RUNTIME_DIR, "html_output")
os.makedirs(OUTPUT_DIR, exist_ok=True)

STATE_FILE = os.path.join(OUTPUT_DIR, "studio_state.json")

active_presentation = {
    "name": "presentation",
    "html": None,
    "html_path": None,
    "scorm_path": None,
    "slide_meta_list": [],
    "media": {},
    "audio_data": {},
    "dirty": False,
}


def _load_persisted_state():
    if active_presentation.get("slide_meta_list"):
        return
    if not os.path.exists(STATE_FILE):
        return
    try:
        with open(STATE_FILE, "r", encoding="utf-8") as f:
            saved = json.load(f)
        active_presentation["name"] = saved.get("name", "presentation")
        active_presentation["slide_meta_list"] = saved.get("slide_meta_list", [])
        active_presentation["media"] = saved.get("media", {})
        active_presentation["audio_data"] = saved.get("audio_data", {})
        active_presentation["html_path"] = saved.get("html_path")
        active_presentation["scorm_path"] = saved.get("scorm_path")
        if active_presentation["html_path"] and os.path.exists(active_presentation["html_path"]):
            with open(active_presentation["html_path"], "r", encoding="utf-8") as hf:
                active_presentation["html"] = hf.read()
    except Exception as e:
        log_error(f"Could not restore studio state: {e}")


def log_info(msg):
    print(f"[INFO] {msg}", flush=True)


def log_success(msg):
    print(f"[SUCCESS] {msg}", flush=True)


def log_error(msg):
    print(f"[ERROR] {msg}", flush=True)


def _save_studio_state():
    """Persist current studio state quickly without rebuilding HTML/SCORM ZIP."""
    active_presentation["dirty"] = True
    try:
        with open(STATE_FILE, "w", encoding="utf-8") as sf:
            json.dump({
                "name": active_presentation["name"],
                "slide_meta_list": active_presentation["slide_meta_list"],
                "media": active_presentation["media"],
                "audio_data": active_presentation["audio_data"],
                "html_path": active_presentation.get("html_path"),
                "scorm_path": active_presentation.get("scorm_path"),
            }, sf, separators=(",", ":"))
    except Exception as e:
        log_error(f"Could not save studio state: {e}")


def _ensure_outputs_fresh():
    if active_presentation.get("dirty") or not active_presentation.get("html"):
        if active_presentation.get("slide_meta_list"):
            _rebuild_outputs()
            active_presentation["dirty"] = False


def _rebuild_outputs():
    """Regenerate standalone HTML and SCORM 2004 ZIP from current slide_meta_list + audio_data."""
    pptx_name = active_presentation["name"]
    slide_meta_list = active_presentation["slide_meta_list"]
    media = active_presentation["media"]
    audio_data = active_presentation["audio_data"]

    html_content = generate_b2b_html(
        pptx_name,
        slide_meta_list,
        video_data_obj=media,
        audio_data_obj=audio_data,
    )
    output_html_path = os.path.join(OUTPUT_DIR, f"{pptx_name}.html")
    with open(output_html_path, "w", encoding="utf-8") as f:
        f.write(html_content)

    scorm_zip_path = os.path.join(OUTPUT_DIR, f"{pptx_name}_SCORM2004.zip")
    build_b2b_scorm_zip_package(
        pptx_name,
        html_content,
        scorm_zip_path,
        slide_meta_list=slide_meta_list,
        video_data_obj=media,
        audio_data_obj=audio_data,
    )

    active_presentation["html"] = html_content
    active_presentation["html_path"] = output_html_path
    active_presentation["scorm_path"] = scorm_zip_path

    try:
        with open(STATE_FILE, "w", encoding="utf-8") as sf:
            json.dump({
                "name": pptx_name,
                "slide_meta_list": slide_meta_list,
                "media": media,
                "audio_data": audio_data,
                "html_path": output_html_path,
                "scorm_path": scorm_zip_path,
            }, sf)
    except Exception as e:
        log_error(f"Could not save studio state: {e}")


@app.route('/', methods=['GET'])
@app.route('/index.html', methods=['GET'])
@app.route('/converter.html', methods=['GET'])
def serve_index():
    return send_from_directory(PUBLIC_DIR, 'converter.html')


@app.route('/studio', methods=['GET'])
def serve_studio():
    return send_from_directory(PUBLIC_DIR, 'studio.html')


def _ver_tuple(v):
    nums = []
    for part in str(v or "0").lstrip("vV").split("."):
        digits = "".join(ch for ch in part if ch.isdigit())
        nums.append(int(digits or 0))
    return tuple(nums)


@app.route('/api/update/check', methods=['GET'])
def api_update_check():
    if os.environ.get("VERCEL"):
        return jsonify({"supported": False, "current": APP_VERSION})
    try:
        req = urllib.request.Request(
            f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest",
            headers={"Accept": "application/vnd.github+json", "User-Agent": "SCORM-Studio-Updater"},
        )
        with urllib.request.urlopen(req, timeout=6) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        latest = str(data.get("tag_name") or "").lstrip("vV")
        assets = data.get("assets") or []
        exe_asset = next((a for a in assets if str(a.get("name", "")).lower().endswith(".exe")), None)
        dl_url = exe_asset.get("browser_download_url") if exe_asset else None
        has_update = bool(latest and _ver_tuple(latest) > _ver_tuple(APP_VERSION) and (dl_url or not getattr(sys, "frozen", False)))
        return jsonify({
            "supported": True,
            "frozen": bool(getattr(sys, "frozen", False)),
            "current": APP_VERSION,
            "latest": latest or APP_VERSION,
            "hasUpdate": has_update,
            "downloadUrl": dl_url,
            "releaseUrl": data.get("html_url"),
        })
    except Exception as e:
        return jsonify({"supported": True, "current": APP_VERSION, "hasUpdate": False, "error": str(e)})


@app.route('/api/update/apply', methods=['POST'])
def api_update_apply():
    if os.environ.get("VERCEL"):
        return Response("Not available on Vercel.", status=400)
    payload = request.get_json(silent=True) or {}
    dl_url = payload.get("downloadUrl")

    if not getattr(sys, "frozen", False):
        try:
            subprocess.run(["git", "-C", WORKSPACE_DIR, "pull"], check=True, timeout=30)
            def _relaunch_src():
                os.execv(sys.executable, [sys.executable] + sys.argv)
            threading.Timer(0.6, _relaunch_src).start()
            return jsonify({"status": "updating", "mode": "git"})
        except Exception as e:
            return Response(f"Git update failed: {e}", status=500)

    if not dl_url:
        return Response("No .exe asset URL found in release.", status=400)
    try:
        tmp_dir = tempfile.gettempdir()
        new_exe = os.path.join(tmp_dir, "SCORM_Studio_update.exe")
        req = urllib.request.Request(dl_url, headers={"User-Agent": "SCORM-Studio-Updater"})
        with urllib.request.urlopen(req, timeout=120) as resp, open(new_exe, "wb") as out_f:
            while True:
                chunk = resp.read(65536)
                if not chunk:
                    break
                out_f.write(chunk)

        cur_exe = sys.executable
        bat_path = os.path.join(tmp_dir, "scorm_studio_swap.bat")
        with open(bat_path, "w", encoding="utf-8") as bf:
            bf.write(
                "@echo off\r\n"
                "timeout /t 2 /nobreak >nul\r\n"
                f'move /Y "{new_exe}" "{cur_exe}"\r\n'
                f'start "" "{cur_exe}"\r\n'
                'del "%~f0"\r\n'
            )
        subprocess.Popen(["cmd.exe", "/c", bat_path], creationflags=0x08000000, close_fds=True)
        threading.Timer(0.6, lambda: os._exit(0)).start()
        return jsonify({"status": "updating", "mode": "exe"})
    except Exception as e:
        return Response(f"Update failed: {e}", status=500)


@app.route('/upload', methods=['POST'])
def handle_upload():
    try:
        filename_header = request.headers.get('X-File-Name', 'presentation.pptx')
        filename = urllib.parse.unquote(filename_header)
        pptx_name = os.path.splitext(filename)[0] or "presentation"

        log_info(f"Receiving file upload: {filename}...")
        file_bytes = request.get_data()
        if not file_bytes:
            return Response("No file data received.", status=400)

        with tempfile.TemporaryDirectory(prefix="pptx_upload_") as tmp_dir:
            temp_pptx_file = os.path.join(tmp_dir, f"{pptx_name}.pptx")
            with open(temp_pptx_file, 'wb') as tf:
                tf.write(file_bytes)

            output_html_path, slide_meta_list, media = convert_b2b_pptx(
                temp_pptx_file,
                output_dir=OUTPUT_DIR,
                status_callback=log_info,
            )

        if not slide_meta_list or not any(s.get("domHtml") or s.get("bg") for s in slide_meta_list):
            return Response(
                "Failed to parse or render presentation slides.",
                status=500,
                mimetype="text/plain",
            )

        for s in slide_meta_list:
            s.setdefault("audioCues", [])
            adv = int(s.get("advanceAfterMs") or 0)
            sc = max(1, int(s.get("linearStepsCount") or s.get("stepsCount") or 1))
            if adv > 0:
                dur = round(adv / 1000.0, 2)
            elif sc > 1:
                iv_sum = sum(int(x or 0) for x in (s.get("stepIntervals") or [])) / 1000.0
                dur = round(max(5.0, iv_sum + 2.5, sc * 1.4), 1)
            else:
                dur = 5.0
            s.setdefault("studioDurationSec", dur)
            s.setdefault("stepTimes", [round((i / sc) * dur, 2) for i in range(sc)])

        active_presentation["name"] = pptx_name
        active_presentation["slide_meta_list"] = slide_meta_list
        active_presentation["media"] = media or {}
        active_presentation["audio_data"] = {}
        active_presentation["html_path"] = output_html_path

        _rebuild_outputs()

        return jsonify({
            "status": "success",
            "name": pptx_name,
            "studio_url": "/studio",
            "preview_url": "/preview",
            "html_url": "/download/html",
            "scorm_url": "/download/scorm",
            "redirect": "/studio",
        })
    except Exception as e:
        log_error(f"Error processing upload: {e}")
        return Response(f"Server Processing Error: {str(e)}", status=500, mimetype="text/plain")


@app.route('/api/studio/state', methods=['GET'])
def api_studio_state():
    _load_persisted_state()
    slides_summary = []
    media = active_presentation.get("media") or {}
    images_map = media.get("__images__", {}) if isinstance(media, dict) else {}
    for idx, s in enumerate(active_presentation.get("slide_meta_list", [])):
        steps_count = int(s.get("linearStepsCount") or s.get("stepsCount") or 1)
        dur = float(s.get("studioDurationSec") or 5.0)
        step_times = s.get("stepTimes")
        if not isinstance(step_times, list) or len(step_times) != steps_count:
            step_times = [round((i / max(1, steps_count)) * dur, 2) for i in range(steps_count)]
        slides_summary.append({
            "index": idx,
            "stepsCount": steps_count,
            "totalStepsCount": int(s.get("stepsCount") or steps_count),
            "durationSec": dur,
            "stepTimes": step_times,
            "hasVideo": bool(s.get("hasVideo", False)),
            "videoKey": s.get("videoKey", ""),
            "left": float(s.get("left", 0) or 0),
            "top": float(s.get("top", 0) or 0),
            "width": float(s.get("width", 100) or 100),
            "height": float(s.get("height", 100) or 100),
            "audioCues": s.get("audioCues", []),
            "domHtml": s.get("domHtml", ""),
            "slideWidth": int(s.get("slideWidth") or 1280),
            "slideHeight": int(s.get("slideHeight") or 720),
            "animWaves": s.get("animWaves", []),
            "interactiveEffects": s.get("interactiveEffects", {}),
            "triggerMap": s.get("triggerMap", {}),
            "triggerLabels": s.get("triggerLabels", {}),
            "transition": s.get("transition", {"type": "none", "dur": 600}),
        })
    return jsonify({
        "hasDeck": bool(slides_summary),
        "name": active_presentation.get("name", "presentation"),
        "slides": slides_summary,
        "imageData": images_map,
    })


@app.route('/api/studio/slide/<int:slide_idx>', methods=['PATCH'])
def api_studio_update_slide(slide_idx):
    _load_persisted_state()
    slides = active_presentation.get("slide_meta_list", [])
    if slide_idx < 0 or slide_idx >= len(slides):
        return Response("Slide not found.", status=404)
    payload = request.get_json(silent=True) or {}
    if "durationSec" in payload:
        try:
            old_dur = float(slides[slide_idx].get("studioDurationSec") or 6.0)
            dur = max(1.0, float(payload["durationSec"]))
            slides[slide_idx]["studioDurationSec"] = round(dur, 2)
            st_times = slides[slide_idx].get("stepTimes")
            if isinstance(st_times, list) and old_dur > 0:
                slides[slide_idx]["stepTimes"] = [min(dur, round(t * (dur / old_dur), 2)) for t in st_times]
        except (TypeError, ValueError):
            return Response("Invalid durationSec.", status=400)
    if "stepTimes" in payload and isinstance(payload["stepTimes"], list):
        dur = float(slides[slide_idx].get("studioDurationSec") or 6.0)
        cleaned = []
        for t in payload["stepTimes"]:
            try:
                cleaned.append(round(min(dur, max(0.0, float(t))), 2))
            except (TypeError, ValueError):
                pass
        if cleaned:
            cleaned[0] = 0.0
            slides[slide_idx]["stepTimes"] = sorted(cleaned)
    _save_studio_state()
    return jsonify({
        "status": "success",
        "durationSec": slides[slide_idx]["studioDurationSec"],
        "stepTimes": slides[slide_idx].get("stepTimes", []),
    })


@app.route('/api/studio/slide/<int:slide_idx>/step/<int:step_idx>', methods=['GET'])
def api_studio_slide_image(slide_idx, step_idx):
    slides = active_presentation.get("slide_meta_list", [])
    if slide_idx < 0 or slide_idx >= len(slides):
        return Response("Slide not found.", status=404)
    step_bgs = slides[slide_idx].get("stepBgs") or []
    if step_idx < 0 or step_idx >= len(step_bgs):
        b64_img = slides[slide_idx].get("bg", "")
    else:
        b64_img = step_bgs[step_idx]
    if not b64_img:
        return Response("Slide image not available.", status=404)
    raw_b64 = b64_img.split(",", 1)[1] if "," in b64_img else b64_img
    return Response(base64.b64decode(raw_b64), mimetype="image/png")


@app.route('/api/studio/audio', methods=['POST'])
def api_studio_add_audio():
    _load_persisted_state()
    slides = active_presentation.get("slide_meta_list", [])
    if not slides:
        return Response("No active presentation loaded.", status=400)

    audio_file = request.files.get("file")
    if not audio_file or not audio_file.filename:
        return Response("No audio file uploaded.", status=400)

    try:
        slide_idx = int(request.form.get("slideIndex", 0))
        step_idx = int(request.form.get("stepIndex", 0))
        trigger_step_raw = request.form.get("triggerStep")
        trigger_step = int(trigger_step_raw) if trigger_step_raw not in (None, "", "null") else None
        delay_ms = max(0, int(float(request.form.get("delayMs", 0) or 0)))
        duration_sec = max(0.2, float(request.form.get("durationSec", 5.0) or 5.0))
        volume = min(1.0, max(0.0, float(request.form.get("volume", 1.0) or 1.0)))
        across_slides = str(request.form.get("acrossSlides", "true" if trigger_step is None else "false")).lower() in ("1", "true", "yes", "on")
        end_slide_raw = request.form.get("endSlide")
        end_slide = int(end_slide_raw) if (end_slide_raw not in (None, "", "null")) else None
        loop_audio = str(request.form.get("loop", "false")).lower() in ("1", "true", "yes", "on")
    except ValueError:
        return Response("Invalid slide/step/delay parameters.", status=400)

    if slide_idx < 0 or slide_idx >= len(slides):
        return Response("Invalid slide index.", status=400)

    raw_bytes = audio_file.read()
    if not raw_bytes:
        return Response("Empty audio file.", status=400)

    audio_key = f"audio_{slide_idx}_{trigger_step if trigger_step is not None else step_idx}_{int(time.time() * 1000)}"
    ext = os.path.splitext(audio_file.filename)[1].lower()
    mime = "audio/mpeg" if ext == ".mp3" else ("audio/wav" if ext == ".wav" else "audio/mp4")
    b64_str = base64.b64encode(raw_bytes).decode("ascii")
    active_presentation["audio_data"][audio_key] = f"data:{mime};base64,{b64_str}"

    # If attaching to an interactive click trigger, replace any existing MP3 on that same trigger (no overlap)
    if trigger_step is not None:
        old_cues = [c for c in slides[slide_idx].get("audioCues", []) if c.get("triggerStep") == trigger_step]
        for oc in old_cues:
            active_presentation["audio_data"].pop(oc.get("audioKey"), None)
        slides[slide_idx]["audioCues"] = [
            c for c in slides[slide_idx].get("audioCues", []) if c.get("triggerStep") != trigger_step
        ]

    cue = {
        "audioKey": audio_key,
        "step": step_idx,
        "triggerStep": trigger_step,
        "delayMs": delay_ms,
        "trimStartSec": 0.0,
        "durationSec": round(duration_sec, 2),
        "volume": round(volume, 2),
        "acrossSlides": False if trigger_step is not None else across_slides,
        "endSlide": end_slide,
        "loop": loop_audio,
        "label": os.path.basename(audio_file.filename),
    }
    slides[slide_idx].setdefault("audioCues", []).append(cue)

    _save_studio_state()
    return jsonify({"status": "success", "cue": cue})


@app.route('/api/studio/audio/<audio_key>', methods=['PATCH'])
def api_studio_update_audio(audio_key):
    _load_persisted_state()
    slides = active_presentation.get("slide_meta_list", [])
    payload = request.get_json(silent=True) or {}

    found_cue = None
    found_slide_idx = None
    for s_idx, s in enumerate(slides):
        for c in s.get("audioCues", []):
            if c.get("audioKey") == audio_key:
                found_cue = c
                found_slide_idx = s_idx
                break
        if found_cue:
            break

    if not found_cue:
        return Response("Audio cue not found.", status=404)

    new_slide_idx = int(payload.get("slideIndex", found_slide_idx))
    if new_slide_idx < 0 or new_slide_idx >= len(slides):
        return Response("Invalid slideIndex.", status=400)

    if "stepIndex" in payload:
        found_cue["step"] = max(0, int(payload["stepIndex"]))
    if "delayMs" in payload:
        found_cue["delayMs"] = max(0, int(round(float(payload["delayMs"]))))
    if "trimStartSec" in payload:
        found_cue["trimStartSec"] = max(0.0, round(float(payload["trimStartSec"]), 2))
    if "durationSec" in payload:
        found_cue["durationSec"] = max(0.2, round(float(payload["durationSec"]), 2))
    if "volume" in payload:
        found_cue["volume"] = min(1.0, max(0.0, round(float(payload["volume"]), 2)))
    if "acrossSlides" in payload:
        found_cue["acrossSlides"] = bool(payload["acrossSlides"])
    if "endSlide" in payload:
        es = payload["endSlide"]
        found_cue["endSlide"] = int(es) if es not in (None, "", "null") else None
    if "loop" in payload:
        found_cue["loop"] = bool(payload["loop"])

    if new_slide_idx != found_slide_idx:
        slides[found_slide_idx]["audioCues"] = [
            c for c in slides[found_slide_idx].get("audioCues", []) if c.get("audioKey") != audio_key
        ]
        slides[new_slide_idx].setdefault("audioCues", []).append(found_cue)

    _save_studio_state()
    return jsonify({"status": "success", "cue": found_cue, "slideIndex": new_slide_idx})


@app.route('/api/studio/video/<video_key>', methods=['GET'])
def api_studio_get_video(video_key):
    _load_persisted_state()
    media = active_presentation.get("media") or {}
    data_uri = media.get(video_key)
    if not data_uri:
        return Response("Video not found.", status=404)
    header, b64_payload = data_uri.split(",", 1) if "," in data_uri else ("data:video/mp4;base64", data_uri)
    mime = header.split(";")[0].replace("data:", "") or "video/mp4"
    return Response(base64.b64decode(b64_payload), mimetype=mime)


@app.route('/api/studio/audio/<audio_key>', methods=['GET'])
def api_studio_get_audio(audio_key):
    data_uri = active_presentation.get("audio_data", {}).get(audio_key)
    if not data_uri:
        return Response("Audio not found.", status=404)
    header, b64_payload = data_uri.split(",", 1) if "," in data_uri else ("data:audio/mpeg;base64", data_uri)
    mime = header.split(";")[0].replace("data:", "") or "audio/mpeg"
    return Response(base64.b64decode(b64_payload), mimetype=mime)


@app.route('/api/studio/audio/<audio_key>', methods=['DELETE'])
def api_studio_delete_audio(audio_key):
    _load_persisted_state()
    removed = False
    if audio_key in active_presentation.get("audio_data", {}):
        del active_presentation["audio_data"][audio_key]
        removed = True

    for s in active_presentation.get("slide_meta_list", []):
        cues = s.get("audioCues", [])
        filtered = [c for c in cues if c.get("audioKey") != audio_key]
        if len(filtered) != len(cues):
            s["audioCues"] = filtered
            removed = True

    if not removed:
        return Response("Audio cue not found.", status=404)

    _save_studio_state()
    return jsonify({"status": "success"})


@app.route('/preview', methods=['GET'])
def handle_preview():
    _load_persisted_state()
    _ensure_outputs_fresh()
    html_content = active_presentation.get("html")
    if not html_content and active_presentation.get("html_path") and os.path.exists(active_presentation["html_path"]):
        with open(active_presentation["html_path"], "r", encoding="utf-8") as f:
            html_content = f.read()

    if not html_content:
        return Response("No converted presentation found.", status=404)

    return Response(html_content, mimetype="text/html; charset=utf-8")


@app.route('/download', methods=['GET'])
@app.route('/download/html', methods=['GET'])
def handle_download():
    _load_persisted_state()
    _ensure_outputs_fresh()
    html_content = active_presentation.get("html")
    if not html_content and active_presentation.get("html_path") and os.path.exists(active_presentation["html_path"]):
        with open(active_presentation["html_path"], "r", encoding="utf-8") as f:
            html_content = f.read()

    if not html_content:
        return Response("No converted presentation found.", status=404)

    filename = f"{active_presentation['name']}.html"
    safe_filename = urllib.parse.quote(filename)

    return Response(
        html_content,
        mimetype="text/html; charset=utf-8",
        headers={
            "Content-Disposition": f'attachment; filename="{safe_filename}"; filename*=UTF-8\'\'{safe_filename}'
        }
    )


@app.route('/download/scorm', methods=['GET'])
def handle_download_scorm():
    _load_persisted_state()
    _ensure_outputs_fresh()
    version = request.args.get("version", "2004").strip()
    if version not in ("1.2", "2004"):
        return Response("Invalid SCORM version. Expected '1.2' or '2004'.", status=400)

    pptx_name = active_presentation.get("name", "presentation")
    html_content = active_presentation.get("html")
    slide_meta_list = active_presentation.get("slide_meta_list") or []
    media = active_presentation.get("media") or {}
    audio_data = active_presentation.get("audio_data") or {}

    if not html_content or not slide_meta_list:
        scorm_path = active_presentation.get("scorm_path")
        if not scorm_path or not os.path.exists(scorm_path):
            return Response("No SCORM package found.", status=404)
        return send_file(
            scorm_path,
            mimetype="application/zip",
            as_attachment=True,
            download_name=f"{pptx_name}_SCORM2004.zip",
        )

    suffix = "SCORM12" if version == "1.2" else "SCORM2004"
    scorm_zip_path = os.path.join(OUTPUT_DIR, f"{pptx_name}_{suffix}.zip")
    build_b2b_scorm_zip_package(
        pptx_name,
        html_content,
        scorm_zip_path,
        slide_meta_list=slide_meta_list,
        video_data_obj=media,
        scorm_version=version,
        audio_data_obj=audio_data,
    )

    return send_file(
        scorm_zip_path,
        mimetype="application/zip",
        as_attachment=True,
        download_name=f"{pptx_name}_{suffix}.zip",
    )


if __name__ == "__main__":
    log_success(f"Python Conversion Studio starting on port {PORT}...")
    app.run(host='0.0.0.0', port=PORT)
