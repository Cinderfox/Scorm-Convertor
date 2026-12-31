# PowerPoint to HTML & SCORM 2004 Studio - Web Server (Single Source of Truth: b2b_converter/engine.py)
import base64
import io
import json
import re
import zipfile
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
import uuid
from flask import Flask, request, jsonify, Response, send_from_directory, send_file

APP_VERSION = "1.2.0"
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
    OUTPUT_DIR = os.path.join(tempfile.gettempdir(), "output")
else:
    OUTPUT_DIR = os.path.join(RUNTIME_DIR, "output")
os.makedirs(OUTPUT_DIR, exist_ok=True)

STATE_FILE = os.path.join(OUTPUT_DIR, "studio_state.json")
MEDIA_STORE_FILE = os.path.join(OUTPUT_DIR, "media_store.json")
PROJECTS_DIR = os.path.join(OUTPUT_DIR, "projects")
PROJECTS_INDEX_FILE = os.path.join(OUTPUT_DIR, "projects_index.json")

DEFAULT_PLAYER_SETTINGS = {
    "playbackMode": "autoplay",
    "navMode": "strict",
    "resumeMode": "always",
    "reportScore": False,
    "showMute": True,
    "showMenu": True,
    "showSpeed": False,
    "playerTheme": "light",
    "audioLanguages": ["English"],
    "defaultAudioLang": "English",
}


def _sanitize_audio_languages(raw_langs):
    cleaned = []
    seen = set()
    for item in (raw_langs or []):
        if isinstance(item, dict):
            name = str(item.get("label") or item.get("code") or "").strip()[:40]
        else:
            name = str(item or "").strip()[:40]
        key = name.lower()
        if not name or key in seen:
            continue
        seen.add(key)
        cleaned.append(name)
    if not cleaned:
        cleaned = ["English"]
    return cleaned

active_presentation = {
    "project_id": "default",
    "name": "presentation",
    "html": None,
    "slide_meta_list": [],
    "media": {},
    "audio_data": {},
    "player_settings": dict(DEFAULT_PLAYER_SETTINGS),
    "dirty": False,
}


def _cleanup_redundant_outputs():
    """Keep studio_state.json as the single source of truth in OUTPUT_DIR."""
    try:
        for fname in os.listdir(OUTPUT_DIR):
            if fname.lower().endswith((".html", ".zip")):
                try:
                    os.remove(os.path.join(OUTPUT_DIR, fname))
                except OSError:
                    pass
    except OSError:
        pass


def _slugify_project_id(name):
    import re
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", str(name or "project")).strip("_")[:32] or "project"
    return f"{slug}_{int(time.time() * 1000) % 1000000}"


def _project_paths(project_id):
    pdir = os.path.join(PROJECTS_DIR, str(project_id or "default"))
    return (
        pdir,
        os.path.join(pdir, "studio_state.json"),
        os.path.join(pdir, "assets"),
        os.path.join(pdir, "media_store.json"),
    )


_MIME_EXT_MAP = {
    "image/png": "png",
    "image/jpeg": "jpg",
    "image/jpg": "jpg",
    "image/gif": "gif",
    "image/webp": "webp",
    "image/svg+xml": "svg",
    "audio/mpeg": "mp3",
    "audio/mp3": "mp3",
    "audio/wav": "wav",
    "audio/ogg": "ogg",
    "audio/mp4": "m4a",
    "audio/x-m4a": "m4a",
    "video/mp4": "mp4",
    "video/webm": "webm",
}


def _decode_data_uri(uri):
    if not isinstance(uri, str) or not uri.startswith("data:") or ";base64," not in uri:
        return None, None
    header, b64_data = uri.split(";base64,", 1)
    mime = header[5:].split(";")[0].strip().lower() or "application/octet-stream"
    try:
        return mime, base64.b64decode(b64_data)
    except Exception:
        return None, None


def _write_assets_dir(assets_dir, media, audio_data):
    import re
    import shutil
    if os.path.exists(assets_dir):
        shutil.rmtree(assets_dir, ignore_errors=True)
    os.makedirs(assets_dir, exist_ok=True)
    index = {"images": {}, "video": {}, "audio": {}}

    def _save_item(bucket, prefix, idx_num, key, uri):
        mime, raw = _decode_data_uri(uri)
        if raw is None:
            return
        ext = _MIME_EXT_MAP.get(mime, "bin")
        safe_key = re.sub(r"[^a-zA-Z0-9_-]+", "_", str(key))[:36].strip("_") or "item"
        fname = f"{prefix}_{idx_num}_{safe_key}.{ext}"
        with open(os.path.join(assets_dir, fname), "wb") as bf:
            bf.write(raw)
        index[bucket][key] = {"file": fname, "mime": mime}

    if isinstance(media, dict):
        imgs = media.get("__images__")
        if isinstance(imgs, dict):
            for i, (k, v) in enumerate(imgs.items()):
                _save_item("images", "img", i, k, v)
        for i, (k, v) in enumerate(media.items()):
            if k in ("__images__", "__audio__"):
                continue
            if isinstance(v, str) and v and not v.startswith("data:"):
                v = f"data:video/mp4;base64,{v}"
            _save_item("video", "vid", i, k, v)

    if isinstance(audio_data, dict):
        for i, (k, v) in enumerate(audio_data.items()):
            _save_item("audio", "aud", i, k, v)

    with open(os.path.join(assets_dir, "assets_index.json"), "w", encoding="utf-8") as af:
        json.dump(index, af, separators=(",", ":"))


_state_save_lock = threading.RLock()
_deferred_save_timer = None


def _schedule_studio_state_save(dirty=True, delay=0.25):
    global _deferred_save_timer
    active_presentation["dirty"] = dirty
    with _state_save_lock:
        if _deferred_save_timer is not None:
            try:
                _deferred_save_timer.cancel()
            except Exception:
                pass
        t = threading.Timer(delay, lambda: _save_studio_state(dirty=active_presentation.get("dirty", True), save_media=False))
        t.daemon = True
        _deferred_save_timer = t
        t.start()


def _upsert_audio_batch_files(items):
    """Write one or more audio binary files and update assets_index.json in a single pass."""
    import re
    if not items:
        return
    pid = active_presentation.get("project_id") or "default"
    _, _, passets, _ = _project_paths(pid)
    idx_path = os.path.join(passets, "assets_index.json")
    with _state_save_lock:
        if not os.path.exists(idx_path):
            _write_assets_dir(passets, active_presentation.get("media", {}), active_presentation.get("audio_data", {}))
            return
        try:
            with open(idx_path, "r", encoding="utf-8") as f:
                index = json.load(f)
        except Exception:
            index = {"images": {}, "video": {}, "audio": {}}
        index.setdefault("audio", {})
        os.makedirs(passets, exist_ok=True)
        for audio_key, mime, raw_bytes in items:
            ext = _MIME_EXT_MAP.get(mime, "mp3")
            safe_key = re.sub(r"[^a-zA-Z0-9_-]+", "_", str(audio_key))[:36].strip("_") or "item"
            fname = f"aud_{safe_key}.{ext}"
            with open(os.path.join(passets, fname), "wb") as bf:
                bf.write(raw_bytes)
            index["audio"][audio_key] = {"file": fname, "mime": mime}
        with open(idx_path, "w", encoding="utf-8") as af:
            json.dump(index, af, separators=(",", ":"))


def _upsert_audio_asset_file(audio_key, mime, raw_bytes):
    _upsert_audio_batch_files([(audio_key, mime, raw_bytes)])


def _delete_audio_asset_file(audio_key):
    pid = active_presentation.get("project_id") or "default"
    _, _, passets, _ = _project_paths(pid)
    idx_path = os.path.join(passets, "assets_index.json")
    with _state_save_lock:
        if not os.path.exists(idx_path):
            return
        try:
            with open(idx_path, "r", encoding="utf-8") as f:
                index = json.load(f)
        except Exception:
            return
        aud_map = index.get("audio")
        if isinstance(aud_map, dict) and audio_key in aud_map:
            info = aud_map.pop(audio_key, None)
            if isinstance(info, dict) and info.get("file"):
                fpath = os.path.join(passets, info["file"])
                if os.path.exists(fpath):
                    try:
                        os.remove(fpath)
                    except OSError:
                        pass
            with open(idx_path, "w", encoding="utf-8") as af:
                json.dump(index, af, separators=(",", ":"))


def _read_assets_dir(assets_dir):
    idx_path = os.path.join(assets_dir, "assets_index.json")
    if not os.path.exists(idx_path):
        return {}, {}
    with open(idx_path, "r", encoding="utf-8") as af:
        index = json.load(af)
    media = {}
    audio_data = {}
    images = {}
    for k, meta in (index.get("images") or {}).items():
        fpath = os.path.join(assets_dir, meta["file"])
        if os.path.exists(fpath):
            with open(fpath, "rb") as bf:
                images[k] = f"data:{meta['mime']};base64,{base64.b64encode(bf.read()).decode('ascii')}"
    if images:
        media["__images__"] = images
    for k, meta in (index.get("video") or {}).items():
        fpath = os.path.join(assets_dir, meta["file"])
        if os.path.exists(fpath):
            with open(fpath, "rb") as bf:
                media[k] = f"data:{meta['mime']};base64,{base64.b64encode(bf.read()).decode('ascii')}"
    for k, meta in (index.get("audio") or {}).items():
        fpath = os.path.join(assets_dir, meta["file"])
        if os.path.exists(fpath):
            with open(fpath, "rb") as bf:
                audio_data[k] = f"data:{meta['mime']};base64,{base64.b64encode(bf.read()).decode('ascii')}"
    return media, audio_data


def _load_projects_index():
    os.makedirs(PROJECTS_DIR, exist_ok=True)
    if os.path.exists(PROJECTS_INDEX_FILE):
        try:
            with open(PROJECTS_INDEX_FILE, "r", encoding="utf-8") as f:
                idx = json.load(f)
            if isinstance(idx, dict) and isinstance(idx.get("projects"), list):
                return idx
        except Exception:
            pass
    idx = {"active_id": "default", "projects": []}
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
            pdir, pstate, passets, _ = _project_paths("default")
            os.makedirs(pdir, exist_ok=True)
            with open(pstate, "w", encoding="utf-8") as sf:
                json.dump(saved, sf, separators=(",", ":"))
            if os.path.exists(MEDIA_STORE_FILE):
                with open(MEDIA_STORE_FILE, "r", encoding="utf-8") as mf:
                    ms = json.load(mf)
                _write_assets_dir(passets, ms.get("media", {}), ms.get("audio_data", {}))
            idx["projects"].append({
                "id": "default",
                "name": saved.get("name", "presentation"),
                "slideCount": len(saved.get("slide_meta_list", [])),
                "updatedAt": int(time.time()),
            })
            _save_projects_index(idx)
        except Exception:
            pass
    return idx


def _save_projects_index(idx):
    try:
        os.makedirs(PROJECTS_DIR, exist_ok=True)
        with open(PROJECTS_INDEX_FILE, "w", encoding="utf-8") as f:
            json.dump(idx, f, separators=(",", ":"))
    except Exception as e:
        log_error(f"Could not save projects index: {e}")


def _load_persisted_state():
    if active_presentation.get("slide_meta_list"):
        return
    idx = _load_projects_index()
    active_id = idx.get("active_id") or "default"
    _, pstate, passets, legacy_pmedia = _project_paths(active_id)
    state_path = pstate if os.path.exists(pstate) else STATE_FILE
    if not os.path.exists(state_path):
        return
    try:
        with open(state_path, "r", encoding="utf-8") as f:
            saved = json.load(f)
        active_presentation["project_id"] = active_id
        active_presentation["name"] = saved.get("name", "presentation")
        active_presentation["slide_meta_list"] = saved.get("slide_meta_list", [])
        if os.path.exists(os.path.join(passets, "assets_index.json")):
            media, audio_data = _read_assets_dir(passets)
            active_presentation["media"] = media
            active_presentation["audio_data"] = audio_data
        elif os.path.exists(legacy_pmedia):
            with open(legacy_pmedia, "r", encoding="utf-8") as mf:
                ms = json.load(mf)
            active_presentation["media"] = ms.get("media", {})
            active_presentation["audio_data"] = ms.get("audio_data", {})
            _write_assets_dir(passets, active_presentation["media"], active_presentation["audio_data"])
            try:
                os.remove(legacy_pmedia)
            except OSError:
                pass
        elif os.path.exists(MEDIA_STORE_FILE):
            with open(MEDIA_STORE_FILE, "r", encoding="utf-8") as mf:
                ms = json.load(mf)
            active_presentation["media"] = ms.get("media", {})
            active_presentation["audio_data"] = ms.get("audio_data", {})
            _write_assets_dir(passets, active_presentation["media"], active_presentation["audio_data"])
            try:
                os.remove(MEDIA_STORE_FILE)
            except OSError:
                pass
        else:
            active_presentation["media"] = saved.get("media", {})
            active_presentation["audio_data"] = saved.get("audio_data", {})
        ps = saved.get("player_settings") or {}
        active_presentation["player_settings"] = {**DEFAULT_PLAYER_SETTINGS, **ps}
        active_presentation["dirty"] = True
    except Exception as e:
        log_error(f"Could not restore studio state: {e}")


def log_info(msg):
    print(f"[INFO] {msg}", flush=True)


def log_success(msg):
    print(f"[SUCCESS] {msg}", flush=True)


def log_error(msg):
    print(f"[ERROR] {msg}", flush=True)


def _save_studio_state(dirty=True, save_media=False):
    """Persist lightweight studio_state.json; write real binary assets into projects/<id>/assets/ only when save_media=True."""
    active_presentation["dirty"] = dirty
    pid = active_presentation.get("project_id") or "default"
    state_payload = {
        "name": active_presentation["name"],
        "slide_meta_list": active_presentation["slide_meta_list"],
        "player_settings": active_presentation.get("player_settings", DEFAULT_PLAYER_SETTINGS),
    }
    try:
        state_json = json.dumps(state_payload, separators=(",", ":"))
        with _state_save_lock:
            with open(STATE_FILE, "w", encoding="utf-8") as sf:
                sf.write(state_json)

            pdir, pstate, passets, legacy_pmedia = _project_paths(pid)
            os.makedirs(pdir, exist_ok=True)
            with open(pstate, "w", encoding="utf-8") as psf:
                psf.write(state_json)

            if save_media or not os.path.exists(os.path.join(passets, "assets_index.json")):
                _write_assets_dir(passets, active_presentation.get("media", {}), active_presentation.get("audio_data", {}))
                for stale in (MEDIA_STORE_FILE, legacy_pmedia):
                    if os.path.exists(stale):
                        try:
                            os.remove(stale)
                        except OSError:
                            pass

            if active_presentation.get("slide_meta_list"):
                idx = _load_projects_index()
                idx["active_id"] = pid
                entry = {
                    "id": pid,
                    "name": active_presentation["name"],
                    "slideCount": len(active_presentation["slide_meta_list"]),
                    "totalDurationSec": round(sum(float(s.get("studioDurationSec") or 5.0) for s in active_presentation["slide_meta_list"]), 1),
                    "updatedAt": int(time.time()),
                }
                existing = [p for p in idx.get("projects", []) if p.get("id") != pid and str(p.get("name", "")).strip().lower() != str(active_presentation["name"]).strip().lower()]
                existing.insert(0, entry)
                idx["projects"] = existing
                _save_projects_index(idx)
    except Exception as e:
        log_error(f"Could not save studio state: {e}")


def _ensure_outputs_fresh():
    if active_presentation.get("dirty") or not active_presentation.get("html"):
        if active_presentation.get("slide_meta_list"):
            _rebuild_outputs()
            active_presentation["dirty"] = False


def _normalize_boundary_audio_cues(slides):
    """Move audio cues stranded right at a slide's end boundary (e.g. from float rounding)
    cleanly onto the next slide at step 0, delayMs 0 so Next/Next plays every slide's audio."""
    if not isinstance(slides, list) or len(slides) < 2:
        return 0
    moved = 0
    for i in range(len(slides) - 1):
        s = slides[i]
        cues = s.get("audioCues") or []
        if not cues:
            continue
        dur = float(s.get("studioDurationSec") or 0.0)
        if dur <= 0.1:
            continue
        st_times = s.get("stepTimes") or []
        keep = []
        for c in cues:
            if c.get("triggerStep") is not None:
                keep.append(c)
                continue
            st_idx = max(0, int(c.get("step") or 0))
            step_base = float(st_times[st_idx]) if st_idx < len(st_times) else 0.0
            cue_start = step_base + max(0.0, float(c.get("delayMs") or 0.0)) / 1000.0
            if cue_start >= dur - 0.05:
                c["step"] = 0
                c["delayMs"] = 0
                slides[i + 1].setdefault("audioCues", []).append(c)
                moved += 1
            else:
                keep.append(c)
        if len(keep) != len(cues):
            s["audioCues"] = keep
    return moved


def _rebuild_outputs():
    """Regenerate standalone HTML in memory from current slide_meta_list + audio_data."""
    pptx_name = active_presentation["name"]
    all_slides = active_presentation["slide_meta_list"]
    _normalize_boundary_audio_cues(all_slides)
    media = active_presentation["media"]
    audio_data = active_presentation["audio_data"]

    html_content = generate_b2b_html(
        pptx_name,
        all_slides,
        video_data_obj=media,
        audio_data_obj=audio_data,
        player_settings=active_presentation.get("player_settings", DEFAULT_PLAYER_SETTINGS),
    )
    active_presentation["html"] = html_content
    active_presentation["dirty"] = False


@app.route('/', methods=['GET'])
@app.route('/index.html', methods=['GET'])
@app.route('/dashboard.html', methods=['GET'])
@app.route('/converter.html', methods=['GET'])
def serve_index():
    return send_from_directory(PUBLIC_DIR, 'dashboard.html')


@app.route('/studio', methods=['GET'])
def serve_studio():
    return send_from_directory(PUBLIC_DIR, 'studio.html')


def _ver_tuple(v):
    nums = []
    for part in str(v or "0").lstrip("vV").split("."):
        digits = "".join(ch for ch in part if ch.isdigit())
        nums.append(int(digits or 0))
    return tuple(nums)


def _ssl_context():
    import ssl
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return ssl.create_default_context()


@app.route('/api/update/check', methods=['GET'])
def api_update_check():
    if os.environ.get("VERCEL"):
        return jsonify({"supported": False, "current": APP_VERSION})
    asset_name = "SCORM_Studio_macOS.dmg" if sys.platform == "darwin" else "SCORM_Studio.exe"
    asset_ext = ".dmg" if sys.platform == "darwin" else ".exe"
    try:
        latest = ""
        dl_url = None
        asset_size = 0
        release_url = f"https://github.com/{GITHUB_REPO}/releases/latest"
        try:
            req = urllib.request.Request(
                f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest",
                headers={"Accept": "application/vnd.github+json", "User-Agent": "SCORM-Studio-Updater"},
            )
            with urllib.request.urlopen(req, timeout=6, context=_ssl_context()) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            latest = str(data.get("tag_name") or "").lstrip("vV")
            assets = data.get("assets") or []
            pkg_asset = next((a for a in assets if str(a.get("name", "")).lower().endswith(asset_ext)), None)
            dl_url = pkg_asset.get("browser_download_url") if pkg_asset else None
            asset_size = (pkg_asset.get("size") or 0) if pkg_asset else 0
            release_url = data.get("html_url") or release_url
        except Exception:
            # Fallback to web redirect (avoids api.github.com 60 req/hr IP rate limit)
            req = urllib.request.Request(
                f"https://github.com/{GITHUB_REPO}/releases/latest",
                headers={"User-Agent": "SCORM-Studio-Updater"},
                method="HEAD",
            )
            with urllib.request.urlopen(req, timeout=8, context=_ssl_context()) as resp:
                final_url = resp.geturl() or ""
            tag = final_url.rstrip("/").split("/")[-1] if "/releases/tag/" in final_url else ""
            latest = tag.lstrip("vV")
            if latest:
                release_url = final_url
                dl_url = f"https://github.com/{GITHUB_REPO}/releases/download/{tag}/{asset_name}"

        has_update = bool(latest and _ver_tuple(latest) > _ver_tuple(APP_VERSION) and (dl_url or not getattr(sys, "frozen", False)))
        return jsonify({
            "supported": True,
            "platform": sys.platform,
            "desktop": bool(getattr(sys, "frozen", False) or os.environ.get("SCORM_DESKTOP") == "1"),
            "frozen": bool(getattr(sys, "frozen", False)),
            "current": APP_VERSION,
            "latest": latest or APP_VERSION,
            "hasUpdate": has_update,
            "downloadUrl": dl_url,
            "assetSize": asset_size,
            "releaseUrl": release_url,
        })
    except Exception as e:
        return jsonify({
            "supported": True,
            "desktop": bool(getattr(sys, "frozen", False) or os.environ.get("SCORM_DESKTOP") == "1"),
            "current": APP_VERSION,
            "hasUpdate": False,
            "error": str(e),
        })


def _shutdown_for_update():
    """Close pywebview windows cleanly so PyInstaller _MEI temp dir can be removed."""
    if sys.platform != "darwin":
        try:
            import webview
            for w in list(getattr(webview, "windows", []) or []):
                try:
                    w.destroy()
                except Exception:
                    pass
        except Exception:
            pass
    time.sleep(0.15)
    os._exit(0)


_UPDATE_PROGRESS = {"state": "idle", "downloaded": 0, "total": 0, "pct": 0, "error": None}


@app.route('/api/update/progress', methods=['GET'])
def api_update_progress():
    return jsonify(_UPDATE_PROGRESS)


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

    if sys.platform == "darwin":
        if not dl_url:
            return Response("No .dmg asset URL found in release.", status=400)
        if _UPDATE_PROGRESS.get("state") in ("downloading", "relaunching"):
            return jsonify({"status": "started", "mode": "dmg"})

        expected_size = int(payload.get("assetSize") or 0)
        _UPDATE_PROGRESS.update({"state": "downloading", "downloaded": 0, "total": expected_size, "pct": 0, "error": None})

        def _run_mac_update():
            try:
                tmp_dir = tempfile.gettempdir()
                new_dmg = os.path.join(tmp_dir, "SCORM_Studio_update.dmg")
                if os.path.exists(new_dmg):
                    try:
                        os.remove(new_dmg)
                    except OSError:
                        pass

                curl_ok = False
                curl_bin = shutil.which("curl")
                if curl_bin:
                    proc = subprocess.Popen(
                        [curl_bin, "-fL", "--connect-timeout", "20", "--max-time", "300", "-sS", "-o", new_dmg, dl_url],
                        stdout=subprocess.PIPE,
                        stderr=subprocess.PIPE,
                    )
                    while proc.poll() is None:
                        if os.path.exists(new_dmg):
                            try:
                                dl_now = os.path.getsize(new_dmg)
                                _UPDATE_PROGRESS["downloaded"] = dl_now
                                if expected_size > 0:
                                    _UPDATE_PROGRESS["pct"] = min(99, int((dl_now * 100) / expected_size))
                            except OSError:
                                pass
                        time.sleep(0.15)
                    if proc.returncode == 0 and os.path.exists(new_dmg) and os.path.getsize(new_dmg) >= 1024 * 100:
                        curl_ok = True
                    else:
                        try:
                            if os.path.exists(new_dmg):
                                os.remove(new_dmg)
                        except OSError:
                            pass

                if not curl_ok:
                    req = urllib.request.Request(dl_url, headers={"User-Agent": "SCORM-Studio-Updater"})
                    with urllib.request.urlopen(req, timeout=30, context=_ssl_context()) as resp, open(new_dmg, "wb") as out_f:
                        total_len = int(resp.headers.get("Content-Length") or expected_size or 0)
                        _UPDATE_PROGRESS["total"] = total_len
                        downloaded = 0
                        while True:
                            chunk = resp.read(65536)
                            if not chunk:
                                break
                            out_f.write(chunk)
                            downloaded += len(chunk)
                            _UPDATE_PROGRESS["downloaded"] = downloaded
                            if total_len > 0:
                                _UPDATE_PROGRESS["pct"] = min(99, int((downloaded * 100) / total_len))

                if not os.path.exists(new_dmg) or os.path.getsize(new_dmg) < 1024 * 100:
                    raise RuntimeError("Downloaded DMG is missing or incomplete.")

                _UPDATE_PROGRESS.update({"pct": 100, "state": "relaunching"})
                exe_dir = os.path.dirname(os.path.abspath(sys.executable))
                app_bundle = os.path.abspath(os.path.join(exe_dir, "..", ".."))
                if not app_bundle.endswith(".app") or "/AppTranslocation/" in app_bundle:
                    app_bundle = "/Applications/SCORM Studio.app"
                mnt_dir = os.path.join(tmp_dir, "scorm_studio_dmg_mnt")
                sh_path = os.path.join(tmp_dir, "scorm_studio_swap.sh")
                jxa_path = os.path.join(tmp_dir, "scorm_studio_updater.js")
                log_path = "/tmp/scorm_studio_update.log"
                old_pid = os.getpid()
                with open(sh_path, "w", encoding="utf-8") as sf:
                    sf.write(
                        "#!/bin/bash\n"
                        f'exec >> "{log_path}" 2>&1\n'
                        f'OLD_PID={old_pid}\n'
                        f'MNT="{mnt_dir}"\n'
                        f'DMG="{new_dmg}"\n'
                        f'APP="{app_bundle}"\n'
                        'for i in $(seq 1 50); do\n'
                        '  kill -0 "$OLD_PID" 2>/dev/null || break\n'
                        '  sleep 0.2\n'
                        'done\n'
                        'mkdir -p "$MNT"\n'
                        'hdiutil detach "$MNT" -quiet 2>/dev/null || true\n'
                        'SWAPPED=0\n'
                        'if hdiutil attach "$DMG" -nobrowse -quiet -mountpoint "$MNT"; then\n'
                        '  SRC="$MNT/SCORM Studio.app"\n'
                        '  if [ -d "$SRC" ]; then\n'
                        '    if rm -rf "$APP" && ditto "$SRC" "$APP"; then\n'
                        '      xattr -cr "$APP" 2>/dev/null || true\n'
                        '      SWAPPED=1\n'
                        '    fi\n'
                        '  fi\n'
                        '  hdiutil detach "$MNT" -quiet 2>/dev/null || true\n'
                        'fi\n'
                        'if [ "$SWAPPED" -eq 1 ]; then\n'
                        '  rm -f "$DMG" "$0"\n'
                        '  open -n "$APP"\n'
                        'else\n'
                        '  rm -f "$0"\n'
                        '  open "$DMG"\n'
                        'fi\n'
                    )
                os.chmod(sh_path, 0o755)
                # Build a native macOS floating progress window via built-in osascript (JXA + AppKit)
                jxa_code = f'''ObjC.import("Cocoa");
ObjC.import("Foundation");
var OLD_PID = {old_pid};
var DMG = {json.dumps(new_dmg)};
var MNT = {json.dumps(mnt_dir)};
var APP = {json.dumps(app_bundle)};
var LOG = {json.dumps(log_path)};
var SELF_SH = {json.dumps(sh_path)};
var SELF_JS = {json.dumps(jxa_path)};

function runShell(cmd) {{
  var task = $.NSTask.alloc.init;
  task.launchPath = "/bin/bash";
  task.arguments = ["-c", cmd + ' >> "' + LOG + '" 2>&1'];
  task.launch;
  task.waitUntilExit;
  return task.terminationStatus;
}}
function pumpUI() {{
  $.NSRunLoop.currentRunLoop.runUntilDate($.NSDate.dateWithTimeIntervalSinceNow(0.05));
}}
function colorHex(r, g, b, a) {{
  return $.NSColor.colorWithSRGBRedGreenBlueAlpha(r / 255.0, g / 255.0, b / 255.0, a);
}}

try {{
  var app = $.NSApplication.sharedApplication;
  app.setActivationPolicy($.NSApplicationActivationPolicyAccessory);

  var W = 420, H = 156;
  var win = $.NSWindow.alloc.initWithContentRectStyleMaskBackingDefer(
    $.NSMakeRect(0, 0, W, H),
    $.NSWindowStyleMaskTitled | $.NSWindowStyleMaskFullSizeContentView,
    $.NSBackingStoreBuffered,
    false
  );
  win.titlebarAppearsTransparent = true;
  win.titleVisibility = $.NSWindowTitleHidden;
  win.movableByWindowBackground = true;
  win.backgroundColor = colorHex(22, 17, 14, 1.0);
  win.level = $.NSFloatingWindowLevel;
  win.hasShadow = true;
  win.center;

  var content = win.contentView;
  try {{
    content.wantsLayer = true;
    content.layer.cornerRadius = 12;
    content.layer.borderWidth = 1;
    content.layer.borderColor = colorHex(224, 172, 115, 0.28).CGColor;
  }} catch (_e) {{}}

  var titleLbl = $.NSTextField.labelWithString("SCORM Studio");
  titleLbl.frame = $.NSMakeRect(28, H - 52, W - 56, 26);
  titleLbl.font = $.NSFont.boldSystemFontOfSize(17);
  titleLbl.textColor = colorHex(247, 239, 230, 1.0);
  content.addSubview(titleLbl);

  var subLbl = $.NSTextField.labelWithString("Updating to the latest version");
  subLbl.frame = $.NSMakeRect(28, H - 72, W - 56, 18);
  subLbl.font = $.NSFont.systemFontOfSize(12);
  subLbl.textColor = colorHex(146, 126, 108, 1.0);
  content.addSubview(subLbl);

  var bar = $.NSProgressIndicator.alloc.initWithFrame($.NSMakeRect(28, 52, W - 56, 12));
  bar.indeterminate = false;
  bar.minValue = 0;
  bar.maxValue = 100;
  bar.doubleValue = 10;
  bar.style = $.NSProgressIndicatorStyleBar;
  content.addSubview(bar);

  var statusLbl = $.NSTextField.labelWithString("Waiting for SCORM Studio to close...");
  statusLbl.frame = $.NSMakeRect(28, 22, W - 56, 18);
  statusLbl.font = $.NSFont.systemFontOfSize(12);
  statusLbl.textColor = colorHex(203, 184, 166, 1.0);
  content.addSubview(statusLbl);

  function setProgress(pct, msg) {{
    bar.doubleValue = pct;
    statusLbl.stringValue = msg;
    win.displayIfNeeded;
    pumpUI();
  }}

  win.makeKeyAndOrderFront(null);
  app.activateIgnoringOtherApps(true);
  pumpUI();

  runShell('echo "==== SCORM Studio macOS Update $(date) ===="');
  setProgress(15, "Waiting for SCORM Studio to close...");
  for (var i = 0; i < 50; i++) {{
    if (runShell('kill -0 ' + OLD_PID + ' 2>/dev/null') !== 0) break;
    $.NSThread.sleepForTimeInterval(0.2);
    pumpUI();
  }}

  setProgress(35, "Mounting update image...");
  runShell('mkdir -p "' + MNT + '" && hdiutil detach "' + MNT + '" -quiet 2>/dev/null || true');
  var swapped = false;
  if (runShell('hdiutil attach "' + DMG + '" -nobrowse -quiet -mountpoint "' + MNT + '"') === 0) {{
    setProgress(65, "Installing new version...");
    var src = MNT + "/SCORM Studio.app";
    if (runShell('[ -d "' + src + '" ] && rm -rf "' + APP + '" && ditto "' + src + '" "' + APP + '"') === 0) {{
      runShell('xattr -cr "' + APP + '" 2>/dev/null || true');
      swapped = true;
    }}
    runShell('hdiutil detach "' + MNT + '" -quiet 2>/dev/null || true');
  }}

  if (swapped) {{
    setProgress(95, "Relaunching SCORM Studio...");
    runShell('rm -f "' + DMG + '" "' + SELF_SH + '" "' + SELF_JS + '"');
    runShell('open -n "' + APP + '"');
    setProgress(100, "Updated! Launching now...");
    $.NSThread.sleepForTimeInterval(1.2);
  }} else {{
    win.orderOut(null);
    var alert = $.NSAlert.alloc.init;
    alert.alertStyle = $.NSAlertStyleWarning;
    alert.messageText = "SCORM Studio Update Could Not Complete";
    alert.informativeText = "The update image has been downloaded. You can open it to drag SCORM Studio into Applications manually, or check the update log.";
    alert.addButtonWithTitle("Open DMG");
    alert.addButtonWithTitle("Open Log");
    alert.addButtonWithTitle("Close");
    var resp = alert.runModal;
    if (resp === $.NSAlertFirstButtonReturn) {{
      runShell('open "' + DMG + '"');
    }} else if (resp === $.NSAlertSecondButtonReturn) {{
      runShell('open "' + LOG + '"');
    }}
    runShell('rm -f "' + SELF_SH + '" "' + SELF_JS + '"');
  }}
}} catch (err) {{
  runShell('echo ' + JSON.stringify("JXA updater fallback: " + String(err)));
  runShell('/bin/bash "' + SELF_SH + '" &');
  runShell('rm -f "' + SELF_JS + '"');
}}
'''
                with open(jxa_path, "w", encoding="utf-8") as jf:
                    jf.write(jxa_code)
                clean_env = {
                    k: v for k, v in os.environ.items()
                    if k not in ("_MEIPASS2", "PYTHONHOME", "PYTHONPATH") and not k.startswith("_PYI_")
                }
                clean_env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
                try:
                    subprocess.Popen(["/usr/bin/osascript", "-l", "JavaScript", jxa_path], env=clean_env, start_new_session=True, close_fds=True)
                except Exception:
                    subprocess.Popen(["/bin/bash", sh_path], env=clean_env, start_new_session=True, close_fds=True)
                threading.Timer(1.0, _shutdown_for_update).start()
            except Exception as e:
                _UPDATE_PROGRESS.update({"state": "error", "error": str(e)})

        threading.Thread(target=_run_mac_update, daemon=True).start()
        return jsonify({"status": "started", "mode": "dmg"})

    if not dl_url:
        return Response("No .exe asset URL found in release.", status=400)

    if _UPDATE_PROGRESS.get("state") in ("downloading", "relaunching"):
        return jsonify({"status": "started", "mode": "exe"})

    _UPDATE_PROGRESS.update({"state": "downloading", "downloaded": 0, "total": 0, "pct": 0, "error": None})

    def _run_exe_update():
        try:
            tmp_dir = tempfile.gettempdir()
            new_exe = os.path.join(tmp_dir, "SCORM_Studio_update.exe")
            req = urllib.request.Request(dl_url, headers={"User-Agent": "SCORM-Studio-Updater"})
            with urllib.request.urlopen(req, timeout=20, context=_ssl_context()) as resp, open(new_exe, "wb") as out_f:
                total_len = int(resp.headers.get("Content-Length") or 0)
                _UPDATE_PROGRESS["total"] = total_len
                downloaded = 0
                while True:
                    chunk = resp.read(65536)
                    if not chunk:
                        break
                    out_f.write(chunk)
                    downloaded += len(chunk)
                    _UPDATE_PROGRESS["downloaded"] = downloaded
                    if total_len > 0:
                        _UPDATE_PROGRESS["pct"] = min(99, int((downloaded * 100) / total_len))

            if total_len > 0 and downloaded < total_len:
                raise RuntimeError(f"Incomplete download ({downloaded}/{total_len} bytes)")
            if not os.path.exists(new_exe) or os.path.getsize(new_exe) < 1024:
                raise RuntimeError("Downloaded update file is missing or empty.")

            cur_exe = sys.executable
            cur_dir = os.path.dirname(os.path.abspath(cur_exe))
            if not os.access(cur_dir, os.W_OK):
                raise RuntimeError(
                    f"Cannot write to app folder ({cur_dir}). Move SCORM Studio to a writable folder or download manually."
                )

            _UPDATE_PROGRESS.update({"pct": 100, "state": "relaunching"})
            log_path = os.path.join(tmp_dir, "scorm_studio_update.log")
            bat_path = os.path.join(tmp_dir, "scorm_studio_swap.bat")
            ps1_path = os.path.join(tmp_dir, "scorm_studio_updater.ps1")
            with open(bat_path, "w", encoding="utf-8") as bf:
                bf.write(
                    "@echo off\r\n"
                    "setlocal enabledelayedexpansion\r\n"
                    "title SCORM Studio Updater\r\n"
                    "mode con: cols=62 lines=12 >nul 2>&1\r\n"
                    f'set "LOG={log_path}"\r\n'
                    f'set "NEW_EXE={new_exe}"\r\n'
                    f'set "CUR_EXE={cur_exe}"\r\n'
                    'echo ==== SCORM Studio Update %DATE% %TIME% ==== > "%LOG%"\r\n'
                    "echo.\r\n"
                    "echo   Updating SCORM Studio...\r\n"
                    "echo   [1/3] Waiting for SCORM Studio to close...\r\n"
                    "timeout /t 2 /nobreak >nul\r\n"
                    "set /a MTRIES=0\r\n"
                    ":do_move\r\n"
                    "set /a MTRIES+=1\r\n"
                    'echo   [2/3] Installing update (attempt !MTRIES!/30)...\r\n'
                    'echo Attempt !MTRIES!: moving "%NEW_EXE%" to "%CUR_EXE%" >> "%LOG%"\r\n'
                    'move /Y "%NEW_EXE%" "%CUR_EXE%" >> "%LOG%" 2>&1\r\n'
                    "if not errorlevel 1 goto moved\r\n"
                    "if !MTRIES! LSS 30 (\r\n"
                    "  timeout /t 1 /nobreak >nul\r\n"
                    "  goto do_move\r\n"
                    ")\r\n"
                    "echo   [ERROR] Could not replace SCORM_Studio.exe after 30 tries.\r\n"
                    'echo   Downloaded file: "%NEW_EXE%"\r\n'
                    'echo   Log file:        "%LOG%"\r\n'
                    'set "_MEIPASS2="\r\n'
                    'set "_PYI_APPLICATION_HOME_DIR="\r\n'
                    'set "_PYI_ARCHIVE_FILE="\r\n'
                    'set "_PYI_PARENT_PROCESS_LEVEL="\r\n'
                    'set "PYINSTALLER_RESET_ENVIRONMENT=1"\r\n'
                    'if exist "%CUR_EXE%" start "" "%CUR_EXE%"\r\n'
                    "pause\r\n"
                    "goto cleanup\r\n"
                    ":moved\r\n"
                    "echo   [3/3] Starting updated SCORM Studio...\r\n"
                    'set "_MEIPASS2="\r\n'
                    'set "_PYI_APPLICATION_HOME_DIR="\r\n'
                    'set "_PYI_ARCHIVE_FILE="\r\n'
                    'set "_PYI_PARENT_PROCESS_LEVEL="\r\n'
                    'set "PYINSTALLER_RESET_ENVIRONMENT=1"\r\n'
                    'start "" "%CUR_EXE%"\r\n'
                    "timeout /t 2 /nobreak >nul\r\n"
                    ":cleanup\r\n"
                    'del "%~f0"\r\n'
                )

            ps_new = new_exe.replace("'", "''")
            ps_cur = cur_exe.replace("'", "''")
            ps_log = log_path.replace("'", "''")
            ps_bat = bat_path.replace("'", "''")
            ps_self = ps1_path.replace("'", "''")
            ps1_code = f'''Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
$newExe = '{ps_new}'
$curExe = '{ps_cur}'
$logPath = '{ps_log}'
$batPath = '{ps_bat}'
$selfPath = '{ps_self}'
$oldPid = {os.getpid()}

"==== SCORM Studio Windows Update $(Get-Date) ====" | Out-File -FilePath $logPath -Encoding UTF8

[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="SCORM Studio Updater" Height="175" Width="430"
        WindowStartupLocation="CenterScreen" WindowStyle="None"
        AllowsTransparency="True" Background="Transparent" Topmost="True" ResizeMode="NoResize">
  <Border Background="#16110E" BorderBrush="#4A3828" BorderThickness="1" CornerRadius="14" Padding="24,20">
    <Border.Effect>
      <DropShadowEffect BlurRadius="24" ShadowDepth="0" Opacity="0.55" Color="#000000"/>
    </Border.Effect>
    <StackPanel>
      <TextBlock Text="SCORM Studio" FontFamily="Segoe UI" FontSize="18" FontWeight="SemiBold" Foreground="#F7EFE6"/>
      <TextBlock Name="SubText" Text="Updating to the latest version" FontFamily="Segoe UI" FontSize="12" Foreground="#927E6C" Margin="0,2,0,16"/>
      <Grid Height="10" Margin="0,0,0,10">
        <Border Background="#291F19" CornerRadius="5"/>
        <Border Name="BarFill" Background="#E0AC73" CornerRadius="5" HorizontalAlignment="Left" Width="38"/>
      </Grid>
      <TextBlock Name="StatusText" Text="Waiting for SCORM Studio to close..." FontFamily="Segoe UI" FontSize="12.5" Foreground="#CBB8A6" TextTrimming="CharacterEllipsis"/>
      <StackPanel Name="BtnRow" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0" Visibility="Collapsed">
        <Button Name="LogBtn" Content="Open Log" Padding="12,5" Margin="0,0,8,0" Background="#291F19" Foreground="#F7EFE6" BorderBrush="#4A3828" Cursor="Hand"/>
        <Button Name="RelaunchBtn" Content="Relaunch Previous" Padding="12,5" Margin="0,0,8,0" Background="#E0AC73" Foreground="#16110E" FontWeight="SemiBold" BorderThickness="0" Cursor="Hand"/>
        <Button Name="CloseBtn" Content="Close" Padding="12,5" Background="#291F19" Foreground="#CBB8A6" BorderBrush="#4A3828" Cursor="Hand"/>
      </StackPanel>
    </StackPanel>
  </Border>
</Window>
"@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$win = [Windows.Markup.XamlReader]::Load($reader)
$barFill = $win.FindName("BarFill")
$statusText = $win.FindName("StatusText")
$subText = $win.FindName("SubText")
$btnRow = $win.FindName("BtnRow")
$logBtn = $win.FindName("LogBtn")
$relaunchBtn = $win.FindName("RelaunchBtn")
$closeBtn = $win.FindName("CloseBtn")
$maxBarW = 380

function Clear-PyiEnv {{
  Remove-Item Env:_MEIPASS2, Env:PYTHONHOME, Env:PYTHONPATH -ErrorAction SilentlyContinue
  Get-ChildItem Env: | Where-Object {{ $_.Name -like "_PYI_*" }} | ForEach-Object {{ Remove-Item "Env:$($_.Name)" -ErrorAction SilentlyContinue }}
  $env:PYINSTALLER_RESET_ENVIRONMENT = "1"
}}

function Set-UiProgress($pct, $msg) {{
  $barFill.Width = [Math]::Max(8, [Math]::Round($maxBarW * ($pct / 100.0)))
  $statusText.Text = $msg
}}

$logBtn.Add_Click({{ if (Test-Path $logPath) {{ Start-Process notepad.exe $logPath }} }})
$relaunchBtn.Add_Click({{
  Clear-PyiEnv
  if (Test-Path $curExe) {{ Start-Process -FilePath $curExe }}
  $win.Close()
}})
$closeBtn.Add_Click({{ $win.Close() }})

$script:phase = "wait"
$script:waitCount = 0
$script:moveCount = 0
$script:doneTicks = 0

$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(400)
$timer.Add_Tick({{
  if ($script:phase -eq "wait") {{
    $script:waitCount++
    $proc = Get-Process -Id $oldPid -ErrorAction SilentlyContinue
    if (-not $proc -or $script:waitCount -ge 15) {{
      $script:phase = "move"
      Set-UiProgress 22 "Installing update..."
    }} else {{
      $p = [Math]::Min(20, 8 + $script:waitCount)
      Set-UiProgress $p "Waiting for SCORM Studio to close..."
    }}
  }} elseif ($script:phase -eq "move") {{
    $script:moveCount++
    $pct = [Math]::Min(88, 25 + ($script:moveCount * 2))
    Set-UiProgress $pct "Installing update (attempt $($script:moveCount)/30)..."
    try {{
      Move-Item -Path $newExe -Destination $curExe -Force -ErrorAction Stop
      "SUCCESS: replaced $curExe on attempt $($script:moveCount)" | Add-Content -Path $logPath
      $script:phase = "launch"
      Set-UiProgress 95 "Starting updated SCORM Studio..."
      Clear-PyiEnv
      Start-Process -FilePath $curExe
    }} catch {{
      "Attempt $($script:moveCount) failed: $($_.Exception.Message)" | Add-Content -Path $logPath
      if ($script:moveCount -ge 30) {{
        $timer.Stop()
        $win.Height = 220
        $subText.Text = "Update could not replace the file"
        $subText.Foreground = "#FCA5A5"
        $barFill.Background = "#EF4444"
        Set-UiProgress 100 "File locked or permission denied. Check log or relaunch previous."
        $btnRow.Visibility = "Visible"
      }}
    }}
  }} elseif ($script:phase -eq "launch") {{
    $script:doneTicks++
    if ($script:doneTicks -ge 4) {{
      $timer.Stop()
      Remove-Item $batPath -Force -ErrorAction SilentlyContinue
      $win.Close()
    }} else {{
      Set-UiProgress 100 "Updated! Launching now..."
    }}
  }}
}})

$win.Add_Loaded({{ $timer.Start() }})
$win.ShowDialog() | Out-Null
Remove-Item $selfPath -Force -ErrorAction SilentlyContinue
'''
            with open(ps1_path, "w", encoding="utf-8") as pf:
                pf.write(ps1_code)

            clean_env = {
                k: v for k, v in os.environ.items()
                if k not in ("_MEIPASS2", "PYTHONHOME", "PYTHONPATH") and not k.startswith("_PYI_")
            }
            meipass = getattr(sys, "_MEIPASS", None)
            if meipass and "PATH" in clean_env:
                clean_env["PATH"] = os.pathsep.join(
                    p for p in clean_env["PATH"].split(os.pathsep)
                    if os.path.normcase(os.path.normpath(p)) != os.path.normcase(os.path.normpath(meipass))
                )
            clean_env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
            try:
                subprocess.Popen(
                    ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-STA", "-File", ps1_path],
                    env=clean_env,
                    creationflags=0x08000000,
                    close_fds=True,
                )
            except Exception:
                subprocess.Popen(["cmd.exe", "/c", bat_path], env=clean_env, creationflags=0x00000010, close_fds=True)
            threading.Timer(1.0, _shutdown_for_update).start()
        except Exception as e:
            _UPDATE_PROGRESS.update({"state": "error", "error": str(e)})

    threading.Thread(target=_run_exe_update, daemon=True).start()
    return jsonify({"status": "started", "mode": "exe"})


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

            _output_html_path, slide_meta_list, media = convert_b2b_pptx(
                temp_pptx_file,
                output_dir=tmp_dir,
                status_callback=log_info,
            )

        if not slide_meta_list or not any(s.get("domHtml") or s.get("bg") for s in slide_meta_list):
            return Response(
                "Failed to parse or render presentation slides.",
                status=500,
                mimetype="text/plain",
            )

        embedded_audio = {}
        if isinstance(media, dict) and media.get("__audio__"):
            embedded_audio = media.pop("__audio__", {}) or {}

        for s in slide_meta_list:
            s.setdefault("audioCues", [])
            s.setdefault("mediaControlTriggers", {})
            adv = int(s.get("advanceAfterMs") or 0)
            sc = max(1, int(s.get("linearStepsCount") or s.get("stepsCount") or 1))
            max_aud_dur = max(
                (float(c.get("durationSec") or 0) + float(c.get("startSec") or 0) for c in (s.get("audioCues") or [])),
                default=0.0,
            )
            if adv > 0:
                dur = round(adv / 1000.0, 2)
            elif max_aud_dur > 0:
                dur = round(max(5.0, max_aud_dur + 0.5), 2)
            elif sc > 1:
                iv_sum = sum(int(x or 0) for x in (s.get("stepIntervals") or [])) / 1000.0
                dur = round(max(5.0, iv_sum + 2.5, sc * 1.4), 1)
            else:
                dur = 5.0
            s.setdefault("studioDurationSec", dur)
            s.setdefault("stepTimes", [round((i / sc) * dur, 2) for i in range(sc)])

        idx_existing = _load_projects_index()
        match_proj = next((p for p in idx_existing.get("projects", []) if str(p.get("name", "")).strip().lower() == str(pptx_name).strip().lower()), None)
        active_presentation["project_id"] = match_proj["id"] if match_proj else _slugify_project_id(pptx_name)
        active_presentation["name"] = pptx_name
        active_presentation["slide_meta_list"] = slide_meta_list
        active_presentation["media"] = media or {}
        active_presentation["audio_data"] = embedded_audio
        active_presentation["html"] = None

        _cleanup_redundant_outputs()
        _save_studio_state(dirty=True, save_media=True)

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
    import re
    _load_persisted_state()
    _normalize_boundary_audio_cues(active_presentation.get("slide_meta_list", []))
    slides_summary = []
    for idx, s in enumerate(active_presentation.get("slide_meta_list", [])):
        steps_count = int(s.get("linearStepsCount") or s.get("stepsCount") or 1)
        dur = float(s.get("studioDurationSec") or 5.0)
        step_times = s.get("stepTimes")
        if not isinstance(step_times, list) or len(step_times) != steps_count:
            step_times = [round((i / max(1, steps_count)) * dur, 2) for i in range(steps_count)]
        raw_dom = s.get("domHtml", "") or ""
        auto_title = ""
        if not (s.get("tocTitle") or "").strip() and raw_dom:
            best_fs = -1.0
            best_txt = ""
            for m_el in re.finditer(r'<(?:p|span)\b([^>]*)>(.*?)</(?:p|span)>', raw_dom, flags=re.I | re.S):
                attrs, inner = m_el.group(1), m_el.group(2)
                t_clean = re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', '', inner)).strip()
                if len(t_clean) < 2 or len(t_clean) > 80:
                    continue
                fs_m = re.search(r'font-size\s*:\s*([0-9.]+)', attrs, flags=re.I)
                fs = float(fs_m.group(1)) if fs_m else 0.0
                if fs > best_fs:
                    best_fs = fs
                    best_txt = t_clean
            if best_txt:
                auto_title = best_txt
            else:
                txt_only = re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', ' ', raw_dom)).strip()
                auto_title = txt_only[:60] if txt_only else f"Slide {idx + 1}"
        include_dom = (idx == 0)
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
            "domHtml": raw_dom if include_dom else "",
            "_domLoaded": include_dom,
            "autoTitle": auto_title,
            "slideWidth": int(s.get("slideWidth") or 1280),
            "slideHeight": int(s.get("slideHeight") or 720),
            "animWaves": s.get("animWaves", []) if include_dom else [],
            "interactiveEffects": s.get("interactiveEffects", {}) if include_dom else {},
            "triggerMap": s.get("triggerMap", {}),
            "triggerLabels": s.get("triggerLabels", {}),
            "mediaControlTriggers": s.get("mediaControlTriggers", {}),
            "requireAllClicks": s.get("requireAllClicks"),
            "isQuiz": bool(s.get("isQuiz", False)),
            "correctTriggers": s.get("correctTriggers", []),
            "tocTitle": s.get("tocTitle", ""),
            "tocHidden": bool(s.get("tocHidden", False)),
            "tocLevel": (1 if s.get("tocLevel") == "child" else (0 if s.get("tocLevel") in (None, "", "topic") else max(0, int(s.get("tocLevel") or 0)))),
            "transition": s.get("transition", {"type": "none", "dur": 600}),
        })
    return jsonify({
        "hasDeck": bool(slides_summary),
        "projectId": active_presentation.get("project_id", "default"),
        "name": active_presentation.get("name", "presentation"),
        "slides": slides_summary,
        "playerSettings": active_presentation.get("player_settings", DEFAULT_PLAYER_SETTINGS),
    })


@app.route('/api/studio/slide/<int:slide_idx>/dom', methods=['GET'])
def api_studio_slide_dom(slide_idx):
    _load_persisted_state()
    slides = active_presentation.get("slide_meta_list", [])
    if slide_idx < 0 or slide_idx >= len(slides):
        return Response("Slide not found.", status=404)
    s = slides[slide_idx]
    return jsonify({
        "index": slide_idx,
        "domHtml": s.get("domHtml", ""),
        "animWaves": s.get("animWaves", []),
        "interactiveEffects": s.get("interactiveEffects", {}),
    })


@app.route('/api/studio/image/<path:img_key>', methods=['GET'])
def api_studio_get_image(img_key):
    _load_persisted_state()
    media = active_presentation.get("media") or {}
    images_map = media.get("__images__", {}) if isinstance(media, dict) else {}
    data_uri = images_map.get(img_key)
    if not data_uri:
        return Response("Image not found.", status=404)
    header, b64_payload = data_uri.split(",", 1) if "," in data_uri else ("data:image/png;base64", data_uri)
    mime = header.split(";")[0].replace("data:", "") or "image/png"
    raw = base64.b64decode(b64_payload)
    return Response(raw, mimetype=mime, headers={"Cache-Control": "public, max-age=3600"})


@app.route('/api/studio/settings', methods=['PATCH'])
def api_studio_update_settings():
    _load_persisted_state()
    payload = request.get_json(silent=True) or {}
    ps = dict(active_presentation.get("player_settings") or DEFAULT_PLAYER_SETTINGS)
    if payload.get("playbackMode") in ("autoplay", "selfpaced"):
        ps["playbackMode"] = payload["playbackMode"]
    if payload.get("navMode") in ("strict", "free"):
        ps["navMode"] = payload["navMode"]
    if payload.get("resumeMode") in ("always", "prompt", "restart"):
        ps["resumeMode"] = payload["resumeMode"]
    if "reportScore" in payload:
        ps["reportScore"] = bool(payload["reportScore"])
    if "showMute" in payload:
        ps["showMute"] = bool(payload["showMute"])
    if "showMenu" in payload:
        ps["showMenu"] = bool(payload["showMenu"])
    if "showSpeed" in payload:
        ps["showSpeed"] = bool(payload["showSpeed"])
    if payload.get("playerTheme") in ("dark", "light"):
        ps["playerTheme"] = payload["playerTheme"]
    if "audioLanguages" in payload and isinstance(payload["audioLanguages"], list):
        ps["audioLanguages"] = _sanitize_audio_languages(payload["audioLanguages"])
        if ps.get("defaultAudioLang") not in ps["audioLanguages"]:
            ps["defaultAudioLang"] = ps["audioLanguages"][0]
    if "defaultAudioLang" in payload:
        d_name = str(payload.get("defaultAudioLang") or "").strip()[:40]
        langs = _sanitize_audio_languages(ps.get("audioLanguages"))
        if d_name in langs:
            ps["defaultAudioLang"] = d_name
    active_presentation["player_settings"] = ps
    _save_studio_state()
    return jsonify({"status": "success", "playerSettings": ps})


@app.route('/api/studio/projects', methods=['GET'])
def api_studio_list_projects():
    idx = _load_projects_index()
    seen = set()
    deduped = []
    for p in idx.get("projects", []):
        pid = str(p.get("id") or "")
        _, pstate, _, _ = _project_paths(pid)
        in_mem = (pid == active_presentation.get("project_id") and bool(active_presentation.get("slide_meta_list")))
        if not in_mem and not os.path.exists(pstate):
            continue
        key = str(p.get("name") or pid).strip().lower()
        if key and key in seen:
            continue
        if key:
            seen.add(key)
        deduped.append(p)
    if len(deduped) != len(idx.get("projects", [])):
        idx["projects"] = deduped
        if deduped and idx.get("active_id") not in {p.get("id") for p in deduped}:
            idx["active_id"] = deduped[0]["id"]
        _save_projects_index(idx)
    total_bytes = 0
    try:
        out_abs = os.path.abspath(OUTPUT_DIR)
        if os.path.isdir(out_abs):
            for root, _, files in os.walk(out_abs):
                for fn in files:
                    try:
                        total_bytes += os.path.getsize(os.path.join(root, fn))
                    except OSError:
                        pass
    except Exception:
        total_bytes = 0

    return jsonify({
        "activeId": idx.get("active_id") or active_presentation.get("project_id", "default"),
        "projects": deduped,
        "outputDir": os.path.abspath(OUTPUT_DIR),
        "outputSizeBytes": total_bytes,
    })


@app.route('/api/studio/open-output', methods=['POST'])
def api_studio_open_output():
    target = os.path.abspath(OUTPUT_DIR)
    os.makedirs(target, exist_ok=True)
    try:
        if sys.platform == "win32":
            os.startfile(target)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", target])
        else:
            subprocess.Popen(["xdg-open", target])
        return jsonify({"status": "ok", "path": target})
    except Exception as e:
        return Response(f"Could not open output folder: {e}", status=500)


@app.route('/api/studio/projects/<project_id>/thumb', methods=['GET'])
def api_studio_project_thumb(project_id):
    import re
    pdir, pstate, passets, legacy_pmedia = _project_paths(project_id)
    thumb_path = os.path.join(pdir, "thumb.json")
    in_mem = (project_id == active_presentation.get("project_id") and bool(active_presentation.get("slide_meta_list")))
    if not in_mem and not os.path.exists(pstate):
        return Response("Project not found.", status=404)
    try:
        if os.path.exists(thumb_path) and (not os.path.exists(pstate) or os.path.getmtime(thumb_path) >= os.path.getmtime(pstate)):
            with open(thumb_path, "r", encoding="utf-8") as tf:
                return Response(tf.read(), mimetype="application/json", headers={"Cache-Control": "public, max-age=300"})

        if in_mem:
            slides = active_presentation.get("slide_meta_list") or []
        else:
            with open(pstate, "r", encoding="utf-8") as sf:
                saved = json.load(sf)
            slides = saved.get("slide_meta_list") or []
        if not slides:
            return jsonify({"domHtml": "", "images": {}})
        s0 = slides[0]
        dom_html = s0.get("domHtml") or ""
        needed_keys = set(re.findall(r'data-img-key="([^"]+)"', dom_html))
        images = {}
        if needed_keys:
            if in_mem:
                all_imgs = (active_presentation.get("media") or {}).get("__images__") or {}
                for k in needed_keys:
                    if k in all_imgs:
                        images[k] = all_imgs[k]
            elif os.path.exists(os.path.join(passets, "assets_index.json")):
                with open(os.path.join(passets, "assets_index.json"), "r", encoding="utf-8") as af:
                    aidx = json.load(af)
                for k in needed_keys:
                    meta = (aidx.get("images") or {}).get(k)
                    if meta:
                        fpath = os.path.join(passets, meta["file"])
                        if os.path.exists(fpath):
                            with open(fpath, "rb") as bf:
                                images[k] = f"data:{meta['mime']};base64,{base64.b64encode(bf.read()).decode('ascii')}"
            elif os.path.exists(legacy_pmedia):
                with open(legacy_pmedia, "r", encoding="utf-8") as mf:
                    ms = json.load(mf)
                all_imgs = (ms.get("media") or {}).get("__images__") or {}
                for k in needed_keys:
                    if k in all_imgs:
                        images[k] = all_imgs[k]
        payload = {
            "domHtml": dom_html,
            "slideWidth": int(s0.get("slideWidth") or 1280),
            "slideHeight": int(s0.get("slideHeight") or 720),
            "images": images,
        }
        payload_json = json.dumps(payload, separators=(",", ":"))
        try:
            os.makedirs(pdir, exist_ok=True)
            with open(thumb_path, "w", encoding="utf-8") as tf:
                tf.write(payload_json)
        except OSError:
            pass
        return Response(payload_json, mimetype="application/json", headers={"Cache-Control": "public, max-age=300"})
    except Exception as e:
        return Response(str(e), status=500)


@app.route('/api/studio/projects/switch', methods=['POST'])
def api_studio_switch_project():
    payload = request.get_json(silent=True) or {}
    pid = str(payload.get("projectId") or "").strip()
    if not pid:
        return Response("Missing projectId.", status=400)
    _, pstate, passets, legacy_pmedia = _project_paths(pid)
    if not os.path.exists(pstate):
        return Response("Project not found.", status=404)
    try:
        with open(pstate, "r", encoding="utf-8") as sf:
            saved = json.load(sf)
        if os.path.exists(os.path.join(passets, "assets_index.json")):
            media, audio_data = _read_assets_dir(passets)
        elif os.path.exists(legacy_pmedia):
            with open(legacy_pmedia, "r", encoding="utf-8") as mf:
                ms = json.load(mf)
            media = ms.get("media", {})
            audio_data = ms.get("audio_data", {})
        else:
            media = saved.get("media", {})
            audio_data = saved.get("audio_data", {})
        active_presentation["project_id"] = pid
        active_presentation["name"] = saved.get("name", "presentation")
        active_presentation["slide_meta_list"] = saved.get("slide_meta_list", [])
        active_presentation["media"] = media
        active_presentation["audio_data"] = audio_data
        ps = saved.get("player_settings") or {}
        active_presentation["player_settings"] = {**DEFAULT_PLAYER_SETTINGS, **ps}
        active_presentation["html"] = None
        _save_studio_state(dirty=True, save_media=True)
        return jsonify({"status": "success", "projectId": pid, "name": active_presentation["name"]})
    except Exception as e:
        return Response(f"Failed to switch project: {e}", status=500)


@app.route('/api/studio/projects/rename', methods=['POST'])
def api_studio_rename_project():
    payload = request.get_json(silent=True) or {}
    pid = str(payload.get("projectId") or active_presentation.get("project_id") or "").strip()
    new_name = str(payload.get("name") or "").strip()[:80]
    if not pid or not new_name:
        return Response("Missing projectId or name.", status=400)
    if pid == active_presentation.get("project_id"):
        active_presentation["name"] = new_name
        _save_studio_state(dirty=True, save_media=False)
    else:
        _, pstate, _, _ = _project_paths(pid)
        if not os.path.exists(pstate):
            return Response("Project not found.", status=404)
        with open(pstate, "r", encoding="utf-8") as sf:
            saved = json.load(sf)
        saved["name"] = new_name
        with open(pstate, "w", encoding="utf-8") as sf:
            json.dump(saved, sf, separators=(",", ":"))
        idx = _load_projects_index()
        for p in idx.get("projects", []):
            if p.get("id") == pid:
                p["name"] = new_name
        _save_projects_index(idx)
    return jsonify({"status": "success", "projectId": pid, "name": new_name})


@app.route('/api/studio/projects/<project_id>', methods=['DELETE'])
def api_studio_delete_project(project_id):
    import shutil
    idx = _load_projects_index()
    projects = [p for p in idx.get("projects", []) if p.get("id") != project_id]
    pdir, _, _, _ = _project_paths(project_id)
    if os.path.exists(pdir):
        shutil.rmtree(pdir, ignore_errors=True)
    idx["projects"] = projects
    if idx.get("active_id") == project_id:
        idx["active_id"] = projects[0]["id"] if projects else "default"
    _save_projects_index(idx)
    if active_presentation.get("project_id") == project_id:
        active_presentation["slide_meta_list"] = []
        active_presentation["media"] = {}
        active_presentation["audio_data"] = {}
        active_presentation["html"] = None
        if projects:
            _, pstate, passets, legacy_pmedia = _project_paths(projects[0]["id"])
            if os.path.exists(pstate):
                with open(pstate, "r", encoding="utf-8") as sf:
                    saved = json.load(sf)
                if os.path.exists(os.path.join(passets, "assets_index.json")):
                    media, audio_data = _read_assets_dir(passets)
                elif os.path.exists(legacy_pmedia):
                    ms = json.load(open(legacy_pmedia, "r", encoding="utf-8"))
                    media, audio_data = ms.get("media", {}), ms.get("audio_data", {})
                else:
                    media, audio_data = {}, {}
                active_presentation["project_id"] = projects[0]["id"]
                active_presentation["name"] = saved.get("name", "presentation")
                active_presentation["slide_meta_list"] = saved.get("slide_meta_list", [])
                active_presentation["media"] = media
                active_presentation["audio_data"] = audio_data
                active_presentation["player_settings"] = {**DEFAULT_PLAYER_SETTINGS, **(saved.get("player_settings") or {})}
                _save_studio_state(dirty=True, save_media=True)
    return jsonify({"status": "success", "projects": projects, "activeId": idx.get("active_id")})


@app.route('/api/studio/project/export', methods=['GET'])
def api_studio_export_project():
    import zipfile
    _load_persisted_state()
    if not active_presentation.get("slide_meta_list"):
        return Response("No active project to export.", status=404)
    _save_studio_state(dirty=active_presentation.get("dirty", True), save_media=True)
    pid = active_presentation.get("project_id") or "default"
    _, pstate, passets, _ = _project_paths(pid)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        if os.path.exists(pstate):
            zf.write(pstate, "studio_state.json")
        elif os.path.exists(STATE_FILE):
            zf.write(STATE_FILE, "studio_state.json")
        if os.path.exists(passets):
            for fname in os.listdir(passets):
                fpath = os.path.join(passets, fname)
                if os.path.isfile(fpath):
                    zf.write(fpath, f"assets/{fname}")
    buf.seek(0)
    proj_name = active_presentation.get("name") or "project"
    return send_file(buf, mimetype="application/octet-stream", as_attachment=True, download_name=f"{proj_name}.scormproj")


@app.route('/api/studio/project/import', methods=['POST'])
def api_studio_import_project():
    import zipfile
    f = request.files.get("file")
    if not f:
        return Response("No .scormproj file uploaded.", status=400)
    try:
        with zipfile.ZipFile(io.BytesIO(f.read()), "r") as zf:
            names = zf.namelist()
            state_member = next((n for n in names if n == "studio_state.json" or n.endswith("/studio_state.json")), None)
            if not state_member:
                if any(n == "imsmanifest.xml" or n.endswith("/imsmanifest.xml") for n in names):
                    return Response(
                        "This is an exported SCORM LMS package (imsmanifest.xml), not a Studio project file. Use 'Save Project' inside Studio's Inspector to export a .scormproj file.",
                        status=400,
                    )
                return Response("Invalid .scormproj archive (missing studio_state.json).", status=400)
            prefix = state_member[:-len("studio_state.json")]
            state_data = json.loads(zf.read(state_member).decode("utf-8"))
            proj_name = state_data.get("name", "presentation")
            new_pid = _slugify_project_id(proj_name)
            pdir, _, passets, _ = _project_paths(new_pid)
            assets_idx_member = prefix + "assets/assets_index.json"
            media_store_member = prefix + "media_store.json"
            if assets_idx_member in names:
                os.makedirs(passets, exist_ok=True)
                for member in names:
                    if member.startswith(prefix + "assets/") and not member.endswith("/"):
                        with open(os.path.join(passets, os.path.basename(member)), "wb") as bf:
                            bf.write(zf.read(member))
                media, audio_data = _read_assets_dir(passets)
            else:
                media_data = json.loads(zf.read(media_store_member).decode("utf-8")) if media_store_member in names else {}
                media = media_data.get("media", state_data.get("media", {}))
                audio_data = media_data.get("audio_data", state_data.get("audio_data", {}))
        active_presentation["project_id"] = new_pid
        active_presentation["name"] = proj_name
        active_presentation["slide_meta_list"] = state_data.get("slide_meta_list", [])
        active_presentation["media"] = media
        active_presentation["audio_data"] = audio_data
        ps = state_data.get("player_settings") or {}
        active_presentation["player_settings"] = {**DEFAULT_PLAYER_SETTINGS, **ps}
        active_presentation["html"] = None
        _cleanup_redundant_outputs()
        _save_studio_state(dirty=True, save_media=True)
        return jsonify({"status": "success", "name": active_presentation["name"], "redirect": "/studio"})
    except Exception as e:
        return Response(f"Failed to import project: {e}", status=400)


_PENDING_REPAIR_DECK = None


def _extract_dom_words(dom_html):
    txt = re.sub(r"<style[^>]*>.*?</style>", " ", str(dom_html or ""), flags=re.I | re.S)
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = re.sub(r"[^a-zA-Z0-9\u0900-\u0DFF]+", " ", txt).lower()
    return {w for w in txt.split() if len(w) >= 2}


def _compute_deck_match(existing_slides, new_slides):
    ex_n = len(existing_slides)
    nw_n = len(new_slides)
    if ex_n != nw_n or ex_n == 0:
        return {
            "slideCountMatch": (ex_n == nw_n and ex_n > 0),
            "existingCount": ex_n,
            "newCount": nw_n,
            "matchPct": 0,
            "lowSlides": [],
        }
    total_score = 0.0
    low_slides = []
    for i in range(ex_n):
        w1 = _extract_dom_words(existing_slides[i].get("domHtml"))
        w2 = _extract_dom_words(new_slides[i].get("domHtml"))
        if not w1 and not w2:
            sc = 1.0
        elif not w1 or not w2:
            sc = 0.0
        else:
            sc = len(w1 & w2) / max(1, len(w1 | w2))
        total_score += sc
        if sc < 0.5:
            low_slides.append({"slide": i + 1, "pct": round(sc * 100)})
    return {
        "slideCountMatch": True,
        "existingCount": ex_n,
        "newCount": nw_n,
        "matchPct": int(round((total_score / ex_n) * 100)),
        "lowSlides": low_slides,
    }


@app.route('/api/studio/deck/repair/preview', methods=['POST'])
def api_studio_repair_deck_preview():
    global _PENDING_REPAIR_DECK
    _load_persisted_state()
    existing = active_presentation.get("slide_meta_list", [])
    if not existing:
        return Response("No active project loaded.", status=400)
    f = request.files.get("file")
    if not f or not f.filename:
        return Response("No .pptx file provided.", status=400)
    if not f.filename.lower().endswith(".pptx"):
        return Response("Please select a .pptx file.", status=400)

    raw_bytes = f.read()
    if not raw_bytes:
        return Response("Uploaded file is empty.", status=400)

    pptx_name = os.path.splitext(os.path.basename(f.filename))[0] or "deck"
    try:
        with tempfile.TemporaryDirectory(prefix="pptx_repair_") as tmp_dir:
            temp_pptx = os.path.join(tmp_dir, f"{pptx_name}.pptx")
            with open(temp_pptx, "wb") as tf:
                tf.write(raw_bytes)
            _out_html, new_slides, media = convert_b2b_pptx(temp_pptx, output_dir=tmp_dir, status_callback=log_info)
    except Exception as e:
        return Response(f"Failed to parse PPTX: {e}", status=500)

    if isinstance(media, dict) and "__audio__" in media:
        media.pop("__audio__", None)

    match = _compute_deck_match(existing, new_slides)
    token = uuid.uuid4().hex
    videos_found = [
        i + 1 for i, s in enumerate(new_slides)
        if s.get("hasVideo") and s.get("videoKey") and isinstance(media, dict) and media.get(s.get("videoKey"))
    ]
    audio_clips_kept = sum(len(s.get("audioCues") or []) for s in existing)
    _PENDING_REPAIR_DECK = {
        "token": token,
        "project_id": active_presentation.get("project_id", "default"),
        "filename": os.path.basename(f.filename),
        "slides": new_slides,
        "media": media or {},
        "slideCountMatch": match["slideCountMatch"],
        "videosFound": videos_found,
    }
    return jsonify({
        "status": "ok",
        "token": token,
        "filename": os.path.basename(f.filename),
        "slideCountMatch": match["slideCountMatch"],
        "existingCount": match["existingCount"],
        "newCount": match["newCount"],
        "matchPct": match["matchPct"],
        "lowSlides": match["lowSlides"],
        "videosFound": videos_found,
        "audioClipsKept": audio_clips_kept,
    })


@app.route('/api/studio/deck/repair/apply', methods=['POST'])
def api_studio_repair_deck_apply():
    global _PENDING_REPAIR_DECK
    _load_persisted_state()
    payload = request.get_json(silent=True) or {}
    token = str(payload.get("token") or "")
    pending = _PENDING_REPAIR_DECK
    if not pending or pending.get("token") != token:
        return Response("Repair session expired. Please select the .pptx file again.", status=400)
    if pending.get("project_id") != active_presentation.get("project_id", "default"):
        return Response("Active project changed. Please re-select the .pptx file.", status=400)
    if not pending.get("slideCountMatch"):
        return Response("Slide count does not match. Cannot swap a different deck.", status=400)

    existing = active_presentation.get("slide_meta_list", [])
    new_slides = pending["slides"]
    visual_fields = (
        "domHtml", "slideWidth", "slideHeight", "animWaves", "interactiveEffects",
        "triggerMap", "triggerLabels", "mediaControlTriggers", "transition",
        "hasVideo", "videoKey", "videoAutoplay", "left", "top", "width", "height",
        "notes", "hyperlinks", "stepsCount", "linearStepsCount",
    )
    for i, cur_s in enumerate(existing):
        ns = new_slides[i]
        for k in visual_fields:
            if k in ns:
                cur_s[k] = ns[k]

    active_presentation["media"] = pending["media"]
    active_presentation["html"] = None
    videos_restored = pending.get("videosFound", [])
    _PENDING_REPAIR_DECK = None
    _cleanup_redundant_outputs()
    _save_studio_state(dirty=True, save_media=True)
    return jsonify({"status": "success", "videosRestored": videos_restored})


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
                sc = len(st_times)
                if sc <= 1:
                    slides[slide_idx]["stepTimes"] = [0.0] if sc == 1 else []
                elif (sc - 1) * 0.1 > dur:
                    slides[slide_idx]["stepTimes"] = [round((i / sc) * dur, 2) for i in range(sc)]
                else:
                    scaled = [0.0]
                    for t in st_times[1:]:
                        prev_t = scaled[-1]
                        nxt = round(float(t) * (dur / old_dur), 2)
                        scaled.append(max(round(prev_t + 0.1, 2), min(round(dur, 2), nxt)))
                    # Clamp backward from end so adjacent steps never collide at `dur`
                    for idx_b in range(sc - 1, 0, -1):
                        max_allowed = round(dur, 2) if idx_b == sc - 1 else round(scaled[idx_b + 1] - 0.1, 2)
                        if scaled[idx_b] > max_allowed:
                            scaled[idx_b] = max(round(idx_b * 0.1, 2), max_allowed)
                    slides[slide_idx]["stepTimes"] = scaled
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
    if "requireAllClicks" in payload:
        val = payload["requireAllClicks"]
        slides[slide_idx]["requireAllClicks"] = None if val is None else bool(val)
    if "isQuiz" in payload:
        slides[slide_idx]["isQuiz"] = bool(payload["isQuiz"])
    if "correctTriggers" in payload and isinstance(payload["correctTriggers"], list):
        slides[slide_idx]["correctTriggers"] = [int(x) for x in payload["correctTriggers"] if str(x).isdigit()]
    if "tocTitle" in payload:
        slides[slide_idx]["tocTitle"] = str(payload["tocTitle"] or "").strip()[:120]
    if "tocLevel" in payload:
        raw_lvl = payload["tocLevel"]
        if raw_lvl == "child":
            slides[slide_idx]["tocLevel"] = 1
        elif raw_lvl in ("topic", "", None):
            slides[slide_idx]["tocLevel"] = 0
        else:
            try:
                slides[slide_idx]["tocLevel"] = max(0, int(raw_lvl))
            except (TypeError, ValueError):
                pass
    _save_studio_state()
    return jsonify({
        "status": "success",
        "durationSec": slides[slide_idx]["studioDurationSec"],
        "stepTimes": slides[slide_idx].get("stepTimes", []),
        "requireAllClicks": slides[slide_idx].get("requireAllClicks"),
        "isQuiz": bool(slides[slide_idx].get("isQuiz", False)),
        "correctTriggers": slides[slide_idx].get("correctTriggers", []),
        "tocTitle": slides[slide_idx].get("tocTitle", ""),
        "tocLevel": slides[slide_idx].get("tocLevel", 0),
    })


@app.route('/api/studio/toc', methods=['POST'])
def api_studio_save_toc():
    _load_persisted_state()
    slides = active_presentation.get("slide_meta_list", [])
    payload = request.get_json(silent=True) or {}
    items = payload.get("items") or []
    for item in items:
        try:
            idx = int(item.get("index", -1))
        except (TypeError, ValueError):
            continue
        if 0 <= idx < len(slides):
            slides[idx]["tocTitle"] = str(item.get("tocTitle") or "").strip()[:120]
            slides[idx]["tocHidden"] = bool(item.get("tocHidden", False))
            lvl = item.get("tocLevel")
            if lvl == "child":
                slides[idx]["tocLevel"] = 1
            elif lvl in ("topic", "", None):
                slides[idx]["tocLevel"] = 0
            else:
                try:
                    slides[idx]["tocLevel"] = max(0, int(lvl))
                except (TypeError, ValueError):
                    slides[idx]["tocLevel"] = 0
    ps = active_presentation.setdefault("player_settings", dict(DEFAULT_PLAYER_SETTINGS))
    ps["tocFinalized"] = True
    _save_studio_state()
    return jsonify({"status": "success", "count": len(items), "tocFinalized": True})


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

    audio_key = f"audio_{slide_idx}_{trigger_step if trigger_step is not None else step_idx}_{int(time.time() * 1000)}_{uuid.uuid4().hex[:6]}"
    ext = os.path.splitext(audio_file.filename)[1].lower()
    mime = "audio/mpeg" if ext == ".mp3" else ("audio/wav" if ext == ".wav" else "audio/mp4")
    b64_str = base64.b64encode(raw_bytes).decode("ascii")
    active_presentation["audio_data"][audio_key] = f"data:{mime};base64,{b64_str}"

    ps = active_presentation.get("player_settings") or DEFAULT_PLAYER_SETTINGS
    default_lang = str(ps.get("defaultAudioLang") or "English").strip() or "English"
    cue_lang = str(request.form.get("lang") or default_lang).strip()[:40] or default_lang

    # If attaching to an interactive click trigger, replace any existing MP3 on that same trigger + lang (no overlap)
    if trigger_step is not None:
        old_cues = [
            c for c in slides[slide_idx].get("audioCues", [])
            if c.get("triggerStep") == trigger_step and (c.get("lang") or default_lang) == cue_lang
        ]
        for oc in old_cues:
            active_presentation["audio_data"].pop(oc.get("audioKey"), None)
        slides[slide_idx]["audioCues"] = [
            c for c in slides[slide_idx].get("audioCues", [])
            if not (c.get("triggerStep") == trigger_step and (c.get("lang") or default_lang) == cue_lang)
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
        "lang": cue_lang,
        "label": os.path.basename(audio_file.filename),
    }
    slides[slide_idx].setdefault("audioCues", []).append(cue)

    _upsert_audio_asset_file(audio_key, mime, raw_bytes)
    _schedule_studio_state_save(dirty=True)
    return jsonify({"status": "success", "cue": cue})


@app.route('/api/studio/audio/batch', methods=['POST'])
def api_studio_add_audio_batch():
    _load_persisted_state()
    slides = active_presentation.get("slide_meta_list", [])
    if not slides:
        return Response("No active presentation loaded.", status=400)

    files = request.files.getlist("files")
    if not files:
        return Response("No audio files uploaded.", status=400)

    try:
        slide_idx = int(request.form.get("slideIndex", 0))
        step_idx = int(request.form.get("stepIndex", 0))
        delay_ms = max(0, int(float(request.form.get("delayMs", 0) or 0)))
        across_slides = str(request.form.get("acrossSlides", "true")).lower() in ("1", "true", "yes", "on")
        durations_raw = request.form.get("durations", "[]")
        durations = json.loads(durations_raw) if durations_raw else []
    except (ValueError, TypeError):
        return Response("Invalid batch parameters.", status=400)

    if slide_idx < 0 or slide_idx >= len(slides):
        return Response("Invalid slide index.", status=400)

    cues_out = []
    asset_items = []
    now_ms = int(time.time() * 1000)
    for i, audio_file in enumerate(files):
        if not audio_file or not audio_file.filename:
            continue
        raw_bytes = audio_file.read()
        if not raw_bytes:
            continue
        dur_sec = 5.0
        if i < len(durations):
            try:
                dur_sec = max(0.2, float(durations[i] or 5.0))
            except (TypeError, ValueError):
                dur_sec = 5.0
        audio_key = f"audio_{slide_idx}_{step_idx}_{now_ms}_{uuid.uuid4().hex[:6]}"
        ext = os.path.splitext(audio_file.filename)[1].lower()
        mime = "audio/mpeg" if ext == ".mp3" else ("audio/wav" if ext == ".wav" else "audio/mp4")
        b64_str = base64.b64encode(raw_bytes).decode("ascii")
        active_presentation["audio_data"][audio_key] = f"data:{mime};base64,{b64_str}"
        ps = active_presentation.get("player_settings") or DEFAULT_PLAYER_SETTINGS
        default_lang = str(ps.get("defaultAudioLang") or "English").strip() or "English"
        cue_lang = str(request.form.get("lang") or default_lang).strip()[:40] or default_lang
        cue = {
            "audioKey": audio_key,
            "step": step_idx,
            "triggerStep": None,
            "delayMs": delay_ms,
            "trimStartSec": 0.0,
            "durationSec": round(dur_sec, 2),
            "volume": 1.0,
            "acrossSlides": across_slides,
            "endSlide": None,
            "loop": False,
            "lang": cue_lang,
            "label": os.path.basename(audio_file.filename),
        }
        slides[slide_idx].setdefault("audioCues", []).append(cue)
        cues_out.append(cue)
        asset_items.append((audio_key, mime, raw_bytes))

    if not cues_out:
        return Response("No valid audio files uploaded.", status=400)

    _upsert_audio_batch_files(asset_items)
    _schedule_studio_state_save(dirty=True)
    return jsonify({"status": "success", "cues": cues_out})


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
    if "lang" in payload:
        new_lang = str(payload.get("lang") or "").strip()[:40]
        if new_lang:
            found_cue["lang"] = new_lang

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
    raw_bytes = base64.b64decode(b64_payload)
    total = len(raw_bytes)
    range_hdr = request.headers.get("Range")
    if range_hdr and range_hdr.startswith("bytes="):
        spec = range_hdr.replace("bytes=", "", 1).split(",")[0].strip()
        start_s, _, end_s = spec.partition("-")
        try:
            start = int(start_s) if start_s else 0
            end = int(end_s) if end_s else (total - 1)
            start = max(0, min(start, total - 1))
            end = max(start, min(end, total - 1))
        except ValueError:
            start, end = 0, total - 1
        chunk = raw_bytes[start:end + 1]
        return Response(
            chunk,
            status=206,
            mimetype=mime,
            headers={
                "Accept-Ranges": "bytes",
                "Content-Range": f"bytes {start}-{end}/{total}",
                "Content-Length": str(len(chunk)),
            },
        )
    return Response(
        raw_bytes,
        mimetype=mime,
        headers={"Accept-Ranges": "bytes", "Content-Length": str(total)},
    )


@app.route('/api/studio/audio/<audio_key>', methods=['GET'])
def api_studio_get_audio(audio_key):
    _load_persisted_state()
    data_uri = active_presentation.get("audio_data", {}).get(audio_key)
    if not data_uri:
        return Response("Audio not found.", status=404)
    header, b64_payload = data_uri.split(",", 1) if "," in data_uri else ("data:audio/mpeg;base64", data_uri)
    mime = header.split(";")[0].replace("data:", "") or "audio/mpeg"
    raw_bytes = base64.b64decode(b64_payload)
    total = len(raw_bytes)
    range_hdr = request.headers.get("Range")
    if range_hdr and range_hdr.startswith("bytes="):
        spec = range_hdr.replace("bytes=", "", 1).split(",")[0].strip()
        start_s, _, end_s = spec.partition("-")
        try:
            start = int(start_s) if start_s else 0
            end = int(end_s) if end_s else (total - 1)
            start = max(0, min(start, total - 1))
            end = max(start, min(end, total - 1))
        except ValueError:
            start, end = 0, total - 1
        chunk = raw_bytes[start:end + 1]
        return Response(
            chunk,
            status=206,
            mimetype=mime,
            headers={
                "Accept-Ranges": "bytes",
                "Content-Range": f"bytes {start}-{end}/{total}",
                "Content-Length": str(len(chunk)),
            },
        )
    return Response(
        raw_bytes,
        mimetype=mime,
        headers={"Accept-Ranges": "bytes", "Content-Length": str(total)},
    )


def _audio_ext_from_mime(mime):
    m = (mime or "").lower()
    if "wav" in m:
        return ".wav"
    if "flac" in m:
        return ".flac"
    if "ogg" in m:
        return ".ogg"
    if "aac" in m:
        return ".aac"
    if "mp4" in m or "m4a" in m:
        return ".m4a"
    return ".mp3"


def _safe_dl_name(raw, fallback="audio"):
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", str(raw or "").strip())
    s = re.sub(r"\s+", " ", s).strip(" ._")
    return s or fallback


def _decode_audio_uri(data_uri):
    header, b64_payload = data_uri.split(",", 1) if "," in data_uri else ("data:audio/mpeg;base64", data_uri)
    mime = header.split(";")[0].replace("data:", "").strip() or "audio/mpeg"
    return base64.b64decode(b64_payload), mime, _audio_ext_from_mime(mime)


def _find_audio_cue(audio_key):
    slides = active_presentation.get("slide_meta_list", [])
    for s_idx, s in enumerate(slides):
        for c in (s.get("audioCues") or []):
            if c.get("audioKey") == audio_key:
                return s_idx, c
    return None, None


@app.route('/api/studio/audio/<audio_key>/download', methods=['GET'])
def api_studio_download_audio(audio_key):
    _load_persisted_state()
    data_uri = active_presentation.get("audio_data", {}).get(audio_key)
    if not data_uri:
        return Response("Audio not found.", status=404)
    raw_bytes, mime, ext = _decode_audio_uri(data_uri)
    s_idx, cue = _find_audio_cue(audio_key)
    base_label = _safe_dl_name((cue or {}).get("label") or audio_key, audio_key)
    if not os.path.splitext(base_label)[1]:
        base_label = f"{base_label}{ext}"
    if s_idx is not None and not base_label.lower().startswith(f"slide{s_idx + 1:02d}"):
        filename = f"Slide{s_idx + 1:02d}_{base_label}"
    else:
        filename = base_label
    return send_file(
        io.BytesIO(raw_bytes),
        mimetype=mime,
        as_attachment=True,
        download_name=filename,
    )


@app.route('/api/studio/audio/download-all', methods=['GET'])
def api_studio_download_audio_all():
    _load_persisted_state()
    lang_filter = str(request.args.get("lang") or "").strip()
    keys_raw = str(request.args.get("keys") or "").strip()
    key_filter = {k.strip() for k in keys_raw.split(",") if k.strip()} if keys_raw else None

    ps = active_presentation.get("player_settings") or DEFAULT_PLAYER_SETTINGS
    default_lang = str(ps.get("defaultAudioLang") or "English").strip() or "English"
    audio_map = active_presentation.get("audio_data", {}) or {}
    slides = active_presentation.get("slide_meta_list", []) or []
    proj_name = _safe_dl_name(active_presentation.get("name") or "presentation", "presentation")

    items = []
    for s_idx, s in enumerate(slides):
        cues = sorted(
            s.get("audioCues") or [],
            key=lambda c: (int(c.get("step") or 0), float(c.get("delayMs") or 0)),
        )
        for c in cues:
            ak = c.get("audioKey")
            if not ak or ak not in audio_map:
                continue
            if key_filter is not None and ak not in key_filter:
                continue
            cue_lang = str(c.get("lang") or default_lang).strip() or default_lang
            if lang_filter and lang_filter != "__all__" and cue_lang != lang_filter:
                continue
            items.append((s_idx, cue_lang, ak, c))

    if not items:
        return Response("No audio clips found for this selection.", status=404)

    # Single clip: return the raw audio file directly (no pointless 1-file ZIP)
    if len(items) == 1:
        s_idx, cue_lang, ak, cue = items[0]
        raw_bytes, mime, ext = _decode_audio_uri(audio_map[ak])
        base_label = _safe_dl_name(cue.get("label") or ak, ak)
        if not os.path.splitext(base_label)[1]:
            base_label = f"{base_label}{ext}"
        filename = base_label if base_label.lower().startswith(f"slide{s_idx + 1:02d}") else f"Slide{s_idx + 1:02d}_{base_label}"
        return send_file(io.BytesIO(raw_bytes), mimetype=mime, as_attachment=True, download_name=filename)

    multi_lang_export = (not lang_filter or lang_filter == "__all__") and len({it[1] for it in items}) > 1
    buf = io.BytesIO()
    used_names = set()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for s_idx, cue_lang, ak, cue in items:
            raw_bytes, _mime, ext = _decode_audio_uri(audio_map[ak])
            base_label = _safe_dl_name(cue.get("label") or ak, ak)
            if not os.path.splitext(base_label)[1]:
                base_label = f"{base_label}{ext}"
            entry_base = base_label if base_label.lower().startswith(f"slide{s_idx + 1:02d}") else f"Slide{s_idx + 1:02d}_{base_label}"
            arc_name = f"{_safe_dl_name(cue_lang, 'audio')}/{entry_base}" if multi_lang_export else entry_base
            # Deduplicate identical arc names cleanly
            stem, a_ext = os.path.splitext(arc_name)
            cand = arc_name
            n = 2
            while cand.lower() in used_names:
                cand = f"{stem} ({n}){a_ext}"
                n += 1
            used_names.add(cand.lower())
            zf.writestr(cand, raw_bytes)

    buf.seek(0)
    if key_filter is not None:
        zip_name = f"{proj_name}_selected_audio.zip"
    elif lang_filter and lang_filter != "__all__":
        zip_name = f"{proj_name}_{_safe_dl_name(lang_filter, 'track')}_audio.zip"
    else:
        zip_name = f"{proj_name}_all_audio.zip"

    return send_file(buf, mimetype="application/zip", as_attachment=True, download_name=zip_name)


_deleted_audio_stash = {}


def _stash_deleted_audio(audio_key, data_uri):
    if not audio_key or not data_uri:
        return
    pid = active_presentation.get("project_id") or "default"
    bucket = _deleted_audio_stash.setdefault(pid, {})
    bucket[audio_key] = data_uri
    while len(bucket) > 50:
        oldest_k = next(iter(bucket))
        del bucket[oldest_k]


def _restore_stashed_audio_keys(needed_keys):
    if not needed_keys:
        return 0
    pid = active_presentation.get("project_id") or "default"
    bucket = _deleted_audio_stash.get(pid) or {}
    audio_map = active_presentation.setdefault("audio_data", {})
    batch_files = []
    restored = 0
    for k in needed_keys:
        if k in audio_map:
            continue
        data_uri = bucket.get(k)
        if not data_uri:
            continue
        audio_map[k] = data_uri
        header, b64_payload = data_uri.split(",", 1) if "," in data_uri else ("data:audio/mpeg;base64", data_uri)
        mime = header.split(";")[0].replace("data:", "") or "audio/mpeg"
        try:
            raw_bytes = base64.b64decode(b64_payload)
            batch_files.append((k, mime, raw_bytes))
        except Exception:
            pass
        restored += 1
    if batch_files:
        _upsert_audio_batch_files(batch_files)
    return restored


@app.route('/api/studio/audio/<audio_key>', methods=['DELETE'])
def api_studio_delete_audio(audio_key):
    _load_persisted_state()
    removed = False
    if audio_key in active_presentation.get("audio_data", {}):
        _stash_deleted_audio(audio_key, active_presentation["audio_data"][audio_key])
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

    _delete_audio_asset_file(audio_key)
    _schedule_studio_state_save(dirty=True)
    return jsonify({"status": "success"})


@app.route('/api/studio/history/restore', methods=['POST'])
def api_studio_history_restore():
    _load_persisted_state()
    payload = request.get_json(silent=True) or {}
    slides_in = payload.get("slides")
    ps_in = payload.get("playerSettings")

    slides_meta = active_presentation.get("slide_meta_list") or []
    needed_audio_keys = set()

    if isinstance(slides_in, list):
        for s_snap in slides_in:
            if not isinstance(s_snap, dict):
                continue
            idx = s_snap.get("index")
            if not isinstance(idx, int) or idx < 0 or idx >= len(slides_meta):
                continue
            target = slides_meta[idx]
            if "durationSec" in s_snap:
                try:
                    target["studioDurationSec"] = max(1.0, float(s_snap["durationSec"]))
                except (TypeError, ValueError):
                    pass
            if isinstance(s_snap.get("stepTimes"), list):
                target["stepTimes"] = [float(t) for t in s_snap["stepTimes"]]
            if isinstance(s_snap.get("audioCues"), list):
                cues_copy = []
                for c in s_snap["audioCues"]:
                    if isinstance(c, dict):
                        c_copy = dict(c)
                        ak = c_copy.get("audioKey")
                        if ak:
                            needed_audio_keys.add(ak)
                        cues_copy.append(c_copy)
                target["audioCues"] = cues_copy
            if "requireAllClicks" in s_snap:
                target["requireAllClicks"] = s_snap["requireAllClicks"]
            if "isQuiz" in s_snap:
                target["isQuiz"] = bool(s_snap["isQuiz"])
            if isinstance(s_snap.get("correctTriggers"), list):
                target["correctTriggers"] = list(s_snap["correctTriggers"])
            if "tocTitle" in s_snap:
                target["tocTitle"] = str(s_snap["tocTitle"] or "")
            if "tocHidden" in s_snap:
                target["tocHidden"] = bool(s_snap["tocHidden"])
            if "tocLevel" in s_snap:
                raw_lvl = s_snap["tocLevel"]
                target["tocLevel"] = 1 if raw_lvl == "child" else (0 if raw_lvl in (None, "", "topic") else max(0, int(raw_lvl or 0)))
            if isinstance(s_snap.get("transition"), dict):
                target["transition"] = dict(s_snap["transition"])

    restored_audio = _restore_stashed_audio_keys(needed_audio_keys)

    if isinstance(ps_in, dict):
        ps = dict(active_presentation.get("player_settings") or DEFAULT_PLAYER_SETTINGS)
        if ps_in.get("playbackMode") in ("autoplay", "selfpaced"):
            ps["playbackMode"] = ps_in["playbackMode"]
        if ps_in.get("navMode") in ("strict", "free"):
            ps["navMode"] = ps_in["navMode"]
        if ps_in.get("resumeMode") in ("always", "prompt", "restart"):
            ps["resumeMode"] = ps_in["resumeMode"]
        for bkey in ("reportScore", "showMute", "showMenu", "showSpeed"):
            if bkey in ps_in:
                ps[bkey] = bool(ps_in[bkey])
        if ps_in.get("playerTheme") in ("dark", "light"):
            ps["playerTheme"] = ps_in["playerTheme"]
        if isinstance(ps_in.get("audioLanguages"), list):
            ps["audioLanguages"] = _sanitize_audio_languages(ps_in["audioLanguages"])
            if ps.get("defaultAudioLang") not in ps["audioLanguages"]:
                ps["defaultAudioLang"] = ps["audioLanguages"][0]
        if "defaultAudioLang" in ps_in:
            d_name = str(ps_in.get("defaultAudioLang") or "").strip()[:40]
            langs = _sanitize_audio_languages(ps.get("audioLanguages"))
            if d_name in langs:
                ps["defaultAudioLang"] = d_name
        active_presentation["player_settings"] = ps

    active_presentation["dirty"] = True
    _schedule_studio_state_save(dirty=True)
    return jsonify({
        "status": "success",
        "restoredAudioCount": restored_audio,
        "playerSettings": active_presentation.get("player_settings", DEFAULT_PLAYER_SETTINGS),
    })


@app.route('/preview', methods=['GET'])
def handle_preview():
    _load_persisted_state()
    _ensure_outputs_fresh()
    html_content = active_presentation.get("html")
    if not html_content:
        return Response("No converted presentation found.", status=404)
    return Response(html_content, mimetype="text/html; charset=utf-8")


def _inject_standalone_html_flag(html_content):
    # Mark standalone HTML exports so browsers prompt for a single click to unlock audio autoplay.
    if html_content and "window.__STANDALONE_HTML__ = true" not in html_content:
        return html_content.replace(
            "</head>",
            "<script>window.__STANDALONE_HTML__ = true;</script></head>",
            1,
        )
    return html_content


@app.route('/download', methods=['GET'])
@app.route('/download/html', methods=['GET'])
def handle_download():
    _load_persisted_state()
    _ensure_outputs_fresh()
    html_content = active_presentation.get("html")
    if not html_content:
        return Response("No converted presentation found.", status=404)

    html_content = _inject_standalone_html_flag(html_content)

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
        return Response("No SCORM package found.", status=404)

    suffix = "SCORM12" if version == "1.2" else "SCORM2004"
    zip_buf = io.BytesIO()
    build_b2b_scorm_zip_package(
        pptx_name,
        html_content,
        zip_buf,
        slide_meta_list=slide_meta_list,
        video_data_obj=media,
        scorm_version=version,
        audio_data_obj=audio_data,
    )
    zip_buf.seek(0)

    return send_file(
        zip_buf,
        mimetype="application/zip",
        as_attachment=True,
        download_name=f"{pptx_name}_{suffix}.zip",
    )


@app.route('/api/studio/export/save', methods=['POST'])
def api_studio_export_save():
    """Open native Save-As dialog when running inside pywebview (Windows/macOS), else fall back to browser download."""
    _load_persisted_state()
    payload = request.get_json(silent=True) or {}
    kind = str(payload.get("kind") or "scorm2004").strip()
    if not active_presentation.get("slide_meta_list"):
        return Response("No active presentation loaded.", status=404)

    win = None
    save_dialog_const = 30
    try:
        import webview
        wins = list(getattr(webview, "windows", []) or [])
        if wins:
            win = wins[0]
            fd_enum = getattr(webview, "FileDialog", None)
            save_dialog_const = getattr(fd_enum, "SAVE", None) or getattr(webview, "SAVE_DIALOG", 30)
    except Exception:
        win = None

    if win is None:
        return jsonify({"status": "browser"})

    pptx_name = active_presentation.get("name", "presentation") or "presentation"
    if kind == "scorm12":
        default_name = f"{pptx_name}_SCORM12.zip"
        file_types = ("SCORM 1.2 ZIP (*.zip)",)
    elif kind == "html":
        default_name = f"{pptx_name}.html"
        file_types = ("HTML Document (*.html)",)
    elif kind == "project":
        default_name = f"{pptx_name}.scormproj"
        file_types = ("SCORM Studio Project (*.scormproj)",)
    else:
        kind = "scorm2004"
        default_name = f"{pptx_name}_SCORM2004.zip"
        file_types = ("SCORM 2004 ZIP (*.zip)",)

    chosen = win.create_file_dialog(save_dialog_const, save_filename=default_name, file_types=file_types)
    if not chosen:
        return jsonify({"status": "cancelled"})
    save_path = chosen[0] if isinstance(chosen, (list, tuple)) else str(chosen)
    if not save_path:
        return jsonify({"status": "cancelled"})

    if kind == "project":
        import zipfile
        _save_studio_state(dirty=active_presentation.get("dirty", True), save_media=True)
        pid = active_presentation.get("project_id") or "default"
        _, pstate, passets, _ = _project_paths(pid)
        with zipfile.ZipFile(save_path, "w", zipfile.ZIP_DEFLATED) as zf:
            if os.path.exists(pstate):
                zf.write(pstate, "studio_state.json")
            elif os.path.exists(STATE_FILE):
                zf.write(STATE_FILE, "studio_state.json")
            if os.path.exists(passets):
                for fname in os.listdir(passets):
                    fpath = os.path.join(passets, fname)
                    if os.path.isfile(fpath):
                        zf.write(fpath, f"assets/{fname}")
        return jsonify({"status": "saved", "path": save_path})

    _ensure_outputs_fresh()
    html_content = active_presentation.get("html")
    slide_meta_list = active_presentation.get("slide_meta_list") or []
    media = active_presentation.get("media") or {}
    audio_data = active_presentation.get("audio_data") or {}
    if not html_content:
        return Response("No converted presentation found.", status=404)

    if kind == "html":
        html_content = _inject_standalone_html_flag(html_content)
        with open(save_path, "w", encoding="utf-8") as hf:
            hf.write(html_content)
        return jsonify({"status": "saved", "path": save_path})

    scorm_ver = "1.2" if kind == "scorm12" else "2004"
    build_b2b_scorm_zip_package(
        pptx_name,
        html_content,
        save_path,
        slide_meta_list=slide_meta_list,
        video_data_obj=media,
        scorm_version=scorm_ver,
        audio_data_obj=audio_data,
    )
    return jsonify({"status": "saved", "path": save_path})


if __name__ == "__main__":
    log_success(f"Python Conversion Studio starting on port {PORT}...")
    app.run(host='0.0.0.0', port=PORT, threaded=True)
