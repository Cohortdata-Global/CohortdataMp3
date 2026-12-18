"""
CohortMP3 Studio - batches, download + processing runner, errors/alerts, Excel files, deliveries.

One uploaded Excel = one batch folder:

  <YT-Folder>/Batch_2/
     Batch_2_downloads/     V001 [videoID].m4a ...      (untouched originals)
     Batch_2_audio/         B2-V001-P001.wav ...        (32 kHz mono 16-bit, PII beeped)
     Batch_2_transcripts/   B2-V001-P001.txt ...        (names etc. replaced by [NAME])
     Batch_2_camera/        camera-mention patients (WAV + TXT) + Batch_2_camera.xlsx (kept, not delivered)
     Batch_2_metadata.xlsx  client columns only, rebuilt after every recording
     Batch_2_errors.xlsx    YouTube link + problem + what to do (only when there are problems)
     Batch_2_links.xlsx     copy of the uploaded sheet
     _work/                 app state, AI results per recording, internal index (not for the client)
  <YT-Folder>/registry.csv  every YouTube ID in every batch (stops double downloads)
  <YT-Folder>/Deliveries/   merged client packages
"""
import csv, io, json, os, random, re, shutil, subprocess, sys, threading, time
from datetime import datetime
from pathlib import Path

import core
from core import AppError

APP = Path(__file__).parent
DATA = APP / "data"; DATA.mkdir(exist_ok=True)

LOCK = threading.RLock()          # protects every batch / item dict
OUT_LOCK = threading.Lock()       # one Excel rebuild at a time
BATCHES = {}                      # name -> batch dict
ALERTS = []
RUNNER = None                     # only one batch runs at a time (YouTube + API safety)

DONE_STATES = ("approved", "skipped", "duplicate")
LABEL = {"waiting": "Waiting", "downloading": "Downloading", "downloaded": "Queued for processing",
         "processing": "Processing", "review": "Ready for review", "approved": "Approved",
         "failed": "Problem", "skipped": "Skipped", "duplicate": "Already in another batch", "reserved": "Adding"}


# ======================================================================= settings + .env
def _default_root():
    if os.name == "nt":
        return r"E:\YT-Folder" if Path("E:/").exists() else r"C:\YT-Folder"
    return str(Path.home() / "Downloads" / "YT-Folder")


DEFAULTS = {"root": _default_root(), "dl_parallel": 2, "dl_pause": 4, "workers": 2,
            "cookies": "none", "min_free_gb": 5}
SETTINGS_F = DATA / "settings.json"


def settings():
    s = dict(DEFAULTS)
    try:
        s.update(json.loads(SETTINGS_F.read_text(encoding="utf-8")))
    except Exception:
        pass
    return s


def save_settings(new):
    s = settings()
    for k in DEFAULTS:
        if k in new and new[k] not in (None, ""):
            s[k] = new[k]
    s["dl_parallel"] = max(1, min(int(s["dl_parallel"]), 3))
    s["workers"] = max(1, min(int(s["workers"]), 3))
    s["dl_pause"] = max(0.0, min(float(s["dl_pause"]), 120))
    s["min_free_gb"] = max(1.0, float(s["min_free_gb"]))
    s["root"] = str(Path(os.path.expanduser(str(s["root"]).strip().strip('"'))))
    SETTINGS_F.write_text(json.dumps(s, indent=1), encoding="utf-8")
    return s


_ENV = {"mtime": None, "cfg": {}}


def env():
    """Keys + processing options from .env (re-read when the file changes)."""
    f = APP / ".env"
    try:
        m = f.stat().st_mtime
    except OSError:
        return {}
    if m != _ENV["mtime"]:
        cfg = {}
        for line in f.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                cfg[k.strip()] = v.strip().strip('"').strip("'")
        _ENV.update(mtime=m, cfg=cfg)
    return _ENV["cfg"]


def root():
    return Path(settings()["root"])


def free_gb(path):
    p = Path(path)
    while not p.exists() and p != p.parent:
        p = p.parent
    try:
        return shutil.disk_usage(p).free / 1e9
    except OSError:
        return None


def tools():
    import importlib.util
    ytv = "missing"
    try:
        import yt_dlp
        ytv = yt_dlp.version.__version__
    except Exception:
        pass
    return {"ffmpeg": bool(shutil.which("ffmpeg")), "ffprobe": bool(shutil.which("ffprobe")),
            "deno": bool(shutil.which("deno")), "ytdlp": ytv,
            "ejs": importlib.util.find_spec("yt_dlp_ejs") is not None,
            "python": ".".join(map(str, sys.version_info[:3])), "python_ok": sys.version_info >= (3, 11),
            "os": "windows" if os.name == "nt" else "mac"}


# ======================================================================= alerts (toasts in the page)
_alert_n = [0]


def alert(level, title, msg="", fix="", batch=None, item=None, actions=()):
    """level: stop (whole batch paused) / warn (one recording) / info / ok"""
    with LOCK:
        _alert_n[0] += 1
        a = {"id": _alert_n[0], "time": time.time(), "level": level, "title": title, "msg": msg, "fix": fix,
             "batch": batch, "item": item, "actions": list(actions), "open": True}
        ALERTS.append(a)
        del ALERTS[:-300]
        return a


def dismiss(aid):
    with LOCK:
        for a in ALERTS:
            if a["id"] == aid: a["open"] = False


# ======================================================================= link parsing
VID = re.compile(r"(?:youtube(?:-nocookie)?\.com/(?:watch\?(?:[^#\s]*&)?v=|shorts/|live/|embed/|v/)|youtu\.be/)"
                 r"([A-Za-z0-9_-]{11})(?![A-Za-z0-9_-])")
PLAYLIST = re.compile(r"youtube\.com/playlist\?(?:[^#\s]*&)?list=([A-Za-z0-9_-]+)")
URLISH = re.compile(r"(?:https?://)?(?:www\.|m\.|music\.)?(?:youtube(?:-nocookie)?\.com|youtu\.be)/[^\s\"'<>,;]+", re.I)


def read_rows(path):
    path = Path(path)
    if path.suffix.lower() == ".csv":
        raw = path.read_bytes()
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                text = raw.decode(enc); break
            except UnicodeDecodeError:
                continue
        return [(i, list(r)) for i, r in enumerate(csv.reader(io.StringIO(text)), 1)]
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)            # normal mode: hyperlink targets are readable
    ws = wb.worksheets[0]; rows = []
    for i, r in enumerate(ws.iter_rows(), 1):
        cells = []
        for c in r:
            link = getattr(getattr(c, "hyperlink", None), "target", None)
            cells.append(f"{c.value if c.value is not None else ''} {link or ''}".strip())
        rows.append((i, cells))
    wb.close()
    return rows


def _cookie_opt():
    c = (settings().get("cookies") or "none").lower()
    return {} if c == "none" else {"cookiesfrombrowser": (c,)}


def parse_links(path):
    items, seen, dupes, invalid = [], set(), [], []
    for rown, cells in read_rows(path):
        line = " ".join(str(c) for c in cells)
        urls = [u for u in URLISH.findall(line) if "PASTE_" not in u.upper()]
        if not urls:
            if rown > 1 and line.strip() and not re.fullmatch(r"[\d\s.]*", line) and len(line.strip()) > 3:
                invalid.append({"row": rown, "text": line.strip()[:150], "why": "no YouTube link in this row"})
            continue
        for u in urls:
            m = VID.search(u)
            found = []
            if m:
                found = [(m.group(1), "")]
            else:
                p = PLAYLIST.search(u)
                if not p:
                    invalid.append({"row": rown, "text": u[:150], "why": "not a video link"}); continue
                try:
                    import yt_dlp
                    with yt_dlp.YoutubeDL({"quiet": True, "no_warnings": True, "extract_flat": "in_playlist",
                                           "skip_download": True, **_cookie_opt()}) as y:
                        info = y.extract_info(f"https://www.youtube.com/playlist?list={p.group(1)}", download=False)
                    found = [(e["id"], e.get("title") or "") for e in info.get("entries") or [] if e and e.get("id")]
                except Exception as e:
                    invalid.append({"row": rown, "text": u[:150], "why": f"playlist could not be read ({str(e)[:60]})"})
                    continue
            for vid, title in found:
                if vid in seen:
                    dupes.append({"row": rown, "text": u[:150], "why": "same video listed twice in this sheet"}); continue
                seen.add(vid)
                items.append(new_item(len(items) + 1, rown, vid, title))
    return items, dupes, invalid


def new_item(n, row, vid, title=""):
    return {"n": n, "code": f"V{n:03d}", "row": row, "vid": vid, "url": f"https://www.youtube.com/watch?v={vid}",
            "title": title, "duration": None, "status": "waiting", "step": "", "stage": "", "err": None,
            "pct": 0, "done_b": 0, "total_b": 0, "speed": 0, "eta": None, "file": "", "size": 0,
            "patients": [], "dl_s": None, "proc_s": None, "attempts": 0, "note": "", "updated": time.time()}


# ======================================================================= batch folders + state files
SAFE = re.compile(r"[^A-Za-z0-9_-]+")


def clean_name(s):
    s = SAFE.sub("_", str(s).strip()).strip("_")
    return s[:40]


def suggest_name(filename):
    m = re.search(r"batch[\s_-]*(\d+)", filename, re.I)
    return f"Batch_{int(m.group(1))}" if m else clean_name(Path(filename).stem) or "Batch"


def batch_code(name):
    m = re.search(r"(\d+)", name)
    base = f"B{int(m.group(1))}" if m else ("B" + re.sub(r"[^A-Z]", "", name.upper())[:4] or "BX")
    used = {b["code"] for b in BATCHES.values() if b["name"] != name}
    code, k = base, 1
    while code in used:
        k += 1; code = f"{base}{chr(96 + k)}"          # B2b, B2c ... if two folders share a number
    return code


def P(b):
    d = Path(b["dir"]); n = b["name"]
    return {"dir": d, "dl": d / f"{n}_downloads", "audio": d / f"{n}_audio", "tx": d / f"{n}_transcripts",
            "cam": d / f"{n}_camera", "work": d / "_work", "meta": d / f"{n}_metadata.xlsx",
            "errors": d / f"{n}_errors.xlsx", "camxl": d / f"{n}_camera" / f"{n}_camera.xlsx",
            "index": d / "_work" / f"{n}_index_internal.xlsx", "state": d / "_work" / "batch.json"}


def save(b, force=False):
    with LOCK:
        now = time.time()
        if not force and now - b.get("_saved", 0) < 2:
            return
        b["_saved"] = now
        data = json.dumps({k: v for k, v in b.items() if not k.startswith("_")}, indent=1)
    f = P(b)["state"]
    try:
        f.parent.mkdir(parents=True, exist_ok=True)
        tmp = f.with_name(f"batch.{threading.get_ident()}.tmp")
        tmp.write_text(data, encoding="utf-8")
        core.replace(tmp, f)
    except OSError:
        pass                                                 # next save retries (drive busy / locked)


def load_batches():
    """Find every batch folder under the root (state lives inside the batch folder)."""
    r = root()
    with LOCK:
        BATCHES.clear()
        if not r.exists():
            return
        for st in sorted(r.glob("*/_work/batch.json")):
            try:
                b = json.loads(st.read_text(encoding="utf-8"))
            except Exception:
                continue
            b["dir"] = str(st.parent.parent)                 # folder may have been moved
            for it in b["items"]:                            # app was closed mid-way: resume cleanly
                if it["status"] == "downloading":
                    it.update(status="waiting", speed=0, eta=None, step="")
                elif it["status"] == "processing":
                    it.update(status="downloaded", step="")
            BATCHES[b["name"]] = b


def create_batch(name, upload_path, original_name):
    name = clean_name(name)
    if not name:
        raise ValueError("Please give the batch a name, e.g. Batch_2")
    r = root()
    try:
        r.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise ValueError(f"Can't create the main folder {r}: {e}. Check Settings > Main folder.")
    if name in BATCHES or (r / name).exists():
        raise ValueError(f"A batch called {name} already exists in {r}. Choose another name (e.g. {name}_b).")
    items, dupes, invalid = parse_links(upload_path)
    if not items:
        raise ValueError("No YouTube links found in this sheet. Use the sample sheet format (links in column B).")
    others = {}
    with LOCK:
        for ob in BATCHES.values():
            for it in ob["items"]:
                if it["status"] not in ("failed", "skipped", "duplicate"):
                    others.setdefault(it["vid"], f"{ob['name']} ({it['code']})")
    for it in items:
        if it["vid"] in others:
            it.update(status="duplicate", note=f"already in {others[it['vid']]}")
    b = {"name": name, "code": "", "dir": str(r / name), "source": original_name, "created": time.time(),
         "started": None, "run_s": 0, "items": items, "dupes": dupes, "invalid": invalid, "pause": None,
         "sent": None, "ever_started": False}
    with LOCK:
        b["code"] = batch_code(name)
        BATCHES[name] = b
    p = P(b)
    for k in ("dl", "audio", "tx", "cam", "work"):
        p[k].mkdir(parents=True, exist_ok=True)
    shutil.copy(upload_path, p["dir"] / f"{name}_links{Path(original_name).suffix.lower()}")
    save(b, force=True)
    rebuild_outputs(b)
    write_registry(force=True)
    return b


def delete_batch(name):
    b = BATCHES.get(name)
    if not b:
        raise ValueError("No such batch")
    if b.get("ever_started") or b.get("_importing") or \
            any(it["status"] not in ("waiting", "duplicate", "downloaded") for it in b["items"]):
        raise ValueError("This batch has already started. Its folder is kept; delete it in File Explorer if you really want to.")
    with LOCK:
        BATCHES.pop(name, None)
    shutil.rmtree(b["dir"], ignore_errors=True)
    write_registry(force=True)


# ======================================================================= summaries, ETAs, batch state
def counts(b):
    c = {}
    for it in b["items"]:
        c[it["status"]] = c.get(it["status"], 0) + 1
    return c


def state(b):
    if b.get("sent"):
        return "sent"
    r = RUNNER
    if r and r.b is b and r.alive():
        if b.get("pause"): return "paused"
        return "stopping" if r.stop else "running"
    if b.get("pause"):
        return "paused"
    c = counts(b)
    if not b.get("ever_started"):
        return "ready"
    if c.get("waiting") or c.get("downloaded") or c.get("downloading") or c.get("processing"):
        return "stopped"
    if c.get("failed"):
        return "attention"
    if c.get("review"):
        return "review"
    return "done"


def _mean(xs):
    xs = [x for x in xs if x]
    return sum(xs) / len(xs) if xs else None


def summary(b):
    s = settings()
    with LOCK:
        its = list(b["items"])
        c = counts(b)
        n = len(its)
        active = [i for i in its if i["status"] not in ("duplicate", "skipped")]
        dl_done = [i for i in active if i["status"] in ("downloaded", "processing", "review", "approved")
                   or (i["status"] == "failed" and i["stage"] == "process")]
        proc_done = [i for i in active if i["status"] in ("review", "approved")]
        dl_left = [i for i in active if i["status"] in ("waiting", "downloading")]
        proc_left = [i for i in active if i["status"] in ("waiting", "downloading", "downloaded", "processing")]
        bytes_done = sum(i["size"] for i in dl_done) + sum(i["done_b"] for i in its if i["status"] == "downloading")
        speed = sum(i["speed"] or 0 for i in its if i["status"] == "downloading")
        dur_known = [i["duration"] for i in active if i["duration"]]
        avg_dur = _mean(dur_known) or 40 * 60
        avg_size = _mean([i["size"] for i in dl_done]) or 0
        # ETA downloads: measured seconds per recording (incl. pauses) / parallel
        per_dl = _mean([i["dl_s"] for i in dl_done if i.get("dl_s")])
        eta_dl = (per_dl * len(dl_left) / s["dl_parallel"]) if per_dl and dl_left else (0 if not dl_left else None)
        # ETA processing: measured processing seconds per audio second
        rate = _mean([i["proc_s"] / i["duration"] for i in proc_done if i.get("proc_s") and i.get("duration")])
        left_audio = sum((i["duration"] or avg_dur) for i in proc_left)
        eta_proc = (rate * left_audio / s["workers"]) if rate and proc_left else (0 if not proc_left else None)
        eta = None
        if eta_dl is not None and eta_proc is not None:
            last = (rate or 0) * avg_dur
            eta = max(eta_dl + last, eta_proc)
        patients = [p for i in proc_done for p in i["patients"]]
        keep = [p for p in patients if not p["camera"]]
        return {
            "name": b["name"], "code": b["code"], "state": state(b), "total": n, "counts": c,
            "active": len(active), "downloaded": len(dl_done), "processed": len(proc_done),
            "approved": c.get("approved", 0), "review": c.get("review", 0), "failed": c.get("failed", 0),
            "dl_pct": round(len(dl_done) * 100 / len(active), 1) if active else 100,
            "proc_pct": round(len(proc_done) * 100 / len(active), 1) if active else 100,
            "bytes_done": bytes_done, "est_total": (avg_size * len(active)) if avg_size else None, "speed": speed,
            "eta_dl": eta_dl, "eta_proc": eta_proc, "eta": eta,
            "audio_hours": round(sum(dur_known) / 3600, 2),
            "patients": len(keep), "camera": len(patients) - len(keep),
            "patient_hours": round(sum(p["seconds"] for p in keep) / 3600, 2),
            "beeps": sum(p["beeps"] for p in patients),
            "run_s": b.get("run_s", 0) + ((time.time() - RUNNER.t0) if RUNNER and RUNNER.b is b and RUNNER.alive() else 0),
            "pause": b.get("pause"), "sent": b.get("sent"), "source": b.get("source"), "created": b.get("created"),
            "dir": b["dir"], "dupes": len(b.get("dupes", [])), "invalid": len(b.get("invalid", [])),
            "free_gb": free_gb(b["dir"]), "kind": b.get("kind", "excel"),
            "importing": b.get("_importing"),
            "no_dl": bool(RUNNER and RUNNER.b is b and RUNNER.alive() and RUNNER.no_dl),
        }


# ======================================================================= Excel outputs
HEAD = ["No", "Patient No", "Patient Name", "Doctor Name", "Duration", "Topic", "Audio Format"]
_locked_warned = set()


def write_xlsx(path, sheets):
    """sheets: [(title, header, rows)]. Saved to a temp file then swapped in (never half-written)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook(); wb.remove(wb.active)
    for title, head, rows in sheets:
        ws = wb.create_sheet(title[:31]); ws.append(head)
        for r in rows:
            ws.append(r)
        for c in ws[1]:
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="E8EEF9")
            c.alignment = Alignment(vertical="center")
        ws.freeze_panes = "A2"
        for i, h in enumerate(head, 1):
            w = max([len(str(h))] + [len(str(r[i - 1])) if i - 1 < len(r) and r[i - 1] is not None else 0 for r in rows]) + 2
            ws.column_dimensions[ws.cell(1, i).column_letter].width = min(max(w, 6), 70)
    path = Path(path); path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name("~" + path.stem + f".{threading.get_ident()}.tmp.xlsx")
    wb.save(tmp)
    try:
        core.replace(tmp, path, tries=4)
        _locked_warned.discard(str(path))
        return True
    except PermissionError:
        tmp.unlink(missing_ok=True)
        if str(path) not in _locked_warned:
            _locked_warned.add(str(path))
            alert("warn", f"Close {path.name} in Excel",
                  "It is open, so the app can't update it. It will update by itself once it's closed.")
        return False


def patient_rows(b, camera):
    fmt = core.audio_format_label(env())
    rows = []
    for it in sorted(b["items"], key=lambda x: x["n"]):
        if it["status"] not in ("review", "approved"):
            continue
        for p in it["patients"]:
            if p["camera"] == camera:
                r = [len(rows) + 1, p["pid"], p["patient_name"], p["doctor_name"], core.hms(p["seconds"]),
                     p["topic"], fmt]
                rows.append(r + ([p["camera_words"]] if camera else []))
    return rows


def rebuild_outputs(b):
    """Metadata, camera sheet, errors sheet and internal index. Safe to call any time."""
    with OUT_LOCK:
        p = P(b)
        with LOCK:
            items = [dict(i) for i in b["items"]]
            keep = patient_rows(b, False); cam = patient_rows(b, True)
            invalid = list(b.get("invalid", [])); dupes = list(b.get("dupes", []))
        done = [i for i in items if i["status"] in ("review", "approved")]
        info = [["Batch", b["name"]], ["Recordings processed", f"{len(done)} of {len(items)}"],
                ["Patients", len(keep)],
                ["Total patient audio", core.hms(sum(pp["seconds"] for i in done for pp in i["patients"] if not pp["camera"]))],
                ["Camera-excluded patients (not in this sheet)", len(cam)],
                ["Audio format", core.audio_format_label(env())],
                ["Names, places, dates in audio", "beeped" if core.cfg_bool(env(), "PII_REDACTION", True) else "NOT redacted"],
                ["Updated", datetime.now().strftime("%Y-%m-%d %H:%M")]]
        write_xlsx(p["meta"], [("Patients", HEAD, keep), ("Batch info", ["Item", "Value"], info)])
        if cam or p["camxl"].exists():
            write_xlsx(p["camxl"], [("Camera excluded", HEAD + ["Camera words"], cam)])
        probs = []
        for i in items:
            if i["status"] in ("failed", "skipped") and i.get("err"):
                e = i["err"]
                probs.append([len(probs) + 1, i["code"], i["url"] or i.get("orig", ""), i["title"], "Download" if i["stage"] == "download" else "Processing",
                              e["title"], e["fix"], e.get("detail", ""), e.get("when", ""),
                              "Skipped" if i["status"] == "skipped" else "Open"])
        not_in = [[x["row"], x["text"], x["why"]] for x in invalid + dupes] + \
                 [[i["row"], i["url"], i["note"]] for i in items if i["status"] == "duplicate"]
        if probs or not_in or p["errors"].exists():
            write_xlsx(p["errors"], [
                ("Problems", ["No", "Recording", "YouTube link / file", "Title", "Stage", "Problem", "What to do",
                              "Details", "When", "Status"], probs),
                ("Not in this batch", ["Sheet row", "Link / text", "Why"], not_in)])
        idx = [[i["code"], i["url"] or i.get("orig", ""), i["title"], core.hms(i["duration"]) if i["duration"] else "",
                LABEL.get(i["status"], i["status"]), len(i["patients"]),
                sum(1 for pp in i["patients"] if pp["camera"]), Path(i["file"]).name if i["file"] else "", i["note"]]
               for i in items]
        write_xlsx(p["index"], [("Recordings", ["Recording", "YouTube link / file", "Title", "Length", "Status",
                                                "Patients", "Camera", "Audio file", "Note"], idx)])


_reg = {"t": 0}


def write_registry(force=False):
    if not force and time.time() - _reg["t"] < 15:
        return
    _reg["t"] = time.time()
    r = root()
    if not r.exists():
        return
    with LOCK:
        rows = [[it["vid"], it["url"], b["name"], it["code"], LABEL.get(it["status"], it["status"]), len(it["patients"])]
                for b in BATCHES.values() for it in b["items"]]
    try:
        tmp = r / "registry.tmp"
        with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f); w.writerow(["video_id", "youtube_link", "batch", "recording", "status", "patients"])
            w.writerows(rows)
        core.replace(tmp, r / "registry.csv", tries=3)
    except OSError:
        pass


# ======================================================================= checks before start / resume
def preflight(b, no_dl=False):
    """Returns an AppError for the first blocking problem, or None. Also warns about space."""
    s, cfg = settings(), env()
    d = Path(b["dir"])
    if not d.exists():
        return AppError("DRIVE", f"{d} not found")
    try:
        t = d / "_work" / ".write_test"; t.write_text("ok"); t.unlink()
    except OSError as e:
        return core.os_error(e) or AppError("NO_WRITE", str(e))
    fg = free_gb(d)
    if fg is not None and fg < s["min_free_gb"]:
        return AppError("DISK_LOW", f"only {fg:.1f} GB free on {d.anchor or d} (minimum {s['min_free_gb']} GB)")
    tl = tools()
    if not (tl["ffmpeg"] and tl["ffprobe"]):
        return AppError("FFMPEG", "ffmpeg / ffprobe not found")
    need_dl = not no_dl and any(i["status"] in ("waiting", "downloading") for i in b["items"])
    if need_dl and tl["ytdlp"] == "missing":
        return AppError("YTDLP_OLD", "yt-dlp is not installed")
    if need_dl and not tl["deno"]:
        return AppError("DENO", "deno not found")
    if not cfg.get("DEEPGRAM_API_KEY"):
        return AppError("DG_KEY", "DEEPGRAM_API_KEY is empty in .env")
    if not cfg.get("ANTHROPIC_API_KEY"):
        return AppError("CL_KEY", "ANTHROPIC_API_KEY is empty in .env")
    if not core.online():
        return AppError("OFFLINE", "no connection to the internet")
    left = sum(1 for i in b["items"] if i["status"] in ("waiting", "downloading", "downloaded"))
    need = left * 0.25                     # ~40 min each: m4a ~40 MB + WAV ~150 MB + working space
    if fg is not None and need > fg - s["min_free_gb"]:
        alert("warn", "Space may run out", f"This batch may need about {need:.0f} GB; {fg:.0f} GB is free. "
              "The app pauses by itself if the disk gets too full.", batch=b["name"])
    return None


# ======================================================================= runner
class Stopped(Exception): pass
class Paused(Exception): pass


def keep_awake(on):
    """Stop the PC sleeping while a batch runs."""
    try:
        if os.name == "nt":
            import ctypes
            ctypes.windll.kernel32.SetThreadExecutionState(0x80000000 | 0x00000001 if on else 0x80000000)
        elif sys.platform == "darwin":
            if on and not _caff.get("p"):
                _caff["p"] = subprocess.Popen(["caffeinate", "-i", "-w", str(os.getpid())])
            elif not on and _caff.get("p"):
                _caff.pop("p").terminate()
    except Exception:
        pass


_caff = {}

DL_ERRORS = [  # (text in yt-dlp's message, code)
    ("not a bot", "YT_BLOCK"), ("confirm you're not a bot", "YT_BLOCK"), ("confirm you’re not a bot", "YT_BLOCK"),
    ("HTTP Error 429", "YT_BLOCK"), ("Too Many Requests", "YT_BLOCK"), ("rate-limited", "YT_BLOCK"),
    ("No supported JavaScript runtime", "DENO"), ("nsig extraction failed", "YTDLP_OLD"),
    ("Signature extraction failed", "YTDLP_OLD"), ("Precondition check failed", "YTDLP_OLD"),
    ("ffmpeg not found", "FFMPEG"), ("ffprobe and ffmpeg not found", "FFMPEG"),
    ("Private video", "PRIVATE"), ("members-only", "MEMBERS"), ("Join this channel", "MEMBERS"),
    ("confirm your age", "AGE"), ("age-restricted", "AGE"), ("inappropriate for some users", "AGE"),
    ("not made this video available in your country", "REGION"), ("not available in your country", "REGION"),
    ("blocked it in your country", "REGION"),
    ("live event will begin", "LIVE"), ("Premieres in", "LIVE"), ("This live event", "LIVE"), ("is live", "LIVE"),
    ("Video unavailable", "UNAVAILABLE"), ("video is unavailable", "UNAVAILABLE"), ("has been removed", "UNAVAILABLE"),
    ("account associated with this video has been terminated", "UNAVAILABLE"), ("no longer available", "UNAVAILABLE"),
    ("Incomplete YouTube ID", "UNAVAILABLE"), ("does not exist", "UNAVAILABLE"),
    ("No space left", "DISK_LOW"), ("There is not enough space", "DISK_LOW"),
    ("Permission denied", "NO_WRITE"), ("being used by another process", "NO_WRITE"),
]
NET_WORDS = ("getaddrinfo failed", "Name or service not known", "nodename nor servname", "Temporary failure in name resolution",
             "Network is unreachable", "No route to host", "Connection reset", "Connection refused", "timed out",
             "Failed to establish a new connection", "Unable to download webpage", "RemoteDisconnected")


def classify(e, stage):
    err = core.os_error(e)
    if err:
        return err
    msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
    if stage == "download":
        for key, code in DL_ERRORS:
            if key.lower() in msg.lower():
                return AppError(code, msg)
        if any(w.lower() in msg.lower() for w in NET_WORDS):
            return AppError("DL_FAIL" if core.online() else "OFFLINE", msg)
        return AppError("DL_FAIL", msg)
    if any(w.lower() in msg.lower() for w in NET_WORDS) and not core.online():
        return AppError("OFFLINE", msg)
    return AppError("PROC_FAIL", msg)


class Runner:
    def __init__(self, b, only=None, no_dl=False):
        self.b, self.only, self.no_dl = b, (set(only) if only else None), no_dl
        self.stop, self.done, self.t0 = False, False, time.time()
        self.threads, self.fails_in_row = [], 0
        self._ex = None

    def alive(self):
        return any(t.is_alive() for t in self.threads)

    def scope(self, it):
        return self.only is None or it["n"] in self.only

    def add(self, ns):
        if self.only is not None:
            self.only |= set(ns)

    # ---------------------------------------------------------------- control
    def start(self):
        b = self.b; s = settings()
        b["ever_started"] = True
        b["started"] = b.get("started") or time.time()
        for i in range(s["dl_parallel"]):
            self.threads.append(threading.Thread(target=self.dl_loop, daemon=True, name=f"dl{i}"))
        for i in range(s["workers"]):
            self.threads.append(threading.Thread(target=self.proc_loop, daemon=True, name=f"proc{i}"))
        mon = threading.Thread(target=self.monitor, daemon=True, name="monitor")
        self.threads.append(mon)
        for t in self.threads:
            t.start()

    def pause(self, err, it=None):
        b = self.b
        with LOCK:
            if b.get("pause"):
                return
            b["pause"] = {"code": err.code, "title": err.title, "fix": err.fix, "detail": err.detail,
                          "when": datetime.now().strftime("%Y-%m-%d %H:%M")}
        actions = ["resume", "stop"] if err.code != "OFFLINE" else ["stop"]
        if err.code in ("YT_BLOCK", "YTDLP_OLD", "DENO"):
            actions.insert(1, "process_only")
        alert("stop", f"{b['name']} paused: {err.title}", err.detail, err.fix, batch=b["name"],
              item=it["code"] if it else None, actions=actions)
        save(b, force=True)

    # ---------------------------------------------------------------- workers
    def take(self, frm, to):
        with LOCK:
            for it in self.b["items"]:
                if it["status"] == frm and self.scope(it):
                    it.update(status=to, step="", updated=time.time())
                    return it
        return None

    def dl_loop(self):
        s = settings()
        while not (self.done or self.stop):
            if self.b.get("pause") or self.no_dl:
                time.sleep(1); continue
            fg = free_gb(self.b["dir"])
            if fg is not None and fg < s["min_free_gb"]:
                self.pause(AppError("DISK_LOW", f"only {fg:.1f} GB free")); continue
            it = self.take("waiting", "downloading")
            if not it:
                time.sleep(1); continue
            t0, fresh = time.time(), False
            try:
                fresh = self.download(it)
                with LOCK:
                    it["dl_s"] = round(time.time() - t0 + (s["dl_pause"] if fresh else 0), 1)
                self.fails_in_row = 0
            except Exception as e:
                self.handle(it, e, "download")
            save(self.b)
            if fresh:                                         # be gentle with YouTube between downloads
                end = time.time() + float(s["dl_pause"]) * random.uniform(0.6, 1.4)
                while time.time() < end and not self.stop:
                    time.sleep(0.3)

    def proc_loop(self):
        while not self.done:
            if self.stop:
                return
            if self.b.get("pause"):
                time.sleep(1); continue
            it = self.take("downloaded", "processing")
            if not it:
                time.sleep(1); continue
            try:
                self.process(it)
            except Exception as e:
                self.handle(it, e, "process")
            save(self.b, force=True)
            try:
                rebuild_outputs(self.b)
            except Exception:
                pass
            write_registry()

    def monitor(self):
        b, s = self.b, settings()
        keep_awake(True)
        last_out = 0
        try:
            while True:
                time.sleep(2)
                fg = free_gb(b["dir"])
                if fg is not None and fg < s["min_free_gb"] and not b.get("pause"):
                    self.pause(AppError("DISK_LOW", f"only {fg:.1f} GB free on {Path(b['dir']).anchor or b['dir']}"))
                p = b.get("pause")
                if p and p["code"] == "OFFLINE" and core.online():
                    with LOCK: b["pause"] = None
                    alert("ok", "Internet is back - continuing", batch=b["name"])
                if not Path(b["dir"]).exists() and not b.get("pause"):
                    self.pause(AppError("DRIVE", f"{b['dir']} disappeared"))
                with LOCK:
                    busy = [i for i in b["items"] if self.scope(i) and i["status"] in ("downloading", "processing")]
                    todo = [i for i in b["items"] if self.scope(i) and
                            i["status"] in (("downloaded",) if self.no_dl else ("waiting", "downloaded"))]
                    importing = b.get("_importing")
                if self.stop and not busy:
                    break
                if not busy and not todo and not importing and not b.get("pause"):
                    break
                save(b)
                if _locked_warned and time.time() - last_out > 30:
                    last_out = time.time()
                    try: rebuild_outputs(b)
                    except Exception: pass
        finally:
            self.done = True
            keep_awake(False)
            with LOCK:
                b["run_s"] = b.get("run_s", 0) + (time.time() - self.t0)
                if self.stop:
                    b["pause"] = None
                    for i in b["items"]:
                        if i["status"] == "downloading": i.update(status="waiting", speed=0, eta=None)
            for t in self.threads:
                if t is not threading.current_thread():
                    t.join(timeout=30)
            save(b, force=True)
            try: rebuild_outputs(b)
            except Exception: pass
            write_registry(force=True)
            global RUNNER
            if RUNNER is self:
                RUNNER = None
            sm = summary(b)
            if self.stop:
                alert("info", f"{b['name']} stopped", "Press Start to continue where it left off.", batch=b["name"])
            elif self.no_dl and sm["counts"].get("waiting"):
                alert("ok", f"{b['name']}: downloaded files are processed",
                      f"{sm['counts']['waiting']} still to download. Press Continue when YouTube allows, or add them by hand.",
                      batch=b["name"])
            elif sm["state"] == "attention":
                alert("warn", f"{b['name']}: finished with {sm['failed']} problem(s)",
                      "See the Problems list or the errors Excel.", batch=b["name"], actions=["open_errors"])
            elif sm["state"] in ("review", "done"):
                alert("ok", f"{b['name']} finished", f"{sm['patients']} patients. Review and approve them.", batch=b["name"])

    # ---------------------------------------------------------------- one recording: download
    def find_file(self, it):
        d = P(self.b)["dl"]
        if not d.exists():
            return None
        for f in d.iterdir():
            if f.is_file() and f"[{it['vid']}]" in f.name and not f.name.endswith((".part", ".ytdl", ".temp", ".tmp")) \
                    and ".part-Frag" not in f.name and f.stat().st_size > 0:
                return f
        return None

    def download(self, it):
        """True if something was actually downloaded (False when the file was already there)."""
        b = self.b
        have = self.find_file(it)
        if have:
            try:
                secs, _ = core.probe(have)
                with LOCK:
                    it.update(status="downloaded", file=str(have), size=have.stat().st_size, duration=secs,
                              pct=100, err=None, stage="", note=it["note"] or "file was already in the downloads folder")
                return False
            except AppError:
                have.unlink(missing_ok=True)
        import yt_dlp

        def hook(d):
            if self.stop: raise Stopped()
            if b.get("pause"): raise Paused()
            if d["status"] == "downloading":
                total = d.get("total_bytes") or d.get("total_bytes_estimate") or 0
                done = d.get("downloaded_bytes") or 0
                with LOCK:
                    it.update(done_b=done, total_b=total, speed=d.get("speed") or 0, eta=d.get("eta"),
                              pct=round(done * 100 / total, 1) if total else it["pct"], step="downloading")

        opts = {"format": "bestaudio[ext=m4a]/bestaudio/best",
                "outtmpl": str(P(b)["dl"] / f"{it['code']} [%(id)s].%(ext)s"), "windowsfilenames": True,
                "noplaylist": True, "quiet": True, "no_warnings": True, "noprogress": True, "continuedl": True,
                "retries": 10, "fragment_retries": 10, "socket_timeout": 30, "overwrites": False,
                "progress_hooks": [hook], **_cookie_opt()}
        with LOCK:
            it.update(err=None, stage="", speed=0, eta=None, pct=0, step="starting")
        with yt_dlp.YoutubeDL(opts) as y:
            info = y.extract_info(it["url"], download=True)
            req = (info.get("requested_downloads") or [{}])[0]
            path = Path(req.get("filepath") or y.prepare_filename(info))
        if not path.exists():
            path = self.find_file(it) or path
        try:
            secs, _ = core.probe(path)
        except AppError:
            path.unlink(missing_ok=True)
            raise
        with LOCK:
            it.update(status="downloaded", file=str(path), size=path.stat().st_size, pct=100, speed=0, eta=None,
                      title=info.get("title") or it["title"], duration=secs, step="")
            it["done_b"] = it["total_b"] = it["size"]
        return True

    # ---------------------------------------------------------------- one recording: process
    def process(self, it):
        process_item(self.b, it)

    # ---------------------------------------------------------------- errors
    def handle(self, it, e, stage):
        b = self.b
        back = "waiting" if stage == "download" else "downloaded"
        if self.stop and (isinstance(e, Stopped) or stage == "download"):
            with LOCK: it.update(status=back, speed=0, eta=None, step="")
            return
        if isinstance(e, (Paused, Stopped)) or (stage == "download" and b.get("pause")):
            with LOCK: it.update(status=back, speed=0, eta=None, step="")
            return
        err = classify(e, stage)
        if err.kind == "global":
            with LOCK: it.update(status=back, speed=0, eta=None, step="")
            self.pause(err, it)
            return
        if stage == "download" and err.code == "DL_FAIL":
            self.fails_in_row += 1
            if self.fails_in_row >= 3:                      # 3 different videos failing in a row = YouTube problem
                with LOCK: it.update(status=back, speed=0, eta=None, step="")
                self.fails_in_row = 0
                self.pause(AppError("YT_BLOCK", f"3 downloads in a row failed. Last: {err.detail}"), it)
                return
        if err.code in ("DL_FAIL", "BAD_FILE") and it["attempts"] < 2 and it.get("url"):   # automatic retry
            with LOCK:
                it["attempts"] += 1
                if err.code == "BAD_FILE" and it["file"]:
                    Path(it["file"]).unlink(missing_ok=True); it["file"] = ""
                it.update(status="waiting" if (stage == "download" or err.code == "BAD_FILE") else back,
                          step="", note=f"automatic retry {it['attempts']}")
            time.sleep(5)
            return
        fail_item(b, it, err, stage)


def fail_item(b, it, err, stage):
    with LOCK:
        it.update(status="failed", stage=stage, speed=0, eta=None, step="",
                  err={"code": err.code, "title": err.title, "fix": err.fix, "detail": err.detail,
                       "when": datetime.now().strftime("%Y-%m-%d %H:%M")})
    actions = ["retry", "skip"] + (["addfile", "link"] if stage == "download" else ["transcript"] if err.code == "NO_PATIENTS" else [])
    alert("warn", f"{b['name']} {it['code']}: {err.title}", err.detail[:200], err.fix, batch=b["name"],
          item=it["code"], actions=actions)


def process_item(b, it):
    """Deepgram -> Claude -> cut/beep/camera -> files. Results are cached in _work/<V001>/ so a retry
    or re-cut never pays twice for the same step."""
    cfg = env(); p = P(b)
    w = p["work"] / it["code"]; w.mkdir(parents=True, exist_ok=True)
    src = Path(it["file"])
    if not src.exists():
        raise AppError("BAD_FILE", f"downloaded file is missing: {src.name}")
    t0 = time.time()
    total, _ = core.probe(src)
    with LOCK:
        it["duration"] = total
    txf, piif, segf = w / "transcript.json", w / "pii.json", w / "segments.json"
    if txf.exists() and piif.exists():
        lines, pii = json.loads(core.rt(txf)), json.loads(core.rt(piif))
    else:
        with LOCK: it["step"] = "transcribing (Deepgram)"
        lines, pii = core.transcribe(src, w, cfg)
        core.wt(txf, json.dumps(lines)); core.wt(piif, json.dumps(pii, indent=1))
    if not lines:
        raise AppError("NO_SPEECH", "the transcript is empty")
    if segf.exists():
        seg = json.loads(core.rt(segf))
    else:
        with LOCK: it["step"] = "finding patients (AI)"
        seg = core.find_patients(lines, cfg)
        core.wt(segf, json.dumps(seg, indent=1)); core.wt(w / "segments_ai_original.json", json.dumps(seg, indent=1))
    if not core.patients_from_seg(seg):
        raise AppError("NO_PATIENTS", f"the AI found 0 consultations in {core.hms(total)} of audio")
    with LOCK: it["step"] = "cutting, beeping names, camera check"
    rows = core.cut_recording(src, lines, pii, seg, f"{b['code']}-{it['code']}",
                              {"audio": p["audio"], "tx": p["tx"], "cam": p["cam"]}, w / "tmp", cfg, total)
    if not rows:
        raise AppError("NO_PATIENTS", "no patient part was long enough to cut")
    core.wt(w / "transcript_full.txt", "\n".join(f"[{core.hms(t['start'])}] {t['speaker']} {t['text']}" for t in lines))
    with LOCK:
        it.update(status="review", patients=rows, step="", err=None, stage="",
                  proc_s=round(time.time() - t0, 1), updated=time.time(), usage=seg.get("claude_usage"))


# ======================================================================= actions from the page
def busy_runner():
    r = RUNNER
    return r if r and r.alive() else None


def start(name, only=None, no_dl=False):
    """Start / continue a batch. only: limit to these recording numbers (used by Retry / Add file).
    no_dl: only process files already downloaded or added by hand (YouTube left alone)."""
    global RUNNER
    b = BATCHES.get(name)
    if not b:
        raise ValueError("No such batch")
    if b.get("sent"):
        raise ValueError("This batch was already sent to the client and is locked.")
    r = busy_runner()
    if r:
        if r.b is b:
            if only is None: r.only = None
            else: r.add(only)
            if not no_dl and r.no_dl and only is None: r.no_dl = False
            return
        raise ValueError(f"{r.b['name']} is running. Stop it first - one batch at a time keeps YouTube and the APIs happy.")
    err = preflight(b, no_dl)
    if err:
        with LOCK:
            b["pause"] = {"code": err.code, "title": err.title, "fix": err.fix, "detail": err.detail,
                          "when": datetime.now().strftime("%Y-%m-%d %H:%M")}
        save(b, force=True)
        alert("stop", f"{b['name']} can't start: {err.title}", err.detail, err.fix, batch=name,
              actions=["resume"])
        return
    with LOCK:
        b["pause"] = None
        for it in b["items"]:
            if it["status"] == "downloading": it["status"] = "waiting"
            if it["status"] == "processing": it["status"] = "downloaded"
    RUNNER = Runner(b, only, no_dl or b.get("kind") == "folder")
    RUNNER.start()
    save(b, force=True)


def resume(name):
    b = BATCHES.get(name)
    if not b:
        raise ValueError("No such batch")
    r = busy_runner()
    if r and r.b is b:
        err = preflight(b, b.get("kind") == "folder")
        if err:
            alert("stop", f"Still can't continue: {err.title}", err.detail, err.fix, batch=name, actions=["resume", "stop"])
            return
        with LOCK: b["pause"] = None
        r.no_dl = b.get("kind") == "folder"
        alert("ok", f"{name} continues", batch=name)
        save(b, force=True)
        return
    with LOCK: b["pause"] = None
    start(name)


def process_only(name):
    """YouTube is blocking: keep processing what is already downloaded / added by hand."""
    b = BATCHES.get(name)
    if not b:
        raise ValueError("No such batch")
    r = busy_runner()
    if r and r.b is b:
        r.no_dl = True
        with LOCK:
            b["pause"] = None
            for it in b["items"]:
                if it["status"] == "downloading": it.update(status="waiting", speed=0, eta=None)
        alert("info", f"{name}: processing downloaded files only",
              "YouTube downloads are paused. Press Continue later to download the rest.", batch=name)
        save(b, force=True)
        return
    with LOCK: b["pause"] = None
    start(name, no_dl=True)


def stop(name):
    b = BATCHES.get(name)
    r = busy_runner()
    if r and r.b is b:
        r.stop = True
        with LOCK: b["pause"] = None
    elif b:
        with LOCK: b["pause"] = None
        save(b, force=True)


def get_item(name, code):
    b = BATCHES.get(name)
    if not b:
        raise ValueError("No such batch")
    for it in b["items"]:
        if it["code"] == code:
            return b, it
    raise ValueError("No such recording")


def _kick(b, it):
    """After Retry / Add file: continue just this recording if nothing is running."""
    r = busy_runner()
    if r and r.b is b:
        r.add([it["n"]])
    elif not r and b.get("ever_started"):
        start(b["name"], only=[it["n"]])


def retry(name, code, ai=False):
    b, it = get_item(name, code)
    if b.get("sent"):
        raise ValueError("Batch already sent - locked.")
    w = P(b)["work"] / it["code"]
    with LOCK:
        if it["status"] in ("downloading", "processing"):
            raise ValueError("It's working on this one right now.")
        e = (it.get("err") or {}).get("code")
        if not it.get("url") and (not it["file"] or not Path(it["file"]).exists() or e == "BAD_FILE"):
            raise ValueError("This file can't be read. Replace it with Add file (a good copy of the audio).")
        if it["stage"] == "download" or not it["file"] or not Path(it["file"]).exists() or e == "BAD_FILE":
            if it["file"] and e == "BAD_FILE":
                Path(it["file"]).unlink(missing_ok=True)
            it.update(status="waiting", file="", size=0, pct=0)
        else:
            if ai or e in ("NO_PATIENTS", "AI_REPLY"):
                (w / "segments.json").unlink(missing_ok=True)
            if e == "NO_SPEECH":
                (w / "transcript.json").unlink(missing_ok=True); (w / "pii.json").unlink(missing_ok=True)
            it["status"] = "downloaded"
        it.update(err=None, stage="", attempts=0, step="", note="retried")
    save(b, force=True); rebuild_outputs(b)
    _kick(b, it)


def skip(name, code, why=""):
    b, it = get_item(name, code)
    with LOCK:
        if it["status"] in ("downloading", "processing"):
            raise ValueError("It's working on this one right now - wait a moment.")
        if it["status"] in ("review", "approved"):
            _remove_outputs(b, it)
        it.update(status="skipped", step="", note=why or "skipped by you", patients=[])
        if not it.get("err"):
            it["err"] = {"code": "SKIP", "title": "Skipped by you", "fix": "", "detail": why,
                         "when": datetime.now().strftime("%Y-%m-%d %H:%M")}
    save(b, force=True); rebuild_outputs(b)


def unskip(name, code):
    b, it = get_item(name, code)
    with LOCK:
        if it["status"] != "skipped":
            return
        it.update(status="downloaded" if it["file"] and Path(it["file"]).exists() else ("waiting" if it.get("url") else "failed"),
                  err=None, stage="", note="restored")
    save(b, force=True); rebuild_outputs(b)


def _remove_outputs(b, it):
    p = P(b); pre = f"{b['code']}-{it['code']}-P"
    for d in (p["audio"], p["tx"], p["cam"]):
        for f in d.glob(pre + "*"):
            f.unlink(missing_ok=True)


def approve(name, codes=None):
    b = BATCHES.get(name)
    if not b:
        raise ValueError("No such batch")
    n = 0
    with LOCK:
        for it in b["items"]:
            if it["status"] == "review" and (codes is None or it["code"] in codes):
                it["status"] = "approved"; n += 1
    save(b, force=True); rebuild_outputs(b)
    return n


def unapprove(name, code):
    b, it = get_item(name, code)
    if b.get("sent"):
        raise ValueError("Batch already sent - locked.")
    with LOCK:
        if it["status"] == "approved": it["status"] = "review"
    save(b, force=True)


def add_file(name, code, tmp_path, filename):
    b, it = get_item(name, code)
    if b.get("sent"):
        raise ValueError("Batch already sent - locked.")
    if it["status"] in ("downloading", "processing"):
        raise ValueError("It's working on this one right now.")
    ext = Path(filename).suffix.lower() or ".m4a"
    if ext not in (".m4a", ".mp3", ".mp4", ".webm", ".opus", ".ogg", ".wav", ".flac", ".aac", ".mkv", ".m4v", ".mov"):
        raise ValueError("Please add an audio or video file (m4a, mp3, mp4, webm, wav ...)")
    try:
        secs, _ = core.probe(tmp_path)
    except AppError as e:
        raise ValueError(f"This file has no usable audio: {e.detail}")
    d = P(b)["dl"]; d.mkdir(parents=True, exist_ok=True)
    if it["vid"]:
        for f in d.glob(f"*[[]{it['vid']}[]]*"):
            f.unlink(missing_ok=True)
        dest = d / f"{it['code']} [{it['vid']}]{ext}"
    else:
        if it["file"] and Path(it["file"]).parent == d:
            Path(it["file"]).unlink(missing_ok=True)
        dest = d / f"{it['code']} {_safe_stem(filename)}{ext}"
    shutil.move(str(tmp_path), dest)
    w = P(b)["work"] / it["code"]
    for f in ("transcript.json", "pii.json", "segments.json"):
        (w / f).unlink(missing_ok=True)
    with LOCK:
        it.update(status="downloaded", file=str(dest), size=dest.stat().st_size, duration=secs, pct=100,
                  err=None, stage="", attempts=0, note="file added by hand",
                  title=it["title"] or Path(filename).stem)
    save(b, force=True); rebuild_outputs(b)
    _kick(b, it)


# ======================================================================= batches from a folder of audio files
AUDIO_EXT = (".m4a", ".mp3", ".wav", ".aac", ".ogg", ".opus", ".webm", ".flac", ".wma",
             ".mp4", ".mkv", ".mov", ".m4v", ".avi")
ID_IN_NAME = re.compile(r"(?<![A-Za-z0-9_-])([A-Za-z0-9_-]{11})(?![A-Za-z0-9_-])")
CODE_IN_NAME = re.compile(r"^\s*V(\d{1,4})(?!\d)", re.I)


def _safe_stem(filename, n=60):
    st = Path(str(filename).replace("\\", "/")).stem
    return (re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", st).strip(" ._") or "audio")[:n]


def fingerprint(path):
    """Same audio file twice? size + first and last 1 MB (fast, also for big files)."""
    import hashlib
    p = Path(path); size = p.stat().st_size; h = hashlib.sha1(str(size).encode())
    with open(p, "rb") as f:
        h.update(f.read(1 << 20))
        if size > 2 << 20:
            f.seek(-(1 << 20), 2); h.update(f.read())
    return h.hexdigest()[:20]


def _known(exclude=None):
    """Fingerprints + YouTube IDs already in other batches (not failed/skipped)."""
    fps, vids = {}, {}
    with LOCK:
        for ob in BATCHES.values():
            if ob is exclude:
                continue
            for it in ob["items"]:
                if it["status"] in ("failed", "skipped", "duplicate"):
                    continue
                if it.get("fp"): fps.setdefault(it["fp"], f"{ob['name']} ({it['code']})")
                if it.get("vid"): vids.setdefault(it["vid"], f"{ob['name']} ({it['code']})")
    return fps, vids


def create_folder_batch(name):
    """Empty batch that is filled with audio files you downloaded yourselves (no YouTube)."""
    name = clean_name(name)
    if not name:
        raise ValueError("Please give the batch a name, e.g. Batch_5")
    r = root()
    try:
        r.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise ValueError(f"Can't create the main folder {r}: {e}. Check Settings > Main folder.")
    if name in BATCHES or (r / name).exists():
        raise ValueError(f"A batch called {name} already exists in {r}. Choose another name (e.g. {name}_b).")
    b = {"name": name, "code": "", "kind": "folder", "dir": str(r / name), "source": "audio files", "created": time.time(),
         "started": None, "run_s": 0, "items": [], "dupes": [], "invalid": [], "pause": None, "sent": None,
         "ever_started": False}
    with LOCK:
        b["code"] = batch_code(name)
        BATCHES[name] = b
    p = P(b)
    for k in ("dl", "audio", "tx", "cam", "work"):
        p[k].mkdir(parents=True, exist_ok=True)
    save(b, force=True)
    return b


def import_file(b, src, orig_name, move=False, known=None):
    """Add one audio file to a folder batch. Returns (result, message): added / duplicate / bad."""
    src = Path(src); orig = str(orig_name).replace("\\", "/")
    if b.get("sent"):
        raise ValueError("Batch already sent - locked.")
    if Path(orig).suffix.lower() not in AUDIO_EXT:
        return "bad", "not an audio/video file"
    try:
        secs, _ = core.probe(src)
    except AppError as e:
        with LOCK: b["invalid"].append({"row": "", "text": orig, "why": f"no usable audio ({e.detail[:80]})"})
        return "bad", "no usable audio"
    fp = fingerprint(src)
    fps, vids = known if known is not None else _known(b)
    m = re.search(r"\[([A-Za-z0-9_-]{11})\]", orig)        # yt-dlp style names keep the YouTube ID
    vid = m.group(1) if m else ""
    with LOCK:
        mine = {it.get("fp") for it in b["items"]}
        if fp in mine:
            b["dupes"].append({"row": "", "text": orig, "why": "same audio file added twice"})
            return "duplicate", "same file already in this batch"
        n = len(b["items"]) + 1
        it = new_item(n, "", vid, Path(orig).stem)
        it.update(url=f"https://www.youtube.com/watch?v={vid}" if vid else "", orig=orig, fp=fp, source="file",
                  status="reserved")
        b["items"].append(it)
    other = fps.get(fp) or (vids.get(vid) if vid else None)
    if other:
        with LOCK: it.update(status="duplicate", note=f"already in {other}")
        return "duplicate", f"already in {other}"
    dest = P(b)["dl"] / f"{it['code']} {_safe_stem(orig)}{Path(orig).suffix.lower()}"
    try:
        if move: shutil.move(str(src), dest)
        else: shutil.copy2(src, dest)
    except Exception as e:
        with LOCK: b["items"].remove(it)
        err = core.os_error(e)
        raise ValueError(err.title + ": " + err.fix if err else f"Couldn't copy the file: {e}")
    with LOCK:
        it.update(status="downloaded", file=str(dest), size=dest.stat().st_size, duration=secs, pct=100,
                  note="added from folder")
    fps[fp] = f"{b['name']} ({it['code']})"
    return "added", it["code"]


def finish_import(name, autostart=False):
    b = BATCHES.get(name)
    if not b:
        raise ValueError("No such batch")
    with LOCK:
        b.pop("_importing", None)
        b["items"] = [i for i in b["items"] if i["status"] != "reserved"]
    save(b, force=True); rebuild_outputs(b); write_registry(force=True)
    c = counts(b)
    if autostart and c.get("downloaded"):
        start(name, no_dl=True)
    return {"added": c.get("downloaded", 0), "duplicates": c.get("duplicate", 0) + len(b["dupes"]),
            "bad": len(b["invalid"])}


def import_path(name, folder, autostart=True):
    """Copy every audio file from a folder on this PC (subfolders too) into a folder batch, in the background."""
    b = BATCHES.get(name)
    folder = Path(str(folder).strip().strip('"'))
    if not folder.is_dir():
        raise ValueError(f"Folder not found: {folder}")
    files = sorted([f for f in folder.rglob("*") if f.is_file() and f.suffix.lower() in AUDIO_EXT
                    and not f.name.startswith(("~", "."))], key=lambda f: str(f.relative_to(folder)).lower())
    if not files:
        raise ValueError("No audio files (m4a, mp3, wav, mp4 ...) in that folder.")
    need = sum(f.stat().st_size for f in files) / 1e9
    fg = free_gb(root())
    if fg is not None and need + settings()["min_free_gb"] > fg:
        raise ValueError(f"Not enough space: the files need {need:.1f} GB, {fg:.1f} GB is free.")
    b["_importing"] = {"done": 0, "total": len(files), "from": str(folder)}

    def work():
        known = _known(b)
        try:
            for k, f in enumerate(files, 1):
                try:
                    import_file(b, f, str(f.relative_to(folder)), known=known)
                except Exception as e:
                    with LOCK: b["invalid"].append({"row": "", "text": str(f.relative_to(folder)), "why": str(e)[:150]})
                b["_importing"]["done"] = k
                if k % 10 == 0: save(b)
        finally:
            res = finish_import(name, autostart=False)
            alert("ok", f"{name}: {res['added']} files added", f"{res['duplicates']} duplicates and {res['bad']} unreadable files left out.",
                  batch=name)
            if autostart and res["added"]:
                try: start(name, no_dl=True)
                except Exception as e: alert("warn", f"{name} didn't start", str(e), batch=name)
    threading.Thread(target=work, daemon=True).start()
    return {"files": len(files), "gb": round(need, 2)}


def match_file(name, tmp_path, filename):
    """Excel batch: attach a hand-downloaded file to its recording. The file name must start with the
    recording number (V005 ...) or contain the YouTube video ID."""
    b = BATCHES.get(name)
    if not b:
        raise ValueError("No such batch")
    base = Path(filename).name
    with LOCK:
        cand = [it for it in b["items"] if it["status"] in ("waiting", "failed", "skipped", "downloaded")]
        hit = None
        m = CODE_IN_NAME.match(base)
        if m:
            hit = next((it for it in cand if it["n"] == int(m.group(1))), None)
        if not hit:
            ids = set(ID_IN_NAME.findall(base))
            hit = next((it for it in cand if it["vid"] and it["vid"] in ids), None)
    if not hit:
        return {"file": base, "matched": None,
                "why": "no recording number (V005 ...) or YouTube ID in the name, or that recording is already done"}
    add_file(name, hit["code"], Path(tmp_path), base)
    return {"file": base, "matched": hit["code"]}


def recut(name, code, patients):
    """Reviewer edits -> new segments -> cut again (no Deepgram / Claude cost)."""
    b, it = get_item(name, code)
    if b.get("sent"):
        raise ValueError("Batch already sent - locked.")
    if it["status"] not in ("review", "approved"):
        raise ValueError("Only processed recordings can be re-cut.")
    w = P(b)["work"] / it["code"]
    seg = json.loads(core.rt(w / "segments.json"))
    cons = []
    for k, p in enumerate(patients, 1):
        ranges = []
        for r in p.get("ranges", []):
            s, e = float(r[0]), float(r[1])
            if e <= s:
                raise ValueError(f"Patient {k}: end must be after start ({s} - {e})")
            ranges.append((s, e))
        if not ranges:
            raise ValueError(f"Patient {k} has no time range")
        for s, e in ranges:
            cons.append({"patient": k, "start": s, "end": e, "patient_name": p.get("patient_name") or "Unknown",
                         "doctor_name": p.get("doctor_name") or "Unknown", "topic": p.get("topic") or "",
                         "camera": p.get("camera", "auto"), "drop": bool(p.get("drop")),
                         "mentions_filming": bool(p.get("mentions_filming")), "filming_quote": p.get("filming_quote", ""),
                         "confidence": p.get("confidence")})
    seg["consultations"] = cons; seg["edited"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    core.wt(w / "segments.json", json.dumps(seg, indent=1))
    lines = json.loads(core.rt(w / "transcript.json")); pii = json.loads(core.rt(w / "pii.json"))
    total, _ = core.probe(it["file"])
    p_ = P(b)
    rows = core.cut_recording(it["file"], lines, pii, seg, f"{b['code']}-{it['code']}",
                              {"audio": p_["audio"], "tx": p_["tx"], "cam": p_["cam"]}, w / "tmp", env(), total)
    with LOCK:
        it.update(patients=rows, status="review", note="edited by reviewer")
    save(b, force=True); rebuild_outputs(b)
    return rows


def item_detail(name, code):
    """Patients with their editable fields (from segments.json) for the review screen."""
    b, it = get_item(name, code)
    w = P(b)["work"] / it["code"]
    seg = {}
    try:
        seg = json.loads(core.rt(w / "segments.json"))
    except Exception:
        pass
    pats = []
    for k, (pno, pat) in enumerate(core.patients_from_seg(seg, keep_dropped=True).items(), 1):
        info = pat["info"]
        row = next((r for r in it["patients"] if r["patient"] == pno), None)
        pats.append({"k": k, "pid": row["pid"] if row else "", "ranges": pat["ranges"],
                     "patient_name": info.get("patient_name") or "Unknown", "doctor_name": info.get("doctor_name") or "Unknown",
                     "topic": info.get("topic") or "", "camera": info.get("camera", "auto"),
                     "mentions_filming": info.get("mentions_filming", False), "filming_quote": info.get("filming_quote", ""),
                     "confidence": info.get("confidence"), "drop": bool(info.get("drop")),
                     "result": row})
    dropped = [c for c in seg.get("consultations", []) if c.get("drop")]
    return {"item": it, "patients": pats, "dropped": dropped, "excluded": seg.get("excluded", []),
            "has_transcript": (w / "transcript_full.txt").exists()}


# ======================================================================= deliveries (merge batches for the client)
DELIV = {"jobs": {}}


def deliveries_dir():
    return root() / "Deliveries"


def deliveries():
    f = deliveries_dir() / "deliveries.json"
    try:
        return json.loads(f.read_text(encoding="utf-8"))
    except Exception:
        return []


def _save_deliveries(lst):
    d = deliveries_dir(); d.mkdir(parents=True, exist_ok=True)
    tmp = d / "deliveries.tmp"; tmp.write_text(json.dumps(lst, indent=1), encoding="utf-8")
    core.replace(tmp, d / "deliveries.json")


def build_delivery(name, batch_names):
    name = clean_name(name)
    if not name:
        raise ValueError("Give the delivery a name, e.g. Delivery_2026-12-20")
    if not batch_names:
        raise ValueError("Tick at least one batch")
    dest = deliveries_dir() / name
    if dest.exists() or any(d["name"] == name for d in deliveries()):
        raise ValueError(f"{name} already exists - choose another name")
    if DELIV["jobs"].get("running"):
        raise ValueError("Another delivery is being built - wait for it to finish")
    bs = []
    for bn in batch_names:
        b = BATCHES.get(bn)
        if not b:
            raise ValueError(f"{bn} not found")
        st = state(b)
        if b.get("sent"):
            raise ValueError(f"{bn} was already sent in {b['sent']}")
        if st != "done":
            raise ValueError(f"{bn} is not finished (status: {st}). Every recording must be Approved or Skipped first.")
        bs.append(b)
    job = {"name": name, "running": True, "pct": 0, "msg": "starting", "error": None}
    DELIV["jobs"] = job
    threading.Thread(target=_build, args=(job, name, bs, dest), daemon=True).start()


def _build(job, name, bs, dest):
    try:
        files, rows = [], []
        fmt = core.audio_format_label(env())
        for b in bs:
            p = P(b)
            for it in sorted(b["items"], key=lambda x: x["n"]):
                if it["status"] != "approved":
                    continue
                for pt in it["patients"]:
                    if pt["camera"]:
                        continue
                    wav, txt = p["audio"] / f"{pt['pid']}.wav", p["tx"] / f"{pt['pid']}.txt"
                    if not wav.exists() or not txt.exists():
                        raise RuntimeError(f"missing file for {pt['pid']} in {b['name']}")
                    files += [(wav, "audio"), (txt, "transcripts")]
                    rows.append([len(rows) + 1, pt["pid"], pt["patient_name"], pt["doctor_name"],
                                 core.hms(pt["seconds"]), pt["topic"], fmt])
        ids = [r[1] for r in rows]
        if len(ids) != len(set(ids)):
            raise RuntimeError("the same Patient No appears twice - check the batches")
        need = sum(f.stat().st_size for f, _ in files) / 1e9
        fg = free_gb(deliveries_dir())
        if fg is not None and need + 1 > fg:
            raise RuntimeError(f"not enough space: needs {need:.1f} GB, {fg:.1f} GB free")
        for sub in ("audio", "transcripts", "metadata"):
            (dest / sub).mkdir(parents=True, exist_ok=True)
        for k, (f, sub) in enumerate(files, 1):
            out = dest / sub / f.name
            if out.exists():
                raise RuntimeError(f"name clash: {f.name}")
            shutil.copy2(f, out)
            if out.stat().st_size != f.stat().st_size:
                raise RuntimeError(f"copy check failed for {f.name}")
            job.update(pct=round(k * 100 / max(1, len(files)), 1), msg=f"copying {k}/{len(files)}")
        write_xlsx(dest / "metadata" / f"{name}_metadata.xlsx", [("Patients", HEAD, rows)])
        na = len(list((dest / "audio").glob("*.wav"))); nt = len(list((dest / "transcripts").glob("*.txt")))
        checks = {"audio files": na, "transcripts": nt, "excel rows": len(rows),
                  "all match": na == nt == len(rows), "unique ids": True}
        secs = sum(pt["seconds"] for b in bs for it in b["items"] if it["status"] == "approved"
                   for pt in it["patients"] if not pt["camera"])
        lst = deliveries()
        lst.append({"name": name, "created": time.time(), "batches": [b["name"] for b in bs], "patients": len(rows),
                    "hours": round(secs / 3600, 2), "size_gb": round(need, 2), "status": "built", "sent_on": None,
                    "checks": checks, "path": str(dest)})
        _save_deliveries(lst)
        logrows = [[r[1], r[2], r[4], next(b["name"] for b in bs if r[1].startswith(b["code"] + "-"))] for r in rows]
        write_xlsx(deliveries_dir() / "_logs" / f"{name}_log.xlsx",
                   [("Delivered", ["Patient No", "Patient Name", "Duration", "Batch"], logrows)])
        job.update(running=False, pct=100, msg="done", checks=checks)
        alert("ok", f"{name} built", f"{len(rows)} patients, {secs/3600:.1f} h. Checks: {'all OK' if checks['all match'] else 'MISMATCH'}")
    except Exception as e:
        job.update(running=False, error=str(e), msg="failed")
        alert("stop", f"Delivery {name} failed", str(e), "Fix the problem, delete the half-built folder in Deliveries, and build again.")


def mark_sent(name):
    lst = deliveries()
    d = next((x for x in lst if x["name"] == name), None)
    if not d:
        raise ValueError("No such delivery")
    d["status"] = "sent"; d["sent_on"] = time.time()
    _save_deliveries(lst)
    for bn in d["batches"]:
        b = BATCHES.get(bn)
        if b:
            b["sent"] = name; save(b, force=True)
    write_registry(force=True)
