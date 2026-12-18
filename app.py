"""
CohortMP3 Studio - web server. Start it with the launcher, then open http://localhost:8780

Upload an Excel of YouTube links = one batch. The app downloads the AUDIO only (.m4a) and processes
each recording as soon as it is downloaded: transcript -> patients -> cut + PII beep + camera filter
-> 32 kHz mono 16-bit WAVs, transcripts and one metadata Excel per batch.
"""
import io, os, re, socket, subprocess, sys, tempfile, time, uuid, webbrowser
from pathlib import Path

APP = Path(__file__).parent
# make pip-installed Deno (venv) + ffmpeg findable even when PATH wasn't refreshed after installing
_extra = [Path(sys.executable).parent, Path.home() / ".deno" / "bin"]
if os.name == "nt":
    _extra += [Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "WinGet" / "Links"]
else:
    _extra += [Path("/opt/homebrew/bin"), Path("/usr/local/bin")]
os.environ["PATH"] = os.pathsep.join([str(p) for p in _extra if p.exists()] + [os.environ.get("PATH", "")])

from fastapi import Body, FastAPI, File, Form, HTTPException, UploadFile  # noqa: E402
from fastapi.responses import FileResponse, HTMLResponse, PlainTextResponse, StreamingResponse  # noqa: E402

import core, engine  # noqa: E402

tempfile.tempdir = str(engine.DATA)      # uploads are buffered next to the app, not on a full C: drive

PORT = int(os.environ.get("PORT", 8780))
app = FastAPI(title="CohortMP3 Studio")
engine.load_batches()


def _err(e):
    if isinstance(e, HTTPException):
        raise e
    raise HTTPException(400, str(e))


def _batch(name):
    b = engine.BATCHES.get(name)
    if not b:
        raise HTTPException(404, "Batch not found")
    return b


# ---------------------------------------------------------------- pages
@app.get("/", response_class=HTMLResponse)
def index():
    return (APP / "static" / "index.html").read_text(encoding="utf-8")


@app.get("/api/overview")
def overview():
    s, cfg = engine.settings(), engine.env()
    r = engine.root()
    with engine.LOCK:
        alerts = [a for a in engine.ALERTS if a["open"]][-40:]
    run = engine.busy_runner()
    return {"settings": s, "tools": engine.tools(), "root": str(r), "root_exists": r.exists(),
            "free_gb": engine.free_gb(r), "env_file": (APP / ".env").exists(),
            "keys": {"deepgram": bool(cfg.get("DEEPGRAM_API_KEY")), "claude": bool(cfg.get("ANTHROPIC_API_KEY"))},
            "audio_format": core.audio_format_label(cfg),
            "pii": core.cfg_bool(cfg, "PII_REDACTION", True),
            "running": run.b["name"] if run else None,
            "batches": [engine.summary(b) for b in sorted(engine.BATCHES.values(), key=lambda x: x["created"], reverse=True)],
            "alerts": alerts, "now": time.time()}


@app.get("/api/batches/{name}")
def batch(name: str):
    b = _batch(name)
    with engine.LOCK:
        items = [{k: v for k, v in it.items() if k not in ("usage",)} for it in b["items"]]
        extra = {"dupes": b.get("dupes", []), "invalid": b.get("invalid", [])}
    return {"summary": engine.summary(b), "items": items, **extra}


# ---------------------------------------------------------------- upload / batch actions
@app.get("/api/suggest_name")
def suggest(filename: str):
    return {"name": engine.suggest_name(filename)}


@app.post("/api/upload")
async def upload(file: UploadFile = File(...), name: str = Form("")):
    fn = Path(file.filename or "links.xlsx").name
    if Path(fn).suffix.lower() not in (".xlsx", ".csv"):
        raise HTTPException(400, "Please upload an .xlsx or .csv file")
    tmp = engine.DATA / f"upload_{uuid.uuid4().hex[:8]}{Path(fn).suffix.lower()}"
    tmp.write_bytes(await file.read())
    try:
        b = engine.create_batch(name or engine.suggest_name(fn), tmp, fn)
    except Exception as e:
        _err(e)
    finally:
        tmp.unlink(missing_ok=True)
    c = engine.counts(b)
    return {"name": b["name"], "links": len(b["items"]), "dupes": len(b["dupes"]), "invalid": len(b["invalid"]),
            "in_other_batches": c.get("duplicate", 0), "to_download": c.get("waiting", 0)}


def _act(fn, *a, **k):
    try:
        return fn(*a, **k) or {"ok": True}
    except Exception as e:
        _err(e)


# ---------------------------------------------------------------- batches from hand-downloaded audio
@app.post("/api/folder_batch")
def folder_batch(body: dict = Body(...)):
    try:
        b = engine.create_folder_batch(body.get("name", ""))
    except Exception as e:
        _err(e)
    if body.get("path"):
        try:
            return {"name": b["name"], **engine.import_path(b["name"], body["path"], bool(body.get("autostart", True)))}
        except Exception as e:
            with engine.LOCK: engine.BATCHES.pop(b["name"], None)
            import shutil; shutil.rmtree(b["dir"], ignore_errors=True)
            _err(e)
    with engine.LOCK: b["_importing"] = {"done": 0, "total": int(body.get("count") or 0), "from": "browser"}
    return {"name": b["name"]}


@app.post("/api/batches/{name}/files")
async def add_files(name: str, file: UploadFile = File(...), path: str = Form("")):
    b = _batch(name)
    fd, tmp = tempfile.mkstemp(suffix=Path(file.filename or "a.m4a").suffix, dir=engine.DATA)
    with os.fdopen(fd, "wb") as f:
        while chunk := await file.read(1 << 20):
            f.write(chunk)
    try:
        res, msg = engine.import_file(b, tmp, path or file.filename, move=True)
    except Exception as e:
        Path(tmp).unlink(missing_ok=True); _err(e)
    Path(tmp).unlink(missing_ok=True)
    imp = b.get("_importing")
    if imp: imp["done"] = imp.get("done", 0) + 1
    return {"result": res, "msg": msg}


@app.post("/api/batches/{name}/files_start")
def files_start(name: str, body: dict = Body(default={})):
    b = _batch(name)
    with engine.LOCK: b["_importing"] = {"done": 0, "total": int(body.get("count") or 0), "from": "browser"}
    return {"ok": True}


@app.post("/api/batches/{name}/files_done")
def files_done(name: str, body: dict = Body(default={})):
    try:
        return engine.finish_import(name, autostart=bool(body.get("autostart")))
    except Exception as e:
        _err(e)


@app.post("/api/batches/{name}/import_path")
def import_more(name: str, body: dict = Body(...)):
    return _act(engine.import_path, name, body.get("path", ""), bool(body.get("autostart", True)))


@app.post("/api/batches/{name}/match")
async def match(name: str, file: UploadFile = File(...)):
    fd, tmp = tempfile.mkstemp(suffix=Path(file.filename or "a.m4a").suffix, dir=engine.DATA)
    with os.fdopen(fd, "wb") as f:
        while chunk := await file.read(1 << 20):
            f.write(chunk)
    try:
        r = engine.match_file(name, tmp, file.filename or "audio.m4a")
    except Exception as e:
        Path(tmp).unlink(missing_ok=True); _err(e)
    Path(tmp).unlink(missing_ok=True)
    return r


@app.post("/api/batches/{name}/process_only")
def b_process_only(name: str): return _act(engine.process_only, name)


@app.post("/api/batches/{name}/start")
def b_start(name: str): return _act(engine.start, name)


@app.post("/api/batches/{name}/resume")
def b_resume(name: str): return _act(engine.resume, name)


@app.post("/api/batches/{name}/stop")
def b_stop(name: str): return _act(engine.stop, name)


@app.post("/api/batches/{name}/delete")
def b_delete(name: str): return _act(engine.delete_batch, name)


@app.post("/api/batches/{name}/approve")
def b_approve(name: str, body: dict = Body(default={})):
    try:
        return {"approved": engine.approve(name, body.get("codes"))}
    except Exception as e:
        _err(e)


# ---------------------------------------------------------------- one recording
@app.get("/api/batches/{name}/items/{code}")
def i_detail(name: str, code: str): return _act(engine.item_detail, name, code)


@app.post("/api/batches/{name}/items/{code}/retry")
def i_retry(name: str, code: str, ai: int = 0): return _act(engine.retry, name, code, bool(ai))


@app.post("/api/batches/{name}/items/{code}/skip")
def i_skip(name: str, code: str, body: dict = Body(default={})): return _act(engine.skip, name, code, body.get("why", ""))


@app.post("/api/batches/{name}/items/{code}/unskip")
def i_unskip(name: str, code: str): return _act(engine.unskip, name, code)


@app.post("/api/batches/{name}/items/{code}/approve")
def i_approve(name: str, code: str):
    try:
        return {"approved": engine.approve(name, [code])}
    except Exception as e:
        _err(e)


@app.post("/api/batches/{name}/items/{code}/unapprove")
def i_unapprove(name: str, code: str): return _act(engine.unapprove, name, code)


@app.post("/api/batches/{name}/items/{code}/recut")
def i_recut(name: str, code: str, body: dict = Body(...)):
    try:
        return {"patients": engine.recut(name, code, body.get("patients", []))}
    except Exception as e:
        _err(e)


@app.post("/api/batches/{name}/items/{code}/file")
async def i_file(name: str, code: str, file: UploadFile = File(...)):
    fd, tmp = tempfile.mkstemp(suffix=Path(file.filename or "a.m4a").suffix, dir=engine.DATA)
    with os.fdopen(fd, "wb") as f:
        while chunk := await file.read(1 << 20):
            f.write(chunk)
    try:
        engine.add_file(name, code, Path(tmp), file.filename or "audio.m4a")
    except Exception as e:
        Path(tmp).unlink(missing_ok=True); _err(e)
    return {"ok": True}


PID = re.compile(r"^[A-Za-z0-9]+-V\d{3}-P\d{3}$")


@app.get("/api/batches/{name}/audio/{pid}")
def audio(name: str, pid: str):
    b = _batch(name)
    if not PID.match(pid):
        raise HTTPException(400)
    p = engine.P(b)
    for d in (p["audio"], p["cam"]):
        f = d / f"{pid}.wav"
        if f.exists():
            return FileResponse(f, media_type="audio/wav")
    raise HTTPException(404, "audio not found")


@app.get("/api/batches/{name}/ptx/{pid}", response_class=PlainTextResponse)
def patient_tx(name: str, pid: str):
    b = _batch(name)
    if not PID.match(pid):
        raise HTTPException(400)
    p = engine.P(b)
    for d in (p["tx"], p["cam"]):
        f = d / f"{pid}.txt"
        if f.exists():
            return f.read_text(encoding="utf-8")
    raise HTTPException(404)


@app.get("/api/batches/{name}/items/{code}/transcript", response_class=PlainTextResponse)
def full_tx(name: str, code: str):
    b, it = engine.get_item(name, code)
    f = engine.P(b)["work"] / it["code"] / "transcript_full.txt"
    if not f.exists():
        raise HTTPException(404, "No transcript yet")
    return f.read_text(encoding="utf-8")


@app.get("/api/batches/{name}/source/{code}")
def source_audio(name: str, code: str):
    b, it = engine.get_item(name, code)
    if not it["file"] or not Path(it["file"]).exists():
        raise HTTPException(404)
    return FileResponse(it["file"])


# ---------------------------------------------------------------- files + folders
KINDS = {"meta": "meta", "errors": "errors", "camera": "camxl", "index": "index"}


@app.get("/api/batches/{name}/xlsx/{kind}")
def xlsx(name: str, kind: str):
    b = _batch(name)
    if kind not in KINDS:
        raise HTTPException(404)
    engine.rebuild_outputs(b)
    f = engine.P(b)[KINDS[kind]]
    if not f.exists():
        raise HTTPException(404, "Not created yet")
    return FileResponse(f, filename=f.name)


def _open(path):
    path = Path(path); path.mkdir(parents=True, exist_ok=True)
    if os.name == "nt":
        os.startfile(str(path))  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


@app.post("/api/batches/{name}/open/{kind}")
def open_folder(name: str, kind: str):
    b = _batch(name)
    if kind not in ("dir", "dl", "audio", "tx", "cam"):
        raise HTTPException(404)
    _open(engine.P(b)[kind]); return {"ok": True}


@app.post("/api/open_root")
def open_root():
    _open(engine.root()); return {"ok": True}


# ---------------------------------------------------------------- settings
@app.get("/api/settings")
def get_settings(): return engine.settings()


@app.post("/api/settings")
def set_settings(body: dict = Body(...)):
    if engine.busy_runner():
        raise HTTPException(400, "Stop the running batch before changing settings.")
    old = engine.settings()["root"]
    s = engine.save_settings(body)
    if s["root"] != old:
        engine.load_batches()
    return s


@app.post("/api/check_keys")
def check_keys(): return core.check_keys(engine.env())


@app.post("/api/alerts/{aid}/dismiss")
def dismiss(aid: int): engine.dismiss(aid); return {"ok": True}


@app.post("/api/alerts/dismiss_all")
def dismiss_all():
    with engine.LOCK:
        for a in engine.ALERTS:
            if a["level"] != "stop": a["open"] = False
    return {"ok": True}


@app.get("/api/sample")
def sample():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook(); ws = wb.active; ws.title = "Links"
    ws.append(["No", "YouTube link", "Notes (optional)"])
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="E8EEF9")
    for i, (u, n) in enumerate([("https://www.youtube.com/watch?v=PASTE_VIDEO_ID", "normal link: replace with your link"),
                                ("https://youtu.be/PASTE_VIDEO_ID", "short link works too"),
                                ("https://www.youtube.com/playlist?list=PASTE_PLAYLIST_ID", "a playlist adds all its videos")], 1):
        ws.append([i, u, n])
    ws.column_dimensions["A"].width = 6; ws.column_dimensions["B"].width = 60; ws.column_dimensions["C"].width = 40
    h = wb.create_sheet("How to")
    for line in ["How to fill this sheet", "", "1. One YouTube link per row in column B.",
                 "2. Delete the example rows (they are ignored anyway).",
                 "3. Name the file after the batch, e.g. Batch_5.xlsx - the app suggests that name.",
                 "4. Links already in another batch are skipped automatically.",
                 "5. Upload it in CohortMP3 Studio and press Start."]:
        h.append([line])
    h["A1"].font = Font(bold=True); h.column_dimensions["A"].width = 90
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": 'attachment; filename="Batch_sample.xlsx"'})


# ---------------------------------------------------------------- deliveries
@app.get("/api/deliveries")
def deliveries():
    return {"list": engine.deliveries(), "job": engine.DELIV["jobs"],
            "batches": [{"name": b["name"], "state": engine.state(b), "sent": b.get("sent"),
                         **{k: engine.summary(b)[k] for k in ("patients", "patient_hours", "camera")}}
                        for b in engine.BATCHES.values()]}


@app.post("/api/deliveries")
def make_delivery(body: dict = Body(...)):
    return _act(engine.build_delivery, body.get("name", ""), body.get("batches", []))


@app.post("/api/deliveries/{name}/sent")
def sent(name: str): return _act(engine.mark_sent, name)


@app.post("/api/deliveries/{name}/open")
def open_delivery(name: str):
    d = engine.deliveries_dir() / engine.clean_name(name)
    if not d.exists():
        raise HTTPException(404)
    _open(d); return {"ok": True}


# ---------------------------------------------------------------- start
def _port_busy(port):
    with socket.socket() as s:
        return s.connect_ex(("127.0.0.1", port)) == 0


if __name__ == "__main__":
    import uvicorn
    url = f"http://localhost:{PORT}"
    if _port_busy(PORT):
        print(f"\n  CohortMP3 Studio is already running - opening {url}\n")
        webbrowser.open(url); sys.exit(0)
    if sys.version_info < (3, 11):
        print("\n  WARNING: Python", sys.version.split()[0], "is too old for current yt-dlp. Use the launcher (installs 3.12).")
    if not (APP / ".env").exists():
        print("\n  WARNING: no .env file - copy .env.example to .env and add your Deepgram + Claude keys.")
    print(f"\n  CohortMP3 Studio is running:  {url}\n  Keep this window open while batches run. Close it to stop.\n")
    if "--no-browser" not in sys.argv:
        import threading
        threading.Timer(1.5, lambda: webbrowser.open(url)).start()
    uvicorn.run(app, host="127.0.0.1", port=PORT, log_level="warning")
