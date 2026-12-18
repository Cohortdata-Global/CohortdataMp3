"""
CohortMP3 Studio - audio + AI processing for ONE recording (no web, no threads here).

  downloaded audio (.m4a, untouched)
    -> FLAC 16 kHz mono copy for the AI           (ffmpeg)
    -> transcript + speakers + PII entities        (Deepgram nova-3-medical)
    -> patients: start/end, names, topic, camera   (Claude)
    -> per patient: cut, beep PII, 32 kHz mono 16-bit WAV + redacted transcript

Every problem is raised as AppError(code) so the engine can decide:
pause the whole batch (global problem) or flag just this recording.
"""
import errno, json, os, re, shutil, socket, subprocess, time, wave
from pathlib import Path

import requests

# ------------------------------------------------------------------ errors
# code: (kind, title, what to do)      kind "global" pauses the batch, "item" flags one recording
ERRORS = {
    # --- whole app pauses
    "DISK_LOW":   ("global", "Disk almost full", "Free some space on this drive (move finished batches or old downloads), then press Resume."),
    "DRIVE":      ("global", "Batch folder not reachable", "Reconnect the drive (e.g. E:) or check the folder in Settings, then press Resume."),
    "NO_WRITE":   ("global", "Can't write to the folder", "Close files open in Excel or a media player, let OneDrive/antivirus finish, then press Resume."),
    "OFFLINE":    ("global", "No internet connection", "Check Wi-Fi / network. The app resumes by itself when the internet is back."),
    "YT_BLOCK":   ("global", "YouTube is limiting this network", "Wait 30-60 minutes (sometimes a few hours), then press Resume. Meanwhile press 'Process downloaded files only', and download the rest by hand (name each file with its number, e.g. V005.mp3) and use Add downloaded files."),
    "YTDLP_OLD":  ("global", "Downloader needs an update", "Close the app window and start it again with the launcher (it updates yt-dlp), then press Resume."),
    "DENO":       ("global", "Deno is missing (needed for YouTube)", "Close the app window and start it again with the launcher."),
    "FFMPEG":     ("global", "ffmpeg is missing", "Close the app and start it again with the launcher (it installs ffmpeg)."),
    "DG_KEY":     ("global", "Deepgram key missing or wrong", "Put a valid DEEPGRAM_API_KEY in the .env file, restart the app, then press Resume."),
    "DG_CREDIT":  ("global", "Deepgram credit finished", "Add credit at console.deepgram.com, then press Resume."),
    "CL_KEY":     ("global", "Claude key missing or wrong", "Put a valid ANTHROPIC_API_KEY in the .env file, restart the app, then press Resume."),
    "CL_CREDIT":  ("global", "Claude credit finished", "Add credit at console.anthropic.com (Billing), then press Resume."),
    "API_DOWN":   ("global", "Deepgram / Claude not responding", "Their service is busy or down. Wait 10-15 minutes, then press Resume."),
    # --- one recording flagged, the rest continue
    "PRIVATE":    ("item", "Private video", "Can't be downloaded. Skip it (or download it manually and use Add file)."),
    "UNAVAILABLE": ("item", "Video removed / unavailable", "Skip it, or find another copy and use Add file."),
    "REGION":     ("item", "Not available in this country", "Skip it, or download it manually and use Add file."),
    "AGE":        ("item", "Age-restricted video", "Settings > Cookies > the browser where you're signed in to YouTube, then Retry. Or download manually and use Add file."),
    "MEMBERS":    ("item", "Members-only video", "Skip it, or download manually with a member account and use Add file."),
    "LIVE":       ("item", "Live stream / premiere not finished", "Retry later, when the stream has ended."),
    "DL_FAIL":    ("item", "Download failed", "Retry. If it fails again, download it by hand, name it with its number (e.g. V005.mp3) and use Add downloaded files."),
    "BAD_FILE":   ("item", "Audio file damaged or has no sound track", "Retry (downloads again). If it repeats, download manually and use Add file."),
    "NO_SPEECH":  ("item", "No speech found", "Probably music or silence. Listen to it; Skip if there is no conversation."),
    "NO_PATIENTS": ("item", "No doctor-patient conversation found", "Open the transcript. If there really is none, Skip. Otherwise Retry AI."),
    "AI_REPLY":   ("item", "AI answer unreadable or cut off", "Retry AI. If it happens again, Skip and tell Sameer."),
    "PROC_FAIL":  ("item", "Processing failed", "Retry. If it repeats, Skip and send the error text to Sameer."),
}


class AppError(Exception):
    def __init__(self, code, detail=""):
        self.code = code if code in ERRORS else "PROC_FAIL"
        self.kind, self.title, self.fix = ERRORS[self.code]
        self.detail = str(detail)[:400]
        super().__init__(f"{self.title}: {self.detail}" if self.detail else self.title)


def online(timeout=4):
    for host in ("www.google.com", "api.deepgram.com", "1.1.1.1"):
        try:
            socket.create_connection((host, 443), timeout=timeout).close()
            return True
        except OSError:
            continue
    return False


def os_error(e):
    """Translate disk / permission problems; None if it's something else."""
    if isinstance(e, AppError):
        return e
    if isinstance(e, FileNotFoundError) and getattr(e, "filename", "") in ("ffmpeg", "ffprobe"):
        return AppError("FFMPEG", str(e))
    if isinstance(e, OSError):
        if e.errno == errno.ENOSPC or getattr(e, "winerror", None) in (39, 112):
            return AppError("DISK_LOW", str(e))
        if isinstance(e, PermissionError) or getattr(e, "winerror", None) in (5, 32, 33):
            return AppError("NO_WRITE", str(e))
    s = str(e).lower()
    if "no space left" in s or "not enough space" in s:
        return AppError("DISK_LOW", str(e))
    return None


# ------------------------------------------------------------------ small utils
NO_WINDOW = 0x08000000 if os.name == "nt" else 0          # don't flash console windows on Windows


def run(cmd):
    try:
        p = subprocess.run([str(c) for c in cmd], capture_output=True, text=True, encoding="utf-8",
                           errors="replace", creationflags=NO_WINDOW)
    except FileNotFoundError as e:
        raise AppError("FFMPEG", f"{cmd[0]} not found") from e
    if p.returncode != 0:
        err = p.stderr[-1500:]
        if "No space left" in err or "not enough space" in err.lower():
            raise AppError("DISK_LOW", err[-300:])
        if "Permission denied" in err:
            raise AppError("NO_WRITE", err[-300:])
        raise RuntimeError(f"{Path(str(cmd[0])).name} failed: {err}")
    return p.stdout


def rt(p): return Path(p).read_text(encoding="utf-8")


def wt(p, s):
    p = Path(p); tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(s, encoding="utf-8"); replace(tmp, p)


def replace(src, dst, tries=10):
    """os.replace that survives antivirus / OneDrive holding the file for a moment (Windows)."""
    for i in range(tries):
        try:
            os.replace(src, dst); return
        except PermissionError:
            if i == tries - 1: raise
            time.sleep(0.5)


def hms(t):
    t = int(round(t or 0)); return f"{t//3600:02d}:{t%3600//60:02d}:{t%60:02d}"


def probe(path):
    """(seconds, has_audio). Raises AppError BAD_FILE when the file can't be read."""
    try:
        out = run(["ffprobe", "-v", "error", "-show_entries", "format=duration:stream=codec_type",
                   "-of", "json", path])
        j = json.loads(out)
        secs = float(j.get("format", {}).get("duration") or 0)
        has = any(s.get("codec_type") == "audio" for s in j.get("streams", []))
    except AppError:
        raise
    except Exception as e:
        raise AppError("BAD_FILE", str(e)[-200:])
    if not has or secs <= 1:
        raise AppError("BAD_FILE", "no audio track" if not has else "audio shorter than 1 second")
    return secs, has


# ------------------------------------------------------------------ settings from .env
def cfg_bool(cfg, k, default):
    return str(cfg.get(k, default)).strip().lower() not in ("false", "0", "no", "off")


def out_rate(cfg): return int(cfg.get("OUTPUT_SAMPLE_RATE", 32000))


def audio_format_label(cfg): return f"WAV {out_rate(cfg)//1000} kHz mono 16-bit"


# ------------------------------------------------------------------ HTTP with retries
def _post(url, what, **kw):
    """POST with retries for network hiccups / busy servers. Returns the response for the caller to check."""
    waits = [10, 30, 60, 120]
    for attempt in range(len(waits) + 1):
        try:
            r = requests.post(url, **kw)
        except (requests.ConnectionError, requests.Timeout) as e:
            if attempt == len(waits):
                raise AppError("API_DOWN" if online() else "OFFLINE", f"{what}: {e}") from e
            if not online():
                raise AppError("OFFLINE", f"{what}: {e}") from e
            time.sleep(waits[attempt]); _rewind(kw); continue
        if r.status_code in (429, 500, 502, 503, 504, 529) and attempt < len(waits):
            time.sleep(waits[attempt]); _rewind(kw); continue
        return r
    return r


def _rewind(kw):
    f = kw.get("data")
    if hasattr(f, "seek"): f.seek(0)


# ------------------------------------------------------------------ 1. transcript + PII (Deepgram)
DEFAULT_PII = ("name,date,date_interval,age,organization,phone_number,email_address,location,dob,"
               "healthcare_number,ssn,account_number,ip_address,credit_card,credit_card_expiration,cvv,"
               "bank_account,routing_number,passport_number,driver_license,numerical_pii,url,username,password")
TITLES = {"doctor", "dr", "dr.", "mr", "mr.", "mrs", "mrs.", "ms", "ms.", "miss", "nurse", "sister", "professor"}


def transcribe(src, work, cfg):
    """One Deepgram call -> (lines, pii). A FLAC 16 kHz mono copy is sent (lossless, exact timing)."""
    key = cfg.get("DEEPGRAM_API_KEY", "").strip()
    if not key:
        raise AppError("DG_KEY", "DEEPGRAM_API_KEY is empty in .env")
    flac = Path(work) / "for_ai.flac"
    run(["ffmpeg", "-nostdin", "-v", "error", "-y", "-i", src, "-vn", "-ac", "1", "-ar", "16000",
         "-c:a", "flac", flac])
    model = cfg.get("DEEPGRAM_MODEL", "nova-3-medical")
    url = (f"https://api.deepgram.com/v1/listen?model={model}&diarize=true&utterances=true"
           "&smart_format=true&punctuate=true&detect_entities=true")
    try:
        with open(flac, "rb") as f:
            r = _post(url, "Deepgram", data=f, timeout=3600,
                      headers={"Authorization": f"Token {key}", "Content-Type": "audio/flac"})
    finally:
        flac.unlink(missing_ok=True)
    body = r.text[:300]
    if r.status_code in (401, 403):
        raise AppError("DG_KEY", f"Deepgram {r.status_code}: {body}")
    if r.status_code != 200 and (r.status_code == 402 or "insufficient" in body.lower() or "balance" in body.lower()):
        raise AppError("DG_CREDIT", f"Deepgram {r.status_code}: {body}")
    if r.status_code >= 500 or r.status_code == 429:
        raise AppError("API_DOWN", f"Deepgram {r.status_code}: {body}")
    if r.status_code != 200:
        raise AppError("PROC_FAIL", f"Deepgram {r.status_code}: {body}")
    res = r.json()["results"]
    lines = [{"start": round(u["start"], 2), "end": round(u["end"], 2), "speaker": f"S{u.get('speaker', 0)}",
              "text": u["transcript"],
              "words": [[round(w["start"], 3), round(w["end"], 3), w.get("punctuated_word") or w["word"]]
                        for w in u.get("words", [])]}
             for u in res.get("utterances", []) if u.get("transcript", "").strip()]
    alt = res["channels"][0]["alternatives"][0]
    return lines, pii_spans(alt.get("words", []), alt.get("entities", []), cfg)


def pii_spans(words, entities, cfg):
    """[{start,end,label,text}] (seconds) for the entity types the client wants removed."""
    want = [w.strip().upper() for w in cfg.get("PII_ENTITIES", DEFAULT_PII).split(",") if w.strip()]
    out = []
    for e in entities:
        lab = e.get("label", "").upper()
        if not any(lab == w or lab.startswith(w + "_") for w in want):
            continue
        s, en = int(e["start_word"]), min(int(e["end_word"]), len(words))     # end_word is exclusive
        ws = words[s:en]
        while len(ws) > 1 and ws[0]["word"].lower().strip(".") in TITLES:      # keep "Doctor" audible
            ws = ws[1:]
        if not ws:
            continue
        out.append({"start": round(ws[0]["start"], 3), "end": round(ws[-1]["end"], 3),
                    "label": lab.split("_")[0] if lab.startswith(("NAME", "LOCATION")) else lab,
                    "text": " ".join(w.get("punctuated_word") or w["word"] for w in ws)})
    return sorted(out, key=lambda x: x["start"])


# ------------------------------------------------------------------ 2. patients (Claude)
SEG_PROMPT = """You are cleaning a dataset of doctor-patient consultation recordings taken from YouTube.
Below is a timestamped transcript (seconds, with speaker labels). Identify each separate DOCTOR-PATIENT CONSULTATION.

Rules:
- One entry per patient consultation: from the first words of that consultation to its last words.
- EXCLUDE anything that is not a doctor-patient conversation: channel intros/outros, narrator voice-over,
  sponsor/ads, "subscribe" talk, interviews with the doctor alone, music, chatter between staff, reception desk calls.
- If one consultation is interrupted by narration or another patient, split it into several ranges with the SAME patient number.
- Times must come from the transcript timestamps.
- patient_name / doctor_name: only if actually said in the conversation (e.g. "Mr Robert Tyler, please", "I'm Dr. Ahmed"), else "Unknown".
- topic: 2-6 words, the medical reason for the visit, e.g. "Knee joint pain".
- mentions_filming: true ONLY if, during this consultation, anyone talks about the film/TV camera, the film crew
  or being recorded for the programme (e.g. "look at the camera", "are they filming?"). A medical camera
  (endoscopy, "camera test", "camera inside me") is NOT filming. filming_quote: the short quote, else "".

Return ONLY JSON:
{"consultations":[{"patient":1,"start":12.3,"end":410.0,"patient_name":"Robert Tyler","doctor_name":"Dr. Ahmed",
   "topic":"Dizziness when exercising","mentions_filming":false,"filming_quote":"","confidence":0.0-1.0}],
 "excluded":[{"start":0,"end":12.3,"reason":"channel intro"}]}

Transcript:
"""


def transcript_text(lines):
    return "\n".join(f"[{t['start']:.0f}-{t['end']:.0f}] {t.get('speaker', '')} {t['text']}" for t in lines)


def find_patients(lines, cfg):
    key = cfg.get("ANTHROPIC_API_KEY", "").strip()
    if not key:
        raise AppError("CL_KEY", "ANTHROPIC_API_KEY is empty in .env")
    model = cfg.get("CLAUDE_MODEL", "claude-sonnet-5-5")
    last = None
    for attempt in range(2):                                   # one automatic retry for unreadable answers
        r = _post("https://api.anthropic.com/v1/messages", "Claude", timeout=900,
                  headers={"x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json"},
                  json={"model": model, "max_tokens": 16000,
                        "messages": [{"role": "user", "content": SEG_PROMPT + transcript_text(lines)}]})
        body = r.text[:400]
        if r.status_code in (401, 403):
            raise AppError("CL_KEY", f"Claude {r.status_code}: {body}")
        if r.status_code != 200 and ("credit balance" in body.lower() or r.status_code == 402):
            raise AppError("CL_CREDIT", f"Claude {r.status_code}: {body}")
        if r.status_code >= 500 or r.status_code == 429:
            raise AppError("API_DOWN", f"Claude {r.status_code}: {body}")
        if r.status_code == 404 or (r.status_code == 400 and "model" in body.lower()):
            raise AppError("CL_KEY", f"Claude model problem ({model}): {body}")
        if r.status_code != 200:
            raise AppError("PROC_FAIL", f"Claude {r.status_code}: {body}")
        data = r.json()
        if data.get("stop_reason") == "max_tokens":
            raise AppError("AI_REPLY", "answer cut off (too many patients for one answer)")
        txt = "".join(b.get("text", "") for b in data.get("content", []) if b.get("type") == "text")
        try:
            seg = json.loads(txt[txt.find("{"): txt.rfind("}") + 1])
            cons = seg["consultations"]
            for c in cons:
                c["patient"] = int(c["patient"]); c["start"] = float(c["start"]); c["end"] = float(c["end"])
            u = data.get("usage", {})
            seg["claude_usage"] = {"model": model, "input_tokens": u.get("input_tokens", 0),
                                   "output_tokens": u.get("output_tokens", 0)}
            return seg
        except Exception as e:
            last = e
    raise AppError("AI_REPLY", f"could not read the AI answer: {last}")


# ------------------------------------------------------------------ 3. camera filter
DEFAULT_CAMERA_WORDS = ("camera,cameras,cameraman,cameramen,camera crew,film crew,filming,filmed,"
                        "being filmed,on film,on tv,on television,documentary,tv crew")
DEFAULT_MEDICAL_NEAR = ("test,tests,inside,down,scope,endoscopy,colonoscopy,gastroscopy,bowel,stomach,"
                        "throat,pipe,bladder,swallow,internal,probe,tube,biopsy,examination,investigation,procedure")


def camera_hits(lines, cfg):
    words = [w.strip() for w in cfg.get("CAMERA_WORDS", DEFAULT_CAMERA_WORDS).split(",") if w.strip()]
    cam_re = re.compile(r"\b(" + "|".join(re.escape(w).replace(r"\ ", r"\s+") for w in words) + r")\b", re.I)
    near = {w.strip().lower() for w in cfg.get("CAMERA_IGNORE_NEAR", DEFAULT_MEDICAL_NEAR).split(",") if w.strip()}
    hits = set()
    for t in lines:
        for m in cam_re.finditer(t["text"]):
            window = re.findall(r"[a-z']+", t["text"][max(0, m.start() - 45):m.end() + 45].lower())
            if m.group(1).lower().startswith("camera") and near & set(window):
                continue                                         # medical camera (endoscopy etc.)
            hits.add(m.group(1).lower())
    return sorted(hits)


# ------------------------------------------------------------------ 4. beep + transcripts
def apply_beeps(wav_path, spans, cfg):
    """Overwrite each (start, end) with a 1 kHz beep; everything else stays bit-identical."""
    import numpy as np
    if not spans:
        return 0
    pad = float(cfg.get("PII_PAD_MS", 80)) / 1000
    hz, amp = float(cfg.get("BEEP_HZ", 1000)), 10 ** (float(cfg.get("BEEP_DBFS", -14)) / 20)
    with wave.open(str(wav_path), "rb") as w:
        p = w.getparams(); raw = w.readframes(p.nframes)
    a = np.frombuffer(raw, dtype=np.int16).reshape(-1, p.nchannels).copy()
    n, sr, done = len(a), p.framerate, 0
    for s, e in spans:
        i0, i1 = max(0, int((s - pad) * sr)), min(n, int((e + pad) * sr))
        if i1 - i0 < 10:
            continue
        tone = np.sin(2 * np.pi * hz * np.arange(i1 - i0) / sr) * amp * 32767
        f = min(int(0.005 * sr), (i1 - i0) // 2)                      # 5 ms fades, no clicks
        if f:
            ramp = np.linspace(0, 1, f); tone[:f] *= ramp; tone[-f:] *= ramp[::-1]
        a[i0:i1, :] = tone.astype(np.int16)[:, None]
        done += 1
    with wave.open(str(wav_path), "wb") as w:
        w.setparams(p); w.writeframes(a.tobytes())
    return done


def redact_line(t, spans):
    if not spans or not t.get("words"):
        return t["text"]
    out, last = [], None
    for ws, we, word in t["words"]:
        hit = next((sp for sp in spans if ws < sp["end"] + 0.02 and we > sp["start"] - 0.02), None)
        if hit:
            if last is not hit: out.append(f"[{hit['label']}]")
            last = hit
        else:
            out.append(word); last = None
    return " ".join(out)


# ------------------------------------------------------------------ 5. cut one recording into patient files
def patients_from_seg(seg, keep_dropped=False):
    """{patient_no: {"ranges": [[s,e],...], "info": first range dict}} (dropped patients removed)."""
    out = {}
    for c in seg.get("consultations", []):
        if c.get("drop") and not keep_dropped:
            continue
        p = out.setdefault(int(c["patient"]), {"ranges": [], "info": c})
        p["ranges"].append([float(c["start"]), float(c["end"])])
    for p in out.values():
        p["ranges"].sort()
    return dict(sorted(out.items()))


def cut_recording(src, lines, pii, seg, prefix, dirs, tmp, cfg, total_s):
    """Writes <prefix>-P001.wav/.txt ... into audio/transcripts or camera. Returns patient rows.
    dirs: {"audio","tx","cam"}. Old files of this recording are removed first (safe re-cut)."""
    for d in dirs.values():
        Path(d).mkdir(parents=True, exist_ok=True)
        for old in Path(d).glob(f"{prefix}-P*"):
            if old.is_file(): old.unlink()
    tmp = Path(tmp); shutil.rmtree(tmp, ignore_errors=True); tmp.mkdir(parents=True, exist_ok=True)
    rate, pad = out_rate(cfg), float(cfg.get("CUT_PAD_S", 0.3))
    pii = pii if cfg_bool(cfg, "PII_REDACTION", True) else []
    rows = []
    for k, (p, pat) in enumerate(patients_from_seg(seg).items(), 1):
        info, ranges = pat["info"], pat["ranges"]
        pid = f"{prefix}-P{k:03d}"
        plines = [t for t in lines if any(t["start"] >= s - 1 and t["end"] <= e + 1 for s, e in ranges)]
        hits = camera_hits(plines, cfg)
        if info.get("mentions_filming"):
            hits.append("filming (AI: " + (info.get("filming_quote") or "mentioned")[:60] + ")")
        cam_choice = info.get("camera", "auto")                  # reviewer override: auto / yes / no
        is_cam = bool(hits) if cam_choice == "auto" else cam_choice == "yes"
        adir = dirs["cam"] if is_cam else dirs["audio"]
        tdir = dirs["cam"] if is_cam else dirs["tx"]
        parts, beeps, used = [], 0, []
        for j, (s0, e0) in enumerate(ranges):
            s, e = max(0.0, s0 - pad), min(total_s, e0 + pad)
            if e - s < 0.5:
                continue
            part = tmp / f"{pid}_{j}.wav"
            run(["ffmpeg", "-nostdin", "-v", "error", "-y", "-ss", f"{s:.3f}", "-t", f"{e - s:.3f}", "-i", src,
                 "-vn", "-ac", "1", "-ar", str(rate), "-c:a", "pcm_s16le", part])
            inside = [sp for sp in pii if sp["end"] > s and sp["start"] < e]
            beeps += apply_beeps(part, [(max(0, sp["start"] - s), sp["end"] - s) for sp in inside], cfg)
            used += inside; parts.append(part)
        if not parts:
            continue
        out = Path(adir) / f"{pid}.wav"
        if len(parts) == 1:
            replace(parts[0], out)
        else:
            lst = tmp / f"{pid}.txt"
            lst.write_text("".join(f"file '{x.name}'\n" for x in parts), encoding="utf-8")
            run(["ffmpeg", "-nostdin", "-v", "error", "-y", "-f", "concat", "-safe", "0", "-i", lst,
                 "-c:a", "pcm_s16le", out])
        wt(Path(tdir) / f"{pid}.txt", "\n".join(
            f"[{hms(t['start'])}] {t.get('speaker', '')} {redact_line(t, used)}" for t in plines))
        secs = 0.0
        with wave.open(str(out), "rb") as w:
            secs = w.getnframes() / w.getframerate()
        rows.append({"pid": pid, "patient": p, "seconds": round(secs, 1),
                     "patient_name": info.get("patient_name") or "Unknown",
                     "doctor_name": info.get("doctor_name") or "Unknown", "topic": info.get("topic") or "",
                     "camera": is_cam, "camera_words": ", ".join(hits), "camera_choice": cam_choice,
                     "ranges": ranges, "confidence": info.get("confidence"),
                     "beeps": beeps, "beep_labels": ", ".join(sorted({b["label"].lower() for b in used}))})
    shutil.rmtree(tmp, ignore_errors=True)
    return rows


# ------------------------------------------------------------------ key / balance checks (Settings page)
def check_keys(cfg):
    out = {"deepgram": {"ok": False, "msg": "no key in .env"}, "claude": {"ok": False, "msg": "no key in .env"}}
    k = cfg.get("DEEPGRAM_API_KEY", "").strip()
    if k:
        try:
            h = {"Authorization": f"Token {k}"}
            r = requests.get("https://api.deepgram.com/v1/projects", headers=h, timeout=15)
            if r.status_code == 200:
                msg = "key OK"
                try:
                    pid = r.json()["projects"][0]["project_id"]
                    b = requests.get(f"https://api.deepgram.com/v1/projects/{pid}/balances", headers=h, timeout=15)
                    bal = b.json().get("balances", []) if b.status_code == 200 else []
                    if bal:
                        msg = f"key OK, balance ${sum(float(x.get('amount', 0)) for x in bal):.2f}"
                except Exception:
                    pass
                out["deepgram"] = {"ok": True, "msg": msg}
            else:
                out["deepgram"] = {"ok": False, "msg": f"rejected ({r.status_code})"}
        except Exception as e:
            out["deepgram"] = {"ok": False, "msg": f"can't reach Deepgram ({type(e).__name__})"}
    k = cfg.get("ANTHROPIC_API_KEY", "").strip()
    if k:
        try:
            r = requests.get("https://api.anthropic.com/v1/models", timeout=15,
                             headers={"x-api-key": k, "anthropic-version": "2023-06-01"})
            out["claude"] = ({"ok": True, "msg": "key OK (credit is checked when used)"} if r.status_code == 200
                             else {"ok": False, "msg": f"rejected ({r.status_code})"})
        except Exception as e:
            out["claude"] = {"ok": False, "msg": f"can't reach Anthropic ({type(e).__name__})"}
    return out
