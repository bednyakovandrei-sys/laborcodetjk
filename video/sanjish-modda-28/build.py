#!/usr/bin/env python3
"""Сборка видео «Мӯҳлати санҷиш» (ст. 28 ТК РТ) из scenes.json.

Озвучка:
  --tts elevenlabs  — ElevenLabs (модель eleven_v4, language_code=tg); ключ из ELEVENLABS_API_KEY
                      или из файла .env в корне репозитория (сам ключ скрипт не печатает).
  --tts mms         — бесплатная модель facebook/mms-tts-tgk (черновик; нужны torch + transformers).

Результат — в out/: video.mp4 (1920x1080), subtitles.srt, thumbnail.png.
Требуется: ffmpeg, python-пакет playwright с Chromium.
"""
import argparse, hashlib, html, json, os, pathlib, shutil, ssl, subprocess, sys, urllib.request, wave

HERE = pathlib.Path(__file__).resolve().parent
REPO = HERE.parent.parent
SR = 44100
PAUSE_LINE = 0.35   # пауза между фразами, с
PAUSE_SCENE = 0.9   # пауза в конце сцены, с
FADE = 0.3


def sh(*cmd):
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)


def wav_dur(p):
    with wave.open(str(p)) as w:
        return w.getnframes() / w.getframerate()


# ---------------------------------------------------------------- TTS
def api_key():
    k = os.environ.get("ELEVENLABS_API_KEY", "").strip()
    env = REPO / ".env"
    if not k and env.exists():
        for line in env.read_text().splitlines():
            if line.startswith("ELEVENLABS_API_KEY="):
                k = line.split("=", 1)[1].strip().strip('"').strip("'")
    if not k:
        # ключ может храниться как network secret окружения: прокси сам подставит заголовок xi-api-key
        print("ELEVENLABS_API_KEY не найден — запрос уйдёт с заглушкой (рассчитано на network secret окружения).")
        k = "set-by-proxy"
    return k


def tts_elevenlabs(text, out_wav, args, prev_text, next_text):
    url = (f"https://api.elevenlabs.io/v1/text-to-speech/{args.voice_id}"
           f"?output_format=mp3_44100_128")
    body = {"text": text, "model_id": args.model, "language_code": "tg",
            "voice_settings": {"stability": 0.5, "similarity_boost": 0.75, "speed": args.speed}}
    if prev_text: body["previous_text"] = prev_text
    if next_text: body["next_text"] = next_text
    req = urllib.request.Request(url, data=json.dumps(body).encode(), method="POST",
                                 headers={"xi-api-key": api_key(), "Content-Type": "application/json",
                                          "Accept": "audio/mpeg"})
    ctx = ssl.create_default_context()
    ca = pathlib.Path("/root/.ccr/ca-bundle.crt")
    if ca.exists():
        ctx.load_verify_locations(str(ca))
    try:
        with urllib.request.urlopen(req, context=ctx, timeout=120) as r:
            mp3 = r.read()
    except urllib.error.HTTPError as e:
        sys.exit(f"ElevenLabs HTTP {e.code}: {e.read()[:400].decode(errors='replace')}")
    tmp = out_wav.with_suffix(".mp3")
    tmp.write_bytes(mp3)
    sh("ffmpeg", "-y", "-i", str(tmp), "-ar", str(SR), "-ac", "1", str(out_wav))
    tmp.unlink()


_mms = None
def tts_mms(text, out_wav, args, *_):
    global _mms
    import torch, numpy as np, scipy.io.wavfile as wf
    if _mms is None:
        from transformers import VitsModel, AutoTokenizer
        _mms = (AutoTokenizer.from_pretrained("facebook/mms-tts-tgk"),
                VitsModel.from_pretrained("facebook/mms-tts-tgk"))
        _mms[1].speaking_rate = args.speed
        _mms[1].noise_scale = 0.6
    tok, m = _mms
    torch.manual_seed(1)
    with torch.no_grad():
        y = m(**tok(text, return_tensors="pt")).waveform[0].numpy()
    tmp = out_wav.with_suffix(".16k.wav")
    wf.write(tmp, m.config.sampling_rate, (y / max(1e-6, abs(y).max()) * 0.9 * 32767).astype(np.int16))
    sh("ffmpeg", "-y", "-i", str(tmp), "-af", "highpass=f=70,loudnorm=I=-16:TP=-1.5",
       "-ar", str(SR), "-ac", "1", str(out_wav))
    tmp.unlink()


# ---------------------------------------------------------------- слайды
CSS = """
*{box-sizing:border-box;margin:0;padding:0}
body{width:1920px;height:1080px;overflow:hidden;font-family:Inter,'DejaVu Sans',sans-serif;color:#14213d;
 background:#ffffff}
.flag{position:absolute;top:0;left:0;right:0;height:14px;display:flex}
.flag i{flex:1}.r{background:#cc0000}.w{background:#e4e4e4;flex:.7!important}.g{background:#006600}
.wm{position:absolute;right:70px;top:120px;font-size:560px;font-weight:800;line-height:1;color:transparent;
 -webkit-text-stroke:4px rgba(10,122,61,.16)}
.kicker{position:absolute;left:120px;top:110px;font-size:34px;font-weight:600;letter-spacing:.06em;
 text-transform:uppercase;color:#c8102e}
h1{position:absolute;left:120px;top:165px;width:1380px;font-size:74px;line-height:1.12;font-weight:800}
ul{position:absolute;left:120px;top:400px;width:1340px;list-style:none}
li{display:flex;align-items:flex-start;gap:28px;font-size:42px;line-height:1.3;margin-bottom:34px;
 padding:22px 30px;border-radius:18px;background:#f3f6f9;border-left:8px solid #0a7a3d}
li.h{visibility:hidden}
li b{flex:none;width:58px;height:58px;border-radius:50%;background:#0a7a3d;color:#ffffff;font-size:32px;
 display:flex;align-items:center;justify-content:center;margin-top:-2px}
.many li{font-size:36px;padding:16px 28px;margin-bottom:20px}.many li b{width:50px;height:50px;font-size:28px}
.main{position:absolute;left:120px;top:100px;width:1380px;height:840px;display:flex;flex-direction:column}
.main .kicker,.main h1,.main ul{position:static;width:auto}.main h1{margin:14px 0 46px;font-size:68px}
.main ul.many li{margin-bottom:18px}.six li{font-size:31px;padding:12px 24px;margin-bottom:14px}.six li b{width:44px;height:44px;font-size:24px}
.big{position:absolute;right:150px;top:150px;font-size:150px;font-weight:800;color:#0a7a3d}
.ref{position:absolute;left:120px;bottom:60px;font-size:28px;padding:12px 24px;border-radius:40px;
 background:#fff6db;color:#6b4f00;border:1px solid #e6c25a}
.brand{position:absolute;right:120px;bottom:66px;font-size:26px;color:#8a96a8}
.prog{position:absolute;left:0;bottom:0;height:10px;background:#cc0000}
.t h1{top:330px;font-size:104px;width:1500px}
.t .kicker{top:250px}
.t .sub{position:absolute;left:120px;top:640px;font-size:52px;color:#4a5568;width:1500px}
.t .ref{bottom:120px;font-size:34px}
"""


def slide_html(sc, show, idx, total):
    e = html.escape
    flag = '<div class="flag"><i class="r"></i><i class="w"></i><i class="g"></i></div>'
    prog = f'<div class="prog" style="width:{1920*(idx+1)/total:.0f}px"></div>'
    brand = '<div class="brand">Ҳуқуқи меҳнат · КМ ҶТ</div>'
    if sc["kind"] == "title":
        body = (f'<div class="t">{flag}<div class="kicker">{e(sc["kicker"])}</div><h1>{e(sc["title"])}</h1>'
                f'<div class="sub">{e(sc["subtitle"])}</div><div class="ref">{e(sc["ref"])}</div>{brand}{prog}</div>')
    else:
        bl = sc.get("bullets", [])
        mark = (lambda i: "✓") if sc["kind"] == "checklist" else (lambda i: str(i + 1))
        lis = "".join(f'<li class="{"" if i < show else "h"}"><b>{mark(i)}</b><span>{e(t)}</span></li>'
                      for i, t in enumerate(bl))
        wm = f'<div class="wm">{e(sc["num"])}</div>' if sc.get("num") else ""
        big = f'<div class="big">{e(sc["big"])}</div>' if sc.get("big") else ""
        cls = "many six" if len(bl) > 4 else ("many" if len(bl) > 3 else "")
        body = (f'{flag}{wm}{big}<div class="main"><div class="kicker">{e(sc["kicker"])}</div><h1>{e(sc["title"])}</h1>'
                f'<ul class="{cls}">{lis}</ul></div><div class="ref">{e(sc["ref"])}</div>{brand}{prog}')
    return f'<!DOCTYPE html><html><head><meta charset="utf-8"><style>{CSS}</style></head><body>{body}</body></html>'


THUMB = """<!DOCTYPE html><html><head><meta charset="utf-8"><style>
*{margin:0;box-sizing:border-box}body{width:1280px;height:720px;font-family:Inter,sans-serif;color:#14213d;overflow:hidden;
background:#ffffff}
.flag{position:absolute;top:0;left:0;right:0;height:16px;display:flex}.flag i{flex:1}
.r{background:#cc0000}.w{background:#e4e4e4}.g{background:#006600}
.n{position:absolute;right:40px;top:40px;font-size:420px;font-weight:900;color:#0a7a3d;line-height:1}
.k{position:absolute;left:70px;top:90px;font-size:40px;font-weight:700;color:#c8102e;letter-spacing:.05em}
h1{position:absolute;left:70px;top:160px;width:820px;font-size:100px;line-height:1.02;font-weight:900}
.s{position:absolute;left:70px;bottom:70px;font-size:44px;font-weight:700;background:#cc0000;color:#fff;padding:10px 26px;border-radius:12px}
</style></head><body><div class="flag"><i class="r"></i><i class="w"></i><i class="g"></i></div>
<div class="n">3</div><div class="k">КОДЕКСИ МЕҲНАТИ ҶТ · М. 28</div>
<h1>МӮҲЛАТИ САНҶИШ</h1><div class="s">9 қоида · рӯйхати пурра</div></body></html>"""


def render_slides(states, total, outdir):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        exe = os.environ.get("CHROMIUM_PATH")
        b = p.chromium.launch(executable_path=exe) if exe else p.chromium.launch()
        pg = b.new_page(viewport={"width": 1920, "height": 1080})
        for (si, show), (sc, png) in states.items():
            pg.set_content(slide_html(sc, show, si, total))
            pg.wait_for_timeout(50)
            pg.screenshot(path=str(png))
        pg.set_viewport_size({"width": 1280, "height": 720})
        pg.set_content(THUMB)
        pg.wait_for_timeout(50)
        pg.screenshot(path=str(outdir / "thumbnail.png"))
        b.close()


# ---------------------------------------------------------------- сборка
def srt_time(t):
    ms = int(round(t * 1000)); h, ms = divmod(ms, 3600000); m, ms = divmod(ms, 60000); s, ms = divmod(ms, 1000)
    return f"{h:02}:{m:02}:{s:02},{ms:03}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tts", choices=["elevenlabs", "mms"], default="elevenlabs")
    ap.add_argument("--voice-id", default="JBFqnCBsd6RMkjVDRZzb", help="ElevenLabs voice_id")
    ap.add_argument("--model", default="eleven_v4")
    ap.add_argument("--speed", type=float, default=None)
    ap.add_argument("--out", default=str(HERE / "out"))
    ap.add_argument("--script-only", action="store_true",
                    help="только subtitles.srt с оценочными таймингами (без озвучки и видео) — для вычитки сценария")
    a = ap.parse_args()
    if a.script_only:
        data = json.loads((HERE / "scenes.json").read_text())
        out = pathlib.Path(a.out); out.mkdir(parents=True, exist_ok=True)
        t, rows = 0.6, []
        for s in data["scenes"]:
            for j, l in enumerate(s["lines"]):
                d = max(1.2, len(l["text"]) / 13.5)  # ~13,5 знака/с — темп черновой озвучки
                rows.append((t, t + d, l["text"]))
                t += d + (PAUSE_SCENE if j == len(s["lines"]) - 1 else PAUSE_LINE)
        (out / "subtitles.srt").write_text("".join(
            f"{i}\n{srt_time(x)} --> {srt_time(y)}\n{txt}\n\n" for i, (x, y, txt) in enumerate(rows, 1)), encoding="utf-8")
        print(f"Сценарий: {out/'subtitles.srt'} ({len(rows)} фраз, ~{t/60:.1f} мин)")
        return
    if a.speed is None:
        a.speed = 1.0 if a.tts == "elevenlabs" else 1.15
    data = json.loads((HERE / "scenes.json").read_text())
    out = pathlib.Path(a.out); out.mkdir(parents=True, exist_ok=True)
    work = out / "work"; work.mkdir(exist_ok=True)
    tts = tts_elevenlabs if a.tts == "elevenlabs" else tts_mms
    scenes = data["scenes"]

    flat = [(si, li, l) for si, s in enumerate(scenes) for li, l in enumerate(s["lines"])]
    timeline = []  # (scene, show, wav, dur_with_pause, text)
    for k, (si, li, l) in enumerate(flat):
        key = hashlib.sha1(json.dumps([a.tts, a.voice_id, a.model, a.speed, l["text"]]).encode()).hexdigest()[:12]
        w = work / f"{a.tts}-{key}.wav"
        if not w.exists():
            prev = flat[k - 1][2]["text"] if k else None
            nxt = flat[k + 1][2]["text"] if k + 1 < len(flat) else None
            print(f"TTS {k+1}/{len(flat)}: {l['text'][:60]}")
            tts(l["text"], w, a, prev, nxt)
        last = li == len(scenes[si]["lines"]) - 1
        timeline.append((si, l["show"], w, wav_dur(w) + (PAUSE_SCENE if last else PAUSE_LINE), l["text"]))

    # аудио-дорожка: фразы + тишина
    lst = work / "audio.txt"
    with open(lst, "w") as f:
        lead = work / "sil-lead.wav"
        sh("ffmpeg", "-y", "-f", "lavfi", "-i", f"anullsrc=r={SR}:cl=mono", "-t", "0.6", str(lead))
        f.write(f"file '{lead}'\n")
        for si, show, w, d, _ in timeline:
            pad = work / f"sil-{round(d - wav_dur(w), 3)}.wav"
            if not pad.exists():
                sh("ffmpeg", "-y", "-f", "lavfi", "-i", f"anullsrc=r={SR}:cl=mono", "-t", str(d - wav_dur(w)), str(pad))
            f.write(f"file '{w}'\nfile '{pad}'\n")
    audio = work / f"voice-{a.tts}.wav"
    sh("ffmpeg", "-y", "-f", "concat", "-safe", "0", "-i", str(lst), "-ar", str(SR), "-ac", "1", str(audio))

    # слайды
    states = {}
    for si, show, *_ in timeline:
        states.setdefault((si, show), (scenes[si], work / f"s{si:02}-{show}.png"))
    render_slides(states, len(scenes), out)

    # видео по сценам (смена слайдов внутри сцены — по фразам; плавный вход/выход сцены)
    clips, t, srt = [], 0.6, []
    for si in range(len(scenes)):
        rows = [r for r in timeline if r[0] == si]
        dl = work / f"scene{si:02}.txt"
        with open(dl, "w") as f:
            for j, (_, show, w, d, text) in enumerate(rows):
                dur = d + (0.6 if si == 0 and j == 0 else 0)
                f.write(f"file '{states[(si, show)][1]}'\nduration {dur:.3f}\n")
                srt.append((t, t + wav_dur(w), text)); t += d
            f.write(f"file '{states[(si, rows[-1][1])][1]}'\n")
        total = sum(r[3] for r in rows) + (0.6 if si == 0 else 0)
        clip = work / f"scene{si:02}.mp4"
        sh("ffmpeg", "-y", "-f", "concat", "-safe", "0", "-i", str(dl), "-vf",
           f"fps=30,format=yuv420p,fade=t=in:st=0:d={FADE},fade=t=out:st={total - FADE:.3f}:d={FADE}",
           "-t", f"{total:.3f}", "-c:v", "libx264", "-preset", "medium", "-crf", "18", "-r", "30", str(clip))
        clips.append(clip)
    cl = work / "clips.txt"
    cl.write_text("".join(f"file '{c}'\n" for c in clips))
    final = out / f"video-{a.tts}.mp4"
    sh("ffmpeg", "-y", "-f", "concat", "-safe", "0", "-i", str(cl), "-i", str(audio), "-map", "0:v", "-map", "1:a",
       "-c:v", "copy", "-af", "loudnorm=I=-14:TP=-1.5:LRA=11", "-c:a", "aac", "-b:a", "192k", "-shortest", "-movflags", "+faststart", str(final))
    (out / "subtitles.srt").write_text("".join(
        f"{i}\n{srt_time(s)} --> {srt_time(e)}\n{txt}\n\n" for i, (s, e, txt) in enumerate(srt, 1)), encoding="utf-8")
    print(f"Готово: {final} ({t:.1f} с), {out/'subtitles.srt'}, {out/'thumbnail.png'}")


if __name__ == "__main__":
    main()
