# Видео «Мӯҳлати санҷиш» — испытательный срок по ст. 28 ТК РТ (на таджикском, ~3,5–4 мин)

- `scenes.json` — сценарий: 11 сцен, текст озвучки по фразам (`lines`), пункты на слайдах (`bullets`),
  `show` — сколько пунктов видно во время фразы. Числа в озвучке — словами.
- `build.py` — сборка: озвучка → слайды 1920×1080 (HTML + Playwright, белый фон) → ffmpeg.
  Результат в `out/` (в git не идёт): `video-<tts>.mp4`, `subtitles.srt` (для YouTube), `thumbnail.png`.

Нормы: ч. 1–8 ст. 28; абз. 20 ч. 1 и ч. 4 ст. 42 ТК РТ (ред. 17.06.2026); п. 40 Пленума ВС РТ от 12.11.2021 № 1.
Ч. 8 ст. 28 в видео передана дословно («не ранее чем за семь календарных дней до истечения»).

## Сборка

```bash
# чистовая озвучка ElevenLabs (eleven_v4, language_code=tg); ключ — ELEVENLABS_API_KEY или .env в корне
python3 video/sanjish-modda-28/build.py --tts elevenlabs --voice-id <voice_id>
```

```bash
# черновая бесплатная озвучка: facebook/mms-tts-tgk (нужны torch, transformers, scipy)
python3 video/sanjish-modda-28/build.py --tts mms
```

Нужны `ffmpeg` и python-пакет `playwright` с Chromium (путь к браузеру можно задать в `CHROMIUM_PATH`).
