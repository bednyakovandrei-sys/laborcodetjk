# Видео «Мӯҳлати санҷиш» — испытательный срок по ст. 28 ТК РТ (на таджикском, ~7 мин)

- `scenes.json` — сценарий: 14 сцен, текст озвучки по фразам (`lines`), пункты на слайдах (`bullets`),
  `show` — сколько пунктов видно во время фразы. Числа в озвучке — словами.
- `build.py` — сборка: озвучка → слайды 1920×1080 (HTML + Playwright, белый фон) → ffmpeg.
  Результат в `out/` (в git не идёт): `video-<tts>.mp4`, `subtitles.srt` (для YouTube), `thumbnail.png`.

Нормы: ч. 1–8 ст. 28; ст. 27 (почему не она); абз. 20 ч. 1 и ч. 4 ст. 42; ст. 44, 51; ч. 2 ст. 240 ТК РТ (ред. 17.06.2026); п. 17, 40, 42 Пленума ВС РТ от 12.11.2021 № 1; комментарий 2026 г., с. 68–69 (см. `doktrina/tafsir-2026/README.md`). Коллизия: комментарий — без профкома, ст. 44 и Пленум — с уведомлением; в видео — «уведомить безопаснее».
Ч. 8 ст. 28 в видео — по официальному таджикскому тексту: «на барвақттар аз ҳафт рӯз ба охир расидани давраи санҷиш».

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

## Готовые файлы для сайта (`release/`, в git)

- `sanjish-modda-28-720p.mp4` — 1280×720, ~5,9 МБ, 6:24, озвучка ElevenLabs (eleven_v4, tg), `faststart` — играет потоково.
- `sanjish-modda-28.tg.vtt` — субтитры для `<track>` (WebVTT); `.srt` — для YouTube.
- `poster.jpg` — обложка до нажатия «Play».

```html
<video controls preload="metadata" playsinline poster="poster.jpg" width="100%">
  <source src="sanjish-modda-28-720p.mp4" type="video/mp4">
  <track kind="subtitles" srclang="tg" label="Тоҷикӣ" src="sanjish-modda-28.tg.vtt">
</video>
```

Голос сделан на бесплатном тарифе ElevenLabs: для коммерческого или публичного использования сверить их условия.
