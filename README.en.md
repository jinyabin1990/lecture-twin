[中文](README.md) · **English**

# Lecture Twin

An AI agent skill that turns ordinary material into a slide deck that can present itself.

Hand it a document, a web page, or a dataset and it runs the whole chain: lay out the slides, write a narration script for each slide, generate the voice-over **in your own voice**, then embed the audio into the PPTX. In slideshow mode every slide plays its narration on entry and advances when the clip ends, so the audience presses "From Beginning" once and watches a complete talk delivered in your voice.

## What it does

1. **Find the spine.** Pull the throughline out of the material (problem, method, result, conclusion) and turn it into a page-level outline.
2. **Build the deck.** A local 16:9 `.pptx` with six layouts (cover, section, bullets, image, quote, closing), separate Latin and CJK font slots, and a text-overflow check.
3. **Write the script.** Per-slide narration paced at roughly 240–300 Chinese characters per minute, saved into the speaker notes.
4. **Your voice.** A 30–60 second sample is enough: every slide is voiced from the same reference so the timbre stays consistent across the deck.
5. **Embed.** Audio is downsampled to 16 kHz mono and stored inside the file, with autoplay on entry plus auto-advance, verified slide by slide.

The result is self-contained. Copy it to anyone; PowerPoint 2013+ or WPS Presentation plays the narrated deck as-is.

## Quick start

```bash
pip install python-pptx lxml mutagen

# 1. Write the outline (see assets/outline.example.json)
python3 scripts/build_deck.py outline.json -o deck.pptx

# 2. Generate one clip per slide, named by page number, into audio/ (01.wav, 02.wav ...)

# 3. Embed: autoplay + auto-advance + script into notes
python3 scripts/embed_narration.py deck.pptx --audio-dir audio --script script.json -o deck_narrated.pptx
```

Common `embed_narration.py` flags:

| Flag | Effect |
| --- | --- |
| `--show-icon` | Show a small speaker icon in the bottom-right corner for manual playback |
| `--no-auto-advance` | Autoplay only, keep manual slide changes |
| `--gap 1.5` | Silence before the auto-advance (default 0.8 s) |
| `--raw-audio` | Keep the original sample rate instead of 16 kHz mono |
| `--dry-run` | Report page matching and total runtime without writing a file |

## Layout

```
lecture-twin/
├── SKILL.md                      # main skill file: triggers + seven-step workflow
├── scripts/
│   ├── build_deck.py             # JSON outline → 16:9 .pptx
│   └── embed_narration.py        # narration: autoplay / auto-advance / notes
├── references/
│   ├── script-writing.md         # narration style guide (pace, length, samples)
│   └── pptx-audio.md             # how embedding works, compatibility, troubleshooting
└── assets/
    ├── icon.svg                  # vector icon
    ├── icon.png                  # 512×512 icon for store listings
    └── outline.example.json      # outline schema example
```

## Compatibility

| Environment | Autoplay | Auto-advance |
| --- | --- | --- |
| PowerPoint 2013+ (Windows/macOS) | Yes | Yes |
| WPS Presentation | Yes | Varies by version |
| Keynote | Manual playback | No |
| Office on the web | No | No |

## Background

Built and tested inside the Skill system of [Doubao](https://www.doubao.com/) office mode. A 325-paragraph PhD proposal went in; 13 slides with 13 narration clips in the author's own voice came out, 9 min 48 s in total, playing end to end from a single click.

## License

MIT
