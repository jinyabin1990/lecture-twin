#!/usr/bin/env python3
"""Embed one narration audio file per slide into an existing .pptx.

What it writes into the package:
  * one media part per audio file (ppt/media/mediaN.wav)
  * an audio shape per slide (hidden by default, or a small speaker icon)
  * a slide timing node that plays the audio automatically on slide entry
  * optionally, an automatic slide advance once the audio has finished
  * optional speaker-notes text from a script JSON

Usage:
    python3 embed_narration.py deck.pptx --audio-dir audio -o deck_narrated.pptx
    python3 embed_narration.py deck_with_notes.pptx --audio-dir audio --no-auto-advance
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import wave

from array import array
from lxml import etree
from pptx import Presentation
from pptx.media import Video
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.media import MediaPart
from pptx.util import Inches, Pt

EMU_PER_INCH = 914400
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

AUDIO_EXT_MIME = {
    ".wav": "audio/wav",
    ".mp3": "audio/mpeg",
    ".m4a": "audio/mp4",
    ".aac": "audio/aac",
    ".ogg": "audio/ogg",
}


def warn(msg: str) -> None:
    print(f"[warn] {msg}", file=sys.stderr)


def audio_duration(path: str) -> float:
    """Return duration in seconds for wav/mp3/m4a files."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".wav":
        with wave.open(path) as f:
            return f.getnframes() / float(f.getframerate())
    try:
        from mutagen import File as MutagenFile
    except ImportError:
        raise SystemExit(
            f"无法读取 {os.path.basename(path)} 的时长：需要 mutagen（pip install mutagen）或先转成 wav。"
        )
    info = MutagenFile(path)
    if info is None or info.info is None:
        raise SystemExit(f"无法读取音频时长：{path}")
    return float(info.info.length)


def compact_wav(path: str, tmp_dir: str) -> str:
    """Downsample a wav to 16 kHz mono PCM to shrink the deck.

    TTS output is often 44.1 kHz stereo; 16 kHz mono is plenty for speech and
    cuts the embedded size by roughly 5x. Non-wav input is returned unchanged.
    """
    if os.path.splitext(path)[1].lower() != ".wav":
        return path
    with wave.open(path) as f:
        nch, sampwidth, sr, nframes = f.getnchannels(), f.getsampwidth(), f.getframerate(), f.getnframes()
        if sampwidth != 2:
            return path
        raw = f.readframes(nframes)
    if sr <= 16000 and nch == 1:
        return path

    samples = array("h")
    samples.frombytes(raw)
    if nch > 1:
        mono = array("h", (sum(samples[i:i + nch]) // nch for i in range(0, len(samples), nch)))
    else:
        mono = samples

    target = 16000
    ratio = sr / target
    window = max(1, int(round(ratio)))
    half = window // 2
    smooth = array("h")
    for i in range(len(mono)):
        lo = max(0, i - half)
        hi = min(len(mono), i + half + 1)
        smooth.append(int(sum(mono[lo:hi]) / (hi - lo)))
    out_len = int(len(mono) / ratio)
    out = array("h")
    for i in range(out_len):
        pos = i * ratio
        idx = int(pos)
        frac = pos - idx
        a = smooth[idx]
        b = smooth[min(idx + 1, len(smooth) - 1)]
        out.append(int(a + (b - a) * frac))

    dest = os.path.join(tmp_dir, f"c_{os.path.basename(path)}")
    with wave.open(dest, "wb") as f:
        f.setnchannels(1)
        f.setsampwidth(2)
        f.setframerate(target)
        f.writeframes(out.tobytes())
    return dest


def index_map(audio_dir: str) -> dict[int, str]:
    """Map slide number -> audio path, matching 01.wav / slide-01.wav / slide_1.mp3."""
    pattern = re.compile(r"^(?:slide|page|s)?[-_ ]?0*(\d{1,3})(?!\d)")
    found: dict[int, str] = {}
    for name in sorted(os.listdir(audio_dir)):
        ext = os.path.splitext(name)[1].lower()
        if ext not in AUDIO_EXT_MIME:
            continue
        m = pattern.match(name)
        if not m:
            continue
        idx = int(m.group(1))
        if idx in found:
            warn(f"第 {idx} 页有多段音频，使用 {os.path.basename(found[idx])}，忽略 {name}")
            continue
        found[idx] = os.path.join(audio_dir, name)
    return found


def get_or_add_media_part(package, media, blob: bytes):
    """Return an existing media part with the same bytes, else create one.

    python-pptx's package-level helper only works for parts it created in this
    session; parts loaded from an existing file are generic Part objects without
    a sha1 property, so match by partname prefix and content hash instead.
    """
    sha1 = hashlib.sha1(blob).hexdigest()
    for part in package.iter_parts():
        if str(part.partname).startswith("/ppt/media/") and part.content_type == media.content_type:
            try:
                if hashlib.sha1(part.blob).hexdigest() == sha1:
                    return part
            except Exception:
                continue
    return MediaPart.new(package, media)


def next_shape_id(slide) -> int:
    ids = [int(sp.get("id")) for sp in slide.shapes._spTree.xpath(".//p:cNvPr") if sp.get("id")]
    return max(ids + [1]) + 1


def max_time_node_id(slide) -> int:
    ids = []
    timing = slide._element.find(qn("p:timing"))
    if timing is not None:
        ids = [int(el.get("id")) for el in timing.xpath(".//p:cTn") if el.get("id")]
    return max(ids + [0])


def add_audio_shape(slide, audio_path: str, shape_id: int, name: str,
                    show_icon: bool, position: tuple[float, float]):
    with open(audio_path, "rb") as f:
        blob = f.read()
    ext = os.path.splitext(audio_path)[1].lower()
    mime = AUDIO_EXT_MIME.get(ext, "audio/wav")
    media = Video.from_blob(blob, mime, os.path.basename(audio_path))
    media_part = get_or_add_media_part(slide.part.package, media, blob)
    slide.part.relate_to(media_part, RT.MEDIA)
    audio_rId = slide.part.relate_to(media_part, RT.AUDIO)

    hidden = "" if show_icon else ' hidden="1"'
    x, y = position
    size = 0.32 if show_icon else 0.02
    xml = f'''<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
  <p:nvSpPr>
    <p:cNvPr id="{shape_id}" name="{name}"{hidden}/>
    <p:cNvSpPr/>
    <p:nvPr><a:audioFile r:link="{audio_rId}"/></p:nvPr>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{int(x * EMU_PER_INCH)}" y="{int(y * EMU_PER_INCH)}"/>
      <a:ext cx="{int(size * EMU_PER_INCH)}" cy="{int(size * EMU_PER_INCH)}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
  </p:spPr>
  <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
</p:sp>'''
    slide.shapes._spTree.append(etree.fromstring(xml.encode()))
    return audio_rId


def audio_par_xml(shape_id: int, dur_ms: int, id_base: int) -> str:
    """The canonical 'play with previous / automatic' media-call timing paragraph."""
    ids = {k: id_base + i for i, k in enumerate(["outer", "inner", "call", "behavior"])}
    return f'''<p:par xmlns:p="{P_NS}" xmlns:a="{A_NS}">
      <p:cTn id="{ids['outer']}" fill="hold">
        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
        <p:childTnLst>
          <p:par>
            <p:cTn id="{ids['inner']}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="withEffect">
              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
              <p:childTnLst>
                <p:cmd type="call" cmd="playFrom(0.0)">
                  <p:cBhvr>
                    <p:cTn id="{ids['call']}" dur="{dur_ms}" fill="hold"/>
                    <p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl>
                  </p:cBhvr>
                </p:cmd>
              </p:childTnLst>
            </p:cTn>
          </p:par>
        </p:childTnLst>
      </p:cTn>
    </p:par>'''


def full_timing_xml(shape_id: int, dur_ms: int) -> str:
    return f'''<p:timing xmlns:p="{P_NS}" xmlns:a="{A_NS}">
  <p:tnLst>
    <p:par>
      <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
        <p:childTnLst>
          <p:seq concurrent="1" nextAc="seek">
            <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
              <p:childTnLst>
                <p:par>
                  <p:cTn id="3" fill="hold">
                    <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                    <p:childTnLst>
                      <p:par>
                        <p:cTn id="4" fill="hold">
                          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                          <p:childTnLst>
                            <p:par>
                              <p:cTn id="5" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="withEffect">
                                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                <p:childTnLst>
                                  <p:cmd type="call" cmd="playFrom(0.0)">
                                    <p:cBhvr>
                                      <p:cTn id="6" dur="{dur_ms}" fill="hold"/>
                                      <p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl>
                                    </p:cBhvr>
                                  </p:cmd>
                                </p:childTnLst>
                              </p:cTn>
                            </p:par>
                          </p:childTnLst>
                        </p:cTn>
                      </p:par>
                    </p:childTnLst>
                  </p:cTn>
                </p:par>
              </p:childTnLst>
            </p:cTn>
          </p:seq>
        </p:childTnLst>
      </p:cTn>
    </p:par>
  </p:tnLst>
  <p:bldLst><p:bldMedia spid="{shape_id}" grpId="0" uiExpand="1" build="p"/></p:bldLst>
</p:timing>'''


def attach_timing(slide, shape_id: int, dur_ms: int, force: bool) -> str:
    """Insert autoplay timing; returns 'new' / 'merged' / 'replaced'."""
    sld = slide._element
    existing = sld.find(qn("p:timing"))
    if existing is not None and not force:
        main_seq = existing.xpath('.//p:cTn[@nodeType="mainSeq"]')
        if main_seq:
            child = main_seq[0].find(qn("p:childTnLst"))
            if child is not None:
                par = etree.fromstring(audio_par_xml(shape_id, dur_ms, max_time_node_id(slide) + 1).encode())
                child.insert(0, par)
                bld = existing.find(qn("p:bldLst"))
                if bld is None:
                    bld = etree.SubElement(existing, qn("p:bldLst"))
                etree.SubElement(bld, qn("p:bldMedia"), spid=str(shape_id), grpId="0", uiExpand="1", build="p")
                return "merged"
        warn(f"第 {slide.slide_id} 页已有动画结构，无法安全插入，改为覆盖 timing（原动画会丢失）")
    for el in sld.findall(qn("p:timing")):
        sld.remove(el)
    sld.append(etree.fromstring(full_timing_xml(shape_id, dur_ms).encode()))
    return "replaced" if existing is not None else "new"


def set_auto_advance(slide, advance_ms: int) -> None:
    sld = slide._element
    for el in sld.findall(qn("p:transition")):
        sld.remove(el)
    tr = etree.Element(qn("p:transition"), nsmap={"p": P_NS})
    tr.set("spd", "med")
    tr.set("advTm", str(advance_ms))
    anchor = sld.find(qn("p:clrMapOvr"))
    if anchor is not None:
        anchor.addnext(tr)
    else:
        sld.insert(0, tr)


def load_scripts(path: str | None) -> list[str] | None:
    if not path:
        return None
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if isinstance(data, dict):
        data = data.get("slides") or data.get("scripts") or []
    if not isinstance(data, list):
        raise SystemExit("讲稿 JSON 应为字符串数组，或含 slides 数组的对象")
    return [str(item) if not isinstance(item, dict) else str(item.get("text", "")) for item in data]


def apply_notes(slide, text: str) -> None:
    notes = slide.notes_slide.notes_text_frame
    notes.text = text


def main() -> int:
    ap = argparse.ArgumentParser(description="Embed per-slide narration into a .pptx")
    ap.add_argument("deck", help="input .pptx")
    ap.add_argument("--audio-dir", required=True, help="directory with 01.wav, 02.wav ...")
    ap.add_argument("-o", "--output", help="output .pptx (default: <deck>_narrated.pptx)")
    ap.add_argument("--gap", type=float, default=0.8, help="seconds of silence before auto-advance")
    ap.add_argument("--no-auto-advance", action="store_true", help="keep manual slide changes")
    ap.add_argument("--show-icon", action="store_true", help="show a small speaker icon on each slide")
    ap.add_argument("--script", help="JSON file with per-slide narration text, written into notes")
    ap.add_argument("--force-timing", action="store_true", help="overwrite existing animation timing")
    ap.add_argument("--raw-audio", action="store_true", help="embed audio as-is (no 16 kHz mono downsample)")
    ap.add_argument("--dry-run", action="store_true", help="report the plan without writing a file")
    args = ap.parse_args()

    prs = Presentation(args.deck)
    audio = index_map(args.audio_dir)
    scripts = load_scripts(args.script)
    slides = list(prs.slides)
    if not audio:
        raise SystemExit(f"{args.audio_dir} 里没有匹配 01.wav / slide-01.wav 的音频文件")

    missing = [i for i in range(1, len(slides) + 1) if i not in audio]
    if missing:
        warn(f"以下页码没有音频，将保持无声：{missing}")

    total_ms = 0
    plan = []
    tmp_dir = tempfile.mkdtemp(prefix="narrated-ppt-")
    try:
        for i, slide in enumerate(slides, start=1):
            src = audio.get(i)
            if not src:
                continue
            size_before = os.path.getsize(src)
            path = src if args.raw_audio else compact_wav(src, tmp_dir)
            dur = audio_duration(path)
            size_after = os.path.getsize(path)
            dur_ms = int(round(dur * 1000))
            total_ms += dur_ms
            plan.append((i, os.path.basename(src), dur))
            if args.dry_run:
                continue
            sid = next_shape_id(slide)
            add_audio_shape(slide, path, sid, f"旁白 {i:02d}", args.show_icon, (12.55, 6.95))
            mode = attach_timing(slide, sid, dur_ms, args.force_timing)
            if not args.no_auto_advance:
                set_auto_advance(slide, dur_ms + int(args.gap * 1000))
            if scripts and i <= len(scripts) and scripts[i - 1].strip():
                apply_notes(slide, scripts[i - 1])
            saved = "" if size_after >= size_before else f"  压缩 {size_before/1e6:.1f}→{size_after/1e6:.1f}MB"
            print(f"[slide {i:02d}] {os.path.basename(src)}  {dur:.1f}s  timing={mode}"
                  + ("  +auto-advance" if not args.no_auto_advance else "") + saved)

        print(f"[total] {len(plan)} 段旁白，约 {total_ms / 60000:.1f} 分钟")
        if args.dry_run:
            return 0

        out = args.output or f"{os.path.splitext(args.deck)[0]}_narrated.pptx"
        prs.save(out)
        print(f"[ok] -> {out}")
        return 0
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    raise SystemExit(main())
