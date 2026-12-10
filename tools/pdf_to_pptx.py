#!/usr/bin/env python3
"""Convert the beamer PDF into a PowerPoint deck with real, playing videos.

Each PDF page becomes one slide carrying a full-bleed picture of the page
(pixel-identical to the PDF, text not editable). Every `run:` launch link that
points at a video (the \\videoclip posters) is replaced by the embedded clip,
placed exactly over the poster's link rectangle, with the rendered poster as
its still frame, set to start automatically and loop. The slide-show media
controls (play bar on hover) are switched off deck-wide unless
--media-controls is given (Slide Show > "Show Media Controls" in PowerPoint).

Clips that are not H.264 are transcoded with ffmpeg (H.264/yuv420p,
faststart) into a cache dir, since PowerPoint on Windows plays those reliably.

    python tools/pdf_to_pptx.py main.pdf main.pptx [--dpi 220] [--cache build/pptx] [--media-controls]

Needs: pymupdf, python-pptx (pip), ffmpeg + ffprobe (system).
"""

import argparse
import io
import json
import subprocess
import sys
from pathlib import Path
from urllib.parse import unquote

import pymupdf as fitz
from lxml import etree
from pptx import Presentation
from pptx.util import Emu

EMU_PER_PT = 12700
VIDEO_EXT = {".mp4", ".m4v", ".mov", ".avi", ".mkv", ".webm"}
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
# MS-PPTX ext URI for p14:showMediaCtrls (media UI during slide show)
EXT_SHOW_MEDIA_CTRLS = "{2FDB2607-1784-4EEB-B798-7EB5836EED8A}"


def probe(path):
    out = subprocess.run(
        ["ffprobe", "-v", "error", "-select_streams", "v:0",
         "-show_entries", "stream=codec_name:format=duration", "-of", "json", str(path)],
        check=True, capture_output=True, text=True).stdout
    d = json.loads(out)
    return d["streams"][0]["codec_name"], float(d["format"]["duration"])


def playable(src, cache):
    """Return (path, duration_s) of an H.264 version of src."""
    codec, dur = probe(src)
    if codec == "h264":
        return src, dur
    dst = cache / (src.stem + "_h264.mp4")
    if not dst.exists() or dst.stat().st_mtime < src.stat().st_mtime:
        print(f"  transcode {src.name} ({codec}) -> {dst.name}", file=sys.stderr)
        subprocess.run(
            ["ffmpeg", "-y", "-v", "error", "-i", str(src), "-c:v", "libx264",
             "-preset", "medium", "-crf", "18", "-pix_fmt", "yuv420p",
             "-c:a", "aac", "-movflags", "+faststart", str(dst)], check=True)
    return dst, dur


def video_links(page, pdf_dir):
    """Launch links on the page that point at an existing video file."""
    for ln in page.get_links():
        target = ln.get("file") or ln.get("uri") or ""
        target = unquote(target).removeprefix("run:").split("?", 1)[0]
        p = (pdf_dir / target).resolve()
        if p.suffix.lower() in VIDEO_EXT and p.exists():
            yield p, ln["from"]


def autoplay_timing(videos):
    """<p:timing> that starts every video automatically and loops it.

    videos: list of (shape_id, duration_ms). Mirrors what PowerPoint writes
    for "Start: Automatically" + "Loop until stopped".
    """
    ids = iter(range(1, 1000))
    root_id, seq_id = next(ids), next(ids)
    outer_id, inner_id = next(ids), next(ids)
    calls = []
    for i, (spid, ms) in enumerate(videos):
        node = "afterEffect" if i == 0 else "withEffect"
        calls.append(
            f'<p:par><p:cTn id="{next(ids)}" presetID="1" presetClass="mediacall" '
            f'presetSubtype="0" fill="hold" nodeType="{node}"><p:stCondLst>'
            f'<p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f'<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>'
            f'<p:cTn id="{next(ids)}" dur="{ms}" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:cmd>'
            f'</p:childTnLst></p:cTn></p:par>')
    media = "".join(
        f'<p:video><p:cMediaNode vol="80000"><p:cTn id="{next(ids)}" '
        f'repeatCount="indefinite" fill="hold" display="0"><p:stCondLst>'
        f'<p:cond delay="indefinite"/></p:stCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cMediaNode></p:video>'
        for spid, _ in videos)
    xml = (
        f'<p:timing xmlns:p="{NS_P}"><p:tnLst><p:par>'
        f'<p:cTn id="{root_id}" dur="indefinite" restart="never" nodeType="tmRoot">'
        f'<p:childTnLst><p:seq concurrent="1" nextAc="seek">'
        f'<p:cTn id="{seq_id}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
        f'<p:par><p:cTn id="{outer_id}" fill="hold"><p:stCondLst>'
        f'<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0">'
        f'<p:tn val="{seq_id}"/></p:cond></p:stCondLst><p:childTnLst>'
        f'<p:par><p:cTn id="{inner_id}" fill="hold"><p:stCondLst>'
        f'<p:cond delay="0"/></p:stCondLst><p:childTnLst>{"".join(calls)}'
        f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
        f'</p:childTnLst></p:cTn>'
        f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/>'
        f'</p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst>'
        f'<p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>'
        f'</p:nextCondLst></p:seq>{media}</p:childTnLst></p:cTn></p:par>'
        f'</p:tnLst></p:timing>')
    return etree.fromstring(xml)


def set_timing(slide, timing):
    sld = slide._element
    for old in sld.findall(f"{{{NS_P}}}timing"):
        sld.remove(old)
    # schema order: cSld, clrMapOvr, transition?, timing?, extLst?
    ext = sld.find(f"{{{NS_P}}}extLst")
    if ext is not None:
        ext.addprevious(timing)
    else:
        sld.append(timing)


def set_media_controls(prs, show):
    """Set Slide Show > Show Media Controls in ppt/presProps.xml."""
    part = next(r.target_part for r in prs.part.rels.values()
                if r.reltype.endswith("/presProps"))
    root = etree.fromstring(part.blob)
    show_pr = root.find(f"{{{NS_P}}}showPr")
    if show_pr is None:
        # schema order: htmlPubPr?, webPr?, prnPr?, showPr?, clrMru?, extLst?
        show_pr = etree.Element(f"{{{NS_P}}}showPr", showNarration="1")
        later = [root.find(f"{{{NS_P}}}{t}") for t in ("clrMru", "extLst")]
        later = [e for e in later if e is not None]
        if later:
            later[0].addprevious(show_pr)
        else:
            root.append(show_pr)
    ext_lst = show_pr.find(f"{{{NS_P}}}extLst")
    if ext_lst is None:
        ext_lst = etree.SubElement(show_pr, f"{{{NS_P}}}extLst")
    for ext in ext_lst.findall(f"{{{NS_P}}}ext[@uri='{EXT_SHOW_MEDIA_CTRLS}']"):
        ext_lst.remove(ext)
    ext = etree.SubElement(ext_lst, f"{{{NS_P}}}ext", uri=EXT_SHOW_MEDIA_CTRLS)
    etree.SubElement(ext, f"{{{NS_P14}}}showMediaCtrls", nsmap={"p14": NS_P14},
                     val="1" if show else "0")
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                                standalone=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("pdf", type=Path)
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--dpi", type=int, default=220,
                    help="page render resolution (220 dpi on 16x9 cm beamer = ~1390 px wide)")
    ap.add_argument("--cache", type=Path, default=Path("build/pptx"),
                    help="where transcoded clips are kept between runs")
    ap.add_argument("--media-controls", action="store_true",
                    help="keep the play bar visible on hover during the slide show")
    a = ap.parse_args()

    a.cache.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(a.pdf)
    pdf_dir = a.pdf.resolve().parent
    w_pt, h_pt = doc[0].rect.width, doc[0].rect.height

    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(round(w_pt * EMU_PER_PT)), Emu(round(h_pt * EMU_PER_PT))
    blank = prs.slide_layouts[6]
    zoom = a.dpi / 72
    n_videos = 0

    for page in doc:
        slide = prs.slides.add_slide(blank)
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")), 0, 0,
                                 prs.slide_width, prs.slide_height)
        videos = []
        for clip, r in video_links(page, pdf_dir):
            r = r & page.rect
            poster = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=r)
            src, dur = playable(clip, a.cache)
            mov = slide.shapes.add_movie(
                str(src),
                Emu(round(r.x0 * EMU_PER_PT)), Emu(round(r.y0 * EMU_PER_PT)),
                Emu(round(r.width * EMU_PER_PT)), Emu(round(r.height * EMU_PER_PT)),
                poster_frame_image=io.BytesIO(poster.tobytes("png")),
                mime_type="video/mp4")
            videos.append((mov.shape_id, round(dur * 1000)))
            print(f"  slide {page.number + 1}: {clip.name}", file=sys.stderr)
        if videos:
            set_timing(slide, autoplay_timing(videos))
            n_videos += len(videos)

    set_media_controls(prs, a.media_controls)
    prs.save(a.pptx)
    mb = a.pptx.stat().st_size / 1e6
    print(f"{a.pptx}: {len(doc)} slides, {n_videos} videos, {mb:.0f} MB")


if __name__ == "__main__":
    main()
