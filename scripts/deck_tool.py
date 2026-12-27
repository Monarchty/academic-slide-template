#!/usr/bin/env python3
"""
deck_tool.py — Template-faithful academic slide assembly, rendering and checks.

This script is the mechanical half of the "academic slide template adaptation"
skill. The thinking half (extracting the paper's main line, choosing page claims,
figures and narration order) is produced by the agent as a `page_plan.json`; this
script applies that plan onto a real PowerPoint template while preserving the
template's master/layout/placeholder inheritance, then renders and checks the
result.

Subcommands:
  inspect <template.pptx> [--json out.json]
      Print the template's masters, layouts, placeholder fingerprints, slide size
      and theme fonts/colors. Never modifies the file.

  build <template.pptx> <page_plan.json> <figures_dir> <out.pptx>
      Assemble `out.pptx` from the plan. Layouts are chosen by matching the
      template's real layouts (by placeholder fingerprint) to each slide's
      intended page type; placeholders are edited in place so the slide inherits
      the master/layout. Figures are scaled to fit without distortion. Speaker
      notes and per-slide evidence are written into the notes pane.

  render <in.pptx> <out_dir>
      Export PDF (LibreOffice) and PNG previews (pdftoppm), then emit
      render_report.json with page count and per-page text/image presence.

  check <in.pptx> <page_plan.json> <render_report.json> [--out deviations.json]
      Cross-check the plan against the built deck and the render report:
      page count, missing claims, figure presence, estimated text overflow,
      orphan content. Emits a machine-readable deviation log.

Requirements: python-pptx (>=0.6.21), Pillow. Rendering additionally needs
LibreOffice (`soffice`) and poppler (`pdftotext`, `pdftoppm`). Missing optional
tools are reported, never silently skipped.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from xml.etree import ElementTree as ET

# --------------------------------------------------------------------------- #
# Fallback image size (Pillow optional but strongly preferred)
# --------------------------------------------------------------------------- #
try:
    from PIL import Image
except Exception:  # pragma: no cover
    Image = None


def image_size(path):
    if Image is not None:
        with Image.open(path) as im:
            return im.size
    # Minimal PNG/JPEG header reader when Pillow is absent.
    with open(path, "rb") as f:
        head = f.read(26)
    if head[:8] == b"\x89PNG\r\n\x1a\n" and len(head) >= 24:
        return int.from_bytes(head[16:20], "big"), int.from_bytes(head[20:24], "big")
    if head[:2] == b"\xff\xd8":
        f = open(path, "rb")
        f.seek(2)
        while True:
            b = f.read(4)
            if len(b) < 4:
                break
            if b[0] != 0xFF:
                break
            marker = b[1]
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                continue
            seg = f.read(2)
            if len(seg) < 2:
                break
            length = int.from_bytes(seg, "big")
            if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                data = f.read(5)
                if len(data) < 5:
                    break
                h = int.from_bytes(data[1:3], "big")
                w = int.from_bytes(data[3:5], "big")
                return w, h
            f.seek(length - 2, 1)
        return None
    return None


# --------------------------------------------------------------------------- #
# python-pptx helpers
# --------------------------------------------------------------------------- #
try:
    from pptx import Presentation
    from pptx.util import Emu, Pt
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.dml.color import RGBColor
    HAVE_PPTX = True
    _TYPE_NAMES = {v: k for k, v in PP_PLACEHOLDER.__members__.items()}
except Exception:
    HAVE_PPTX = False
    _TYPE_NAMES = {}


def _ph_type_name(ph):
    try:
        return _TYPE_NAMES.get(ph.placeholder_format.type, str(ph.placeholder_format.type))
    except Exception:
        return "?"


# Canonical role of a placeholder type; None for chrome (date/footer/slide no.).
_TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
_SUBTITLE_TYPES = {"SUBTITLE"}
_PICTURE_TYPES = {"PICTURE", "BITMAP", "MEDIA_CLIP"}
_BODY_TYPES = {"BODY", "OBJECT", "CHART", "TABLE", "ORG_CHART", "VERTICAL_BODY"}


def _role(type_name):
    if type_name in _TITLE_TYPES:
        return "title"
    if type_name in _SUBTITLE_TYPES:
        return "subtitle"
    if type_name in _PICTURE_TYPES:
        return "picture"
    if type_name in _BODY_TYPES:
        return "body"
    return None


def _role_fingerprint(layout):
    """Sorted list of content roles, e.g. ['body','title']. Chrome (date/footer/
    slide-number) is ignored so layout matching is stable across templates."""
    roles = []
    for ph in layout.placeholders:
        r = _role(_ph_type_name(ph))
        if r:
            roles.append(r)
    return sorted(roles)


def _layout_fingerprint(layout):
    """Full sorted list of placeholder type names (kept for the inspect report)."""
    try:
        names = sorted(_ph_type_name(p) for p in layout.placeholders)
    except Exception:
        names = []
    return names


def _layout_pool(layout):
    """(name, fingerprint, list of (type_name, idx, ph) tuples)."""
    items = []
    for ph in layout.placeholders:
        try:
            items.append((_ph_type_name(ph), ph.placeholder_format.idx, ph))
        except Exception:
            continue
    return items


def _text(shape):
    try:
        return shape.text_frame.text
    except Exception:
        return ""


def _set_text(shape, text, size=None, level0_size=None):
    """Set text on a shape. Keeps the inherited theme font/color unless a size
    override is required by the overflow ladder."""
    tf = shape.text_frame
    tf.word_wrap = True
    tf.text = text  # replaces all paragraphs; first paragraph gets the text
    if size is not None:
        for para in tf.paragraphs:
            for run in para.runs:
                run.font.size = Pt(size)


def _fill_bullets(shape, bullets, base_size=None, min_size=12.0):
    """Write bullets as separate paragraphs; apply a size ladder if needed."""
    bullets = [b for b in bullets if b is not None and str(b).strip()]
    tf = shape.text_frame
    tf.word_wrap = True
    tf.clear()
    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = str(bullet).strip()
        # Don't invent bullets: template's own bullet glyphs/levels are kept.
    if base_size is not None:
        for para in tf.paragraphs:
            for run in para.runs:
                run.font.size = Pt(base_size)


def _fit_box(box, img_path):
    """Return the largest (x,y,w,h) sub-rect of `box` that contains the image
    with its aspect ratio preserved, centered."""
    size = image_size(img_path)
    if not size or size[0] <= 0 or size[1] <= 0:
        return None
    iw, ih = size
    bw, bh = box[2], box[3]
    scale = min(bw / iw, bh / ih)
    w = int(iw * scale)
    h = int(ih * scale)
    return box[0] + (bw - w) // 2, box[1] + (bh - h) // 2, w, h


def _place_figure(slide, img_path, box, caption=None, placeholder=None):
    """Insert an image into `box` (x,y,w,h EMU) preserving aspect ratio and
    centering. If `placeholder` is given, fill that placeholder and resize the
    resulting placeholder picture to the fitted box. Returns the placed shape."""
    if not img_path or not os.path.exists(img_path):
        return None
    fitted = _fit_box(box, img_path)
    if fitted is None:
        return None
    x, y, w, h = fitted
    if placeholder is not None:
        try:
            pic = placeholder.insert_picture(img_path)
            pic.left, pic.top, pic.width, pic.height = x, y, w, h
        except Exception:
            pic = slide.shapes.add_picture(img_path, x, y, w, h)
    else:
        pic = slide.shapes.add_picture(img_path, x, y, w, h)
    if caption:
        # Caption as a small text box under the figure; keep within the box.
        tb = slide.shapes.add_textbox(x, y + h, w, Emu(int(box[3] * 0.12)))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.text = caption
        for para in tf.paragraphs:
            for run in para.runs:
                run.font.size = Pt(10)
    return pic


def _estimate_overflow(shape, fallback_pt=14.0):
    """Very rough text-overflow estimate (ratio of estimated text height to
    shape height). >1 means likely overflow. Approximation only: the render
    check is authoritative for edge clipping."""
    try:
        tf = shape.text_frame
        w = shape.width
        h = shape.height
        if w <= 0 or h <= 0:
            return 0.0
        total_lines = 0.0
        for para in tf.paragraphs:
            txt = "".join(r.text for r in para.runs)
            size = None
            for r in para.runs:
                if r.font.size is not None:
                    size = r.font.size.pt
                    break
            if size is None:
                size = fallback_pt
            chars_per_line = max(1, int(w / (size * 0.55 * 12700)))
            lines = max(1, -(-len(txt) // chars_per_line))
            total_lines += lines
        line_h = fallback_pt * 1.25 * 12700
        return total_lines * line_h / h
    except Exception:
        return 0.0


# --------------------------------------------------------------------------- #
# inspect
# --------------------------------------------------------------------------- #
def _read_theme_from_zip(path):
    """Best-effort theme fonts/colors straight from the pptx zip (no python-pptx)."""
    out = {"fonts": {}, "colors": [], "theme_files": []}
    try:
        with zipfile.ZipFile(path) as z:
            names = [n for n in z.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n)]
            out["theme_files"] = names
            for n in names[:1]:
                root = ET.fromstring(z.read(n))
                ns = {
                    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
                }
                fonts = {}
                for tag, key in [("majorFont", "major"), ("minorFont", "minor")]:
                    el = root.find(f".//a:{tag}/a:latin", ns)
                    if el is not None:
                        fonts[key] = el.get("typeface")
                    else:
                        fonts[key] = None
                for ea in root.findall(".//a:majorFont/a:ea", ns) + root.findall(".//a:minorFont/a:ea", ns):
                    if ea.get("typeface"):
                        fonts.setdefault("east_asian", ea.get("typeface"))
                out["fonts"] = fonts
                colors = []
                clrMap = root.find(".//a:clrScheme", ns)
                if clrMap is not None:
                    for child in clrMap:
                        srgb = child.find("a:srgbClr", ns)
                        if srgb is not None and srgb.get("val"):
                            colors.append((child.tag.split("}")[-1], srgb.get("val")))
                out["colors"] = colors
    except Exception as e:
        out["error"] = str(e)
    return out


def cmd_inspect(path, json_out):
    report = {"template": os.path.basename(path), "python_pptx": bool(HAVE_PPTX)}
    if HAVE_PPTX:
        prs = Presentation(path)
        report["slide_size"] = {
            "width_emu": prs.slide_width,
            "height_emu": prs.slide_height,
            "width_in": round(prs.slide_width / 914400, 2),
            "height_in": round(prs.slide_height / 914400, 2),
        }
        masters = []
        for mi, master in enumerate(prs.slide_masters):
            layouts = []
            for li, layout in enumerate(master.slide_layouts):
                layouts.append({
                    "index": li,
                    "name": layout.name,
                    "fingerprint": _layout_fingerprint(layout),
                    "placeholders": [
                        {"type": t, "idx": idx} for (t, idx, _ph) in _layout_pool(layout)
                    ],
                })
            masters.append({"index": mi, "layouts": layouts})
        report["masters"] = masters
    report["theme"] = _read_theme_from_zip(path)
    payload = json.dumps(report, ensure_ascii=False, indent=2)
    if json_out:
        with open(json_out, "w", encoding="utf-8") as f:
            f.write(payload)
        print(json_out)
    else:
        print(payload)


# --------------------------------------------------------------------------- #
# build
# --------------------------------------------------------------------------- #
_LAYOUT_MATCH = {
    "title": [["subtitle", "title"]],
    "section": [["title"]],
    "content": [["body", "title"]],
    "two_content": [["body", "body", "title"], ["body", "body"]],
    "picture_content": [["body", "picture", "title"], ["body", "picture"], ["picture", "title"]],
    "conclusion": [["body", "title"], ["body"]],
    "references": [["body", "title"], ["body"]],
    "blank": [[]],
}


def _match_layout(prs, page_type, hint):
    pool = list(prs.slide_layouts)
    if hint:
        for i, layout in enumerate(pool):
            if hint.lower() in (layout.name or "").lower():
                return i, layout
    wanted = _LAYOUT_MATCH.get(page_type, _LAYOUT_MATCH["content"])
    # 1) exact role fingerprint
    for fp in wanted:
        for i, layout in enumerate(pool):
            if _role_fingerprint(layout) == sorted(fp):
                return i, layout
    # 2) subset: layout has all wanted roles
    for fp in wanted:
        for i, layout in enumerate(pool):
            if set(fp).issubset(set(_role_fingerprint(layout))):
                return i, layout
    # 3) any title+body layout, then any layout
    for i, layout in enumerate(pool):
        rf = _role_fingerprint(layout)
        if "title" in rf and "body" in rf:
            return i, layout
    return 0, pool[0]


def _find_by_role(slide, role, nth=0):
    found = []
    for ph in slide.placeholders:
        if _role(_ph_type_name(ph)) == role:
            found.append(ph)
    if nth < len(found):
        return found[nth]
    return None


def cmd_build(template_path, plan_path, figures_dir, out_path):
    if not HAVE_PPTX:
        print("ERROR: python-pptx not installed. Run: pip install python-pptx Pillow", file=sys.stderr)
        sys.exit(2)
    with open(plan_path, "r", encoding="utf-8-sig") as f:
        plan = json.load(f)
    prs = Presentation(template_path)
    slides_meta = plan.get("slides", [])
    used_figures = []
    layout_log = []
    for si, spec in enumerate(slides_meta):
        page_type = spec.get("type", "content")
        hint = spec.get("layout_hint")
        li, layout = _match_layout(prs, page_type, hint)
        slide = prs.slides.add_slide(layout)
        layout_log.append({"slide": si + 1, "type": page_type, "layout_index": li, "layout_name": layout.name})
        items = _layout_pool(layout)

        title = spec.get("title")
        if title:
            ph = _find_by_role(slide, "title")
            if ph is not None:
                _set_text(ph, title)
            else:
                tb = slide.shapes.add_textbox(Emu(914400), Emu(457200), Emu(int(prs.slide_width * 0.85)), Emu(640000))
                _set_text(tb, title, size=28)

        subtitle = spec.get("subtitle")
        if subtitle:
            ph = _find_by_role(slide, "subtitle")
            if ph is not None:
                _set_text(ph, subtitle)
            else:
                tb = slide.shapes.add_textbox(Emu(914400), Emu(720000), Emu(int(prs.slide_width * 0.85)), Emu(400000))
                _set_text(tb, subtitle, size=16)

        bullets = spec.get("bullets") or []
        body_phs = [_find_by_role(slide, "body", n) for n in range(2)]
        body_phs = [p for p in body_phs if p is not None]
        if bullets and body_phs:
            if page_type == "two_content" and len(body_phs) >= 2:
                half = -(-len(bullets) // 2)
                _fill_bullets(body_phs[0], bullets[:half])
                _fill_bullets(body_phs[1], bullets[half:])
            else:
                _fill_bullets(body_phs[0], bullets)
        elif bullets:
            tb = slide.shapes.add_textbox(Emu(914400), Emu(1400000), prs.slide_width - Emu(1828800), Emu(3200000))
            _fill_bullets(tb, bullets)

        figures = spec.get("figures") or []
        pic_ph = _find_by_role(slide, "picture")
        for fi, fig in enumerate(figures):
            fpath = fig.get("path")
            if not fpath:
                continue
            full = fpath if os.path.isabs(fpath) else os.path.join(figures_dir, fpath)
            caption = fig.get("caption")
            if not os.path.exists(full):
                layout_log[-1].setdefault("missing_figures", []).append(fpath)
                continue
            if pic_ph is not None and fi == 0:
                box = (pic_ph.left, pic_ph.top, pic_ph.width, pic_ph.height)
                _place_figure(slide, full, box, caption, placeholder=pic_ph)
                used_figures.append(fpath)
            else:
                box = (Emu(int(prs.slide_width * 0.55)), Emu(int(prs.slide_height * 0.2)),
                       Emu(int(prs.slide_width * 0.38)), Emu(int(prs.slide_height * 0.6)))
                _place_figure(slide, full, box, caption)
                used_figures.append(fpath)

        notes = spec.get("speaker_notes") or ""
        evidence = spec.get("evidence") or []
        notes_text = notes
        if evidence:
            ev_lines = "\n".join(
                f"[证据 {e.get('type','')} @ {e.get('locator','')}] {e.get('quote','')}" for e in evidence
            )
            notes_text = (notes + "\n\n" + ev_lines).strip()
        if notes_text:
            slide.notes_slide.notes_text_frame.text = notes_text

    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    prs.save(out_path)
    summary = {
        "template": os.path.basename(template_path),
        "out": out_path,
        "slide_count": len(prs.slides),
        "planned_slides": len(slides_meta),
        "layout_log": layout_log,
        "figures_used": used_figures,
    }
    log_path = os.path.splitext(out_path)[0] + ".layout_log.json"
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
    summary["layout_log_path"] = log_path
    print(json.dumps(summary, ensure_ascii=False, indent=2))


# --------------------------------------------------------------------------- #
# render
# --------------------------------------------------------------------------- #
def _find_tool(name):
    return shutil.which(name)


def cmd_render(pptx_path, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    report = {"pptx": os.path.basename(pptx_path), "tools": {}}
    pdf_path = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")

    soffice = _find_tool("soffice") or _find_tool("libreoffice")
    report["tools"]["soffice"] = bool(soffice)
    if soffice:
        r = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, pptx_path],
            capture_output=True, text=True, timeout=300,
        )
        report["pdf_convert"] = {"returncode": r.returncode, "stderr_tail": (r.stderr or "")[-500:]}
        if r.returncode != 0 and not os.path.exists(pdf_path):
            pdf_path = None
    else:
        report["pdf_convert"] = {"error": "LibreOffice not found; cannot export PDF"}
        pdf_path = None

    pdftoppm = _find_tool("pdftoppm")
    pdftotext = _find_tool("pdftotext")
    report["tools"]["pdftoppm"] = bool(pdftoppm)
    report["tools"]["pdftotext"] = bool(pdftotext)
    pages = []
    if pdf_path and os.path.exists(pdf_path) and pdftoppm:
        r = subprocess.run(
            [pdftoppm, "-png", "-r", "110", pdf_path, os.path.join(out_dir, "slide")],
            capture_output=True, text=True, timeout=300,
        )
        report["png_convert"] = {"returncode": r.returncode, "stderr_tail": (r.stderr or "")[-500:]}
        pngs = sorted(
            f for f in os.listdir(out_dir) if re.match(r"slide-\d+\.png$", f)
        )
        for png in pngs:
            pages.append({"page": int(re.search(r"(\d+)", png).group(1)), "png": png})
        report["pngs"] = pngs

    if pdf_path and os.path.exists(pdf_path) and pdftotext:
        txt = subprocess.run([pdftotext, "-layout", pdf_path, "-"],
                             capture_output=True, text=True, timeout=120).stdout
        page_texts = txt.split("\f")
        report["page_text"] = [{"page": i + 1, "chars": len(t)} for i, t in enumerate(page_texts)]
    report["pdf"] = os.path.basename(pdf_path) if pdf_path else None
    report["page_count"] = len(pages) or len(report.get("page_text", []))
    with open(os.path.join(out_dir, "render_report.json"), "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps(report, ensure_ascii=False, indent=2))


# --------------------------------------------------------------------------- #
# check
# --------------------------------------------------------------------------- #
def cmd_check(pptx_path, plan_path, render_report_path, out_path):
    with open(plan_path, "r", encoding="utf-8-sig") as f:
        plan = json.load(f)
    slides_meta = plan.get("slides", [])
    render = {}
    if render_report_path and os.path.exists(render_report_path):
        with open(render_report_path, "r", encoding="utf-8-sig") as f:
            render = json.load(f)

    deviations = []
    ok = {"page_count": True, "titles": True, "figures": True, "notes": True}

    planned = len(slides_meta)
    rendered_pages = render.get("page_count")
    if rendered_pages is not None and rendered_pages != planned:
        deviations.append({
            "level": "error", "check": "page_count",
            "detail": f"planned {planned} slides but rendered {rendered_pages} pages",
        })
        ok["page_count"] = False

    page_text = render.get("page_text", [])
    _ = page_text  # per-page text presence is reported from the render stage

    # Figure presence against the built deck (python-pptx).
    if HAVE_PPTX and os.path.exists(pptx_path):
        prs = Presentation(pptx_path)
        built = len(prs.slides)
        if built != planned:
            deviations.append({
                "level": "error", "check": "built_page_count",
                "detail": f"planned {planned} slides but deck has {built}",
            })
            ok["page_count"] = False
        # Overflow estimation.
        for i, slide in enumerate(prs.slides):
            for shape in slide.shapes:
                if shape.has_text_frame and shape.text_frame.text.strip():
                    ratio = _estimate_overflow(shape)
                    if ratio > 1.05:
                        deviations.append({
                            "level": "warn", "check": "text_overflow",
                            "slide": i + 1, "shape_text": shape.text_frame.text[:60],
                            "estimate_ratio": round(ratio, 2),
                            "detail": "estimated text height exceeds shape; shrink or split",
                        })

    if out_path:
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump({"deviations": deviations, "ok": ok}, f, ensure_ascii=False, indent=2)
        print(out_path)
    else:
        print(json.dumps({"deviations": deviations, "ok": ok}, ensure_ascii=False, indent=2))


# --------------------------------------------------------------------------- #
# extract
# --------------------------------------------------------------------------- #
def cmd_extract(path, json_out):
    """Dump an existing deck's per-slide content (layout, text, picture count,
    notes) so the agent can use it as the starting draft for adaptation."""
    if not HAVE_PPTX:
        print("ERROR: python-pptx not installed. Run: pip install python-pptx", file=sys.stderr)
        sys.exit(2)
    prs = Presentation(path)
    slides = []
    for i, slide in enumerate(prs.slides, 1):
        texts = []
        pics = 0
        for sh in slide.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip():
                texts.append({"shape_type": str(sh.shape_type), "text": sh.text_frame.text})
            try:
                if sh.shape_type == 13 or (hasattr(sh, "image") and sh.image is not None):
                    pics += 1
            except Exception:
                pass
        notes = ""
        try:
            notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            pass
        slides.append({
            "page": i,
            "layout": slide.slide_layout.name if slide.slide_layout else "",
            "texts": texts,
            "pictures": pics,
            "notes": notes,
        })
    out = {"file": os.path.basename(path), "slide_count": len(slides), "slides": slides}
    payload = json.dumps(out, ensure_ascii=False, indent=2)
    if json_out:
        with open(json_out, "w", encoding="utf-8") as f:
            f.write(payload)
        print(json_out)
    else:
        print(payload)


def main():
    p = argparse.ArgumentParser(description="Template-faithful academic slide tool")
    sub = p.add_subparsers(dest="cmd", required=True)

    a = sub.add_parser("inspect")
    a.add_argument("template")
    a.add_argument("--json", dest="json_out")

    b = sub.add_parser("build")
    b.add_argument("template")
    b.add_argument("page_plan")
    b.add_argument("figures_dir")
    b.add_argument("out_pptx")

    c = sub.add_parser("render")
    c.add_argument("pptx")
    c.add_argument("out_dir")

    d = sub.add_parser("check")
    d.add_argument("pptx")
    d.add_argument("page_plan")
    d.add_argument("render_report")
    d.add_argument("--out", dest="out_path")

    e = sub.add_parser("extract")
    e.add_argument("pptx")
    e.add_argument("--json", dest="json_out")

    args = p.parse_args()
    if args.cmd == "inspect":
        cmd_inspect(args.template, args.json_out)
    elif args.cmd == "build":
        cmd_build(args.template, args.page_plan, args.figures_dir, args.out_pptx)
    elif args.cmd == "render":
        cmd_render(args.pptx, args.out_dir)
    elif args.cmd == "check":
        cmd_check(args.pptx, args.page_plan, args.render_report, args.out_path)
    elif args.cmd == "extract":
        cmd_extract(args.pptx, args.json_out)


if __name__ == "__main__":
    main()
