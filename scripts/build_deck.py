#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_deck.py — 按 plan.json 构建/编辑可编辑演示稿。

构建模式: 打开模板 target-template.pptx, 为每页选择最匹配版式, 填充标题/主张/要点/
图(真实文件)/演讲备注; 仅使用模板占位符与主题, 不改母版; 估算文本溢出时自动缩字号。
编辑模式: 打开起始 deck, 仅对 edit_ops 指定的页执行修改, 其余页保持原样。
版本管理: 覆盖前把上一版 presentation.pptx 存入 versions/; 写 change_record.json。
无 python-pptx 时调用 pptx_nolib.py 纯 XML 兜底(降级会在记录中注明)。

输出: output/presentation.pptx, work/presentation.pptx, output/content_map.json,
      work/change_record.json, work/build_log.json
用法: python3 build_deck.py [--work DIR] [--plan PATH]
"""
import copy
import datetime
import json
import os
import re
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import skill_lib as L

INP, WORK, OUT = L.default_roots()
logger = None

LAYOUT_BONUS = {
    "title": {"title slide": 6, "标题": 6, "title": 4},
    "section": {"section": 6, "节": 6},
}
PIC_TYPES = {"PICTURE", "PICTURE (13)"}


def layout_score(layout, role, has_fig, has_bullets):
    name = (layout.get("name") or "").lower()
    ph_types = [str(p.get("type", "")).upper() for p in layout.get("placeholders", [])]
    has_title = any("TITLE" in t and "VERTICAL" not in t for t in ph_types)
    has_body = any(t.startswith(("BODY", "OBJECT")) for t in ph_types)
    has_pic = any(t.startswith("PICTURE") for t in ph_types)
    score = 0
    if has_title:
        score += 3
    if has_body:
        score += 4
    if has_bullets and "title and content" in name:
        score += 2
    if has_fig and not has_bullets:
        if has_pic and "picture with caption" in name:
            score += 6
        if "blank" in name or "title only" in name:
            score += 3
    for key, bonus in LAYOUT_BONUS.get(role, {}).items():
        if key in name:
            score += bonus
    if role in ("appendix", "thankyou") and "blank" in name:
        score += 2
    return score


def choose_layout(prs, role, has_fig, has_bullets):
    best, best_score = 0, -1
    for i, lay in enumerate(prs.slide_layouts):
        info = {"name": lay.name or "", "placeholders": [
            {"type": str(p.placeholder_format.type), "idx": p.placeholder_format.idx}
            for p in lay.placeholders]}
        s = layout_score(info, role, has_fig, has_bullets)
        if s > best_score:
            best, best_score = i, s
    return best


def find_ph(slide, idx=None, types=()):
    """按 idx 或类型找占位符 shape。"""
    for sh in list(slide.placeholders):
        pf = sh.placeholder_format
        if idx is not None and pf.idx == idx:
            return sh
        if types and pf.type in types:
            return sh
    return None


def set_title(slide, text):
    """设置标题占位符文本, 并按占位符盒尺寸自适应字号(防止与正文重叠)。"""
    ph = None
    if slide.shapes.title is not None:
        ph = slide.shapes.title
    else:
        ph = find_ph(slide, types=("TITLE", "CENTER_TITLE", "CENTER TITLE"))
    if ph is None:
        return False
    from pptx.util import Pt
    tf = ph.text_frame
    tf.word_wrap = True
    tf.clear()
    tf.text = text
    box_w, box_h = L.emu_to_in(ph.width), L.emu_to_in(ph.height)
    if box_h <= 0:
        box_w, box_h = 9.0, 1.2
    pt, _, fits = L.pick_font_size([text], 32, box_w, box_h, min_pt=18)
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(pt)
    return True


def fill_body(slide, claim, bullets, start_pt=16, min_pt=10):
    """填充主张(加粗)+要点; 估算溢出时降字号。返回记录。"""
    ph = (find_ph(slide, types=("BODY", "OBJECT", "SUBTITLE")) or find_ph(slide, idx=1))
    if ph is None:
        return {"body": False, "reason": "no body placeholder"}
    from pptx.util import Pt
    tf = ph.text_frame
    tf.word_wrap = True
    tf.clear()
    box_w, box_h = L.emu_to_in(ph.width), L.emu_to_in(ph.height)
    paras = []
    if claim:
        paras.append(("claim", claim))
    for b in bullets:
        txt = str(b.get("text") or "")
        if b.get("derived"):
            txt += "  [推算: %s]" % str(b.get("basis") or "依据见证据")
        paras.append(("bullet", txt))
    texts = [t for _, t in paras]
    pt, est_h, fits = L.pick_font_size(texts, start_pt, box_w, box_h, min_pt=min_pt)
    for kind, txt in paras:
        p = tf.paragraphs[0] if (kind == "claim" and not tf.paragraphs[0].runs and
                                 not tf.paragraphs[0].text) else tf.add_paragraph()
        p.text = txt
        p.level = 0
        for r in p.runs:
            r.font.size = Pt(pt + 2 if kind == "claim" else pt)
            if kind == "claim":
                r.font.bold = True
    rec = {"body": True, "font_pt": pt, "est_h_in": round(est_h, 2),
           "box_h_in": box_h, "fits": fits, "paras": len(paras)}
    if not fits:
        rec["note"] = "text still may overflow at min size; consider trimming"
    return rec


def insert_pic_placeholder(slide, base, pic_ph, fspec, prs_w, prs_h):
    """把图插入图片占位符(保持纵横比, 居中), 图注写入相邻文字占位符(有 claim 时加粗置顶)。"""
    from pptx.util import Inches, Pt, Emu
    try:
        pic = pic_ph.insert_picture(base)
    except Exception as e:
        return {"figure": False, "reason": "insert_picture failed: %s" % str(e)[:80]}
    from PIL import Image
    im = Image.open(base)
    iw, ih = im.size
    ar = iw / ih if ih else 1.0
    ph_w, ph_h = L.emu_to_in(pic_ph.width), L.emu_to_in(pic_ph.height)
    w = min(ph_w, ph_h * ar)
    h = w / ar
    pic.width = Emu(int(w * 914400))
    pic.height = Emu(int(h * 914400))
    pic.left = pic_ph.left + Emu(int((ph_w - w) * 914400 / 2))
    pic.top = pic_ph.top + Emu(int((ph_h - h) * 914400 / 2))
    cap_ph = find_ph(slide, types=("BODY", "OBJECT"))
    cap = str(fspec.get("caption") or "").strip()
    label = str(fspec.get("source_label") or "").strip()
    caption_line = (label + ". " + cap) if (label and cap and not cap.startswith(label)) else (cap or label)
    claim = str(fspec.get("claim") or "").strip()
    if cap_ph is not None and (caption_line or claim):
        tf = cap_ph.text_frame
        tf.word_wrap = True
        tf.clear()
        first = True
        for txt, bold in ((claim, True), (caption_line, False)):
            if not txt:
                continue
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.text = txt
            for r in p.runs:
                r.font.size = Pt(12 if bold else 10)
                if bold:
                    r.font.bold = True
    return {"figure": True, "via": "placeholder", "file": os.path.basename(base),
            "w_in": round(w, 2), "h_in": round(h, 2), "caption": caption_line[:120]}


def add_picture_shape(slide, base, fspec, prs_w, prs_h):
    """以普通形状插入图片(保持纵横比)+逐字图注文本框。"""
    from pptx.util import Inches, Pt
    from PIL import Image
    im = Image.open(base)
    iw, ih = im.size
    ar = iw / ih if ih else 1.0
    pos = (fspec.get("position") or "right")
    max_w = float(fspec.get("max_width_in") or (prs_w * 0.42 if pos == "right" else prs_w * 0.92))
    max_h = float(fspec.get("max_height_in") or prs_h * 0.52)
    w = min(max_w, max_h * ar)
    h = w / ar
    if h > max_h:
        h = max_h
        w = h * ar
    if pos == "right":
        left, top = prs_w - w - 0.35, 1.55
    else:
        left, top = (prs_w - w) / 2, prs_h - h - 0.9
    pic = slide.shapes.add_picture(base, Inches(left), Inches(top), Inches(w), Inches(h))
    cap = str(fspec.get("caption") or "").strip()
    label = str(fspec.get("source_label") or "").strip()
    if cap or label:
        caption_line = (label + ". " + cap) if (label and cap and not cap.startswith(label)) \
            else (cap or label)
        n_lines = L.estimate_lines(caption_line, 10, w)
        cap_h = n_lines * 10 * 1.15 / 72.0 + 0.08
        tb = slide.shapes.add_textbox(Inches(left), Inches(top + h + 0.06),
                                      Inches(w), Inches(cap_h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.text = caption_line
        for r in tf.paragraphs[0].runs:
            r.font.size = Pt(10)
    return {"figure": True, "via": "shape", "file": os.path.basename(base), "w_in": round(w, 2),
            "h_in": round(h, 2), "caption": (cap or label)[:120]}


def shrink_body(slide, ph):
    """按占位符盒尺寸压缩正文段落字号。"""
    from pptx.util import Pt
    if ph is None:
        return False
    tf = ph.text_frame
    if not tf.text.strip():
        return False
    box_w, box_h = L.emu_to_in(ph.width), L.emu_to_in(ph.height)
    cur = []
    for p in tf.paragraphs:
        for r in p.runs:
            if r.font.size:
                cur.append(r.font.size.pt)
    start = max(cur) if cur else 16
    pt, _, fits = L.pick_font_size([p.text for p in tf.paragraphs], start, box_w, box_h)
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(pt)
    return True


def write_notes(slide, notes, sources):
    text = notes.strip()
    if sources:
        text += "\n\n[证据定位]\n" + "\n".join("- %s" % s for s in sources)
    slide.notes_slide.notes_text_frame.text = text


def slide_summary(slide, index):
    texts, pics = [], 0
    for sh in slide.shapes:
        if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
            texts.append(L.short(sh.text_frame.text, 90))
        if "PICTURE" in str(getattr(sh, "shape_type", "")):
            pics += 1
    try:
        nlen = len(slide.notes_slide.notes_text_frame.text)
    except Exception:
        nlen = 0
    return {"index": index, "texts": texts[:10], "pictures": pics, "notes_len": nlen}


def build_new(prs, plan, prepared):
    records = []
    summary = prepared.get("case_summary", {})
    prs_w, prs_h = L.emu_to_in(prs.slide_width), L.emu_to_in(prs.slide_height)
    slides = plan.get("slides", [])
    for s in slides:
        role = str(s.get("role") or "result")
        figs = s.get("figures") or []
        bullets = [b for b in s.get("bullets") or [] if isinstance(b, dict)]
        claim = str(s.get("claim") or "").strip()
        li = choose_layout(prs, role, bool(figs), bool(bullets))
        slide = prs.slides.add_slide(prs.slide_layouts[li])
        t_ok = set_title(slide, str(s.get("title") or "").strip())
        # 图片占位符(仅纯图页使用)
        pic_ph = find_ph(slide, types=("PICTURE",)) if (figs and not bullets) else None
        # 图文页: 图在右时收缩正文占位符宽度
        body_ph = find_ph(slide, types=("BODY", "OBJECT")) or find_ph(slide, idx=1)
        if figs and bullets and body_ph is not None and \
                any((f.get("position") or "right") == "right" for f in figs):
            from pptx.util import Emu
            # 写入 xfrm 时须同时写全 off/cy: python-pptx 生成新 xfrm 会以 0 填充缺失项
            old_w, old_h = body_ph.width, body_ph.height
            old_l, old_t = body_ph.left, body_ph.top
            body_ph.left = old_l
            body_ph.top = old_t
            body_ph.width = max(int(old_w * 0.52), Emu(2743200))
            body_ph.height = old_h
        if pic_ph is not None:
            body_rec = {"body": "skipped", "reason": "figure-only page uses picture placeholder"}
        else:
            body_rec = fill_body(slide, claim, bullets) if (claim or bullets) else \
                {"body": "skipped", "reason": "empty page"}
        fig_recs = []
        for f in figs:
            base = L.resolve_fig_path(f.get("file"), WORK)
            if base is None:
                fig_recs.append({"figure": False, "reason": "file not found: %s" % f.get("file")})
                continue
            fspec = dict(f)
            fspec["claim"] = claim
            if pic_ph is not None:
                fig_recs.append(insert_pic_placeholder(slide, base, pic_ph, fspec, prs_w, prs_h))
            else:
                fig_recs.append(add_picture_shape(slide, base, fspec, prs_w, prs_h))
        sources = ["%s: %s" % (ev.get("locator"), L.short(str(ev.get("anchor") or ""), 100))
                   for ev in (s.get("evidence") or []) if ev.get("locator")]
        write_notes(slide, str(s.get("notes") or ""), sources)
        rec = {"index": s.get("index"), "action": "add_slide",
               "layout_idx": li, "layout": prs.slide_layouts[li].name,
               "role": role, "title_ok": bool(t_ok), "body": body_rec,
               "figures": fig_recs}
        records.append(rec)
        logger.log("built slide %s (%s) layout=%s" % (s.get("index"), role, prs.slide_layouts[li].name))
    return records


def apply_ops(prs, plan, prepared, records):
    """编辑模式: 应用 edit_ops, 未列出的页保持原样。"""
    deck = prepared.get("deck") or {}
    before_map = {s.get("index"): s for s in deck.get("slides", [])}
    prs_w, prs_h = L.emu_to_in(prs.slide_width), L.emu_to_in(prs.slide_height)
    slides_list = list(prs.slides)
    for op in plan.get("edit_ops") or []:
        idx = int(op.get("slide"))
        if idx < 1 or idx > len(slides_list):
            records.append({"slide": idx, "action": "skip", "reason": "index out of range"})
            continue
        slide = slides_list[idx - 1]
        before = before_map.get(idx, {})
        for act in op.get("actions") or []:
            atype = act.get("type") if isinstance(act, dict) else act
            if atype == "set_title":
                ok = set_title(slide, str(act.get("text") or ""))
                records.append({"slide": idx, "action": "set_title", "ok": ok,
                                "before": L.short("".join(t.get("text", "") for t in before.get("texts", [])), 80)})
            elif atype == "set_bullets":
                claim = act.get("claim") or ""
                bullets = act.get("paragraphs") or []
                body_ph = (find_ph(slide, types=("BODY", "OBJECT")) or find_ph(slide, idx=1))
                if body_ph is None:
                    # 无正文占位符: 用最大文本框
                    cand = [sh for sh in slide.shapes
                            if getattr(sh, "has_text_frame", False) and
                            sh.text_frame.text.strip() and sh != slide.shapes.title]
                    body_ph = max(cand, key=lambda sh: sh.height) if cand else None
                if body_ph is not None:
                    from pptx.util import Emu
                    if act.get("shrink_width") and body_ph.width:
                        old_w, old_h = body_ph.width, body_ph.height
                        old_l, old_t = body_ph.left, body_ph.top
                        body_ph.left = old_l
                        body_ph.top = old_t
                        body_ph.width = max(int(old_w * 0.55), Emu(2743200))
                        body_ph.height = old_h
                    rec = fill_body(slide, claim, bullets)
                    records.append({"slide": idx, "action": "set_bullets", "body": rec,
                                    "before": L.short(" | ".join(t.get("text", "") for t in before.get("texts", [])), 120)})
                else:
                    records.append({"slide": idx, "action": "set_bullets", "ok": False,
                                    "reason": "no editable text shape found"})
            elif atype == "set_notes":
                write_notes(slide, str(act.get("text") or ""), act.get("sources") or [])
                records.append({"slide": idx, "action": "set_notes",
                                "before_notes_len": before.get("notes_len")})
            elif atype in ("add_figure", "replace_figure"):
                pics = [sh for sh in slide.shapes if "PICTURE" in str(getattr(sh, "shape_type", ""))]
                if atype == "replace_figure":
                    pidx = int(act.get("index") or 0)
                    if pidx < len(pics):
                        target = pics[pidx]
                        # 删除旧图
                        target._element.getparent().remove(target._element)
                base = L.resolve_fig_path(act.get("file"), WORK)
                if base is None:
                    records.append({"slide": idx, "action": atype, "figure": False,
                                    "reason": "file not found: %s" % act.get("file")})
                else:
                    rec = add_picture_shape(slide, base, act, prs_w, prs_h)
                    records.append({"slide": idx, "action": atype, "figure": rec,
                                    "before_images": len(pics)})
            elif atype == "delete_picture":
                pics = [sh for sh in slide.shapes if "PICTURE" in str(getattr(sh, "shape_type", ""))]
                pidx = int(act.get("index") or 0)
                if pidx < len(pics):
                    pics[pidx]._element.getparent().remove(pics[pidx]._element)
                    records.append({"slide": idx, "action": "delete_picture", "index": pidx})
            elif atype == "shrink_to_fit":
                body_ph = (find_ph(slide, types=("BODY", "OBJECT")) or find_ph(slide, idx=1))
                ok = shrink_body(slide, body_ph)
                records.append({"slide": idx, "action": "shrink_to_fit", "ok": ok})
            elif atype == "keep":
                records.append({"slide": idx, "action": "keep"})
            else:
                records.append({"slide": idx, "action": "unknown", "type": atype})
        after = slide_summary(slide, idx)
        records.append({"slide": idx, "after": after})
        logger.log("edited slide %d (%s)" % (idx, str(op.get("reason") or "")[:80]))
    return records


def build_content_map(plan, work):
    cm = []
    for s in plan.get("slides", []):
        cm.append({
            "slide": s.get("index"), "role": s.get("role"),
            "title": s.get("title"), "claim": s.get("claim"),
            "bullets": [{"text": str(b.get("text") or ""), "source": b.get("source"),
                         "derived": bool(b.get("derived")), "basis": b.get("basis")}
                        for b in (s.get("bullets") or [])],
            "figures": [{"file": f.get("file"), "source_label": f.get("source_label"),
                         "caption": f.get("caption")} for f in (s.get("figures") or [])],
            "evidence": s.get("evidence") or [],
            "notes_len": len(str(s.get("notes") or "")),
            "time_sec": s.get("time_sec"),
        })
    return cm


def version_previous(out_path, work):
    if os.path.isfile(out_path):
        vdir = os.path.join(work, "versions")
        os.makedirs(vdir, exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
        dest = os.path.join(vdir, "v_%s.pptx" % stamp)
        shutil.copy2(out_path, dest)
        return dest
    return None


def main():
    global WORK, logger
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default=WORK)
    ap.add_argument("--plan", default=None)
    ap.add_argument("--output", default=os.path.join(OUT, "presentation.pptx"))
    a = ap.parse_args()
    WORK = a.work
    logger = L.Logger(os.path.join(a.work, "run.log"))

    plan = L.load_json(a.plan or os.path.join(a.work, "plan.json"))
    prepared = L.load_json(os.path.join(a.work, "prepared.json"), {})
    summary = prepared.get("case_summary", {})
    mode = str(plan.get("mode") or summary.get("mode") or "build").lower()

    template = summary.get("template_path")
    deck_path = summary.get("deck_path")
    records = []
    degraded = False
    os.makedirs(OUT, exist_ok=True)

    prev = version_previous(a.output, a.work)
    if mode == "edit" and deck_path and os.path.isfile(deck_path):
        # 起始 deck 归档为 v0(编辑基线)
        vdir = os.path.join(a.work, "versions")
        os.makedirs(vdir, exist_ok=True)
        v0 = os.path.join(vdir, "v0-starting-deck.pptx")
        if not os.path.isfile(v0):
            shutil.copy2(deck_path, v0)
        records.insert(0, {"action": "archive_v0", "file": v0})

    try:
        import pptx  # noqa
        from pptx import Presentation
        if mode == "edit":
            src = deck_path or template
            if not src or not os.path.isfile(src):
                logger.log("edit 模式缺少起始 deck; 退化为按模板新建(记录于 exceptions)")
                mode = "build"
                degraded = True
        if mode == "build":
            if not template or not os.path.isfile(template):
                logger.log("template missing; 使用 python-pptx 内置默认模板(记录于 exceptions)")
                prs = Presentation()
                degraded = True
            else:
                prs = Presentation(template)
            records = build_new(prs, plan, prepared)
        else:
            prs = Presentation(src)
            records = apply_ops(prs, plan, prepared, records)
        prs.save(a.output)
        logger.log("saved %s" % a.output)
    except Exception as e:
        logger.log("python-pptx path failed: %s; trying pptx_nolib fallback" % e)
        import pptx_nolib
        if mode == "edit" and deck_path and os.path.isfile(deck_path):
            records = pptx_nolib.edit_deck(deck_path, plan, prepared, a.output, records, logger)
        else:
            records = pptx_nolib.build_new(template, plan, prepared, a.output, records, logger)
        degraded = True

    # work 副本
    try:
        shutil.copy2(a.output, os.path.join(a.work, "presentation.pptx"))
    except Exception:
        pass

    cm = build_content_map(plan, a.work)
    L.save_json(os.path.join(OUT, "content_map.json"), cm)
    chg = {
        "generated_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "mode": mode,
        "previous_version": prev,
        "degraded_xml_fallback": degraded,
        "records": records,
    }
    if os.path.isfile(os.path.join(a.work, "change_record.json")):
        old = L.load_json(os.path.join(a.work, "change_record.json"), [])
        if isinstance(old, dict):
            old = old.get("history") or [old]
        chg = {"history": (old or []) + [chg], "generated_at": chg["generated_at"]}
    L.save_json(os.path.join(a.work, "change_record.json"), chg)
    L.save_json(os.path.join(a.work, "build_log.json"),
                {"mode": mode, "degraded_xml_fallback": degraded, "records": records})
    print("build_deck done: mode=%s slides=%d degraded=%s" %
          (mode, len(plan.get("slides", [])), degraded))


if __name__ == "__main__":
    main()
