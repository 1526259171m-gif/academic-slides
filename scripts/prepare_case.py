#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prepare_case.py — 解析案例输入与科研材料, 产出结构化工作文件。

输入(自动探测, 默认):
  /input/case.json、material.json、artifacts/slide-workorder.json
  模板 pptx(target-template.pptx 或名字含 template)、起始 deck pptx(编辑模式)
  论文/材料 PDF(实际文件, 无预提取答案层)

输出(/app/work 下):
  case_summary.json   案例约束、路径映射、未识别字段、workorder 摘要
  prepared.json       论文解析、模板解析、起始 deck 解析、可用图表清单
  papers/<id>.txt     论文全文文本(-layout)
  papers/<id>.bbox.txt 词级坐标(-bbox-layout)
  papers/<id>.compact.txt  压缩精读文本(标题/摘要/章节/图表注/含数字句子)
  pages/<id>_pNNN.png 页面栅格
  figs/<id>_<label>.png 图/表区域裁剪(基于图注坐标, 白边自动裁切)
  img/<id>_NNN.png    pdfimages 提取的内嵌位图
  run.log             运行日志

用法: python3 prepare_case.py [--input DIR] [--work DIR]
"""
import glob
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import skill_lib as L

INP, WORK, OUT = L.default_roots()
logger = None


def pick_file(candidates):
    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return None


def find_inputs(inp):
    """在 /input 下递归定位关键文件。"""
    pptx = sorted(glob.glob(os.path.join(inp, "**", "*.pptx"), recursive=True))
    pdfs = sorted(glob.glob(os.path.join(inp, "**", "*.pdf"), recursive=True))
    jsons = sorted(glob.glob(os.path.join(inp, "**", "*.json"), recursive=True))
    # 散装材料(非 PDF 文本)
    materials = []
    for ext in ("*.txt", "*.md", "*.csv"):
        materials += sorted(glob.glob(os.path.join(inp, "**", ext), recursive=True))
    materials = [m for m in materials
                 if not os.path.basename(m).lower().startswith(("case", "material.json", "workorder"))]
    case_file = pick_file([os.path.join(inp, "case.json")] +
                          [j for j in jsons if j.lower().endswith("case.json")] +
                          [j for j in jsons if "/case.json" in j.replace("\\", "/")])
    material_file = pick_file([j for j in jsons if "material" in os.path.basename(j).lower()])
    wo_file = pick_file([j for j in jsons if "workorder" in os.path.basename(j).lower()])
    template = pick_file([p for p in pptx if "template" in os.path.basename(p).lower()])
    deck = pick_file([p for p in pptx if p != template and
                      any(k in os.path.basename(p).lower()
                          for k in ("deck", "starting", "source", "draft", "edit"))])
    if deck is None and len(pptx) == 2 and template:
        deck = pick_file([p for p in pptx if p != template])
    if deck is None and template is None and len(pptx) == 1:
        template = pptx[0]
    return {"case": case_file, "material": material_file, "workorder": wo_file,
            "template": template, "deck": deck, "pdfs": pdfs, "other_pptx": pptx,
            "materials": materials}


def probe_case(case_file, material_file, wo_file):
    """从 case.json 提取约束; 键名按多种同义写法探测。未识别字段原样留档。"""
    summary = {"case_id": None, "mode": None, "slide_count_target": None,
               "duration_min": None, "audience": None, "language": None,
               "title": None, "output_contract": None, "unrecognized": {},
               "template_hint": None, "deck_hint": None, "material_hints": []}
    case = {}
    if case_file:
        try:
            case = L.load_json(case_file)
        except Exception as e:
            summary["unrecognized"]["case.json_parse_error"] = str(e)
    mat = {}
    if material_file:
        try:
            mat = L.load_json(material_file)
        except Exception as e:
            summary["unrecognized"]["material.json_parse_error"] = str(e)
    wo = {}
    if wo_file:
        try:
            wo = L.load_json(wo_file)
        except Exception as e:
            summary["unrecognized"]["workorder_parse_error"] = str(e)

    blob = {}
    if isinstance(case, dict):
        blob.update(case)
    if isinstance(mat, dict):
        blob.update(mat)

    def any_key(*keys):
        for k in keys:
            if k in blob and blob[k] not in (None, ""):
                return blob[k]
        return None

    summary["case_id"] = any_key("case_id", "caseId", "id")
    summary["mode"] = str(any_key("mode", "task_mode", "taskMode", "requested_mode", "operation")) or None
    if summary["mode"]:
        m = summary["mode"].lower()
        summary["mode"] = "edit" if any(k in m for k in ("edit", "modify", "adapt", "update", "revise", "修订", "修改", "编辑")) else "build"
    summary["slide_count_target"] = any_key("slide_count", "slideCount", "total_slides", "totalSlides",
                                            "target_slides", "page_count", "pages", "max_slides", "slide_limit")
    summary["duration_min"] = any_key("duration_min", "durationMin", "duration", "time_min", "minutes", "talk_time_min")
    summary["audience"] = any_key("audience", "target_audience", "targetAudience", "听众", "受众")
    summary["language"] = any_key("language", "lang", "output_language", "slide_language", "语言")
    summary["title"] = any_key("title", "deck_title", "presentation_title", "topic", "主题", "标题")
    summary["output_contract"] = any_key("output_contract", "outputContract", "required_fields")
    if isinstance(summary["output_contract"], list):
        summary["output_contract"] = [str(x) for x in summary["output_contract"]]
    summary["template_hint"] = any_key("template", "template_path", "templatePath", "template_file")
    summary["deck_hint"] = any_key("starting_deck", "startingDeck", "source_deck", "sourceDeck", "deck_path", "input_deck")
    for k in ("materials", "material_files", "material_paths", "sources", "papers", "input_files"):
        v = blob.get(k)
        if isinstance(v, list):
            summary["material_hints"] = [str(x) for x in v]
            break

    known = set()
    for d in (case, mat):
        if isinstance(d, dict):
            known.update(d.keys())
    for k, v in blob.items():
        if k in ("case_id", "caseId", "id", "mode", "task_mode", "taskMode", "requested_mode",
                 "operation", "slide_count", "slideCount", "total_slides", "totalSlides",
                 "target_slides", "page_count", "pages", "max_slides", "slide_limit",
                 "duration_min", "durationMin", "duration", "time_min", "minutes",
                 "talk_time_min", "audience", "target_audience", "targetAudience",
                 "language", "lang", "output_language", "slide_language", "title",
                 "deck_title", "presentation_title", "topic", "output_contract",
                 "outputContract", "required_fields", "template", "template_path",
                 "templatePath", "template_file", "starting_deck", "startingDeck",
                 "source_deck", "sourceDeck", "deck_path", "input_deck", "materials",
                 "material_files", "material_paths", "sources", "papers", "input_files"):
            continue
        s = json.dumps(v, ensure_ascii=False, default=str)
        summary["unrecognized"][k] = (type(v).__name__ + ": " + L.short(s, 200))
    # workorder 原样摘要, 供 Agent 阅读具体编辑要求
    summary["workorder"] = wo if isinstance(wo, (dict, list)) else None
    return summary


# ---------------------------------------------------------------- PDF 解析

CAPTION_RE = re.compile(
    r"^\s*(?:(?P<en>(?:Fig(?:ure)?|Table|Scheme|Tab\.?))\s*\.?\s*(?P<ennum>\d+(?:[.-]\d+)?)"
    r"|(?P<zh>图|表|附图|附表)\s*\.?\s*(?P<zhnum>\d+(?:[.-]\d+)?))\s*[.:：]?\s*(?P<body>.*)$",
    re.I)


def parse_bbox_file(path):
    """解析 pdftotext -bbox-layout 输出的 XML, 返回 blocks 列表。"""
    import xml.etree.ElementTree as ET
    try:
        root = ET.parse(path).getroot()
    except Exception:
        return []
    ns = {"x": "http://www.w3.org/1999/xhtml"}
    blocks = []
    page = 0
    for el in root.iter():
        tag = el.tag.split("}")[-1]
        if tag == "page":
            page += 1
        elif tag == "block":
            try:
                x0, y0 = float(el.get("xMin")), float(el.get("yMin"))
                x1, y1 = float(el.get("xMax")), float(el.get("yMax"))
            except Exception:
                continue
            txt = " ".join(L.norm_ws(t.text or "") for t in el.iter()
                           if t.tag.split("}")[-1] == "word")
            txt = L.norm_ws(txt)
            blocks.append({"page": page, "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                           "text": txt})
    return blocks


def parse_pdf(pdf_path, pid, work, tc):
    """解析单个 PDF: 文本、bbox、页面栅格、内嵌位图、图注与图区裁剪。"""
    rec = {"id": pid, "path": pdf_path, "pages": 0, "text_path": None,
           "bbox_path": None, "page_images": [], "image_files": [], "captions": []}
    pdftotext = tc.get("pdftotext")
    pdftoppm = tc.get("pdftoppm")
    pdfimages = tc.get("pdfimages")
    if pdftotext is None and pdftoppm is None and tc.get("lib_pymupdf") is False:
        logger.log("paper %s: no PDF text tool available" % pid)
        return rec
    os.makedirs(os.path.join(work, "papers"), exist_ok=True)
    os.makedirs(os.path.join(work, "pages"), exist_ok=True)
    os.makedirs(os.path.join(work, "figs"), exist_ok=True)
    os.makedirs(os.path.join(work, "img"), exist_ok=True)

    if pdftotext:
        txt_path = os.path.join(work, "papers", pid + ".txt")
        code, _, _ = L.run([pdftotext, "-layout", "-enc", "UTF-8", pdf_path, txt_path])
        if code == 0:
            rec["text_path"] = txt_path
        bbox_path = os.path.join(work, "papers", pid + ".bbox.txt")
        code, _, _ = L.run([pdftotext, "-bbox-layout", "-enc", "UTF-8", pdf_path, bbox_path])
        if code == 0:
            rec["bbox_path"] = bbox_path
    else:
        # PyMuPDF 兜底: 文本 + 页面栅格
        try:
            import fitz
            doc = fitz.open(pdf_path)
            rec["pages"] = doc.page_count
            txt = "\n".join("\n\n[[PAGE %d]]\n" % (i + 1) + pg.get_text() for i, pg in enumerate(doc))
            txt_path = os.path.join(work, "papers", pid + ".txt")
            with open(txt_path, "w", encoding="utf-8") as f:
                f.write(txt)
            rec["text_path"] = txt_path
            for i in range(doc.page_count):
                png = os.path.join(work, "pages", "%s_p%03d.png" % (pid, i + 1))
                pix = doc[i].get_pixmap(dpi=160)
                pix.save(png)
                rec["page_images"].append(png)
            doc.close()
        except Exception as e:
            logger.log("paper %s: pymupdf fallback failed: %s" % (pid, e))

    if pdftoppm:
        base = os.path.join(work, "pages", pid)
        code, out, err = L.run([pdftoppm, "-png", "-r", "160", pdf_path, base], timeout=600)
        if code == 0:
            rec["page_images"] = sorted(glob.glob(base + "-*.png"))
        else:
            logger.log("pdftoppm failed for %s: %s" % (pid, err[:200]))

    if pdfimages:
        base = os.path.join(work, "img", pid)
        code, out, err = L.run([pdfimages, "-png", "-p", pdf_path, base], timeout=300)
        if code == 0:
            rec["image_files"] = sorted(glob.glob(base + "-*.png"))
        else:
            logger.log("pdfimages failed for %s: %s" % (pid, err[:200]))

    if rec.get("pages") == 0:
        rec["pages"] = len(rec["page_images"]) or None
    build_captions_and_crops(rec, work)
    return rec


def build_captions_and_crops(rec, work):
    """从文本层/bbox 块抽取图/表注; 图注下方为图区、表注下方为表体, 按坐标裁剪并自动裁白边。"""
    txt_path = rec["text_path"]
    blocks = parse_bbox_file(rec["bbox_path"]) if rec.get("bbox_path") else []
    captions = []
    if blocks:
        # 优先用 bbox 块: 块文本即图注全文(多行图注通常合并为一块), 坐标精确
        for bi, b in enumerate(blocks):
            m = CAPTION_RE.match(b["text"])
            if not m:
                continue
            en_key = m.group("en")
            zh_key = m.group("zh")
            num = m.group("ennum") or m.group("zhnum")
            if en_key:
                kind = "Table" if en_key.lower().startswith(("tab", "scheme")) else "Figure"
            else:
                kind = "Table" if zh_key in ("表", "附表") else "Figure"
            merged_text = b["text"]
            if kind == "Figure":
                # 合并同页图注延续行(折行图注; 表体在图注下方, 不合并)
                j = bi + 1
                while j < len(blocks):
                    nxt = blocks[j]
                    if nxt["page"] != b["page"] or CAPTION_RE.match(nxt["text"]):
                        break
                    if not (nxt["y0"] >= b["y1"] - 2 and nxt["y0"] <= b["y1"] + 30):
                        break
                    if not (nxt["x0"] < b["x1"] + 60 and nxt["x1"] > b["x0"] - 60):
                        break
                    merged_text += " " + nxt["text"]
                    j += 1
            captions.append({"label": "%s %s" % (kind, num), "kind": kind,
                             "number": num, "page": b["page"],
                             "text": L.norm_ws(merged_text), "block": b,
                             "crop_file": None, "crop_ok": False})
    elif txt_path and os.path.isfile(txt_path):
        # 无 bbox: 行级合并兜底
        with open(txt_path, "r", encoding="utf-8") as f:
            raw = f.read()
        page_lines = re.split(r"\f", raw)
        for pno, ptext in enumerate(page_lines, start=1):
            lines = ptext.splitlines()
            for i, ln in enumerate(lines):
                m = CAPTION_RE.match(ln)
                if not m:
                    continue
                en_key = m.group("en")
                zh_key = m.group("zh")
                num = m.group("ennum") or m.group("zhnum")
                if en_key:
                    kind = "Table" if en_key.lower().startswith(("tab", "scheme")) else "Figure"
                else:
                    kind = "Table" if zh_key in ("表", "附表") else "Figure"
                body = (m.group("body") or "").strip()
                j = i + 1
                extra = []
                while j < len(lines) and lines[j].strip() and not CAPTION_RE.match(lines[j]):
                    if re.match(r"^\s*\d+(\.\d+)*\s+[A-Z]", lines[j]):
                        break
                    extra.append(lines[j].strip())
                    if len(" ".join(extra)) > 200 or len(extra) >= 2:
                        break
                    j += 1
                text = (body + " " + " ".join(extra)).strip()
                captions.append({"label": "%s %s" % (kind, num), "kind": kind,
                                 "number": num, "page": pno, "text": L.norm_ws(text),
                                 "crop_file": None, "crop_ok": False})
    rec["captions"] = captions
    # 页面栅格文件名 → 页码
    page_files = {}
    for p in rec["page_images"]:
        base = os.path.basename(p)
        m = re.search(r"(\d+)\s*\.(?:png|jpg|jpeg)$", base)
        if m:
            page_files[int(m.group(1))] = p
    have_pil = True
    try:
        from PIL import Image  # noqa
    except Exception:
        have_pil = False
    if not have_pil or not page_files:
        return
    for cap in captions:
        pg = cap["page"]
        pf = page_files.get(pg)
        if not pf:
            continue
        if cap.get("block"):
            cb = cap["block"]
        else:
            # 行级图注: 在块中回找坐标(优先标签开头匹配)
            cands = [b for b in blocks if b["page"] == pg and b["text"].startswith(cap["label"])]
            if not cands:
                cands = [b for b in blocks if b["page"] == pg and
                         b["text"] and b["text"] in cap["text"][:120]]
            if not cands:
                continue
            cb = min(cands, key=lambda b: b["y0"])
        H = 3.4 * 72
        try:
            img = Image.open(pf)
            k = 160.0 / 72.0
            box = None
            if cap["kind"] == "Table":
                # 表体在图注下方: 带 [cb.y1+2, cb.y1+H], 取首个墨迹簇
                box = cluster_crop(img, cb["y1"] + 2, min(cb["y1"] + H, 841.68), take="first")
                if box is None:
                    box = (cb["x0"], cb["x1"] + 6, cb["y1"] + 2, cb["y1"] + H)
            else:
                # 图区在图注上方: 带 [页顶, cb.y0-3], 取最末墨迹簇(高图不会被截)
                box = cluster_crop(img, 0, cb["y0"] - 3, take="last")
                if box is None:
                    box = (cb["x0"], cb["x1"] + 6, max(0, cb["y0"] - H), cb["y0"])
            # box 为 pt 坐标 → px
            px = tuple(int(v * k) for v in box)
            l, t, r, b = (max(0, min(px[0], img.width)), max(0, min(px[2], img.height)),
                          max(0, min(px[1], img.width)), max(0, min(px[3], img.height)))
            if r > l + 20 and b > t + 20:
                crop = img.crop((l, t, r, b))
                crop = auto_trim(crop)
                if crop and crop.width > 30 and crop.height > 20:
                    out = os.path.join(work, "figs",
                                       "%s_%s_%s_p%d.png" % (rec["id"], cap["kind"].lower(),
                                                             cap["number"].replace(".", "-"), pg))
                    crop.save(out)
                    cap["crop_file"] = out
                    cap["crop_ok"] = True
        except Exception as e:
            logger.log("crop failed %s: %s" % (cap["label"], e))


def cluster_crop(img, y0_pt, y1_pt, take="last", tol=12, gap_pt=30, margin=5, scale=160.0 / 72.0):
    """在页面渲染图的 [y0_pt, y1_pt] 行带内做墨迹行/列聚类, 返回主体内容盒 (l,r,t,b) pt。
    take: 'last'=距图注最近的行簇(图), 'first'=距表注最近的行簇(表体)。
    行簇合并阈值 30pt(合并折行); 列簇合并阈值 10pt(合并词间距/柱间距, 但不跨栏合并)。"""
    try:
        import numpy as np
    except Exception:
        return None
    h0 = int(max(0, y0_pt * scale))
    h1 = int(min(img.height, y1_pt * scale))
    if h1 - h0 < 10:
        return None
    rgb = img.convert("RGB")
    bg = rgb.getpixel((2, 2))
    arr = np.asarray(rgb, dtype=np.int16)[h0:h1, :, :]
    diff = np.abs(arr - np.asarray(bg, dtype=np.int16)).sum(axis=2)
    ink = diff > tol * 3
    rowsum = ink.any(axis=1)
    gap_px = int(gap_pt * scale)
    col_gap_px = int(10 * scale)
    # 行聚类(合并小间隙)
    clusters = []
    start = None
    for i, v in enumerate(rowsum):
        if v and start is None:
            start = i
        elif not v and start is not None:
            clusters.append([start, i])
            start = None
    if start is not None:
        clusters.append([start, len(rowsum)])
    merged = []
    for c in clusters:
        if merged and c[0] - merged[-1][1] <= gap_px:
            merged[-1][1] = c[1]
        else:
            merged.append(list(c))
    if not merged:
        return None
    band = merged[-1] if take == "last" else merged[0]
    r0, r1 = band
    # 列聚类(限定在该行带内), 先按 gap_px 合并相邻列簇(词间距/柱间距), 再取墨量最大者
    colsum = ink[r0:r1, :].any(axis=0)
    cclusters = []
    start = None
    for i, v in enumerate(colsum):
        if v and start is None:
            start = i
        elif not v and start is not None:
            cclusters.append([start, i])
            start = None
    if start is not None:
        cclusters.append([start, len(colsum)])
    cmerged = []
    for c in cclusters:
        if cmerged and c[0] - cmerged[-1][1] <= col_gap_px:
            cmerged[-1][1] = c[1]
        else:
            cmerged.append(list(c))
    if not cmerged:
        return None
    best = max(cmerged, key=lambda c: int(ink[r0:r1, c[0]:c[1]].sum()))
    c0, c1 = best
    l = (c0 - margin) / scale
    r = (c1 + margin) / scale
    t = (h0 + r0 - margin) / scale
    b = (h0 + r1 + margin) / scale
    return (l, r, t, b)


def auto_trim(img, tol=12, margin=4):
    """按四角背景色裁掉白边(容忍轻微扫描噪声), 留少量边距。"""
    try:
        from PIL import ImageChops
        bg = img.convert("RGB").getpixel((2, 2))
        diff = ImageChops.difference(img.convert("RGB"), Image.new("RGB", img.size, bg))
        bbox = diff.point(lambda p: 255 if p > tol else 0).getbbox()
        if not bbox:
            return None
        l, t, r, b = bbox
        l, t = max(0, l - margin), max(0, t - margin)
        r, b = min(img.width, r + margin), min(img.height, b + margin)
        return img.crop((l, t, r, b))
    except Exception:
        return img


# ---------------------------------------------------------------- 压缩文本

HEADING_RE = re.compile(
    r"^\s*(\d+(?:\.\d+){0,3}\s+[A-Z][A-Za-z ,\-&:/()']{2,60}|"
    r"(?:Abstract|Introduction|Methods?|Materials? and Methods|Results?|Discussion|"
    r"Conclusion|Conclusions|References|Appendix|Acknowledgments?|Related Work|"
    r"摘要|引言|绪论|方法|材料与方法|结果|讨论|结论|参考文献|附录|致谢)\s*[:：]?)$",
    re.I)

STOP_HEADS = {"abstract", "introduction", "method", "methods", "materials and methods",
              "result", "results", "discussion", "conclusion", "conclusions",
              "references", "appendix", "acknowledgment", "acknowledgements", "related work"}


def build_compact(rec, work):
    """生成 ≤4000 字符的压缩精读文本(标题/摘要/章节/图注/关键数字句)。"""
    if not rec.get("text_path"):
        return None
    with open(rec["text_path"], "r", encoding="utf-8") as f:
        raw = f.read()
    pages = re.split(r"\f", raw)
    lines_all = []
    for pno, ptext in enumerate(pages, 1):
        for ln in ptext.splitlines():
            s = ln.strip()
            if s:
                lines_all.append((pno, s))
    out = ["===== paper %s =====" % rec["id"]]
    out.append("PATH: %s | pages: %s" % (rec["path"], rec.get("pages") or "?"))
    # 标题: 第一页前 3 个非空长行
    title_cand = [s for pno, s in lines_all if pno == 1 and len(s) > 20]
    if title_cand:
        out.append("TITLE: " + " ".join(title_cand[:2]))
    # 摘要
    try:
        ai = next(i for i, (pno, s) in enumerate(lines_all) if s.lower() == "abstract" or s == "摘要")
        ab = []
        for pno, s in lines_all[ai + 1: ai + 30]:
            if HEADING_RE.match(s) or s.lower() == "introduction":
                break
            ab.append(s)
        if ab:
            out.append("ABSTRACT: " + " ".join(ab)[:1500])
    except StopIteration:
        pass
    # 章节
    heads = []
    for pno, s in lines_all:
        if HEADING_RE.match(s) and s.lower().rstrip(":") not in STOP_HEADS:
            heads.append("p%d %s" % (pno, s))
    if heads:
        out.append("SECTIONS: " + " | ".join(heads[:40]))
    # 图注/表注(原文, 完整)
    if rec["captions"]:
        out.append("FIGURES/TABLES:")
        for c in rec["captions"]:
            txt = c["text"]
            # 去重复的标签前缀(块级提取时文本已含 "Figure N. ")
            pref = c["label"] + ". "
            if txt.startswith(pref):
                txt = txt[len(pref):]
            pref2 = c["label"] + " "
            if txt.startswith(pref2):
                txt = txt[len(pref2):]
            out.append("  %s (p%s): %s" % (c["label"], c["page"], txt))
    # 关键数字句(摘要与结论优先 + 含数字句子)
    num_sents = []
    seen = set()
    for pno, s in lines_all:
        if len(s) < 30 or len(s) > 300:
            continue
        if not re.search(r"\d", s):
            continue
        key = L.norm_for_match(s)[:80]
        if key in seen:
            continue
        seen.add(key)
        num_sents.append((pno, s))
    if num_sents:
        out.append("KEY NUMERIC SENTENCES (page: sentence):")
        shown = 0
        for pno, s in num_sents:
            out.append("  p%d: %s" % (pno, s))
            shown += 1
            if shown >= 45:
                out.append("  ... (%d more omitted; read papers/%s.txt for full text)" %
                           (len(num_sents) - shown, rec["id"]))
                break
    compact = os.path.join(work, "papers", rec["id"] + ".compact.txt")
    with open(compact, "w", encoding="utf-8") as f:
        f.write("\n".join(out))
    return compact


# ---------------------------------------------------------------- PPTX 解析

def parse_pptx(path, kind, work):
    """解析模板或起始 deck 的版式/主题/页面结构。无 python-pptx 时用 XML 兜底。"""
    info = {"path": path, "kind": kind}
    try:
        import pptx
        from pptx import Presentation
        prs = Presentation(path)
        info["slide_size_in"] = [round(prs.slide_width / 914400, 3), round(prs.slide_height / 914400, 3)]
        layouts = []
        for i, lay in enumerate(prs.slide_layouts):
            phs = []
            for ph in lay.placeholders:
                phs.append({"idx": ph.placeholder_format.idx,
                            "type": str(ph.placeholder_format.type),
                            "name": ph.name or "",
                            "x": L.emu_to_in(ph.left or 0), "y": L.emu_to_in(ph.top or 0),
                            "w": L.emu_to_in(ph.width or 0), "h": L.emu_to_in(ph.height or 0)})
            layouts.append({"idx": i, "name": lay.name or "Layout %d" % i, "placeholders": phs})
        info["layouts"] = layouts
        info["theme_fonts"] = theme_fonts_xml(path)
        info["theme_colors"] = theme_colors_xml(path)
        if kind == "deck":
            slides = []
            for i, s in enumerate(prs.slides, 1):
                texts, images = [], 0
                for sh in s.shapes:
                    if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                        texts.append({"shape": sh.shape_type.__name__ if hasattr(sh.shape_type, "__name__") else str(sh.shape_type),
                                      "text": L.short(sh.text_frame.text, 160)})
                    if getattr(sh, "shape_type", None) is not None and "PICTURE" in str(sh.shape_type):
                        images += 1
                try:
                    notes = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ""
                except Exception:
                    notes = ""
                slides.append({"index": i, "layout": s.slide_layout.name,
                               "texts": texts[:14], "images": images,
                               "notes_len": len(notes), "notes": L.short(notes, 200)})
            info["slides"] = slides
        return info
    except Exception as e:
        logger.log("%s python-pptx parse failed (%s); trying XML" % (path, e))
        return parse_pptx_xml(path, kind)


def parse_pptx_xml(path, kind):
    """纯 zip+XML 兜底解析(只提取关键结构信息)。"""
    import zipfile
    import xml.etree.ElementTree as ET
    info = {"path": path, "kind": kind, "xml_only": True}
    try:
        z = zipfile.ZipFile(path)
        names = z.namelist()
        sld = sorted(n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n))
        info["slide_count"] = len(sld)
        info["layouts"] = []
        layout_names = sorted(n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n))
        for li, ln in enumerate(layout_names):
            phs = []
            try:
                root = ET.fromstring(z.read(ln))
                ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
                      "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
                for ph in root.iter("{%s}ph" % ns["p"]):
                    off = ph.find("{%s}off" % ns["a"]); ext = ph.find("{%s}ext" % ns["a"])
                    def pct(v):
                        return round(int(v) / 914400, 3) if v is not None else None
                    phs.append({"idx": int(ph.get("idx", -1)), "type": ph.get("type", ""),
                                "x": pct(off.get("x")) if off is not None else None,
                                "y": pct(off.get("y")) if off is not None else None,
                                "w": pct(ext.get("cx")) if ext is not None else None,
                                "h": pct(ext.get("cy")) if ext is not None else None})
            except Exception:
                pass
            info["layouts"].append({"idx": li, "name": os.path.basename(ln), "placeholders": phs})
        info["theme_fonts"] = theme_fonts_xml(path)
        info["theme_colors"] = theme_colors_xml(path)
        if kind == "deck":
            slides = []
            for si, sn in enumerate(sld, 1):
                try:
                    root = ET.fromstring(z.read(sn))
                    texts = []
                    for t in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t"):
                        txt = "".join(t.text or "" for t in list(t.itertext()))
                        if txt.strip():
                            texts.append({"text": L.short(txt, 160)})
                    slides.append({"index": si, "texts": texts[:14], "images": 0})
                except Exception:
                    slides.append({"index": si, "texts": []})
            info["slides"] = slides
        z.close()
    except Exception as e:
        info["parse_error"] = str(e)
    return info


def theme_fonts_xml(path):
    try:
        import zipfile
        import xml.etree.ElementTree as ET
        z = zipfile.ZipFile(path)
        t = [n for n in z.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n)]
        if not t:
            return {}
        root = ET.fromstring(z.read(t[0]))
        out = {}
        for tag in ("majorFont", "minorFont"):
            el = next((e for e in root.iter() if e.tag.endswith(tag)), None)
            if el is not None:
                lat = el.find("{http://schemas.openxmlformats.org/drawingml/2006/main}latin")
                ea = el.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ea")
                out[tag] = {"latin": lat.get("typeface") if lat is not None else None,
                            "ea": ea.get("typeface") if ea is not None else None}
        z.close()
        return out
    except Exception:
        return {}


def theme_colors_xml(path):
    try:
        import zipfile
        import xml.etree.ElementTree as ET
        z = zipfile.ZipFile(path)
        t = [n for n in z.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n)]
        if not t:
            return {}
        root = ET.fromstring(z.read(t[0]))
        out = {}
        for el in root.iter():
            tag = el.tag.split("}")[-1]
            if tag.startswith(("dk", "lt", "accent")) and tag.endswith(("1", "2", "3", "4", "5", "6")):
                v = el.get("val")
                out[tag] = v
                if el.get("lastClr") and tag.endswith("1"):
                    out[tag + ":lastClr"] = el.get("lastClr")
        z.close()
        return out
    except Exception:
        return {}


# ---------------------------------------------------------------- main

def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default=INP)
    ap.add_argument("--work", default=WORK)
    a = ap.parse_args()
    global logger
    logger = L.Logger(os.path.join(a.work, "run.log"))
    os.makedirs(a.work, exist_ok=True)
    logger.log("prepare_case start; input=%s work=%s" % (a.input, a.work))

    found = find_inputs(a.input)
    logger.log("found: %s" % json.dumps(found, ensure_ascii=False, default=str)[:800])
    summary = probe_case(found["case"], found["material"], found["workorder"])

    # 模板与 deck 确定
    template = found["template"] or (summary["template_hint"] and
                                     L.file_exists_abs_or_rel(str(summary["template_hint"]), a.input) and
                                     (os.path.join(a.input, str(summary["template_hint"]))
                                      if not os.path.isabs(str(summary["template_hint"]))
                                      else str(summary["template_hint"])))
    deck = found["deck"] or (summary["deck_hint"] and
                             (os.path.join(a.input, str(summary["deck_hint"]))
                              if not os.path.isabs(str(summary["deck_hint"]))
                              else str(summary["deck_hint"])))
    if template and not os.path.isfile(template):
        template = None
    if deck and not os.path.isfile(deck):
        deck = None
    summary["template_path"] = template
    summary["deck_path"] = deck
    summary["found_files"] = found

    tc = L.toolchain()
    logger.log("toolchain: %s" % json.dumps(tc, ensure_ascii=False, default=str))

    papers = []
    for i, p in enumerate(found["pdfs"], 1):
        if template and os.path.abspath(p) == os.path.abspath(template):
            continue
        rec = parse_pdf(p, "paper%d" % i, a.work, tc)
        if rec.get("text_path"):
            rec["compact_path"] = build_compact(rec, a.work)
        papers.append(rec)
        logger.log("paper%d parsed: pages=%s captions=%d" %
                   (i, rec.get("pages"), len(rec.get("captions", []))))
    # 散装材料(txt/md/csv)作为证据源 materialN
    for i, m in enumerate(found.get("materials") or [], 1):
        try:
            with open(m, "r", encoding="utf-8", errors="replace") as f:
                content = f.read(200000)
        except Exception as e:
            logger.log("material %s read failed: %s" % (m, e))
            continue
        rec = {"id": "material%d" % i, "path": m, "pages": None,
               "text_path": None, "bbox_path": None, "page_images": [],
               "image_files": [], "captions": [],
               "kind": "material"}
        txt_path = os.path.join(a.work, "papers", "material%d.txt" % i)
        with open(txt_path, "w", encoding="utf-8") as f:
            f.write(content)
        rec["text_path"] = txt_path
        rec["compact_path"] = build_compact(rec, a.work)
        papers.append(rec)
        logger.log("material%d ingested: %s (%d chars)" % (i, m, len(content)))

    template_info = None
    if template:
        template_info = parse_pptx(template, "template", a.work)
    deck_info = None
    if deck:
        deck_info = parse_pptx(deck, "deck", a.work)

    prepared = {
        "case_summary": summary,
        "toolchain": tc,
        "papers": papers,
        "template": template_info,
        "deck": deck_info,
        "paths": {"input": a.input, "work": a.work},
    }
    L.save_json(os.path.join(a.work, "prepared.json"), prepared)
    L.save_json(os.path.join(a.work, "case_summary.json"), summary)
    logger.log("prepare_case done. prepared.json written.")
    print(json.dumps({"case_id": summary.get("case_id"), "mode": summary.get("mode"),
                      "slide_count_target": summary.get("slide_count_target"),
                      "papers": len(papers), "template": template, "deck": deck},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
