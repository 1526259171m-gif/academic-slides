#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pptx_nolib.py — 无 python-pptx 时的纯 zip+XML 兜底构建器(标准库实现)。

能力(降级路径, 会在 change_record 注明 degraded_xml_fallback=true):
  build_new: 基于模板(或最小默认母版)新建 deck: 克隆版式占位符、填充标题/正文/图片/备注。
  edit_deck: 复制起始 deck, 仅改写指定页的标题/正文/图片/备注。
不做字体微调与溢出压缩(检查报告会如实标出)。
"""
import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

ET.register_namespace("a", A_NS)
ET.register_namespace("p", P_NS)
ET.register_namespace("r", R_NS)


def q(tag, ns):
    return "{%s}%s" % (ns, tag)


def read_xml(z, name):
    return ET.fromstring(z.read(name))


def xml_str(el):
    return ET.tostring(el, encoding="unicode")


def set_text_in_sp(sp, paragraphs, font_sz_hundredths=None, bold_first=False):
    """重写 sp 的 txBody(p:txBody, 段落/run 在 a:): paragraphs = [(text, level, bold)]。"""
    txbodies = sp.findall(".//" + q("txBody", P_NS))
    if not txbodies:
        return False
    tb = txbodies[0]
    for p in tb.findall(q("p", A_NS)):
        tb.remove(p)
    for i, (txt, lvl, bold) in enumerate(paragraphs):
        p = ET.SubElement(tb, q("p", A_NS))
        ppr = ET.SubElement(p, q("pPr", A_NS))
        ppr.set("lvl", str(lvl or 0))
        r = ET.SubElement(p, q("r", A_NS))
        rpr = ET.SubElement(r, q("rPr", A_NS))
        if font_sz_hundredths:
            rpr.set("sz", str(font_sz_hundredths))
        if bold or (i == 0 and bold_first):
            rpr.set("b", "1")
        t = ET.SubElement(r, q("t", A_NS))
        t.text = txt
    return True


def find_sp_by_ph(slide_el, types, idx=None):
    """按占位符类型(小写, startswith 匹配)或 idx 找 shape 元素。"""
    for sp in slide_el.findall(".//" + q("sp", P_NS)):
        ph = sp.find(".//" + q("ph", P_NS))
        if ph is None:
            continue
        t = str(ph.get("type", "")).lower()
        if types and t and any(t.startswith(x) for x in types):
            return sp
        if idx is not None and str(ph.get("idx")) == str(idx):
            return sp
    return None


def get_sp_text(sp):
    out = []
    for t in sp.findall(".//" + q("t", A_NS)):
        if t.text:
            out.append(t.text)
    return " ".join(out)[:200]


def make_textbox_el(text, left_emu, top_emu, cx, cy, sz=1000, bold_first=False):
    sp = ET.Element(q("sp", P_NS))
    nv = ET.SubElement(sp, q("nvSpPr", P_NS))
    cnp = ET.SubElement(nv, q("cNvPr", P_NS)); cnp.set("id", "0"); cnp.set("name", "TextBox")
    ET.SubElement(nv, q("cNvSpPr", P_NS)); ET.SubElement(nv, q("nvPr", P_NS))
    sppr = ET.SubElement(sp, q("spPr", P_NS))
    xfrm = ET.SubElement(sppr, q("xfrm", A_NS))
    off = ET.SubElement(xfrm, q("off", A_NS)); off.set("x", str(left_emu)); off.set("y", str(top_emu))
    ext = ET.SubElement(xfrm, q("ext", A_NS)); ext.set("cx", str(cx)); ext.set("cy", str(cy))
    ET.SubElement(sppr, q("prstGeom", A_NS)).set("prst", "rect")
    tb = ET.SubElement(sp, q("txBody", P_NS))
    ET.SubElement(tb, q("bodyPr", A_NS)); ET.SubElement(tb, q("lstStyle", A_NS))
    for i, line in enumerate((text or "").splitlines() or [""]):
        p = ET.SubElement(tb, q("p", A_NS))
        r = ET.SubElement(p, q("r", A_NS))
        rpr = ET.SubElement(r, q("rPr", A_NS))
        rpr.set("sz", str(sz))
        if bold_first and i == 0:
            rpr.set("b", "1")
        t = ET.SubElement(r, q("t", A_NS)); t.text = line
    return sp


def build_pic_element(r_id, name, left_emu, top_emu, cx, cy):
    pic = ET.Element(q("pic", P_NS))
    nv = ET.SubElement(pic, q("nvPicPr", P_NS))
    cnp = ET.SubElement(nv, q("cNvPr", P_NS)); cnp.set("id", "0"); cnp.set("name", name)
    cpp = ET.SubElement(nv, q("cNvPicPr", P_NS))
    locks = ET.SubElement(cpp, q("picLocks", A_NS)); locks.set("noChangeAspect", "1")
    ET.SubElement(nv, q("nvPr", P_NS))
    bf = ET.SubElement(pic, q("blipFill", P_NS))
    blip = ET.SubElement(bf, q("blip", A_NS))
    blip.set(q("embed", R_NS), r_id)
    st = ET.SubElement(bf, q("stretch", A_NS)); ET.SubElement(st, q("fillRect", A_NS))
    sppr = ET.SubElement(pic, q("spPr", P_NS))
    xfrm = ET.SubElement(sppr, q("xfrm", A_NS))
    off = ET.SubElement(xfrm, q("off", A_NS)); off.set("x", str(left_emu)); off.set("y", str(top_emu))
    ext = ET.SubElement(xfrm, q("ext", A_NS)); ext.set("cx", str(cx)); ext.set("cy", str(cy))
    geom = ET.SubElement(sppr, q("prstGeom", A_NS)); geom.set("prst", "rect")
    ET.SubElement(geom, q("avLst", A_NS))
    return pic


def make_slide_xml():
    root = ET.Element(q("sld", P_NS))
    cSld = ET.SubElement(root, q("cSld", P_NS))
    spTree = ET.SubElement(cSld, q("spTree", P_NS))
    nv = ET.SubElement(spTree, q("nvGrpSpPr", P_NS))
    cnp = ET.SubElement(nv, q("cNvPr", P_NS)); cnp.set("id", "1"); cnp.set("name", "")
    ET.SubElement(nv, q("cNvGrpSpPr", P_NS))
    ET.SubElement(nv, q("nvPr", P_NS))
    ET.SubElement(spTree, q("grpSpPr", P_NS))
    cmo = ET.SubElement(root, q("clrMapOvr", P_NS))
    ET.SubElement(cmo, q("masterClrMapping", A_NS))
    return root


def make_notes_xml(text):
    root = ET.Element(q("notes", P_NS))
    cSld = ET.SubElement(root, q("cSld", P_NS))
    spTree = ET.SubElement(cSld, q("spTree", P_NS))
    nv = ET.SubElement(spTree, q("nvGrpSpPr", P_NS))
    cnp = ET.SubElement(nv, q("cNvPr", P_NS)); cnp.set("id", "1"); cnp.set("name", "")
    ET.SubElement(nv, q("cNvGrpSpPr", P_NS)); ET.SubElement(nv, q("nvPr", P_NS))
    ET.SubElement(spTree, q("grpSpPr", P_NS))
    sp = ET.SubElement(spTree, q("sp", P_NS))
    nv2 = ET.SubElement(sp, q("nvSpPr", P_NS))
    cnp2 = ET.SubElement(nv2, q("cNvPr", P_NS)); cnp2.set("id", "2"); cnp2.set("name", "Notes 2")
    ET.SubElement(nv2, q("cNvSpPr", P_NS))
    nvpr = ET.SubElement(nv2, q("nvPr", P_NS))
    ph = ET.SubElement(nvpr, q("ph", P_NS)); ph.set("type", "body"); ph.set("idx", "1")
    ET.SubElement(sp, q("spPr", P_NS))
    tb = ET.SubElement(sp, q("txBody", P_NS))
    ET.SubElement(tb, q("bodyPr", A_NS)); ET.SubElement(tb, q("lstStyle", A_NS))
    for line in (text or "").splitlines() or [""]:
        p = ET.SubElement(tb, q("p", A_NS))
        r = ET.SubElement(p, q("r", A_NS))
        t = ET.SubElement(r, q("t", A_NS)); t.text = line
    cmo = ET.SubElement(root, q("clrMapOvr", P_NS))
    ET.SubElement(cmo, q("masterClrMapping", A_NS))
    return root


PH_IDX_DEFAULT = {"title": 0, "ctrTitle": 0, "subTitle": 3, "body": 1, "obj": 1,
                  "dt": 10, "ftr": 11, "sldNum": 12}


def clone_layout_sp_shapes(layout_el, slide_sp_tree):
    """把版式的占位符 sp 克隆进 slide spTree。"""
    n = 2
    for sp in layout_el.findall(".//" + q("sp", P_NS)):
        ph = sp.find(".//" + q("ph", P_NS))
        if ph is None:
            continue
        clone = ET.fromstring(xml_str(sp))
        ph2 = clone.find(".//" + q("ph", P_NS))
        t = str(ph2.get("type", "")).lower()
        if ph2.get("idx") is None and t in PH_IDX_DEFAULT:
            ph2.set("idx", str(PH_IDX_DEFAULT[t]))
        # 重新编号 cNvPr id
        cnp = clone.find(".//" + q("cNvPr", P_NS))
        if cnp is not None:
            cnp.set("id", str(n))
            n += 1
        slide_sp_tree.append(clone)
    return n


def layout_choice(prepared, role, has_fig, has_bullets):
    tpl = (prepared.get("template") or {}).get("layouts") or []
    best, best_score = 0, -1
    for lay in tpl:
        types = [str(p.get("type", "")).lower() for p in lay.get("placeholders", [])]
        name = (lay.get("name") or "").lower()
        has_title = any(t.startswith(("title", "ctrtitle", "center_title")) and "vertical" not in t
                        for t in types)
        has_body = any(t.startswith(("body", "obj")) for t in types)
        has_pic = any(t.startswith("pic") for t in types)
        score = 0
        if has_title:
            score += 3
        if has_body:
            score += 4
        if has_pic:
            score += 2
        if role == "title" and ("title slide" in name or "标题" in name):
            score += 10
        if role == "section" and ("section" in name or "节" in name):
            score += 6
        if has_fig and not has_bullets and ("picture with caption" in name and has_pic):
            score += 4
        if has_fig and not has_bullets and ("blank" in name or "title only" in name):
            score += 3
        if has_bullets and "title and content" in name:
            score += 2
        if score > best_score:
            best, best_score = int(lay.get("idx", 0)), score
    return best


def image_size(path):
    try:
        from PIL import Image
        im = Image.open(path)
        return im.size
    except Exception:
        return (800, 600)


def resolve_fig(ffile, work):
    import skill_lib as L
    return L.resolve_fig_path(ffile, work)


# ---------------------------------------------------------------- build_new

def build_new(template_path, plan, prepared, out_path, records, logger):
    """基于模板新建 deck(纯 XML)。模板缺失时用最小默认母版。"""
    work = prepared.get("paths", {}).get("work", "/app/work")
    have_template = bool(template_path) and os.path.isfile(template_path)
    zout = zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED)
    try:
        if have_template:
            zin = zipfile.ZipFile(template_path)
            entries = {n: zin.read(n) for n in zin.namelist()}
            zin.close()
            # 丢弃模板原有 slides/notes
            entries = {n: v for n, v in entries.items()
                       if not re.match(r"ppt/(slides|notesSlides)/", n)}
        else:
            entries = minimal_default_deck()
        ct = entries.get("[Content_Types].xml")
        pres = read_xml_bytes(entries.get("ppt/presentation.xml"))
        pres_rels = (read_xml_bytes(entries["ppt/_rels/presentation.xml.rels"])
                     if "ppt/_rels/presentation.xml.rels" in entries
                     else ET.Element(q("Relationships", PKG_NS)))
        sldidlst = pres.find(".//" + q("sldIdLst", P_NS))
        if sldidlst is None:
            # 模板无 sldIdLst(空 deck): 插在 sldMasterIdLst 之后
            sldidlst = ET.Element(q("sldIdLst", P_NS))
            master_lst = pres.find(".//" + q("sldMasterIdLst", P_NS))
            children = list(pres)
            if master_lst is not None:
                idx = children.index(master_lst)
                pres.insert(idx + 1, sldidlst)
            else:
                pres.append(sldidlst)
        for sldid in list(sldidlst):
            sldidlst.remove(sldid)

        layouts = sorted([n for n in entries if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)],
                         key=lambda n: int(re.search(r"(\d+)", n).group(1)))
        used_pres_rids = [int(r.get("Id", "rId0")[3:]) for r in pres_rels.findall(q("Relationship", PKG_NS))]
        base_rid = (max(used_pres_rids) + 1) if used_pres_rids else 1
        n_pics = 0
        for si, s in enumerate(plan.get("slides", []), 1):
            role = str(s.get("role") or "result")
            figs = s.get("figures") or []
            bullets = s.get("bullets") or []
            li = layout_choice(prepared, role, bool(figs), bool(bullets))
            layout_el = read_xml_bytes(entries.get("ppt/slideLayouts/slideLayout%d.xml" % (li + 1)))
            slide_el = make_slide_xml()
            sp_tree = slide_el.find(".//" + q("spTree", P_NS))
            clone_layout_sp_shapes(layout_el, sp_tree)
            # 标题
            title_sp = find_sp_by_ph(slide_el, ("title", "ctrtitle"))
            if title_sp is not None:
                set_text_in_sp(title_sp, [(str(s.get("title") or ""), 0, True)])
            # 正文(无 type 的正文占位符以 idx=1 识别)
            body_sp = find_sp_by_ph(slide_el, ("body", "obj")) or \
                find_sp_by_ph(slide_el, None, idx=1)
            if body_sp is not None:
                # 图文页: 收缩正文宽度给图让位(修改克隆来的 xfrm ext)
                if figs and bullets:
                    xfrm = body_sp.find(".//" + q("xfrm", A_NS))
                    if xfrm is not None:
                        ext = xfrm.find(q("ext", A_NS))
                        if ext is not None and ext.get("cx"):
                            ext.set("cx", str(max(2743200, int(int(ext.get("cx")) * 0.52))))
                paras = []
                if s.get("claim"):
                    paras.append((str(s["claim"]), 0, True))
                for b in bullets:
                    if isinstance(b, dict):
                        txt = str(b.get("text") or "")
                        if b.get("derived"):
                            txt += "  [推算: %s]" % str(b.get("basis") or "")
                        paras.append((txt, 0, False))
                set_text_in_sp(body_sp, paras, 1800)
            # 图片
            slide_rels = ET.Element(q("Relationships", PKG_NS))
            rel_id = 1
            layout_rel = ET.SubElement(slide_rels, q("Relationship", PKG_NS))
            layout_rel.set("Id", "rId1")
            layout_rel.set("Type", R_NS + "/slideLayout")
            layout_rel.set("Target", "../slideLayouts/slideLayout%d.xml" % (li + 1))
            for fi, f in enumerate(figs):
                base = resolve_fig(f.get("file"), work)
                if not base:
                    records.append({"slide": si, "action": "figure_missing",
                                    "file": f.get("file")})
                    continue
                n_pics += 1
                media_name = "ppt/media/img%d.png" % n_pics
                entries[media_name] = open(base, "rb").read()
                rel_id += 1
                rel = ET.SubElement(slide_rels, q("Relationship", PKG_NS))
                rel.set("Id", "rId%d" % rel_id)
                rel.set("Type", R_NS + "/image")
                rel.set("Target", "../media/img%d.png" % n_pics)
                iw, ih = image_size(base)
                w_in = float(f.get("max_width_in") or 4.2)
                h_in = w_in * ih / iw if iw else 3.0
                left_emu = int(5.6 * 914400)
                top_emu = int(1.7 * 914400)
                pic_el = build_pic_element("rId%d" % rel_id, "Picture %d" % n_pics,
                                           left_emu, top_emu, int(w_in * 914400), int(h_in * 914400))
                sp_tree.append(pic_el)
                cap = str(f.get("caption") or "").strip()
                label = str(f.get("source_label") or "").strip()
                if cap or label:
                    caption_line = (label + ". " + cap) if (label and cap and not cap.startswith(label)) \
                        else (cap or label)
                    import skill_lib as _L
                    n_lines = _L.estimate_lines(caption_line, 10, w_in)
                    cap_h = n_lines * 10 * 1.15 / 72.0 + 0.08
                    sp_tree.append(make_textbox_el(caption_line, left_emu,
                                                   top_emu + int((h_in + 0.06) * 914400),
                                                   int(w_in * 914400), int(cap_h * 914400), sz=1000))
                records.append({"slide": si, "action": "add_picture", "file": os.path.basename(base)})
            # 备注
            notes_text = str(s.get("notes") or "")
            if s.get("evidence"):
                notes_text += "\n\n[证据定位]\n" + "\n".join(
                    "- %s" % ev.get("locator") for ev in s["evidence"] if ev.get("locator"))
            notes_el = make_notes_xml(notes_text)
            entries["ppt/notesSlides/notesSlide%d.xml" % si] = xml_str(notes_el).encode("utf-8")
            rel_id += 1
            rel = ET.SubElement(slide_rels, q("Relationship", PKG_NS))
            rel.set("Id", "rId%d" % rel_id)
            rel.set("Type", R_NS + "/notesSlide")
            rel.set("Target", "../notesSlides/notesSlide%d.xml" % si)
            # 登记 slide 到 presentation
            entries["ppt/slides/slide%d.xml" % si] = xml_str(slide_el).encode("utf-8")
            entries["ppt/slides/_rels/slide%d.xml.rels" % si] = xml_str(slide_rels).encode("utf-8")
            sldid = ET.SubElement(sldidlst, q("sldId", P_NS))
            sldid.set("id", str(255 + si))
            sldid.set(q("id", R_NS), "rId%d" % (base_rid + si - 1))
            rel = ET.SubElement(pres_rels, q("Relationship", PKG_NS))
            rel.set("Id", "rId%d" % (base_rid + si - 1))
            rel.set("Type", R_NS + "/slide")
            rel.set("Target", "slides/slide%d.xml" % si)
            records.append({"slide": si, "action": "add_slide", "layout_idx": li, "role": role})
        # 更新内容类型(png / slide / notesSlide)
        ct_str = ct.decode("utf-8") if isinstance(ct, bytes) else ct
        if ct_str and 'Extension="png"' not in ct_str:
            ct_str = re.sub(r'(</Types>)',
                            '<Default Extension="png" ContentType="image/png"/>\\1',
                            ct_str, count=1)
        for si in range(1, len(plan.get("slides", [])) + 1):
            if "/slide%d" % si not in ct_str:
                ct_str = re.sub(r'(</Types>)',
                                '<Override PartName="/ppt/slides/slide%d.xml" '
                                'ContentType="application/vnd.openxmlformats-officedocument.'
                                'presentationml.slide+xml"/>\\1' % si, ct_str, count=1)
            if "/notesSlide%d" % si not in ct_str:
                ct_str = re.sub(r'(</Types>)',
                                '<Override PartName="/ppt/notesSlides/notesSlide%d.xml" '
                                'ContentType="application/vnd.openxmlformats-officedocument.'
                                'presentationml.notesSlide+xml"/>\\1' % si, ct_str, count=1)
        entries["[Content_Types].xml"] = ct_str.encode("utf-8")
        entries["ppt/presentation.xml"] = xml_str(pres).encode("utf-8")
        entries["ppt/_rels/presentation.xml.rels"] = xml_str(pres_rels).encode("utf-8")
        for n, v in entries.items():
            zout.writestr(n, v)
    finally:
        zout.close()
    return records


# ---------------------------------------------------------------- edit_deck

def edit_deck(deck_path, plan, prepared, out_path, records, logger):
    """复制起始 deck 并仅改写指定页(纯 XML)。"""
    work = prepared.get("paths", {}).get("work", "/app/work")
    shutil.copy2(deck_path, out_path)
    ops_by_slide = {}
    for op in plan.get("edit_ops") or []:
        ops_by_slide.setdefault(int(op.get("slide")), []).append(op)

    tmp = out_path + ".tmp"
    zin = zipfile.ZipFile(out_path)
    entries = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    n_pics = len([n for n in entries if re.match(r"ppt/media/", n)])

    for idx, ops in sorted(ops_by_slide.items()):
        slide_name = "ppt/slides/slide%d.xml" % idx
        if slide_name not in entries:
            records.append({"slide": idx, "action": "skip", "reason": "slide part not found"})
            continue
        slide_el = read_xml_bytes(entries[slide_name])
        sp_tree = slide_el.find(".//" + q("spTree", P_NS))
        rels_name = "ppt/slides/_rels/slide%d.xml.rels" % idx
        rels_el = read_xml_bytes(entries.get(rels_name)) if rels_name in entries else ET.Element(q("Relationships", PKG_NS))
        used_ids = [int(r.get("Id", "rId0")[3:]) for r in rels_el.findall(q("Relationship", PKG_NS))]
        next_rid = (max(used_ids) + 1) if used_ids else 1
        for op in ops:
            for act in op.get("actions") or []:
                atype = act.get("type") if isinstance(act, dict) else act
                if atype == "set_title":
                    sp = find_sp_by_ph(slide_el, ("title", "ctrtitle"))
                    ok = set_text_in_sp(sp, [(str(act.get("text") or ""), 0, True)]) if sp is not None else False
                    records.append({"slide": idx, "action": "set_title", "ok": ok})
                elif atype == "set_bullets":
                    sp = find_sp_by_ph(slide_el, ("body", "obj")) or \
                        find_sp_by_ph(slide_el, None, idx=1)
                    if sp is None:
                        sp = find_sp_by_ph(slide_el, ("subtitle",))
                    if sp is not None:
                        paras = []
                        if act.get("claim"):
                            paras.append((str(act["claim"]), 0, True))
                        for b in act.get("paragraphs") or []:
                            txt = str(b.get("text") or "") if isinstance(b, dict) else str(b)
                            paras.append((txt, 0, False))
                        set_text_in_sp(sp, paras, 1800)
                        records.append({"slide": idx, "action": "set_bullets", "ok": True,
                                        "before": get_sp_text(sp)})
                    else:
                        records.append({"slide": idx, "action": "set_bullets", "ok": False,
                                        "reason": "no body placeholder"})
                elif atype in ("add_figure", "replace_figure"):
                    if atype == "replace_figure":
                        pics = sp_tree.findall(q("pic", P_NS))
                        pidx = int(act.get("index") or 0)
                        if pidx < len(pics):
                            sp_tree.remove(pics[pidx])
                    base = resolve_fig(act.get("file"), work)
                    if base:
                        n_pics += 1
                        entries["ppt/media/img%d.png" % n_pics] = open(base, "rb").read()
                        rel = ET.SubElement(rels_el, q("Relationship", PKG_NS))
                        rel.set("Id", "rId%d" % next_rid)
                        rel.set("Type", R_NS + "/image")
                        rel.set("Target", "../media/img%d.png" % n_pics)
                        iw, ih = image_size(base)
                        w_in = float(act.get("max_width_in") or 4.2)
                        h_in = w_in * ih / iw if iw else 3.0
                        sp_tree.append(build_pic_element("rId%d" % next_rid, "Picture %d" % n_pics,
                                                         int(5.6 * 914400), int(1.7 * 914400),
                                                         int(w_in * 914400), int(h_in * 914400)))
                        next_rid += 1
                        records.append({"slide": idx, "action": atype, "file": os.path.basename(base)})
                    else:
                        records.append({"slide": idx, "action": atype, "ok": False,
                                        "reason": "file not found: %s" % act.get("file")})
                elif atype == "set_notes":
                    notes_name = "ppt/notesSlides/notesSlide%d.xml" % idx
                    text = str(act.get("text") or "")
                    if act.get("sources"):
                        text += "\n\n[证据定位]\n" + "\n".join("- %s" % s for s in act["sources"])
                    if notes_name in entries:
                        notes_el = read_xml_bytes(entries[notes_name])
                        sp = find_sp_by_ph(notes_el, ("body",))
                        if sp is not None:
                            tb = sp.find(".//" + q("txBody", P_NS))
                            for p in tb.findall(q("p", A_NS)):
                                tb.remove(p)
                            for line in text.splitlines() or [""]:
                                p = ET.SubElement(tb, q("p", A_NS))
                                r = ET.SubElement(p, q("r", A_NS))
                                t = ET.SubElement(r, q("t", A_NS)); t.text = line
                        else:
                            entries[notes_name] = xml_str(make_notes_xml(text)).encode("utf-8")
                    else:
                        entries[notes_name] = xml_str(make_notes_xml(text)).encode("utf-8")
                        rel = ET.SubElement(rels_el, q("Relationship", PKG_NS))
                        rel.set("Id", "rId%d" % next_rid)
                        rel.set("Type", R_NS + "/notesSlide")
                        rel.set("Target", "../notesSlides/notesSlide%d.xml" % idx)
                        next_rid += 1
                    records.append({"slide": idx, "action": "set_notes"})
                elif atype == "delete_picture":
                    pics = sp_tree.findall(q("pic", P_NS))
                    pidx = int(act.get("index") or 0)
                    if pidx < len(pics):
                        sp_tree.remove(pics[pidx])
                        records.append({"slide": idx, "action": "delete_picture", "index": pidx})
                elif atype == "keep":
                    records.append({"slide": idx, "action": "keep"})
                else:
                    records.append({"slide": idx, "action": "unknown", "type": atype})
        entries[slide_name] = xml_str(slide_el).encode("utf-8")
        entries[rels_name] = xml_str(rels_el).encode("utf-8")

    # 内容类型: 补 png Default(新增媒体)
    if "[Content_Types].xml" in entries:
        ct_str = entries["[Content_Types].xml"].decode("utf-8")
        if 'Extension="png"' not in ct_str:
            ct_str = re.sub(r'(</Types>)',
                            '<Default Extension="png" ContentType="image/png"/>\\1',
                            ct_str, count=1)
        entries["[Content_Types].xml"] = ct_str.encode("utf-8")

    zout = zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED)
    for n, v in entries.items():
        zout.writestr(n, v)
    zout.close()
    os.replace(tmp, out_path)
    return records


# ---------------------------------------------------------------- helpers

def read_xml_bytes(data):
    if isinstance(data, bytes):
        return ET.fromstring(data)
    return ET.fromstring(data.encode("utf-8"))


def minimal_default_deck():
    """最小可用 16:9 空白母版(模板缺失时兜底)。"""
    slides = {}
    slides["[Content_Types].xml"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>""").encode()
    slides["_rels/.rels"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>""").encode()
    slides["ppt/presentation.xml"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst/><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>""").encode()
    slides["ppt/_rels/presentation.xml.rels"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
</Relationships>""").encode()
    slides["ppt/slideMasters/slideMaster1.xml"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>""").encode()
    slides["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>""").encode()
    slides["ppt/slideLayouts/slideLayout1.xml"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="title" preserve="1">
<p:cSld name="Title and Content"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="11277600" cy="1143000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t/></a:r></a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="1600200"/><a:ext cx="11277600" cy="4968240"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t/></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>""").encode()
    slides["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>""").encode()
    slides["ppt/theme/theme1.xml"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Default"><a:themeElements>
<a:clrScheme name="Default"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="1F497D"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Default"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Default"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
</a:themeElements></a:theme>""").encode()
    slides["docProps/core.xml"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title/></cp:coreProperties>""").encode()
    slides["docProps/app.xml"] = ("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>academic-slides</Application><Slides>0</Slides></Properties>""").encode()
    return slides
