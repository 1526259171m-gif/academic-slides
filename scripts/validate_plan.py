#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
validate_plan.py — 校验 Agent 产出的 plan.json, 输出问题清单。

校验项:
  1. schema 完整性(标题/角色/主张/要点/备注/证据);
  2. 页数 == 案例要求(严格); 时间预算 <= 时长(+10% 容忍);
  3. 每个主张/标题/要点中的数字必须逐字出现在论文原文(或 derived:true 且写明依据,
     或属于案例派生数字的允许集合);
  4. 图注必须与论文文本层提取的图注逐字一致(归一化后子串);
  5. 引用的图文件必须真实存在(work/figs、work/img、work/pages);
  6. 证据定位必须指向存在的 paper id; 结果/方法/结论等页必须有证据;
  7. 编辑模式: edit_ops 目标页号必须在起始 deck 页数范围内。

退出码: 0=无 error; 1=有 error。写 work/plan_validation.json。
用法: python3 validate_plan.py [--work DIR] [--plan PATH]
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import skill_lib as L

INP, WORK, OUT = L.default_roots()

ALLOWED_ROLES = {"title", "agenda", "motivation", "background", "question",
                 "method", "result", "discussion", "limitation", "conclusion",
                 "appendix", "section", "thankyou"}
EVIDENCE_REQUIRED = {"motivation", "background", "question", "method", "result",
                     "discussion", "limitation", "conclusion"}


def clean_axis_labels(t):
    """剔除 pdftotext 混入正文流的图内刻度文本(C0..C9 等标签行、连续孤立数字), 供引文核对。"""
    t = re.sub(r"(?<!\S)[Cc]\d{1,2}(?!\S)", " ", t)
    t = re.sub(r"(?<!\S)-?\d{1,3}(?:\.\d+)?(?=\s+-?\d{1,3}(?:\.\d+)?%?\.?(?!\S))", "", t)
    return re.sub(r"\s+", " ", t)


def load_plan(plan_path):
    return L.load_json(plan_path)


def validate(plan, prepared, case_summary, work_dir=None):
    global WORK
    if work_dir:
        WORK = work_dir
    issues = []  # {"severity": "error"|"warning", "item": ..., "detail": ...}

    def err(item, detail):
        issues.append({"severity": "error", "item": item, "detail": detail})

    def warn(item, detail):
        issues.append({"severity": "warning", "item": item, "detail": detail})

    papers = prepared.get("papers", [])
    paper_texts = {}
    paper_captions = {}
    for p in papers:
        pid = p.get("id")
        txt = ""
        if p.get("text_path") and os.path.isfile(p["text_path"]):
            with open(p["text_path"], "r", encoding="utf-8") as f:
                txt = f.read()
        paper_texts[pid] = txt
        paper_captions[pid] = [L.norm_ws(c.get("text", "")) for c in p.get("captions", [])]

    # ---- 顶层
    mode = str(plan.get("mode") or case_summary.get("mode") or "").lower()
    if plan.get("case_id") and case_summary.get("case_id") and \
            str(plan["case_id"]) != str(case_summary["case_id"]):
        warn("case_id", "plan.case_id 与 case.json 不一致: %s vs %s" %
             (plan["case_id"], case_summary["case_id"]))
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        err("slides", "plan.slides 缺失或为空")
        return issues
    target = case_summary.get("slide_count_target")
    if target is not None:
        try:
            n = int(target)
            if len(slides) != n:
                err("slide_count", "要求 %d 页, plan 给出 %d 页" % (n, len(slides)))
        except (TypeError, ValueError):
            warn("slide_count", "case 页数要求无法解析为整数: %r" % target)

    duration = case_summary.get("duration_min")
    is_edit = (str(plan.get("mode") or "").lower() == "edit") or (mode == "edit")
    if duration is not None and not is_edit:
        try:
            budget = float(duration) * 60
            total = sum(float(s.get("time_sec") or 0) for s in slides)
            if total > budget * 1.10:
                err("time_budget", "总时长 %.0fs 超出预算 %.0fs(+10%% 容忍)" % (total, budget))
            elif total < budget * 0.5:
                warn("time_budget", "总时长 %.0fs 远低于预算 %.0fs, 可充实讲解" % (total, budget))
        except (TypeError, ValueError):
            warn("time_budget", "时长预算无法解析: %r" % duration)

    # 允许的数字集合: 案例派生(页数、时长) + 引用定位中的数字
    allowed = set()
    for s in slides:
        for ev in s.get("evidence", []) or []:
            for tok in L.extract_numbers(str(ev.get("locator", ""))):
                allowed.add(tok)
            for tok in L.extract_numbers(str(ev.get("anchor", ""))):
                allowed.add(tok)
    if target is not None:
        allowed.add(str(target).replace(",", ""))

    seen_titles = set()
    for idx, s in enumerate(slides, 1):
        tag = "slide[%d]" % idx
        role = str(s.get("role") or "").strip().lower()
        if role not in ALLOWED_ROLES:
            err(tag + ".role", "非法角色 %r; 允许: %s" % (role, sorted(ALLOWED_ROLES)))
        if not s.get("title") or not str(s["title"]).strip():
            err(tag + ".title", "缺标题")
        claim = str(s.get("claim") or "").strip()
        if not claim:
            err(tag + ".claim", "缺主张(claim)")
        elif len(claim) > 300:
            warn(tag + ".claim", "主张过长(%d 字符), 建议 <= 180" % len(claim))
        bullets = s.get("bullets") or []
        if role in ("result", "method", "discussion", "motivation", "background", "question"):
            if len(bullets) < 2:
                warn(tag + ".bullets", "内容页建议 >= 2 个要点")
        if len(bullets) > 7:
            err(tag + ".bullets", "要点过多(%d), 上限 7" % len(bullets))
        for bi, b in enumerate(bullets):
            if not isinstance(b, dict) or not str(b.get("text") or "").strip():
                err("%s.bullets[%d]" % (tag, bi), "要点为空")
        notes = str(s.get("notes") or "").strip()
        if role not in ("title", "agenda", "thankyou", "section", "appendix") and len(notes) < 40:
            warn(tag + ".notes", "演讲备注过短(%d 字符)" % len(notes))

        # ---- 数字逐字核对(标题/主张/要点; 备注不查)
        if paper_texts:
            checked = [s.get("title", ""), claim]
            derived_allowed = True
            for b in bullets:
                if isinstance(b, dict) and b.get("derived"):
                    derived_allowed = derived_allowed and bool(b.get("basis"))
                checked.append(str(b.get("text", "")))
            res = L.numbers_verbatim(checked, paper_texts, allowed)
            for miss in res["missing"]:
                err(tag + ".number", "数字 %r 未在论文原文逐字出现(文本: %r)。如为推算值, "
                      "须在该要点上设 derived=true 并写明 basis; 或修正为论文原值。" %
                      (miss["token"], miss["from"]))
            if derived_allowed is False:
                err(tag + ".derived", "存在 derived=true 但缺 basis 的要点")

        # ---- 图
        for fi, f in enumerate(s.get("figures") or []):
            ftag = "%s.figures[%d]" % (tag, fi)
            ffile = f.get("file") or ""
            if not ffile:
                err(ftag, "缺 file 字段")
            elif L.resolve_fig_path(ffile, WORK) is None:
                err(ftag, "图文件不存在: %s" % ffile)
            cap = L.norm_ws(f.get("caption") or "")
            src_label = str(f.get("source_label") or "")
            if cap:
                ok = False
                for pid, caps in paper_captions.items():
                    for c in caps:
                        if cap in c or c in cap:
                            ok = True
                            break
                    if ok:
                        break
                if not ok and src_label:
                    # 标签行本身也核对
                    for pid, caps in paper_captions.items():
                        if any(src_label in c for c in caps):
                            ok = True
                            break
                if not ok:
                    err(ftag, "图注与论文文本层图注不一致: %r (请逐字复制论文图注)" % cap[:120])
            elif src_label and paper_captions:
                pid0 = list(paper_captions.keys())[0]
                if not any(src_label in c for c in paper_captions[pid0]):
                    warn(ftag, "source_label %r 未在论文图注中找到" % src_label)

        # ---- 证据
        evs = s.get("evidence") or []
        if role in EVIDENCE_REQUIRED and not evs:
            err(tag + ".evidence", "该角色页面必须有 evidence(证据定位)")
        for ei, ev in enumerate(evs):
            loc = str(ev.get("locator") or "")
            if not loc:
                err("%s.evidence[%d]" % (tag, ei), "缺 locator")
                continue
            m = re.match(r"(paper\d+|case|workorder|material)", loc)
            if m:
                pid = m.group(1)
                if pid.startswith("paper") and pid not in paper_texts:
                    err("%s.evidence[%d]" % (tag, ei), "locator 指向不存在的 %s" % pid)
            else:
                warn("%s.evidence[%d]" % (tag, ei),
                     "locator 建议以 paperN/§/图号开头: %r" % loc)
            if str(ev.get("anchor") or "").strip() and paper_texts:
                anchor = L.norm_for_match(ev["anchor"])
                if not any(anchor[:60] in L.norm_for_match(t) or
                           anchor in clean_axis_labels(L.norm_for_match(t))
                           for t in paper_texts.values()):
                    warn("%s.evidence[%d]" % (tag, ei),
                         "anchor 引文未在论文全文找到(可能被折行, 仅警告): %r" % anchor[:80])

    # ---- 编辑模式
    if mode == "edit":
        deck = prepared.get("deck") or {}
        deck_n = deck.get("slide_count") or (len(deck.get("slides") or []))
        ops = plan.get("edit_ops")
        if not isinstance(ops, list) or not ops:
            err("edit_ops", "编辑模式必须有 edit_ops")
        elif deck_n:
            for op in ops:
                if not isinstance(op, dict) or not op.get("slide"):
                    err("edit_ops", "op 缺 slide 号: %r" % op)
                else:
                    try:
                        n = int(op["slide"])
                        if n < 1 or n > deck_n:
                            err("edit_ops", "op.slide=%d 超出起始 deck 页数 1..%d" % (n, deck_n))
                    except (TypeError, ValueError):
                        err("edit_ops", "op.slide 无法解析: %r" % op["slide"])
        changed = {int(op.get("slide")) for op in (ops or []) if isinstance(op.get("slide"), int)}
        for s in slides:
            if int(s.get("index") or 0) not in changed:
                warn("slides", "编辑模式: slides 中含未出现在 edit_ops 的页 %s" % s.get("index"))
    else:
        if plan.get("edit_ops"):
            warn("edit_ops", "build 模式不需要 edit_ops, 已忽略")

    # ---- 角色顺序合理性(仅 build 模式检查整稿)
    if mode != "edit":
        roles = [str(s.get("role") or "") for s in slides]
        if roles and roles[0] != "title":
            warn("deck_order", "第 1 页建议为 title")
        if "result" in roles and "method" in roles and roles.index("result") < roles.index("method"):
            warn("deck_order", "result 页出现在 method 页之前, 请确认讲解顺序")

    return issues


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default=WORK)
    ap.add_argument("--plan", default=None)
    a = ap.parse_args()
    plan_path = a.plan or os.path.join(a.work, "plan.json")
    prepared = L.load_json(os.path.join(a.work, "prepared.json"), {})
    case_summary = L.load_json(os.path.join(a.work, "case_summary.json"), {})
    if not os.path.isfile(plan_path):
        print("FATAL: plan.json not found at %s" % plan_path)
        sys.exit(1)
    try:
        plan = load_plan(plan_path)
    except Exception as e:
        print("FATAL: plan.json 无法解析: %s" % e)
        sys.exit(1)
    issues = validate(plan, prepared, case_summary, work_dir=a.work)
    errors = [i for i in issues if i["severity"] == "error"]
    warnings = [i for i in issues if i["severity"] == "warning"]
    L.save_json(os.path.join(a.work, "plan_validation.json"),
                {"errors": errors, "warnings": warnings, "total": len(issues)})
    print("validate_plan: %d error(s), %d warning(s)" % (len(errors), len(warnings)))
    for i in issues:
        print("  [%s] %s: %s" % (i["severity"].upper(), i["item"], i["detail"]))
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
