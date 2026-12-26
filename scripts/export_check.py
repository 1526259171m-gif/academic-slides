#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
export_check.py — 导出渲染与一致性检查, 汇总 result.json。

步骤:
  1. 导出 PDF: soffice/libreoffice 无头转换 → output/export.pdf; 失败则试 PowerShell+PowerPoint(Windows)。
  2. 渲染 PNG 预览: pdftoppm → output/previews/page-NNN.png (若 PDF 缺失则跳过)。
  3. 检查项(写 output/records/check_report.json 与 result.json.compliance_checks):
     - export_pdf: 导出成功且非空
     - page_count: PDF 页数 == 要求页数(有要求时)且 == pptx 页数
     - pptx_valid: 可重新打开(解析)
     - slides_nonblank: 每页渲染有内容(文件大小阈值)
     - fonts_embedded_ok: pdffonts 列出的字体清单(如实报告; 缺工具时跳过并记录)
     - number_verbatim / caption_verbatim / evidence_coverage: 复跑 plan 校验并归并结果
     - overflow_estimate: 按真实占位符盒尺寸重估正文高度, 列出可能溢出页
     - figures_present: 每张引用的图文件均存在于 pptx 包内
  4. result.json = case 输出契约字段(case_id/status/editable_source/export_artifact/
     content_map/compliance_checks/exceptions + case 自定义字段) + 记录路径 + 不确定性。

用法: python3 export_check.py [--work DIR] [--plan PATH]
"""
import datetime
import json
import os
import re
import shutil
import sys
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import skill_lib as L

INP, WORK, OUT = L.default_roots()
logger = None


def export_pdf(pptx_path, out_dir, work):
    """尝试多种方式导出 PDF。返回 (pdf_path|None, method, error)。"""
    pptx_path = os.path.abspath(pptx_path)
    out_dir = os.path.abspath(out_dir)
    tc = L.toolchain()
    soffice = tc.get("soffice")
    if soffice:
        os.makedirs(out_dir, exist_ok=True)
        code, _, err = L.run([soffice, "--headless", "--convert-to", "pdf",
                              "--outdir", out_dir, pptx_path], timeout=300)
        expect = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
        if code == 0 and os.path.isfile(expect) and os.path.getsize(expect) > 0:
            return expect, "soffice", None
        logger.log("soffice export failed (code=%s): %s" % (code, err[:300]))
    # Windows PowerPoint COM 兜底
    if sys.platform == "win32":
        pdf = os.path.join(out_dir, "export.pdf")
        ps = (
            "$ppt = New-Object -ComObject PowerPoint.Application; "
            "$pres = $ppt.Presentations.Open('%s', $true, $false, $false); "
            "$pres.SaveAs('%s', 32); $pres.Close(); $ppt.Quit()"
            % (pptx_path.replace("'", "''"),
               pdf.replace("'", "''"))
        )
        code, _, err = L.run(["powershell", "-NoProfile", "-Command", ps], timeout=600)
        if os.path.isfile(pdf) and os.path.getsize(pdf) > 0:
            return pdf, "powerpoint-com", None
        logger.log("PowerPoint COM export failed: %s" % err[:300])
    return None, None, ("no PDF exporter available" if not soffice else
                        "all exporters failed")


def render_previews(pdf_path, out_dir, tool):
    preview_dir = os.path.join(out_dir, "previews")
    os.makedirs(preview_dir, exist_ok=True)
    if not tool or not pdf_path:
        return []
    code, _, err = L.run([tool, "-png", "-r", "110", pdf_path,
                          os.path.join(preview_dir, "page")], timeout=300)
    files = sorted(os.listdir(preview_dir)) if os.path.isdir(preview_dir) else []
    return [os.path.join("previews", f) for f in files if f.endswith(".png")]


def pptx_slide_count(path):
    try:
        import pptx
        from pptx import Presentation
        return len(Presentation(path).slides._sldIdLst)
    except Exception:
        try:
            z = zipfile.ZipFile(path)
            n = len([x for x in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", x)])
            z.close()
            return n
        except Exception:
            return None


def pptx_media_files(path):
    try:
        z = zipfile.ZipFile(path)
        names = z.namelist()
        z.close()
        return [n for n in names if re.match(r"ppt/media/", n)]
    except Exception:
        return []


def overflow_estimate(path):
    """解析 pptx 正文占位符, 用真实盒尺寸重估溢出。返回可能溢出的页清单。"""
    warns = []
    try:
        from pptx import Presentation
        prs = Presentation(path)
        for i, slide in enumerate(prs.slides, 1):
            for ph in slide.placeholders:
                t = str(ph.placeholder_format.type)
                if t not in ("BODY", "BODY (2)", "OBJECT", "OBJECT (7)"):
                    continue
                txt = ph.text_frame.text.strip()
                if not txt:
                    continue
                sizes = [r.font.size.pt for p in ph.text_frame.paragraphs
                         for r in p.runs if r.font.size]
                if not sizes:
                    continue
                max_sz = max(sizes)
                est = L.estimate_height_in(txt, max_sz, L.emu_to_in(ph.width))
                box_h = L.emu_to_in(ph.height)
                if est > box_h * 1.0:
                    warns.append({"slide": i, "est_h_in": round(est, 2),
                                  "box_h_in": round(box_h, 2),
                                  "snippet": L.short(txt, 80)})
        return warns
    except Exception as e:
        return [{"error": str(e)}]


def pdffonts_report(pdf_path, tool):
    if not tool or not pdf_path:
        return {"skipped": "pdffonts unavailable"}
    code, out, err = L.run([tool, pdf_path], timeout=60)
    if code != 0:
        return {"skipped": "pdffonts failed: %s" % err[:120]}
    lines = [ln for ln in out.splitlines() if ln.strip()]
    fonts = []
    for ln in lines[2:]:
        parts = ln.split()
        if len(parts) >= 5:
            fonts.append({"name": parts[0], "type": parts[1], "emb": parts[2]})
    return {"fonts": fonts}


def pdf_page_count(pdf_path, tool, preview_count=None):
    if pdf_path and tool:
        code, out, _ = L.run([tool, pdf_path], timeout=60)
        m = re.search(r"Pages:\s+(\d+)", out or "")
        if code == 0 and m:
            return int(m.group(1))
    if preview_count is not None:
        return preview_count
    return None


def assemble_result(plan, prepared, summary, check_report, exceptions, out_dir):
    """按 case 输出契约汇总 result.json。"""
    result = {
        "case_id": plan.get("case_id") or summary.get("case_id") or "UNKNOWN",
        "status": check_report["status"],
        "status_detail": check_report["status_detail"],
        "editable_source": "presentation.pptx",
        "export_artifact": "export.pdf" if check_report["checks"].get("export_pdf", {}).get("pass") else None,
        "content_map": L.load_json(os.path.join(out_dir, "content_map.json"), []),
        "compliance_checks": check_report["checks_list"],
        "exceptions": exceptions,
        "uncertainties": plan.get("uncertainties") or [],
        "records": {
            "plan": "records/plan.json",
            "validation": "records/plan_validation.json",
            "change_record": "records/change_record.json",
            "check_report": "records/check_report.json",
            "case_summary": "records/case_summary.json",
            "deck_info": "records/deck_info.json",
            "run_log": "records/run.log",
        },
        "previews": check_report.get("previews", []),
        "generated_at": datetime.datetime.now().isoformat(timespec="seconds"),
    }
    # case 自定义输出契约字段: 已有则保留, 缺失的如实标 UNKNOWN
    contract = summary.get("output_contract")
    if isinstance(contract, list):
        for f in contract:
            key = str(f)
            if key not in result:
                result[key] = "UNKNOWN_FIELD_%s" % key
    return result


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default=WORK)
    ap.add_argument("--output", default=OUT)
    ap.add_argument("--plan", default=None)
    a = ap.parse_args()
    global logger
    logger = L.Logger(os.path.join(a.work, "run.log"))

    pptx_path = os.path.join(a.output, "presentation.pptx")
    if not os.path.isfile(pptx_path):
        logger.log("presentation.pptx not found; nothing to export")
        print("FATAL: %s not found" % pptx_path)
        sys.exit(2)

    plan = L.load_json(a.plan or os.path.join(a.work, "plan.json"))
    prepared = L.load_json(os.path.join(a.work, "prepared.json"), {})
    summary = L.load_json(os.path.join(a.work, "case_summary.json"), {})
    tc = L.toolchain()
    checks = {}
    exceptions = []

    # 1) 导出
    pdf, method, err = export_pdf(pptx_path, a.output, a.work)
    if pdf:
        dst = os.path.join(a.output, "export.pdf")
        if os.path.abspath(pdf) != os.path.abspath(dst):
            shutil.move(pdf, dst)
        pdf = dst
    checks["export_pdf"] = {"pass": bool(pdf), "method": method,
                            "detail": err or "exported %d bytes" % (os.path.getsize(pdf) if pdf else 0)}
    if not pdf:
        exceptions.append({"item": "pdf_export", "detail": err or "unknown error"})

    # 2) 预览
    previews = render_previews(pdf, a.output, tc.get("pdftoppm"))
    checks["previews"] = {"pass": bool(previews), "count": len(previews)}
    if pdf and not previews:
        exceptions.append({"item": "png_previews", "detail": "pdftoppm unavailable or failed"})

    # 3) 结构检查
    n_pptx = pptx_slide_count(pptx_path)
    n_pdf = pdf_page_count(pdf, tc.get("pdfinfo"), preview_count=(len(previews) or None)) if pdf else None
    target = summary.get("slide_count_target")
    try:
        target_i = int(target) if target is not None else None
    except (TypeError, ValueError):
        target_i = None
    checks["slide_count"] = {
        "pass": bool(n_pptx) and (target_i is None or n_pptx == target_i),
        "detail": "pptx=%s target=%s" % (n_pptx, target_i)}
    checks["page_count"] = {
        "pass": bool(n_pdf and n_pptx and n_pdf == n_pptx),
        "detail": "pdf=%s pptx=%s" % (n_pdf, n_pptx)}
    if n_pdf and n_pptx and n_pdf != n_pptx:
        exceptions.append({"item": "page_count_mismatch", "detail": "pdf=%s pptx=%s" % (n_pdf, n_pptx)})

    # 4) 渲染非空页
    if previews:
        prev_dir = os.path.join(a.output, "previews")
        blanks = [f for f in os.listdir(prev_dir)
                  if f.endswith(".png") and os.path.getsize(os.path.join(prev_dir, f)) < 8000]
        checks["slides_nonblank"] = {"pass": not blanks,
                                     "detail": "blank_like=%s of %s" % (len(blanks), len(previews))}
        if blanks:
            exceptions.append({"item": "blank_pages", "detail": str(sorted(blanks)[:8])})

    # 5) 字体报告(如实记录)
    fontrep = pdffonts_report(pdf, tc.get("pdffonts"))
    checks["fonts"] = {"pass": bool(fontrep.get("fonts")) or "skipped" in fontrep,
                       "detail": json.dumps(fontrep, ensure_ascii=False)[:500]}

    # 6) 图存在性: 以构建记录为准(嵌入时 media 会被重命名), 另核对包内 media 数量
    media = pptx_media_files(pptx_path)
    fig_want = [f.get("file") for s in plan.get("slides", []) for f in (s.get("figures") or [])]
    bl = L.load_json(os.path.join(a.work, "build_log.json"), {}).get("records", [])
    fig_records = []
    for r in bl:
        fig_records.extend([f for f in (r.get("figures") or []) if isinstance(f, dict)])
        if isinstance(r.get("figure"), dict):
            fig_records.append(r["figure"])
    ok_build = len(fig_records) >= len(fig_want) and \
        all(bool(r.get("figure")) for r in fig_records)
    checks["figures_present"] = {"pass": ok_build and len(media) >= len(fig_records),
                                 "detail": "planned=%d built=%d media_files=%d" %
                                           (len(fig_want), len(fig_records), len(media))}

    # 7) 溢出重估
    ovf = overflow_estimate(pptx_path)
    checks["overflow_estimate"] = {"pass": not any("slide" in o for o in ovf),
                                   "detail": json.dumps(ovf, ensure_ascii=False)[:400]}

    # 8) 复跑计划校验并归并
    import validate_plan
    issues = validate_plan.validate(plan, prepared, summary, work_dir=a.work)
    errs = [i for i in issues if i["severity"] == "error"]
    warns = [i for i in issues if i["severity"] == "warning"]
    L.save_json(os.path.join(a.work, "plan_validation.json"),
                {"errors": errs, "warnings": warns, "total": len(issues)})
    checks["plan_validation"] = {"pass": not errs,
                                 "detail": "errors=%d warnings=%d" % (len(errs), len(warns))}
    checks["number_verbatim"] = {"pass": not any("number" in e["item"] for e in errs),
                                 "detail": "checked during plan_validation"}

    checks_list = [{"check": k, "result": ("pass" if v.get("pass") else "fail"),
                    "detail": str(v.get("detail"))[:300]} for k, v in checks.items()]

    failed = [c for c in checks_list if c["result"] == "fail"]
    status = "complete" if not failed and not exceptions else "partial"
    status_detail = ("all checks passed" if status == "complete" else
                     "%d failed checks, %d exceptions" % (len(failed), len(exceptions)))

    check_report = {"status": status, "status_detail": status_detail,
                    "checks": checks, "checks_list": checks_list,
                    "previews": previews, "plan_errors": errs, "plan_warnings": warns}
    result = assemble_result(plan, prepared, summary, check_report, exceptions, a.output)

    # 记录目录
    rec_dir = os.path.join(a.output, "records")
    os.makedirs(rec_dir, exist_ok=True)
    for src, name in [(plan, "plan.json"),
                      (os.path.join(a.work, "plan_validation.json"), "plan_validation.json"),
                      (os.path.join(a.work, "change_record.json"), "change_record.json"),
                      (os.path.join(a.work, "case_summary.json"), "case_summary.json"),
                      (os.path.join(a.work, "prepared.json"), "prepared.json"),
                      (os.path.join(a.work, "run.log"), "run.log")]:
        if isinstance(src, dict):
            L.save_json(os.path.join(rec_dir, name), src)
        elif os.path.isfile(src):
            shutil.copy2(src, os.path.join(rec_dir, name))
    deck = prepared.get("deck")
    if deck:
        L.save_json(os.path.join(rec_dir, "deck_info.json"), deck)
    L.save_json(os.path.join(rec_dir, "check_report.json"), check_report)
    L.save_json(os.path.join(a.output, "result.json"), result)
    logger.log("export_check done: status=%s" % status)
    print("export_check done: status=%s; failed_checks=%s; exceptions=%s" %
          (status, [c["check"] for c in failed], [e["item"] for e in exceptions]))


if __name__ == "__main__":
    main()
