#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
skill_lib.py — academic-slides 技能公共库
用途: JSON 读写(原子写)、子进程执行、工具探测、数字逐字核对、文本高度估算、日志。
仅依赖 Python 标准库。兼容 Python 3.8+。
"""
import json
import os
import re
import shutil
import subprocess
import sys
import time
import unicodedata

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

# ---------------------------------------------------------------- paths

def skill_dir():
    """定位技能根目录: 优先 /skills/weekly-skill, 否则按本文件位置向上两级。"""
    if os.path.isdir("/skills/weekly-skill"):
        return "/skills/weekly-skill"
    here = os.path.dirname(os.path.abspath(__file__))
    return os.path.dirname(here)


def default_roots():
    """返回 (input_dir, work_dir, output_dir)。可用环境变量覆盖。"""
    inp = os.environ.get("SKILL_INPUT_DIR", "/input")
    work = os.environ.get("SKILL_WORK_DIR", "/app/work")
    out = os.environ.get("SKILL_OUTPUT_DIR", "/app/output")
    return inp, work, out


# ---------------------------------------------------------------- logging

class Logger:
    def __init__(self, path):
        self.path = path
        os.makedirs(os.path.dirname(path), exist_ok=True)

    def log(self, msg):
        line = "[%s] %s" % (time.strftime("%Y-%m-%d %H:%M:%S"), msg)
        try:
            with open(self.path, "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except Exception:
            pass
        print(line, flush=True)


# ---------------------------------------------------------------- json

def load_json(path, default=None):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def save_json(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)
    return path


# ---------------------------------------------------------------- subprocess

def run(cmd, cwd=None, timeout=300, env=None):
    """执行命令, 返回 (exit_code, stdout, stderr)。"""
    try:
        p = subprocess.run(
            cmd, cwd=cwd, timeout=timeout, env=env,
            stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        )
        return p.returncode, p.stdout.decode("utf-8", "replace"), p.stderr.decode("utf-8", "replace")
    except FileNotFoundError:
        return 127, "", "command not found: %s" % cmd[0]
    except subprocess.TimeoutExpired:
        return 124, "", "timeout: %s" % " ".join(cmd)


def which(*names):
    """探测第一个可执行文件; 全无则返回 None。"""
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    return None


def toolchain():
    """探测运行时工具链, 返回 dict。"""
    info = {}
    for key, names in {
        "pdftotext": ["pdftotext"], "pdftoppm": ["pdftoppm"],
        "pdfimages": ["pdfimages"], "pdfinfo": ["pdfinfo"], "pdffonts": ["pdffonts"],
        "soffice": ["soffice", "libreoffice", "lowriter"],
        "python3": ["python3", "python"],
    }.items():
        info[key] = which(*names)
    # python 库探测
    for mod, name in [("fitz", "pymupdf"), ("pptx", "python-pptx"), ("PIL", "pillow"),
                      ("pypdf", "pypdf"), ("PyPDF2", "PyPDF2")]:
        try:
            __import__(mod)
            info["lib_" + name] = True
        except Exception:
            info["lib_" + name] = False
    return info


# ---------------------------------------------------------------- text utils

def norm_ws(s):
    """空白归一: 全角转半角、Unicode 归一、折叠空白、去首尾。"""
    if s is None:
        return ""
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def norm_for_match(s):
    """数字核对用归一: 去逗号、折叠空白。"""
    s = norm_ws(s)
    s = s.replace(",", "")
    return s


NUMBER_RE = re.compile(
    r"-?\d[\d,]*(?:\.\d+)?(?:[eE][+-]?\d+)?"
    r"(?:\s*(?:%|‰|°[CF]?|×10\^?-?\d+|[a-zA-Zµμ][a-zA-Z-]{0,8}))?"
)
UNIT_STOP = re.compile(r"^(of|in|to|and|the|for|with|was|were|from|per|by|on|at|a|an|is|are|be|or|as|that|this|than|between|while|after|before|during|via|using|about|each|per)\b", re.I)


def extract_numbers(text):
    """提取文本中的数字 token(含紧邻单位), 用于逐字核对。"""
    tokens = []
    for m in NUMBER_RE.finditer(text or ""):
        tok = m.group(0)
        # 去掉误吞的普通单词单位
        unit = re.search(r"\s+([a-zA-Zµμ%-]+)$", tok)
        if unit and UNIT_STOP.match(unit.group(1)):
            tok = tok[: unit.start()]
        # 去掉单位后可能遗留的斜杠(如 "12.7 ms/样本" 的 "/")
        tok = tok.rstrip("/")
        tok = norm_for_match(tok)
        if re.search(r"\d", tok):
            tokens.append(tok)
    return tokens


def numbers_verbatim(slide_texts, source_texts, allowed=()):
    """检查 slide 文本中的数字是否逐字出现在源文本(或允许集合)中。
    返回 {"ok": [...], "missing": [{"token":..., "found_in": None}]}。
    source_texts: {name: full_text}; allowed: 额外允许的归一化 token 集合。"""
    sources_norm = {k: norm_for_match(v) for k, v in source_texts.items()}
    allowed_norm = {norm_for_match(a) for a in allowed}
    found, missing = [], []
    for txt in slide_texts:
        for tok in extract_numbers(txt):
            if tok in allowed_norm or any(tok in s for s in sources_norm.values()):
                found.append(tok)
            else:
                missing.append({"token": tok, "from": txt[:120]})
    return {"ok": sorted(set(found)), "missing": missing}


# ---------------------------------------------------------------- fit estimation

def char_width_pt(ch, font_pt):
    """粗略字符宽度(pt): CJK 约 1.0*size, 数字/大写约 0.6, 小写约 0.5, 空格 0.3。"""
    if unicodedata.east_asian_width(ch) in ("F", "W"):
        return 1.0 * font_pt
    if ch.isdigit() or ch.isupper():
        return 0.60 * font_pt
    if ch == " ":
        return 0.30 * font_pt
    return 0.50 * font_pt


def estimate_lines(text, font_pt, box_w_in, line_spacing=1.18, inset_in=0.1):
    """估算文本行数。"""
    if not text:
        return 0
    usable = max(0.2, (box_w_in - 2 * inset_in) * 72.0)
    total = 0
    for para in re.split(r"\n+", text):
        w = sum(char_width_pt(c, font_pt) for c in para)
        lines = max(1, int(w // usable + (1 if w % usable > 0.5 else 0)))
        # 允许按词折行造成的损失 8%
        total += lines
    return total


def estimate_height_in(text, font_pt, box_w_in, line_spacing=1.18):
    """估算文本高度(inches)。"""
    lines = estimate_lines(text, font_pt, box_w_in, line_spacing)
    return lines * font_pt * line_spacing / 72.0


def pick_font_size(texts, start_pt, box_w_in, box_h_in, min_pt=10, line_spacing=1.15):
    """从 start_pt 逐级下调, 直到全部文本估算高度放进盒子; 返回 (font_pt, est_h, fits)。"""
    pt = start_pt
    while pt >= min_pt:
        h = max(estimate_height_in(t, pt, box_w_in, line_spacing) for t in texts)
        if h <= box_h_in:
            return pt, h, True
        pt -= 1
    h = max(estimate_height_in(t, min_pt, box_w_in, line_spacing) for t in texts)
    return min_pt, h, False


# ---------------------------------------------------------------- misc

def emu_to_in(v):
    return round(v / 914400.0, 3)


def short(s, n=140):
    s = norm_ws(s)
    return s if len(s) <= n else s[: n - 1] + "…"


def fail(msg):
    print("FATAL: " + msg, file=sys.stderr)
    sys.exit(1)


def file_exists_abs_or_rel(p, base):
    if not p:
        return False
    if os.path.isabs(p):
        return os.path.exists(p)
    return os.path.exists(os.path.join(base, p))


def resolve_fig_path(ffile, work_dir):
    """解析 plan 中的图路径: 约定相对 WORK 目录根("figs/..." 或 "work/figs/..."), 也兼容绝对路径。
    返回存在的绝对路径或 None。"""
    if not ffile:
        return None
    f = str(ffile).replace("\\", "/")
    if os.path.isabs(f):
        return f if os.path.isfile(f) else None
    if f.startswith("work/"):
        f = f[len("work/"):]
    cands = [os.path.join(work_dir, f),
             os.path.join(os.path.dirname(os.path.abspath(work_dir)), f)]
    for c in cands:
        if os.path.isfile(c):
            return c
    return None
