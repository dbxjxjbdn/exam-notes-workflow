# -*- coding: utf-8 -*-
"""看题版流水线 v1 —— 一个科目文件夹进，一个单页 HTML 出。

五段：
  S0 提取   题库 xls/xlsx + 材料 docx/pptx  -> _out/题库.json, _out/材料.json
  S1 建库   切块 1500 字 + 每题 IDF 归块      -> _out/模块.json
  S2 拆分   每块一次 AI 调用拆考点、归章      -> _out/进度.json["s2"]
  S3 要点   每考点一次 AI 调用 + 逐题校验      -> _out/进度.json["s3"]
  S4 排版   纯代码渲染模板 + 数量质检          -> _out/看题版_<科目>.html

规矩（用户 11-22 定）：
  · AI 只写「一句话 + 三组要点」；结构/数量/排序/考频/题型全部代码算
  · 每段先报三个数，等点头再花钱（--yes 跳过询问；非交互直接停）
  · 并发 4；每完成一个单元立刻落盘，重跑跳过（断点续跑）

用法：
  python 流水线.py <科目文件夹> --stage s0
  python 流水线.py <科目文件夹> --stage s1
  python 流水线.py <科目文件夹> --stage s2 [--yes] [--limit N]
  python 流水线.py <科目文件夹> --stage s3 [--yes] [--limit N]
  python 流水线.py <科目文件夹> --stage s4
  python 流水线.py <科目文件夹> --stage all [--yes]

  可选：--bank <题库路径>   文件夹里题库不止一份时手动指定
        --workers 4        并发数
        --price-in 1.0     元/百万 token（输入）
        --price-out 2.0    元/百万 token（输出）
"""
import argparse
import hashlib
import html
import json
import math
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

CHUNK = 1500          # 建库目标块长
MIN_CHUNK = 400       # 小于这个就并进上一块
NOTHINK = {"thinking": {"type": "disabled"}}   # 关思考：输出 token 直接降到 1/5
MAX_Q_PER_KP = 15     # 每块题数上限（超过只报数，不硬拆）
MIN_Q_PER_KP = 4
CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"
LETTERS = "ABCDEFGH"
LEAK = re.compile(r"选项|本题答案|答案选|直接选|不选|A\.|B\.|C\.|D\.")

CFG = {"price_in": 2.0, "price_cache": 0.2, "price_out": 3.0, "workers": 4}


# ---------------------------------------------------------------- 小工具

def jload(path, default=None):
    if not os.path.exists(path):
        return {} if default is None else default
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def atomic_dump(obj, path):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def atomic_text(s, path):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(s)
    os.replace(tmp, path)


def say(*a):
    print(*a, flush=True)


def cost(tok_in, tok_out, tok_cache=0):
    """tok_in = 未命中缓存的输入；tok_cache = 命中缓存的输入。"""
    return (tok_in * CFG["price_in"] + tok_cache * CFG["price_cache"]
            + tok_out * CFG["price_out"]) / 1e6


def money(u):
    """按一次调用返回的 usage 算钱（DeepSeek 会给 prompt_cache_hit_tokens）。"""
    if not u:
        return 0.0, 0, 0, 0
    pin = int(u.get("prompt_tokens", 0))
    hit = int(u.get("prompt_cache_hit_tokens", 0))
    miss = int(u.get("prompt_cache_miss_tokens", pin - hit))
    out = int(u.get("completion_tokens", 0))
    return cost(miss, out, hit), miss, out, hit


def save_prog(prog, st2=None, st3=None):
    """只改指定段，别的段原样保留（断点续跑不互相覆盖）"""
    d = jload(prog, {})
    if st2 is not None:
        d["s2"] = st2
    if st3 is not None:
        d["s3"] = st3
    atomic_dump(d, prog)


def line(title, pairs):
    """报数块：title + 三个数"""
    say("")
    say("┌" + "─" * 62)
    say("│ " + title)
    for k, v in pairs:
        say(f"│   {k}：{v}")
    say("└" + "─" * 62)


def norm_key(s):
    return re.sub(r"[\s，。、：；（）()“”\"'·—\-…]", "", s or "")


def bigrams(s):
    s = norm_key(s)
    return {s[i:i + 2] for i in range(len(s) - 1)}


def keywords(s):
    s = (s or "").lower()
    toks = []
    for run in re.findall(r"[\u4e00-\u9fff]+", s):
        if len(run) < 2:
            continue
        for i in range(len(run) - 1):
            toks.append(run[i:i + 2])
    toks += re.findall(r"[a-z0-9]{2,}", s)
    return toks


# ---------------------------------------------------------------- AI 客户端

class AI(object):
    """读配置的优先级：环境变量 > 同目录 config.json > 内置默认值。

    这样别人拿到代码后不用改任何文件：
        set DEEPSEEK_API_KEY=sk-xxx
        python 流水线.py 我的科目 --stage s2
    """

    def __init__(self):
        p = os.path.join(HERE, "config.json")
        self.cfg = jload(p, {})
        self.cfg_path = p
        self.base = (os.environ.get("DEEPSEEK_API_BASE")
                     or self.cfg.get("api_base") or "https://api.deepseek.com/v1").rstrip("/")
        self.key = (os.environ.get("DEEPSEEK_API_KEY")
                    or os.environ.get("OPENAI_API_KEY")
                    or self.cfg.get("api_key") or "")
        self.model = (os.environ.get("DEEPSEEK_MODEL")
                      or self.cfg.get("model") or "deepseek-flash")
        if not self.key:
            raise RuntimeError(
                "没有 API Key。二选一：\n"
                "  ① 设置环境变量 DEEPSEEK_API_KEY=sk-xxx\n"
                f"  ② 新建一个文本文件 {self.cfg_path}，内容：{{\"api_key\": \"sk-xxx\"}}\n"
                "（只跑 --stage s0 / s1 / s4 不需要 Key，不花钱）")

    def call(self, prompt, temp=0.3, timeout=300, retries=3, extra=None):
        body = {"model": self.model,
                "messages": [{"role": "user", "content": prompt}],
                "temperature": temp}
        if extra:
            body.update(extra)
        data = json.dumps(body).encode("utf-8")
        last = None
        for n in range(retries):
            try:
                req = urllib.request.Request(
                    self.base + "/chat/completions", data=data,
                    headers={"Content-Type": "application/json",
                             "Authorization": "Bearer " + self.key},
                    method="POST")
                with urllib.request.urlopen(req, timeout=timeout) as r:
                    d = json.loads(r.read().decode())
                u = d.get("usage", {}) or {}
                return (d["choices"][0]["message"].get("content") or ""), u
            except urllib.error.HTTPError as e:
                last = "HTTP %s" % e.code
                if e.code in (400, 401, 403):
                    raise
                time.sleep(2 + 3 * n)
            except Exception as e:            # 超时 / 连接断
                last = "%s: %s" % (type(e).__name__, e)
                time.sleep(2 + 3 * n)
        raise RuntimeError("重试 %d 次仍失败：%s" % (retries, last))

    @staticmethod
    def tok_of(u):
        u = u or {}
        return int(u.get("prompt_tokens", 0)) + int(u.get("completion_tokens", 0))


# ---------------------------------------------------------------- S0 提取

def is_locked(name):
    return name.startswith("~$")


def convert_xls(path):
    """真 .xls -> .xlsx。先看是不是伪装的，再试 LibreOffice，再试 WPS/Excel COM。"""
    with open(path, "rb") as f:
        head = f.read(8)
    if head[:4] == b"PK\x03\x04":
        return path                      # 其实是 xlsx
    out_dir = os.path.join(os.path.dirname(path), "_out")
    os.makedirs(out_dir, exist_ok=True)
    dst = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0] + "_转.xlsx")
    if os.path.exists(dst):
        return dst
    cands = [r"C:\Program Files\LibreOffice\program\soffice.exe",
             r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
             shutil.which("soffice")]
    for so in [c for c in cands if c and os.path.exists(c)]:
        try:
            subprocess.run([so, "--headless", "--convert-to", "xlsx",
                            "--outdir", out_dir, path],
                           check=True, timeout=180,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            if os.path.exists(dst):
                return dst
        except Exception:
            pass
    ps = ("$ErrorActionPreference='Stop';"
          "$src='%s';$dst='%s';"
          "try{$a=New-Object -ComObject Excel.Application}catch{"
          "  $a=New-Object -ComObject KET.Application};"
          "$a.Visible=$false;$a.DisplayAlerts=$false;"
          "$w=$a.Workbooks.Open($src);$w.SaveAs($dst,51);$w.Close($false);"
          "$a.Quit()" % (path.replace("'", "''"), dst.replace("'", "''")))
    try:
        subprocess.run(["powershell.exe", "-NoProfile", "-Command", ps],
                       check=True, timeout=240,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        pass
    if os.path.exists(dst):
        return dst
    raise RuntimeError(
        "题库是 .xls，转 xlsx 失败（没找到 LibreOffice，COM 也不可用）。\n"
        "  手动用 WPS/Excel 另存为 .xlsx 放进同一文件夹，再跑一次。")


def norm_type(t):
    t = str(t or "")
    if "多选" in t or "多項" in t:
        return "多选题"
    if "判断" in t:
        return "判断题"
    if "单选" in t or "单项" in t:
        return "单选题"
    if "填空" in t:
        return "填空题"
    return (t.strip() or "单选题")


def split_opts(s):
    s = str(s or "").strip()
    if not s:
        return []
    for sep in ("$;$", "$$", "\n", "；;", "|"):
        if sep in s:
            # 有的题库写成「正确;$$错误」「电压;$$ 电阻$$ …」，分隔符旁边会粘一个分号
            return [x.strip(" ;；,，\t") for x in s.split(sep) if x.strip(" ;；,，\t")]
    return [s]


def is_header_row(r):
    """真表头：某一格是「题干/试题正文/题目/题目内容」，另一格是「题型」或「答案」。
    不能用「包含」判断 —— 「填写说明」页里有一大段文字列了这些词，会被误当表头。
    有的题库没有题型列（如 electronics 的 题号|题目内容|试题选项|试题答案），也算表头。"""
    cells = [c.strip() for c in r]
    has_tx = any(c in ("题干", "试题正文", "题目", "题目内容") for c in cells)
    has_ty = any(c == "题型" for c in cells)
    has_an = any(c in ("答案", "试题答案", "标准答案") for c in cells)
    return has_tx and (has_ty or has_an) and sum(1 for c in cells if c) >= 3


def find_col(header, names, prefer_exact=True):
    for nm in names:
        for i, h in enumerate(header):
            if h.strip() == nm:
                return i
    for nm in names:
        for i, h in enumerate(header):
            if nm in h:
                return i
    return -1


QTYPES = {"单选题", "多选题", "判断题", "填空题", "简答题", "论述题", "计算题",
          "排序题", "不定项选择题", "选择题", "多项选择题", "单项选择"}


def guess_headerless(rows):
    """没有表头的题库也能认：常见是「题型 | 题干 | 选项($;$) | 答案」四列，第一行就开题。
    按每一列的内容特征猜（题型词表 / 有没有 $;$ / 长文本 / 短答案），返回
    (c_ty, c_tx, c_op, c_an, c_sr)，认不出返回 None。
    """
    rs = [r for r in rows[:80] if any(r)]
    if len(rs) < 5:
        return None
    ncol = max(len(r) for r in rs)
    stat = {}
    for c in range(ncol):
        vals = [(r[c] if c < len(r) else "").strip() for r in rs]
        vals = [v for v in vals if v]
        if len(vals) < 5:
            continue
        n = float(len(vals))
        stat[c] = {
            "ty": sum(1 for v in vals if v in QTYPES) / n,
            "op": sum(1 for v in vals if "$;$" in v or "$; $" in v) / n,
            "long": sum(1 for v in vals if len(v) >= 12 and "$;$" not in v) / n,
            "short": sum(1 for v in vals if 1 <= len(v) <= 6) / n,
        }
    c_ty = next((c for c, s in stat.items() if s["ty"] >= 0.5), -1)
    if c_ty < 0:
        return None
    c_op = next((c for c, s in stat.items() if s["op"] >= 0.4), -1)
    pool = [c for c in stat if c not in (c_ty, c_op)]
    if not pool:
        return None
    c_tx = max(pool, key=lambda c: stat[c]["long"])
    if stat[c_tx]["long"] < 0.5:
        return None
    rest = [c for c in pool if c != c_tx]
    if not rest:
        return None
    c_an = max(rest, key=lambda c: stat[c]["short"])
    return c_ty, c_tx, c_op, c_an, -1


def read_bank(path):
    import openpyxl
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        path = convert_xls(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    best = None
    for ws in wb.worksheets:
        rows = [["" if c is None else str(c).strip() for c in r]
                for r in ws.iter_rows(values_only=True)]
        used = sum(1 for r in rows if any(r))
        # 有表头的 sheet 优先（防止「说明」页行数更多被误选），其次看 sheet 名
        has_head = any(is_header_row(r) for r in rows[:10])
        name_bonus = 300 if ("试题" in ws.title or "题库" in ws.title) else 0
        big = used >= 20                    # 「实例」「填写说明」这种十几行的小页不是题库
        hl = guess_headerless(rows) if not has_head else None
        score = used + name_bonus
        if big and has_head:
            score += 10000
        if big and hl:
            score += 4000
        if not big:
            score -= 6000
        if best is None or score > best[0]:
            best = (score, ws.title, rows)
    if not best or best[0] == 0:
        raise RuntimeError("题库里没读到内容：%s" % path)
    _, sheet, rows = best

    hi, header, hl = -1, None, None
    for i, r in enumerate(rows[:10]):
        if is_header_row(r):
            hi, header = i, r
            break
    if header is None:
        hl = guess_headerless(rows)
        if not hl:
            raise RuntimeError("题库[%s]里找不到表头（要有「题型」和「题干/试题正文」两列），"
                               "也不像无表头的四列题库" % sheet)
        c_ty, c_tx, c_op, c_an, c_sr = hl
        c_id = -1
        say("  题库没有表头，按列内容认出：题型=%d 题干=%d 选项=%d 答案=%d"
            % (c_ty, c_tx, c_op, c_an))
    else:
        c_id = find_col(header, ["试题编号", "编号", "题号"])
        c_ty = find_col(header, ["题型"])
        c_tx = find_col(header, ["题干", "试题正文", "题目"])
        c_op = find_col(header, ["试题选项", "选项"])
        c_an = find_col(header, ["试题答案", "标准答案", "答案"])
        c_sr = find_col(header, ["依据出处", "出处", "来源"])
    if c_tx < 0 or c_an < 0:
        raise RuntimeError("题库表头不全：题干=%d 答案=%d" % (c_tx, c_an))

    out, seen = [], set()
    for r in rows[hi + 1:]:
        def get(i):
            return r[i] if 0 <= i < len(r) else ""

        tx = get(c_tx)
        if not tx or len(tx) < 4:
            continue
        ty = norm_type(get(c_ty)) if c_ty >= 0 else ""
        ans = get(c_an).strip()
        opts = split_opts(get(c_op))
        if not ty:
            # 题库没有题型列时按内容判：两张固定卡→判断题；答案多个字母→多选题；否则单选
            if len(opts) == 2 and opts[0].strip() in ("正确", "错误", "对", "错", "是", "否"):
                ty = "判断题"
            elif len(set(ch for ch in ans.upper() if ch in LETTERS)) >= 2:
                ty = "多选题"
            else:
                ty = "单选题"
        if ty == "填空题":
            continue
        if ty == "判断题":
            opts = ["正确", "错误"]
            a = ans.upper()
            ans = "正确" if (a.startswith("正确") or a in ("A", "对", "√", "T", "TRUE", "1")) else "错误"
        else:
            ans = "".join(ch for ch in ans.upper() if ch in LETTERS)
            if not ans and opts:
                continue
        if not opts:
            continue
        key = norm_key(tx)[:80]
        if key in seen:
            continue
        seen.add(key)
        out.append({"编号": get(c_id), "题型": ty, "题干": tx, "选项": opts,
                    "答案": ans, "出处": get(c_sr)})
    return out


def docx_material(path):
    from docx import Document
    doc = Document(path)
    paras = []
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if t:
            paras.append(t)
    for tb in doc.tables:
        for row in tb.rows:
            cells = [c.text.strip() for c in row.cells]
            t = " | ".join([c for c in cells if c])
            if t:
                paras.append(t)
    return paras


def pptx_material(path):
    from pptx import Presentation
    prs = Presentation(path)
    pages = []
    for i, slide in enumerate(prs.slides, 1):
        buf = []
        for sh in slide.shapes:
            if sh.has_text_frame:
                t = (sh.text_frame.text or "").strip()
                if t:
                    buf.append(t)
            if getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    cells = [c.text.strip() for c in row.cells]
                    t = " | ".join([c for c in cells if c])
                    if t:
                        buf.append(t)
        if buf:
            pages.append("--- 第 %d 页 ---" % i)
            pages.extend(buf)
    return pages


def txt_material(path):
    """纯文本 / Markdown 材料：一行一段，空行跳过。同学导出的课件常是这种。"""
    for enc in ("utf-8-sig", "utf-8", "gbk"):
        try:
            with open(path, encoding=enc) as f:
                raw = f.read()
            break
        except UnicodeDecodeError:
            continue
    else:
        raise RuntimeError("这个 txt 的编码认不出来（试过 utf-8 / gbk）")
    paras = []
    for ln in raw.splitlines():
        t = ln.strip()
        if not t:
            continue
        t = re.sub(r"^#{1,6}\s*", "", t)          # Markdown 标题号去掉，留文字
        t = re.sub(r"^\s*[-*+]\s+", "", t)        # 列表符号去掉
        if t:
            paras.append(t)
    return paras


def toc_chapters(paras):
    chs = []
    pat = re.compile(r"^(?:第[一二三四五六七八九十百]+(?:章|篇|部分|单元|情境)|情境[一二三四五六七八九十]+)"
                     r"[\s　]*[^\s].{0,30}$")
    for p in paras:
        s = p.strip()
        if not pat.match(s):
            continue
        s = re.sub(r"[.．·…\s]+\d+$", "", s)          # 去目录页码
        s = re.sub(r"[.．·…]{3,}", " ", s).strip()
        s = re.sub(r"\s{2,}", " ", s)
        if 4 <= len(s) <= 34 and s not in chs:
            chs.append(s)
    return chs


def stage_s0(subj, args):
    out = os.path.join(subj, "_out")
    os.makedirs(out, exist_ok=True)
    files = [f for f in sorted(os.listdir(subj))
             if os.path.isfile(os.path.join(subj, f)) and not is_locked(f)]
    banks = [f for f in files if f.lower().endswith((".xls", ".xlsx", ".xlsm"))]
    if args.bank:
        bank = args.bank if os.path.isabs(args.bank) else os.path.join(subj, args.bank)
        if not os.path.exists(bank):
            raise RuntimeError("--bank 指定的题库不存在：%s" % bank)
    elif len(banks) == 1:
        bank = os.path.join(subj, banks[0])
    elif not banks:
        raise RuntimeError("文件夹里没有题库（.xls / .xlsx）")
    else:
        raise RuntimeError("文件夹里有 %d 份题库：%s\n用 --bank 指定其中一份"
                           % (len(banks), "、".join(banks)))
    reserved = ("标题.txt", "章.txt", "任务.txt", "先看我.txt", "怎么用.txt", "目录.txt", "顺序.txt")   # 这几种是说明/配置，不是材料
    docs = [f for f in files
            if f.lower().endswith((".docx", ".pptx", ".txt", ".md")) and f not in reserved]

    qs = read_bank(bank)
    if not qs:
        raise RuntimeError("题库解析出 0 道题：%s" % bank)

    mats, paras_all, chs = [], [], []
    for f in docs:
        p = os.path.join(subj, f)
        low = f.lower()
        try:
            if low.endswith(".docx"):
                ps = docx_material(p)
                if ps:
                    mats.append({"来源": f, "段落": ps})
                    paras_all += [(f, x) for x in ps]
                    chs += toc_chapters(ps)
                else:
                    say("  [跳过] %s：没有文字层（扫描件/纯图片），要用请先 OCR" % f)
            elif low.endswith((".txt", ".md")):
                ps = txt_material(p)
                if ps:
                    mats.append({"来源": f, "段落": ps})
                    paras_all += [(f, x) for x in ps]
                    chs += toc_chapters(ps)
                else:
                    say("  [跳过] %s：文件里没有文字" % f)
            else:
                ps = pptx_material(p)
                if ps:
                    mats.append({"来源": f, "段落": ps})
                    paras_all += [(f, x) for x in ps]
        except Exception as e:
            say("  [跳过] %s：%s: %s" % (f, type(e).__name__, e))

    chs = [c for c in chs if not re.search(r"[，。,.]$", c)][:20]
    txt = os.path.join(subj, "章.txt")
    if os.path.exists(txt):
        chs = [x.strip() for x in open(txt, encoding="utf-8-sig").read().splitlines()
               if x.strip()][:24]
        say("  章.txt 覆盖：%d 章" % len(chs))

    # 重跑 S0 别抹掉 S1 打的「块」标记（否则 S1 得重跑一遍）
    _bp = os.path.join(out, "题库.json")
    _old = {q.get("编号"): q.get("块") for q in jload(_bp, []) if q.get("块") is not None}
    if _old:
        _kept = 0
        for q in qs:
            if q.get("块") is None and q.get("编号") in _old:
                q["块"] = _old[q["编号"]]
                _kept += 1
        say("  沿用上次的块归属：%d 题" % _kept)
    atomic_dump(qs, os.path.join(out, "题库.json"))
    atomic_dump({"材料": mats, "章候选": chs}, os.path.join(out, "材料.json"))

    chars = sum(len(x) for _, x in paras_all)
    by_t = {}
    for q in qs:
        by_t[q["题型"]] = by_t.get(q["题型"], 0) + 1
    line("S0 提取", [("题库", "%s（sheet 自动选）" % os.path.basename(bank)),
                    ("题数", "%d 道  %s" % (len(qs), by_t)),
                    ("材料", "%d 个文件 / %d 段 / %d 字" % (len(mats), len(paras_all), chars)),
                    ("章候选", "%d 章 %s" % (len(chs), chs[:3] + ["…"] if len(chs) > 3 else chs))])
    return {"题数": len(qs), "材料字": chars, "文件数": len(mats)}


# ---------------------------------------------------------------- S1 建库

def split_long(p, limit=700):
    """超长段落按句子切，免得一个 2 万字的段把整块撑爆"""
    if len(p) <= limit:
        return [p]
    out, buf = [], ""
    for s in re.split(r"(?<=[。！？；\n])", p):
        if not s:
            continue
        if buf and len(buf) + len(s) > limit:
            out.append(buf)
            buf = ""
        buf += s
    if buf:
        out.append(buf)
    # 实在没有句末标点（OCR 表格残渣）：硬切，别留一个两万字的块
    hard = []
    for s in out:
        if len(s) <= limit * 2:
            hard.append(s)
            continue
        for i in range(0, len(s), limit):
            hard.append(s[i:i + limit])
    return hard


def stage_s1(subj, args):
    out = os.path.join(subj, "_out")
    qs = jload(os.path.join(out, "题库.json"), [])
    mat = jload(os.path.join(out, "材料.json"), {})
    mats = mat.get("材料", [])
    if not qs or not mats:
        raise RuntimeError("先跑 S0")

    # 1) 段落 -> 块（顺带按位置继承「当前章」：章标题在原文出现过，就用它，不让 AI 猜）
    chapters = mat.get("章候选") or []
    chset = {c: re.sub(r"[\s　]+", "", c) for c in chapters}

    def chap_of(p):
        k = re.sub(r"[\s　]+", "", p.strip())
        if len(k) < 4 or len(k) > 34:
            return []
        hits = []
        for c, kc in chset.items():
            if k == kc or k.startswith(kc) or (len(k) >= 6 and kc.startswith(k) and len(k) > len(kc) * 0.6):
                hits.append(c)
        return hits

    def chapterish(p):
        """看起来是章标题、但不在章.txt 的名单里（换了一本书/名字不一样）。
        这种情况要清掉「当前章」，不然上一章会被一路继承下去 —— 电机、高压都踩过。"""
        s = p.strip()
        return bool(re.match(r"^第[一二三四五六七八九十0-9]+[章篇]", s)) and len(s) <= 40

    # 块长自适应：目标「每块 ≈9 道题」，材料多就切大、材料少就切小（电机只有 4 万字，1500 会切太粗）
    total_chars = sum(len(p) for m in mats for p in m["段落"])
    want_blocks = max(20, min(90, int(round(len(qs) / 9.0))))
    if getattr(args, "blocks", 0):
        want_blocks = max(5, int(args.blocks))
    chunk = max(600, min(6000, int(total_chars / max(1, want_blocks))))
    min_chunk = max(300, int(chunk * 0.55))
    print("  切块目标：%d 块 / 每块约 %d 字（材料 %d 字，题 %d 道）"
          % (want_blocks, chunk, total_chars, len(qs)))

    chunks, cur, cur_len, cur_src, cur_page, cur_chap = [], [], 0, "", "", ""
    for m in mats:
        src = m["来源"]
        if cur and src != cur_src:
            chunks.append((cur_src, cur_page, cur_chap, "\n".join(cur)))
            cur, cur_len, cur_page, cur_chap = [], 0, "", ""
        for p in m["段落"]:
            p = p.strip()
            if not p:
                continue
            pm = re.match(r"^--- 第 (\d+) 页 ---$", p)
            if pm:
                if cur:
                    chunks.append((cur_src, cur_page, cur_chap, "\n".join(cur)))
                    cur, cur_len = [], 0
                cur_src = src
                cur_page = "第 %s 页" % pm.group(1)
                continue
            hits = chap_of(p)
            if len(hits) == 1:
                cur_chap = hits[0]
            elif not hits and chapterish(p):
                cur_chap = ""
            # 命中 2 个以上 = 目录页（一行里好几个章名），不参与继承，免得后面全被带错
            if not cur:
                cur_src, cur_page = src, (cur_page if src == cur_src else "")
            for piece in split_long(p):
                cur.append(piece)
                cur_len += len(piece)
                if cur_len >= chunk:
                    chunks.append((cur_src, cur_page, cur_chap, "\n".join(cur)))
                    cur, cur_len = [], 0
    if cur:
        chunks.append((cur_src, cur_page, cur_chap, "\n".join(cur)))
    # 合并太短的块：不跨文件、不跨章，也不把上一块撑成两万字
    merged = []
    for src, page, chap, t in chunks:
        prev = merged[-1] if merged else None
        same = (prev and prev[0] == src
                and not (chap and prev[2] and chap != prev[2])
                and len(prev[3]) + len(t) <= chunk * 1.6)
        if len(t) < min_chunk and same:
            merged[-1][3] += "\n" + t
            if chap and not merged[-1][2]:
                merged[-1][2] = chap
        else:
            merged.append([src, page, chap, t])

    blocks = []
    # 文件名里带章号（「情境二任务一…」「第三章…」）就直接定章，比正文里找标题可靠
    def head_key(s):
        m = re.match(r"^\s*(情境[一二三四五六七八九十]+|第[一二三四五六七八九十0-9]+[章篇]|Chapter\s*\d+)", s)
        return re.sub(r"\s+", "", m.group(1)) if m else None
    ckey = {}
    for c in chapters:
        hk = head_key(c)
        if hk:
            ckey[hk] = c
    src_chap = {}
    for m in mats:
        hk = head_key(os.path.splitext(os.path.basename(m["来源"]))[0])
        if hk and hk in ckey:
            src_chap[m["来源"]] = ckey[hk]
    for i, (src, page, chap, t) in enumerate(merged, 1):
        title = next((x for x in t.splitlines() if 6 <= len(x.strip()) <= 30), t[:24])
        blocks.append({"id": "b%02d" % i, "来源": src, "页": page,
                       "章": chap or src_chap.get(src, ""),
                       "标题": title.strip()[:30], "正文": t, "题目": []})

    # 2) 段落级索引：题先找「最像的那一段」，再落到那一段所在的块。
    #    只在块级别打分会退化成「谁短谁赢」——电工这门 49 道感抗/容抗全被吸进三相那一块。
    lines, l2b = [], []
    def skip_line(t):
        """图注/表注/水印/纯公式行不当「讲解句」用：它们关键词最密，会把题全吸过去，
        但一句可讲的内容都没有（电工这门就是被「图5.26 RR串联交流电路」这类句子带偏的）。"""
        if re.match(r"^(图|表|题|附图|附表)\s*[0-9０-９一二三四五六七八九十]", t):
            return True
        if "gqpdf" in t or "高清PDF" in t:
            return True
        return len(re.findall(r"[\u4e00-\u9fff]", t)) < 8

    for bi, b in enumerate(blocks):
        for ln in b["正文"].split("\n"):
            ln = ln.strip()
            if len(ln) >= 24 and not skip_line(ln):
                lines.append(ln)
                l2b.append(bi)
    ltok = [set(keywords(t)) for t in lines]
    ldf = {}
    for ts in ltok:
        for w in ts:
            ldf[w] = ldf.get(w, 0) + 1
    NL = max(1, len(lines))
    lidf = {w: math.log((NL + 1.0) / (c + 1.0)) + 1.0 for w, c in ldf.items()}
    llens = [max(1.0, len(ts)) for ts in ltok]
    # 太常见的词（>30% 段落都有）不进倒排表，否则候选爆炸、也几乎不带信息
    post = {}
    for i, ts in enumerate(ltok):
        for w in ts:
            if ldf[w] <= NL * 0.3:
                post.setdefault(w, []).append(i)

    # 块级 BM25 只当兜底（一段都对不上时用）
    df, docs, tfs = {}, [], []
    for b in blocks:
        toks = keywords(b["正文"])
        docs.append(set(toks))
        tf = {}
        for w in toks:
            tf[w] = tf.get(w, 0) + 1
        tfs.append(tf)
        for w in set(toks):
            df[w] = df.get(w, 0) + 1
    N = len(blocks)
    idf = {w: math.log((N + 1.0) / (c + 1.0)) + 1.0 for w, c in df.items()}
    blen = [max(1.0, len(d)) for d in docs]
    avg_len = sum(blen) / max(1, len(blen))
    K1, B = 1.2, 0.75

    def bm25(qtoks, bi):
        tf, dl = tfs[bi], blen[bi]
        s = 0.0
        for w in (qtoks & docs[bi]):
            if w not in idf:
                continue
            f = tf.get(w, 0)
            s += idf[w] * (f * (K1 + 1)) / (f + K1 * (1 - B + B * dl / avg_len))
        return s

    def best_block(qtoks):
        cand = set()
        for w in qtoks:
            p = post.get(w)
            if p:
                cand.update(p)
        best, bs = -1, 0.0
        for li in cand:
            inter = qtoks & ltok[li]
            if not inter:
                continue
            s = sum(lidf.get(w, 1.0) * (1 + (len(w) - 2) * 0.5) for w in inter)
            s /= math.sqrt(llens[li])
            if s > bs:
                bs, best = s, li
        if best >= 0:
            return l2b[best], bs
        return None, 0.0

    zero = 0
    for qi, q in enumerate(qs):
        toks = set(keywords(q["题干"] + " " + " ".join(q["选项"])))
        bi, bs = best_block(toks)
        if bi is None:                       # 一段都对不上：退回块级 BM25
            best, bs2 = 0, -1.0
            for bj, b in enumerate(blocks):
                if not b["正文"]:
                    continue
                s = bm25(toks, bj)
                if s > bs2:
                    bs2, best = s, bj
            bi, bs = best, bs2
        if bs <= 0:
            zero += 1
        blocks[bi]["题目"].append(qi)
        q["块"] = blocks[bi]["id"]

    atomic_dump(blocks, os.path.join(out, "模块.json"))
    atomic_dump(qs, os.path.join(out, "题库.json"))
    sizes = [len(b["正文"]) for b in blocks]
    use = [b for b in blocks if b["题目"]]
    line("S1 建库", [("块数", "%d 块（有题 %d 块）" % (len(blocks), len(use))),
                    ("块长", "平均 %d 字，最长 %d" % (sum(sizes) // max(1, len(sizes)), max(sizes))),
                    ("归块", "%d 题全部落块；零分题 %d" % (len(qs), zero))])
    return {"块数": len(blocks), "有题块": len(use), "零分题": zero}


# ---------------------------------------------------------------- S2 拆分

S2_TPL = """你在整理《{subj}》的期末复习资料。下面是课件原文的一个片段「{name}」，以及押在其中的 {n} 道题。

请把这些题拆成「学生读一句话就能答完」的小考点，每个考点是复习资料里的一节。
{chapter}
要求：
1. 本块共 {n} 道题，**必须正好输出 {k} 个考点**（代码已经算好了，多一个少一个都不收）；每个考点 4~12 道题，同类问法必须合并；宁可把两个相近的并成一个，也别把一道题单独成组；
1b. **一个考点只讲一件事**：不许把两类内容混进同一个考点，宁可多分一个考点。反例（都是错的）：「架空线路结构与参数」把杆塔导线绝缘子和电纳电抗混在一起；「调压措施与变压器分接头」把分接头位置和调压措施混在一起；「电压等级与联合系统」把电压等级和备用容量混在一起；
2. 「名称」≤12 字，是考点名（如「后备与选择性」），不要写「知识点一」；
3. 「一句话」20~30 字，必须是能直接答题的答案，不许写「掌握/理解/熟悉/包括/分为」；
4. 题号必须来自 1~{n}，每道题只出现一次，不能漏；题目之间意思相近就并进同一个考点。

题目（`题号|题干|标准答案`）：
{qs}

只输出 JSON，不要解释：
{{"考点":[{{"章":"{ch0}","名称":"12字内","一句话":"20~30字","题号":[1,2,3]}}]}}"""


def parse_json_obj(raw):
    if not raw:
        return None
    m = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", raw, re.S)
    cand = m.group(1) if m else None
    if not cand:
        i, j = raw.find("{"), raw.rfind("}")
        cand = raw[i:j + 1] if i >= 0 and j > i else None
    if not cand:
        return None
    try:
        return json.loads(cand)
    except Exception:
        try:
            return json.loads(cand.replace("，", ",").replace("：", ":"))
        except Exception:
            return None


def pick_best_kp(text, kps):
    """题干和哪个考点最像（bigram 重合）"""
    t = bigrams(text)
    best, bs = 0, -1
    for i, k in enumerate(kps):
        b = bigrams(k["名称"] + k.get("一句话", ""))
        s = len(t & b) / (math.sqrt(len(b)) or 1)
        if s > bs:
            bs, best = s, i
    return best


def clean_kps(raw_kps, nq, block, chapters):
    """把 AI 的考点表修成：题号不重不漏、章合法、名称不超长"""
    kps, used = [], set()
    chap_ok = set(chapters) if chapters else set()
    for k in raw_kps:
        if not isinstance(k, dict):
            continue
        name = str(k.get("名称") or "").strip()[:12]
        ids = []
        for x in (k.get("题号") or []):
            try:
                v = int(str(x).strip())
            except Exception:
                continue
            if 1 <= v <= nq and v not in used:
                used.add(v)
                ids.append(v)
        if not name or not ids:
            continue
        ch = str(k.get("章") or "").strip()
        if chap_ok and ch not in chap_ok:
            ch = block.get("章") or "其他"
        elif not chap_ok:
            ch = "全部"
        kps.append({"章": ch, "名称": name, "一句话": trim_one(str(k.get("一句话") or "").strip()),
                    "题号": ids})
    # 漏掉的题：归到最像的考点
    left = [i for i in range(1, nq + 1) if i not in used]
    if left:
        if not kps:
            kps = [{"章": "其他" if chap_ok else "全部", "名称": block["标题"][:12] or "整块",
                    "一句话": "", "题号": []}]
        for v in left:
            q = block["_题目"][v - 1]
            kps[pick_best_kp(q["题干"] + "".join(q["选项"]), kps)]["题号"].append(v)
    for k in kps:
        k["题号"].sort()
    # 代码兜底：AI 拆太碎就强制合并到 k_max 个（k_max 按「一个考点 8 题」算，别让考点变肥）
    k_max = 1 if nq <= 7 else max(2, int(math.ceil(nq / 8.0)))
    while len(kps) > k_max:
        victim = min(range(len(kps)), key=lambda i: len(kps[i]["题号"]))
        v = kps[victim]
        rest = [k for i, k in enumerate(kps) if i != victim]
        if not rest:
            break
        text = v["名称"] + "".join(block["_题目"][i - 1]["题干"] for i in v["题号"])
        tgt = pick_best_kp(text, rest)
        rest[tgt]["题号"].extend(v["题号"])
        rest[tgt]["题号"].sort()
        if not rest[tgt].get("一句话"):
            rest[tgt]["一句话"] = v.get("一句话", "")
        kps = rest
    return kps, len(left)


def stage_s2(subj, args):
    out = os.path.join(subj, "_out")
    blocks = jload(os.path.join(out, "模块.json"), [])
    qs = jload(os.path.join(out, "题库.json"), [])
    mat = jload(os.path.join(out, "材料.json"), {})
    chapters = mat.get("章候选") or []
    prog = os.path.join(out, "进度.json")
    st = jload(prog, {}).setdefault("s2", {})
    todo = [b for b in blocks if b["题目"] and (args.force or b["id"] not in st)]
    todo.sort(key=lambda b: -len(b["题目"]))          # 题多的块先跑，--limit 时更有代表性
    if args.limit:
        todo = todo[:args.limit]

    est_in = sum(400 + sum(len(qs[i]["题干"][:70]) + 8 for i in b["题目"]) for b in todo)
    tin, tout = int(est_in / 1.5), 400 * len(todo)
    line("S2 拆分（要花钱）", [
        ("待跑块", "%d 块（已完成 %d）" % (len(todo), len(st))),
        ("预估 token", "输入 ~%d / 输出 ~%d（%d 字材料）" % (tin, tout, est_in)),
        ("预估费用", "≈ %.3f 元（并发 %d）" % (cost(tin, tout), CFG["workers"]))])
    if not todo:
        say("  没有待跑的块。")
        return {"块": 0}
    if not gate(args):
        return {"块": 0, "跳过": True}

    ai = AI()
    lock = threading.Lock()

    def work(b):
        b2 = dict(b)
        b2["_题目"] = [qs[i] for i in b["题目"]]
        ql = "\n".join("%d|%s|%s" % (n, str(q["题干"])[:70], q["答案"])
                       for n, q in enumerate(b2["_题目"], 1))
        chp = ""
        if chapters:
            chp = ("章只能从这 %d 个里选（一字不改）：\n" % len(chapters)
                   + "\n".join("- " + c for c in chapters))
            if b.get("章"):
                chp += "\n这一块在原文里的位置属于《%s》，除非明显不符，否则就用它。" % b["章"]
        else:
            chp = "章统一写「全部」。"
        prompt = S2_TPL.format(subj=os.path.basename(subj), name=b["标题"], n=len(b["题目"]),
                               k=(1 if len(b["题目"]) <= 7 else max(2, int(math.ceil(len(b["题目"]) / 8.0)))),
                               chapter=chp, qs=ql, ch0=(chapters[0] if chapters else "全部"))
        raw, u = ai.call(prompt, temp=0.2, timeout=180, extra=NOTHINK)
        data = parse_json_obj(raw) or {}
        kps, left = clean_kps(data.get("考点", []), len(b["题目"]), b2, chapters)
        return (b["id"], kps, left,
                int(u.get("prompt_tokens", 0)), int(u.get("completion_tokens", 0)),
                money(u)[0], raw[:120])

    done, fail = 0, 0
    with ThreadPoolExecutor(max_workers=CFG["workers"]) as ex:
        futs = [ex.submit(work, b) for b in todo]
        for fu in as_completed(futs):
            try:
                bid, kps, left, tin, tout, mc, raw = fu.result()
            except Exception as e:
                fail += 1
                say("  [失败] %s: %s" % (type(e).__name__, e))
                continue
            with lock:
                st[bid] = {"考点": kps, "tin": tin, "tout": tout, "cost": mc,
                           "补题": left, "raw": raw}
                save_prog(prog, st2=st)
            done += 1
            say("  %2d/%d  %s → %d 考点（补 %d 题）" % (done, len(todo), bid, len(kps), left))

    allk = [k for v in st.values() for k in v["考点"]]
    cnt = sum(len(k["题号"]) for k in allk)
    spent = sum(st[b["id"]].get("cost", 0) for b in todo if b["id"] in st)   # 只算本次
    total_all = sum(v.get("cost", 0) for v in st.values())
    line("S2 完成", [("块", "成功 %d / 失败 %d" % (done, fail)),
                    ("考点", "%d 个" % len(allk)),
                    ("题", "%d 题（题库 %d）" % (cnt, len(qs))),
                    ("本次实花", "%.3f 元" % spent),
                    ("累计已花", "%.3f 元（整个科目）" % total_all)])
    return {"考点": len(allk), "失败": fail}


# ---------------------------------------------------------------- S3 要点

S3_TPL = """你是{subj}课的老师，给同学写一个知识点的讲解。

知识点：{name}
一句话（已定，别改）：{one}

材料一：课件原文（节选）
「{body}」

材料二：教材同章段落（节选）
「{book}」

材料三：这个知识点下面的 {n} 道题（含标准答案）
{q}

要求：
0. 第一行先写「一句话：<内容>」——20~30 字，必须是能直接回答一道题的结论（不是「掌握/理解/熟悉」这类学习目标）；写不出来就写现有那句。
1. 「原理」4~6 条：写为什么 / 是什么 / 公式 / 前提 / 因果，每条 1~2 句、约 20~70 字；公式用纯文本；每条尽量「原理 + 判断结果」。
2. 「解题步骤」4~6 条：写拿到题先做什么、再做什么、最后怎么核对；每条以动作开头、带序号（1. 2. 3.…），覆盖单选/多选/判断；写判据，但禁止出现选项字母（A/B/C/D）。
3. 「易错点」4~5 条：每条写「把 A 误认为 B：正确说法…」或「混淆 X 与 Y：…」或「误认为…：实际上…」，必须写正确说法与理由；禁止出现选项字母。
4. 只写材料里有依据的话；数值必须与材料一致，材料里没有就别写；不要写「掌握/理解/熟悉/重点掌握」等空话。
5. 输出格式（别的字不要）：

一句话：<20~30 字的答案>
## 原理
· <原理要点>
## 解题步骤
1. <可执行步骤>
## 易错点
· <错法 + 正解>
"""


def q_lines(qs):
    out = []
    for i, q in enumerate(qs, 1):
        if q["题型"] == "判断题":
            opts = "A.正确 / B.错误"
        else:
            opts = " / ".join("%s.%s" % (LETTERS[j], o) for j, o in enumerate(q["选项"]))
        out.append("%d. [%s] %s  %s  答案：%s" % (i, q["题型"], q["题干"], opts, q["答案"]))
    return "\n".join(out)


def verify_kp(qs, lecture, ai):
    prompt = ("下面是某知识点的【讲解】和 %d 道题。\n\n【讲解】\n%s\n\n【题目】\n%s\n\n"
              "请只用上面的讲解去答每一道题。输出格式：每行「题号:答案字母」，例如 1:A\n"
              "多选题写多个字母，如 7:AC；判断题 A=正确、B=错误。不要解释。"
              % (len(qs), lecture, q_lines(qs)))
    raw, u = ai.call(prompt, temp=0, timeout=300, extra=NOTHINK)
    got = {}
    for m in re.finditer(r"(\d+)\s*[:：]\s*([A-Ga-g]+)", raw):
        got[int(m.group(1))] = set(m.group(2).upper())
    bad = []
    for i, q in enumerate(qs, 1):
        ans = q["答案"].strip().upper()
        if q["题型"] == "判断题":
            want = {"A"} if (ans.startswith("正确") or ans == "A") else {"B"}
        else:
            want = set(ch for ch in ans if ch in LETTERS)
        if not want or got.get(i) != want:
            bad.append((i, q["题干"][:40], q["答案"], got.get(i)))
    return (len(qs) - len(bad), len(qs), bad,
            int(u.get("prompt_tokens", 0)), int(u.get("completion_tokens", 0)),
            money(u)[0])


def parse_lecture(raw):
    groups, cur, one = [], None, ""
    limits = {"原理": 6, "解题步骤": 6, "易错点": 5}
    for ln in (raw or "").splitlines():
        s = ln.strip()
        if not s:
            continue
        mo = re.match(r"^一句话[：:]\s*(.+)$", s)
        if mo:
            one = mo.group(1).strip()
            continue
        m = re.match(r"^#+\s*(.+)$", s)
        if m:
            cur = (m.group(1).strip(" ：:*"), [])
            groups.append(cur)
            continue
        if cur is not None:
            t = ""
            if s[0] in "·•-—*":
                t = re.sub(r"^[·•\-—*\s]+", "", s).strip("* ")
            elif re.match(r"^\d+[.、)）]\s*", s):
                t = s
            if t and not LEAK.search(t) and len(cur[1]) < limits.get(cur[0], 5):
                cur[1].append(t)
    return [(g, it) for g, it in groups if it], one


def trim_one(one, limit=34):
    """一句话压到 limit 以内：在标点处断开，保前半句"""
    one = (one or "").strip()
    if len(one) <= limit:
        return one
    cuts = [m.end() for m in re.finditer(r"[，；。、]", one)]
    best = ""
    for c in cuts:
        if 18 <= c <= limit:
            best = one[:c].rstrip("，；。、")
    if best:
        return best
    return one[:limit].rstrip("，；。、")


def stage_s3(subj, args):
    out = os.path.join(subj, "_out")
    blocks = {b["id"]: b for b in jload(os.path.join(out, "模块.json"), [])}
    qs = jload(os.path.join(out, "题库.json"), [])
    mat = jload(os.path.join(out, "材料.json"), {})
    chapters = mat.get("章候选") or []
    prog = os.path.join(out, "进度.json")
    st = jload(prog, {}).setdefault("s2", {})
    done3 = jload(prog, {}).setdefault("s3", {})

    # 组装考点（保持块序、块内按 AI 顺序）
    kps = []
    for bid in sorted(st):
        b = blocks.get(bid)
        if not b:
            continue
        for k in st[bid]["考点"]:
            qs_k = [qs[b["题目"][i - 1]] for i in k["题号"]]
            if not qs_k:
                continue
            uid = hashlib.md5(("%s|%s|%s" % (bid, k["名称"],
                                             ",".join(map(str, k["题号"])))).encode()).hexdigest()[:10]
            kps.append({"uid": uid, "章": k["章"] if chapters else (k["章"] or "全部"),
                        "名称": k["名称"], "一句话": k.get("一句话", ""),
                        "题号": k["题号"], "块": bid, "题": qs_k})
    todo = [k for k in kps if k["uid"] not in done3]
    if args.limit:
        todo = todo[:args.limit]

    est_in = sum(3000 + 80 * len(k["题"]) for k in todo)
    est_ver = sum(1200 + 80 * len(k["题"]) for k in todo)
    tin = int((est_in + est_ver) / 1.5)
    tout = sum(600 + 12 * len(k["题"]) for k in todo)
    line("S3 要点（要花钱）", [
        ("考点", "%d 个（已完成 %d）" % (len(todo), len(done3))),
        ("预估 token", "输入 ~%d / 输出 ~%d（生成 + 逐题校验，最多重写一轮）" % (tin, tout)),
        ("预估费用", "≈ %.3f 元（并发 %d）" % (cost(tin, tout), CFG["workers"]))])
    if not todo:
        say("  没有待跑的考点。")
        return {"考点": 0}
    if not gate(args):
        return {"考点": 0, "跳过": True}

    ai = AI()
    lock = threading.Lock()
    paras = []
    for m in mat.get("材料", []):
        for p in m["段落"]:
            if len(p) >= 12:
                paras.append(p)

    def pick_book(text, limit=900):
        probe = bigrams(text)
        scored = []
        for p in paras:
            b = bigrams(p)
            if b:
                scored.append((len(probe & b) / math.sqrt(len(b)), p))
        scored.sort(key=lambda x: -x[0])
        got, n = [], 0
        for _, p in scored:
            if n + len(p) > limit:
                continue
            got.append(p)
            n += len(p)
            if n >= limit * 0.85:
                break
        return "\n".join(got)

    def pick_body(b, text, limit=1000):
        """块可能很大（几千字），只挑和这个考点的题最相关的段落送进 prompt"""
        ps = [x.strip() for x in b["正文"].split("\n") if len(x.strip()) >= 8]
        if len(ps) <= 1 or len(b["正文"]) <= limit:
            return b["正文"][:limit]
        probe = bigrams(text)
        scored = []
        for i, p in enumerate(ps):
            bb = bigrams(p)
            if bb:
                scored.append((len(probe & bb) / math.sqrt(len(bb)), i, p))
        scored.sort(key=lambda x: -x[0])
        keep, n = [], 0
        for _, i, p in scored:
            if n + len(p) > limit:
                continue
            keep.append(i)
            n += len(p)
            if n >= limit * 0.85:
                break
        keep.sort()
        return "\n".join(ps[i] for i in keep) if keep else b["正文"][:limit]

    def work(k):
        b = blocks[k["块"]]
        qtxt = q_lines(k["题"])
        text = k["名称"] + k.get("一句话", "") + "".join(q["题干"][:30] for q in k["题"])
        body = pick_body(b, text)
        book = pick_book(text)
        prompt = S3_TPL.format(subj=os.path.basename(subj), name=k["名称"],
                               one=k.get("一句话", ""), body=body, book=book,
                               n=len(k["题"]), q=qtxt)
        raw, u1 = ai.call(prompt, temp=0.3, timeout=300, extra=(None if args.think else NOTHINK))
        groups, one = parse_lecture(raw)
        tin, tout = int(u1.get("prompt_tokens", 0)), int(u1.get("completion_tokens", 0))
        mc = money(u1)[0]
        lec = "\n".join(g + "\n" + "\n".join("· " + p for p in it) for g, it in groups)
        ok, total, bad, t2in, t2out, mc2 = verify_kp(k["题"], lec, ai)
        tin += t2in
        tout += t2out
        mc += mc2
        if ok < total:
            raw2, u2 = ai.call(prompt, temp=0.2, timeout=300, extra=(None if args.think else NOTHINK))
            g2, one2 = parse_lecture(raw2)
            tin += int(u2.get("prompt_tokens", 0))
            tout += int(u2.get("completion_tokens", 0))
            mc += money(u2)[0]
            lec2 = "\n".join(g + "\n" + "\n".join("· " + p for p in it) for g, it in g2)
            ok2, tot2, bad2, t3in, t3out, mc3 = verify_kp(k["题"], lec2, ai)
            tin += t3in
            tout += t3out
            mc += mc3
            if ok2 >= ok:
                groups, ok, total, bad = g2, ok2, tot2, bad2
                if one2:
                    one = one2
        return k["uid"], {"一句话": trim_one(one or k.get("一句话", "")),
                          "要点组": [[g, it] for g, it in groups],
                          "通过": ok, "题数": total,
                          "错题": [x[0] for x in bad][:5],
                          "tin": tin, "tout": tout, "cost": mc}

    done, fail = 0, 0
    with ThreadPoolExecutor(max_workers=CFG["workers"]) as ex:
        futs = [ex.submit(work, k) for k in todo]
        for fu in as_completed(futs):
            try:
                uid, rec = fu.result()
            except Exception as e:
                fail += 1
                say("  [失败] %s: %s" % (type(e).__name__, e))
                continue
            with lock:
                done3[uid] = rec
                save_prog(prog, st2=st, st3=done3)
            done += 1
            flag = "OK " if rec["通过"] == rec["题数"] else "差 "
            say("  %2d/%d %s 过 %d/%d" % (done, len(todo), flag, rec["通过"], rec["题数"]))

    full = [k for k in kps if k["uid"] in done3]
    pas = sum(1 for k in full if done3[k["uid"]]["通过"] == done3[k["uid"]]["题数"])
    run = [k for k in todo if k["uid"] in done3]          # 只算本次跑的，别把历史花费算进来
    tin = sum(done3[k["uid"]].get("tin", 0) for k in run)
    tout = sum(done3[k["uid"]].get("tout", 0) for k in run)
    mc = sum(done3[k["uid"]].get("cost", 0) for k in run)
    tc = sum(done3[k["uid"]].get("cost", 0) for k in full)
    line("S3 完成", [("考点", "%d 个（新跑 %d，失败 %d）" % (len(full), done, fail)),
                    ("逐题校验", "%d 个全过 / %d" % (pas, len(full))),
                    ("本次实花", "%.3f 元（输入 %d + 输出 %d token）" % (mc, tin, tout)),
                    ("累计已花", "%.3f 元（整个科目）" % tc)])
    return {"考点": len(full), "全过": pas}


# ---------------------------------------------------------------- S4 排版

HEAD = """<!DOCTYPE html><html lang=zh><meta charset=utf-8><meta name=viewport content='width=device-width,initial-scale=1'><title>{title}</title><style>
:root{{--g:#1e8449;--r:#c0392b;--b:#1f6feb}}
*{{box-sizing:border-box}}
body{{margin:0;padding:14px 14px 60px;font:16px/1.65 -apple-system,"Segoe UI","Microsoft YaHei",sans-serif;
     color:#1a1a1a;background:#fafafa;max-width:560px;margin:0 auto}}
h1{{font-size:22px;margin:6px 0 4px}}
.sub{{color:#777;font-size:13px;margin-bottom:10px}}
.bar{{position:sticky;top:0;background:#fafafa;padding:8px 0;display:flex;gap:8px;align-items:center;z-index:9}}
#kw{{flex:1;padding:8px 10px;border:1px solid #ddd;border-radius:8px;font-size:15px}}
button{{padding:8px 12px;border:1px solid #ddd;background:#fff;border-radius:8px;font-size:14px;cursor:pointer}}
details.ch{{margin:10px 0;border:1px solid #e6e6e6;border-radius:10px;background:#fff}}
details.ch>summary{{padding:12px 14px;font-weight:700;font-size:17px;cursor:pointer;list-style:none}}
details.ch>summary::-webkit-details-marker{{display:none}}
details.ch>summary::before,details.kp>summary::before{{content:"▸";display:inline-block;
 flex:0 0 auto;color:#9aa4b2;font-size:13px;margin-right:2px}}
details[open]>summary::before{{content:"▾"}}
details.kp{{margin:6px 12px;border-left:3px solid #eaeaea;padding:2px 0 2px 10px}}
details.kp>summary{{cursor:pointer;list-style:none;padding:6px 0}}
details.kp>summary::-webkit-details-marker{{display:none}}
.kn{{font-weight:600}}
.kq{{color:#999;font-size:12px;margin-left:6px}}
.one{{background:#fff8e1;border-left:3px solid #f0b400;padding:8px 10px;margin:6px 0;font-size:15px}}
h4{{font-size:13px;color:var(--g);margin:10px 0 4px;font-weight:600}}
details.lec{{margin:8px 0 10px;border:1px solid #dde3ea;border-radius:8px;background:#fbfcfd}}
details.lec>summary{{cursor:pointer;list-style:none;padding:9px 12px;font-size:14px;
 color:#2d6a9f;font-weight:600}}
details.lec>summary::-webkit-details-marker{{display:none}}
details.lec>summary::before{{content:"▸ ";font-size:12px}}
details.lec[open]>summary::before{{content:"▾ "}}
details.lec .lecbody{{padding:2px 12px 12px;line-height:1.8}}
details.lec h4:first-child{{margin-top:4px}}
.li{{font-size:14.5px;margin:2px 0;padding-left:2px}}
.q{{border-top:1px dashed #eee;padding:8px 0}}
.q .t{{font-size:15px}}
.q ol{{list-style:none;padding:0;margin:6px 0 0}}
.q li{{padding:5px 8px;border-radius:6px;font-size:14.5px;margin:2px 0}}
.q li.ok{{background:#e8f7ee;color:#14663a}}
.al{{color:#888;font-size:13px;margin-top:4px}}
body.hide .q li.ok{{background:none;color:inherit}}
body.hide .al{{visibility:hidden}}
.hidden{{display:none}}

details.kp>summary{{display:flex;align-items:center;gap:8px;flex-wrap:nowrap}}
details.kp>summary .rank{{flex:0 0 auto;min-width:26px;height:26px;border-radius:8px;background:#2563eb;color:#fff;
 font-size:13px;display:flex;align-items:center;justify-content:center;font-weight:700}}
details.kp>summary .kn{{flex:1;min-width:0}}
details.kp>summary .cnt{{flex:0 0 auto;font-size:12px;color:#b45309;background:#fff7ed;
 border:1px solid #fed7aa;border-radius:999px;padding:1px 8px;font-weight:600;white-space:nowrap}}
details.kp>summary .meta{{display:block;font-weight:400;font-size:12px;color:#7b8794;line-height:1.45;margin-top:1px}}
.foot{{color:#8a94a3;font-size:12px;line-height:1.75;margin:26px 0 8px;border-top:1px dashed #e5e7eb;padding-top:12px}}
.foot code{{background:#f3f4f6;color:#374151;padding:1px 5px;border-radius:5px;font-size:12px}}
</style><body>
<h1>{h1}</h1><div class=sub>{sub}</div>
<div class=bar><input id=kw placeholder="搜知识点 / 搜题干…"><button id=tg>答案：显示</button></div>
"""

TAIL = """<div class=foot>想换成你自己的题库：把 <code>题库.xlsx</code>（表头要有 题型/题干/答案，有 选项 更好）
和课件（<code>.docx .pptx .txt .md</code>）放进一个文件夹，然后跑
<code>python run_pipeline.py 你的文件夹 --stage all --yes</code> · 详细步骤见 <code>流水线_怎么用.md</code>
<br>考点数由内容聚类决定，一门课通常 40~70 个；本示例只有 20 题，所以是 3 个。</div>
<script>
const kw=document.getElementById('kw');
kw.addEventListener('input',()=>{
  const v=kw.value.trim();
  document.querySelectorAll('details.kp').forEach(d=>{
    const hit=!v||d.dataset.txt.includes(v);
    d.classList.toggle('hidden',!hit);
    if(v&&hit)d.open=true;
  });
  document.querySelectorAll('details.ch').forEach(c=>{
    const any=[...c.querySelectorAll('details.kp')].some(d=>!d.classList.contains('hidden'));
    c.classList.toggle('hidden',!any); if(v&&any)c.open=true;
  });
});
const tg=document.getElementById('tg');
tg.onclick=()=>{document.body.classList.toggle('hide');
  tg.textContent=document.body.classList.contains('hide')?'答案：隐藏':'答案：显示';};
</script></body></html>"""


def esc(s):
    return html.escape(str(s), quote=True)


CALC_CSS = ('<style>.q.qhide{display:none}details.kp.kempty{display:none}'
            'details.ch.cempty{display:none}'
            '.q[data-calc="1"]{border-left:3px solid #f0b400;padding-left:8px}'
            '@media(max-width:430px){.bar{flex-wrap:wrap}#kw{flex:1 1 100%}}</style>')

CALC_JS = """<script>
(function(){var cb=document.getElementById('calc');if(!cb)return;var mode=0;
var LAB=['只看要算的','只看不用算的','全部题'];
function apply(){
  document.querySelectorAll('details.kp').forEach(function(k){
    var qs=k.querySelectorAll('.q'),vis=0;
    qs.forEach(function(q){
      var c=q.getAttribute('data-calc')==='1';
      var hide=(mode===1&&!c)||(mode===2&&c);
      q.classList.toggle('qhide',hide);if(!hide)vis++;
    });
    k.classList.toggle('kempty',vis===0);
  });
  document.querySelectorAll('details.ch').forEach(function(c){
    c.classList.toggle('cempty',c.querySelectorAll('details.kp:not(.kempty)').length===0);
  });
}
cb.onclick=function(){mode=(mode+1)%3;cb.textContent=LAB[mode];apply();};
})();
</script>"""


def q_html(q, calc=None):
    tag = ' data-calc="1"' if calc else ""
    if q["题型"] == "判断题":
        opts, letters = ["正确", "错误"], ("A" if str(q["答案"]).startswith("正确") else "B")
    else:
        opts = q["选项"]
        letters = "".join(ch for ch in str(q["答案"]).upper() if ch in LETTERS)
    lis = []
    for j, o in enumerate(opts):
        k = LETTERS[j] if j < len(LETTERS) else "?"
        cls = "opt ok" if k in letters else "opt"
        lis.append('<li data-k="%s" class="%s">%s. %s</li>' % (k, cls, k, esc(o)))
    return ('<div class="q"%s data-a="%s"><div class="t">%s</div><ol>%s</ol>'
            '<div class="al">答案：%s</div></div>'
            % (tag, ",".join(letters), esc(q["题干"]), "".join(lis), letters))


def type_meta(qs):
    order = ["单选题", "多选题", "判断题", "填空题"]
    cnt = {}
    for q in qs:
        cnt[q["题型"]] = cnt.get(q["题型"], 0) + 1
    parts = []
    for t in order:
        if cnt.get(t):
            parts.append("%s %d" % (t.replace("题", ""), cnt[t]))
    return " / ".join(parts)


def stage_s4(subj, args):
    out = os.path.join(subj, "_out")
    qs = jload(os.path.join(out, "题库.json"), [])
    flags = jload(os.path.join(out, "计算标记.json"), {})
    calc_ids = set()
    for fk, fv in flags.items():
        try:
            fi = int(fk)
        except (TypeError, ValueError):
            continue
        if fv == "算" and 1 <= fi <= len(qs):
            calc_ids.add(id(qs[fi - 1]))
    use_calc = bool(calc_ids)
    blocks = {b["id"]: b for b in jload(os.path.join(out, "模块.json"), [])}
    mat = jload(os.path.join(out, "材料.json"), {})
    chapters = mat.get("章候选") or []
    prog = jload(os.path.join(out, "进度.json"), {})
    st2, st3 = prog.get("s2", {}), prog.get("s3", {})
    if not st2:
        raise RuntimeError("先跑 S2；已有 %d 个块" % len(st2))

    kps, no_lec = [], []
    for bid in sorted(st2):
        b = blocks.get(bid)
        if not b:
            continue
        for k in st2[bid]["考点"]:
            qs_k = [qs[b["题目"][i - 1]] for i in k["题号"] if 1 <= i <= len(b["题目"])]
            if not qs_k:
                continue
            uid = hashlib.md5(("%s|%s|%s" % (bid, k["名称"],
                                             ",".join(map(str, k["题号"])))).encode()).hexdigest()[:10]
            rec = st3.get(uid, {})
            groups = rec.get("要点组") or []
            if not groups:                      # 三层讲解没生成，就别放进页面（放进去像个空壳）
                no_lec.append(k["名称"])
                continue
            kps.append({"章": k["章"] if chapters else (k["章"] or "全部"),
                        "名称": k["名称"], "一句话": rec.get("一句话") or k.get("一句话", ""),
                        "要点组": groups, "题": qs_k,
                        "通过": rec.get("通过"), "题数": rec.get("题数"),
                        "块": bid, "uid": uid})

    # —— 顺序：科目里放了 目录.txt（一行一个考点/章/小节名）就按课本目录排，没放就按题数排
    cat, cat_src = [], ""
    for fn in ("目录.txt", "顺序.txt"):
        fp = os.path.join(subj, fn)
        if os.path.exists(fp):
            try:
                cat = [x.strip() for x in open(fp, encoding="utf-8-sig").read().splitlines()
                       if x.strip() and not x.strip().startswith("#")]
            except Exception:
                cat = []
            if cat:
                cat_src = fn
                break

    def _nk(x):
        return re.sub(r"[\s，。、：；（）()“”\"'·—\-…]", "", str(x or ""))

    def cat_pos(*names):
        """这条考点在目录里的位置；匹配不上给一个大数（排最后）"""
        if not cat:
            return 10 ** 6
        for i, c in enumerate(cat):
            cn = _nk(c)
            if not cn:
                continue
            for nm in names:
                n = _nk(nm)
                if not n:
                    continue
                if cn in n or n in cn or (len(cn) >= 4 and cn[:4] in n):
                    return i
        return 10 ** 6

    have = {}
    for k in kps:
        have[k["章"]] = have.get(k["章"], 0) + 1
    if cat:
        chap_list = sorted(have, key=lambda c: min(
            [cat_pos(k["名称"], k["章"]) for k in kps if k["章"] == c] or [10 ** 6]))
    else:
        order = ["基础"] + [c for c in chapters if c != "基础"] if chapters else []
        chap_list = [c for c in order if c in have]
        chap_list += [c for c in have if c not in chap_list]
        if "其他" in chap_list:
            chap_list.remove("其他")
            chap_list.append("其他")

    def kp_key(k):
        return (cat_pos(k["名称"], k["章"]), -len(k["题"]))

    # 名次：有目录 → 按课本顺序 1,2,3…；没目录 → 按题数降序，同题数同名次、后面跳号
    orderd = [k for c in chap_list for k in sorted([x for x in kps if x["章"] == c], key=kp_key)]
    if cat:
        rank = {id(k): pos for pos, k in enumerate(orderd, 1)}
    else:
        # 名次是全局考频排名：跟章内顺序无关，1 页里 80 个考点一起排
        rank, last_n, last_r = {}, None, 0
        for pos, k in enumerate(sorted(kps, key=lambda x: (-len(x["题"]), x["名称"])), 1):
            if len(k["题"]) != last_n:
                last_r, last_n = pos, len(k["题"])
            rank[id(k)] = last_r

    title = os.path.basename(subj)
    tp = os.path.join(subj, "标题.txt")
    if os.path.exists(tp):
        try:
            first = open(tp, encoding="utf-8-sig").read().strip().splitlines()
            if first and first[0].strip():
                title = first[0].strip()
        except Exception:
            pass

    lead = ("蓝框数字＝课本目录顺序（来源：%s）" % cat_src) if cat else "蓝框数字＝考频排名（题越多越靠前）"
    parts = [HEAD.format(title=esc(title) + " · 知识点目录",
                         h1=esc(title) + " · 知识点目录",
                         sub=lead + " · %d 个知识点 · %d 题 · %d 章 · 每个知识点都能用一句话答完"
                             % (len(kps), sum(len(k["题"]) for k in kps), len(chap_list)))]
    used = 0
    for ci, ch in enumerate(chap_list):
        ks = [k for k in kps if k["章"] == ch]
        ks.sort(key=kp_key)
        # 圈号跟着「章.txt 里的序号」走，缺章时号码不串（⑥ 不会跑到项目8 头上）
        idx = chapters.index(ch) if (chapters and ch in chapters) else ci
        num = CIRCLED[idx] if idx < len(CIRCLED) else "%d." % (idx + 1)
        parts.append('<details class=ch><summary>%s %s<span class=kq>%d 个知识点 · %d 题</span></summary>'
                     % (num, esc(ch), len(ks), sum(len(k["题"]) for k in ks)))
        for k in ks:
            txt = " ".join([k["名称"], k["一句话"]]
                           + [p for _, its in k["要点组"] for p in its]
                           + [q["题干"] for q in k["题"]])
            parts.append('<details class=kp data-txt="%s"><summary><span class=rank>%d</span>'
                         '<span class=kn>%s<span class=meta>%s</span></span>'
                         '<span class=cnt>考过 %d 次</span></summary>\n'
                         % (esc(txt), rank[id(k)], esc(k["名称"]), esc(type_meta(k["题"])), len(k["题"])))
            parts.append('<div class=one>%s</div>\n' % esc(k["一句话"]))
            n_li = sum(len(its) for _, its in k["要点组"])
            parts.append('<details class=lec><summary>讲清楚这个考点（%d 条）</summary><div class=lecbody>\n' % n_li)
            for gname, items in k["要点组"]:
                parts.append("<h4>%s</h4>\n" % esc(gname))
                for it in items:
                    prefix = "" if re.match(r"^\d+[.、)）]\s*", it) else "· "
                    parts.append("<div class=li>%s%s</div>\n" % (prefix, esc(it)))
            parts.append("</div></details>\n")
            for q in k["题"]:
                parts.append(q_html(q, (id(q) in calc_ids) if use_calc else None) + "\n")
                used += 1
            parts.append("</details>\n")
        parts.append("</details>\n")
    parts.append(TAIL)
    page = "".join(parts)

    if use_calc:
        page = page.replace('<button id=tg>答案：显示</button>',
                            '<button id=tg>答案：显示</button><button id=calc>只看要算的</button>', 1)
        page = page.replace('<body>', '<body>' + CALC_CSS, 1)
        page = page.replace('</script></body></html>', '</script>' + CALC_JS + '</body></html>')

    dst = os.path.join(out, "看题版_%s.html" % os.path.basename(subj))
    atomic_text(page, dst)

    n_kp = page.count("<details class=kp ")
    n_ch = page.count("<details class=ch>")
    n_q = page.count('<div class="q"')
    n_al = page.count('<div class="al">')
    n_rank = page.count("class=rank>")
    n_cnt = page.count("class=cnt>")
    n_meta = page.count("class=meta>")
    n_txt = page.count("data-txt=")
    n_calc = page.count('<div class="q" data-calc="1"')
    size = len(page.encode("utf-8"))
    long_name = [k["名称"] for k in kps if len(k["名称"]) > 12]
    odd_one = [k["名称"] for k in kps if not (18 <= len(k["一句话"]) <= 34)]
    bad_q = [k["名称"] for k in kps if not (1 <= len(k["题"]) <= MAX_Q_PER_KP)]
    nod = [k["名称"] for k in kps if not k["要点组"]]
    chk = {
        "题卡数": n_q, "答案行数": n_al, "题库题数": len(qs),
        "rank": n_rank, "cnt": n_cnt, "meta": n_meta, "考点数": n_kp,
        "details.ch": n_ch, "章数": len(chap_list), "data-txt": n_txt,
        "KB": round(size / 1024, 1), "顺序来源": (cat_src or "题数"),
        "名称超12": long_name[:5], "一句话不达标": odd_one[:5],
        "题数越界": bad_q[:5], "缺要点": nod[:5],
    }
    atomic_dump(chk, os.path.join(out, "质检.json"))
    ok = (n_q == n_al == len(qs) and n_rank == n_cnt == n_meta == n_kp == n_txt
          and n_ch == len(chap_list) and size < 500 * 1024)
    line("S4 排版质检", [
        ("题", "题卡 %d = 答案行 %d = 题库 %d" % (n_q, n_al, len(qs))),
        ("门牌", "考点 %d 个：rank %d / cnt %d / meta %d / data-txt %d" % (n_kp, n_rank, n_cnt, n_meta, n_txt)),
        ("结构", "%d 章 · %.1f KB · 判据%s" % (len(chap_list), size / 1024, "全过" if ok else "有差"))])
    if use_calc:
        say("  · 要动笔算的题 %d 道（页面上有「只看要算的」按钮）" % n_calc)
    if no_lec:
        say("  · 还有 %d 个考点没写三层讲解，没放进页面：%s" % (len(no_lec), no_lec[:5]))
    for k, v in (("名称超12", long_name), ("一句话不在 20~30", odd_one),
                 ("题数越界", bad_q), ("缺要点", nod)):
        if v:
            say("  · %s %d 个：%s" % (k, len(v), v[:5]))
    say("  → %s" % dst)
    return {"ok": ok, "文件": dst}


# ---------------------------------------------------------------- 闸门 / 主程序

# ---------------------------------------------------------------- S5 归属核对

S5_TPL = """你是{subj}课的助教。下面 {n} 道题来自同一个知识点，要判断它属于教材的哪个项目。

只根据这三件事判断：题干问的是什么、标准答案是什么、题目之间在考同一件事。
不要猜，也不要因为某道题里出现一个词就下结论。

可选项目（只能选一个，一字不改；｜后面是这一项下面的小任务，用来对照）：
{chs}

题目：
{qs}

只输出一行 JSON，不要写别的：
{{"项目":"项目3","置信":"高","理由":"15 字以内"}}
置信只能写 高 / 中 / 低。若这几道题本身不属于同一个项目，选占多数的那个，置信写低。
"""


def s5_kps(subj):
    """把 S2 的考点还原成「章 + 名称 + 题目」，S4/S5 共用同一套 uid。"""
    out = os.path.join(subj, "_out")
    qs = jload(os.path.join(out, "题库.json"), [])
    blocks = {b["id"]: b for b in jload(os.path.join(out, "模块.json"), [])}
    prog = jload(os.path.join(out, "进度.json"), {})
    st2 = prog.get("s2", {})
    kps = []
    for bid in sorted(st2):
        b = blocks.get(bid)
        if not b:
            continue
        for k in st2[bid]["考点"]:
            qs_k = [qs[b["题目"][i - 1]] for i in k["题号"] if 1 <= i <= len(b["题目"])]
            if not qs_k:
                continue
            uid = hashlib.md5(("%s|%s|%s" % (bid, k["名称"],
                                             ",".join(map(str, k["题号"])))).encode()).hexdigest()[:10]
            kps.append({"uid": uid, "块": bid, "章": k["章"], "名称": k["名称"],
                        "一句话": k.get("一句话", ""), "题": qs_k})
    return kps


def s5_pick_chapter(raw, chapters):
    """把模型返回的项目名对回章候选。"""
    t = (raw or "").strip().strip("《》\"' ")
    t = re.sub(r"^(第|项目)\s*", "", t)
    for c in chapters:
        if t and (t in c or c in t):
            return c
    m = re.search(r"项目\s*(\d+)", raw or "")
    if m:
        for c in chapters:
            if re.search(r"项目\s*%s\b" % m.group(1), c):
                return c
    m = re.search(r"(\d+)", t)
    if m:
        for c in chapters:
            if c.startswith("项目" + m.group(1)):
                return c
    if chapters:                                    # 兜底：字面最像的
        bg = bigrams(t)
        best = max(chapters, key=lambda c: len(bg & bigrams(c)))
        if bg & bigrams(best):
            return best
    return raw or ""


def apply_s5_fixes(subj, prog, chapters, prog_path, bad):
    """把「置信=高」的判定写回 s2 的章。bad 为空时退回读上次的对账单。"""
    out = os.path.join(subj, "_out")
    rep = os.path.join(out, "归属核对.json")
    src_rows = list(bad or [])
    if not src_rows:                          # 这次没新跑（以前跑过），就从对账单里读回来改
        old = jload(rep, {})
        src_rows = [r for r in old.get("结果", []) if not r.get("一致")]
        if src_rows:
            say("  （这次没有新核对，按上次的对账单 %d 条不一致来改）" % len(src_rows))
    fixed = 0
    for r in src_rows:
        if r.get("置信") != "高" or not r.get("判定"):
            continue
        for bid, v in prog.get("s2", {}).items():
            for k in v["考点"]:
                if k["名称"] == r["名称"] and k["章"] == r["现章"] and r["判定"] in chapters:
                    k["章"] = r["判定"]
                    fixed += 1
    if fixed:
        atomic_dump(prog, prog_path)
        say("  已按判定改回 %d 个（置信=高 才改），重跑 --stage s4 页面就更新" % fixed)
    else:
        say("  没有可改的（都是置信 低/中）。")
    return {"改回": fixed}


def stage_s5(subj, args):
    out = os.path.join(subj, "_out")
    mat = jload(os.path.join(out, "材料.json"), {})
    chapters = mat.get("章候选") or []
    if len(chapters) < 2:
        raise RuntimeError("只有一个章候选，没得核对。先在科目文件夹里放 章.txt")
    prog_path = os.path.join(out, "进度.json")
    prog = jload(prog_path, {})
    kps = s5_kps(subj)
    if not kps:
        raise RuntimeError("先跑 S2；没读到考点")

    st = prog.setdefault("s5", {})
    nchk = args.selftest or min(6, len(kps))
    items = []
    if args.selftest:
        # 自检：随机挑 N 个考点，故意改成别章，看能不能抓出来
        picked = kps[:: max(1, len(kps) // nchk)][:nchk]
        for k in picked:
            i = chapters.index(k["章"]) if k["章"] in chapters else 0
            k2 = dict(k)
            k2["章"] = chapters[(i + 1) % len(chapters)]      # 换到下一章 = 一定错
            k2["_故意错"] = True
            items.append(k2)
        todo = items
        label = "S5 自检（故意放错 %d 个，看抓不抓得到）" % nchk
    else:
        todo = [k for k in kps if args.force or k["uid"] not in st]
        # 先查「题多、影响大」的，--limit 时更有用
        todo.sort(key=lambda k: -len(k["题"]))
        if args.limit:
            todo = todo[:args.limit]
        label = "S5 归属核对（要花钱）"

    est_n = min(4, 5)
    est_in = sum(300 + sum(len(q["题干"][:45]) + 12 for q in k["题"][:est_n]) for k in todo)
    tin, tout = int(est_in / 1.6), 40 * len(todo)
    line(label, [("待核对", "%d 个（已完成 %d）" % (len(todo), len(st))),
                 ("预估 token", "输入 ~%d / 输出 ~%d" % (tin, tout)),
                 ("预估费用", "≈ %.3f 元（并发 %d）" % (cost(tin, tout), CFG["workers"]))])
    if not todo:
        say("  没有待核对的考点。")
        if args.apply:
            return apply_s5_fixes(subj, prog, chapters, prog_path, [])
        return {"核对": 0}
    if not gate(args):
        return {"核对": 0, "跳过": True}

    ai = AI()
    lock = threading.Lock()
    tasks = {}
    tp = os.path.join(subj, "任务.txt")
    if os.path.exists(tp):
        try:
            for ln in open(tp, encoding="utf-8-sig").read().splitlines():
                if "::" not in ln:
                    continue
                left, right = ln.split("::", 1)
                key = s5_pick_chapter(left.strip(), chapters)
                if key in chapters:
                    tasks[key] = " / ".join(x.strip() for x in right.split("；") if x.strip())
        except Exception:
            tasks = {}
    chs = "\n".join("- " + c + ("｜" + tasks[c] if c in tasks else "") for c in chapters)

    def work(k):
        sample = k["题"][:4]
        ql = "\n".join("%d. %s（答案：%s）" % (i, str(q["题干"])[:90], q["答案"])
                       for i, q in enumerate(sample, 1))
        prompt = S5_TPL.format(subj=os.path.basename(subj), n=len(sample), chs=chs, qs=ql)
        raw, u = ai.call(prompt, temp=0, timeout=120, extra=NOTHINK)
        d = parse_json_obj(raw) or {}
        got = s5_pick_chapter(str(d.get("项目", "")), chapters)
        return (k, got, str(d.get("置信", "")), str(d.get("理由", ""))[:40],
                int(u.get("prompt_tokens", 0)), int(u.get("completion_tokens", 0)),
                money(u)[0])

    rows = []
    with ThreadPoolExecutor(max_workers=CFG["workers"]) as ex:
        futs = [ex.submit(work, k) for k in todo]
        for fu in as_completed(futs):
            try:
                k, got, conf, why, tin, tout, mc = fu.result()
            except Exception as e:
                say("  [失败] %s: %s" % (type(e).__name__, e))
                continue
            ok = (got == k["章"])
            rec = {"名称": k["名称"], "现章": k["章"], "判定": got, "一致": ok,
                   "置信": conf, "理由": why, "题数": len(k["题"]),
                   "tin": tin, "tout": tout, "cost": mc}
            if k.get("_故意错"):
                rec["自检"] = True
            with lock:
                if args.selftest:
                    prog.setdefault("s5_test", {})[k["uid"]] = rec
                else:
                    st[k["uid"]] = rec
                atomic_dump(prog, prog_path)
            rows.append(rec)

    bad = [r for r in rows if not r["一致"]]
    spent = sum(r["cost"] for r in rows)
    if args.selftest:
        hit = sum(1 for r in bad if r["置信"] in ("高", "中"))
        line("S5 自检结果", [("故意放错", "%d 个" % len(rows)),
                            ("抓到", "%d 个（置信 高/中）" % hit),
                            ("漏掉", "%d 个" % (len(rows) - len(bad))),
                            ("实花", "%.3f 元" % spent)])
        for r in rows:
            say("  %s %-18s 现章 %-16s → 判 %-16s [%s] %s"
                % ("✔抓到" if not r["一致"] else "✘漏掉", r["名称"][:18],
                   r["现章"][:16], r["判定"][:16], r["置信"], r["理由"]))
        return {"自检": len(rows), "抓到": hit}

    ac = len(rows) - len(bad)
    line("S5 完成", [("核对", "%d 个" % len(rows)),
                     ("一致", "%d 个" % ac),
                     ("不一致", "%d 个" % len(bad)),
                     ("实花", "%.3f 元" % spent)])
    for r in sorted(bad, key=lambda x: (-x["题数"])):
        say("  ✗ %-18s %2d 题 | 现 %-14s → 判 %-14s [%s] %s"
            % (r["名称"][:18], r["题数"], r["现章"][:14], r["判定"][:14], r["置信"], r["理由"]))

    # 落一份可读的对账单
    rep = os.path.join(out, "归属核对.json")
    atomic_dump({"章候选": chapters, "结果": rows, "不一致": len(bad)}, rep)
    say("  → %s" % rep)

    if args.apply:
        apply_s5_fixes(subj, prog, chapters, prog_path, bad)
    return {"核对": len(rows), "不一致": len(bad)}


def stage_split(subj, args):
    """把「一个考点塞了太多题」拆成几个小考点：AI 拆、代码校验覆盖，不动 S2。

    用法：
        python 流水线.py 科目 --stage split                # 自动拆所有 >12 题的
        python 流水线.py 科目 --stage split --kp 主接线     # 只拆名字里带这两个字的
    拆完必须重跑 --stage s3（新考点还没有讲解）再 --stage s4。
    """
    out = os.path.join(subj, "_out")
    blocks = {b["id"]: b for b in jload(os.path.join(out, "模块.json"), [])}
    qs = jload(os.path.join(out, "题库.json"), [])
    prog_path = os.path.join(out, "进度.json")
    prog = jload(prog_path, {})
    st = prog.get("s2", {})
    if not st:
        say("  还没跑过 S2，没有考点可拆。")
        return {"拆": 0}

    targets = []
    for bid in sorted(st):
        for k in st[bid]["考点"]:
            n = len(k["题号"])
            if args.kp:
                if args.kp in k["名称"]:
                    targets.append((bid, k, n))
            elif n > args.over:
                targets.append((bid, k, n))
    if args.limit:
        targets = targets[:args.limit]
    if not targets:
        say("  没有要拆的考点（阈值 >%d 题）" % args.over)
        return {"拆": 0}

    line("S2.5 拆胖考点（要花钱）", [
        ("对象", "%d 个（阈值 >%d 题%s）" % (len(targets), args.over,
                                            "；点名：%s" % args.kp if args.kp else "")),
        ("预估费用", "≈ %.3f 元" % (0.002 * len(targets))),
        ("说明", "只拆上面这些；拆完重跑 --stage s3 再 --stage s4")])
    if not gate(args):
        return {"拆": 0, "跳过": True}

    ai = AI()
    total, n_new = 0.0, 0
    for bid, k, n in targets:
        b = blocks.get(bid)
        if not b:
            continue
        want = max(2, int(math.ceil(n / 10.0)))
        items = []
        for i, t in enumerate(k["题号"], 1):
            q = qs[b["题目"][t - 1] - 1]
            items.append("%d|%s|%s" % (i, q["题干"], q["答案"]))
        pr = ("把下面 %d 道题拆成 %d 个考点（每个 4~12 题，一个考点只讲一件事）。\n"
              "每个考点给：名称（≤12 字）、一句话（20~30 字，能直接答题）、"
              "题号列表（用下面的序号，不重不漏）。\n"
              "只输出 JSON：{\"考点\":[{\"名称\":\"...\",\"一句话\":\"...\",\"题号\":[1,2]}]}\n\n"
              "题目：\n%s\n" % (len(items), want, "\n".join(items)))
        try:
            raw, u = ai.call(pr, temp=0, extra=NOTHINK)
        except Exception as e:
            say("  [跳过] %s %s：%s" % (bid, k["名称"], e))
            continue
        total += money(u)[0]
        obj = parse_json_obj(raw) or {}
        new, seen = [], set()
        for x in (obj.get("考点") or []):
            ts = []
            for v in (x.get("题号") or []):
                try:
                    v = int(v)
                except Exception:
                    continue
                if 1 <= v <= len(items) and v not in seen:
                    ts.append(v)
            if not ts or len(ts) > 15:
                continue
            seen.update(ts)
            new.append({"名称": str(x.get("名称", ""))[:12],
                        "一句话": trim_one(str(x.get("一句话", "")), 34),
                        "章": k.get("章", ""),
                        "题号": [k["题号"][v - 1] for v in ts]})
        if len(new) < 2:
            say("  [跳过] %s %s：AI 没拆开（只给了 %d 个）" % (bid, k["名称"], len(new)))
            continue
        left = [k["题号"][v - 1] for v in range(1, len(items) + 1) if v not in seen]
        if left:
            new[-1]["题号"] += left
            say("  · %s：%d 题没被分到，塞进最后一个" % (k["名称"], len(left)))

        def _uid(kk):
            return hashlib.md5(("%s|%s|%s" % (bid, kk["名称"],
                                              ",".join(map(str, kk["题号"])))).encode()).hexdigest()[:10]

        lst = st[bid]["考点"]
        lst[lst.index(k):lst.index(k) + 1] = new
        for kk in [k] + new:
            prog.get("s3", {}).pop(_uid(kk), None)
        n_new += len(new) - 1
        say("  · %s %s（%d 题）→ %s" % (bid, k["名称"], n,
                                        " / ".join("%s %d" % (x["名称"], len(x["题号"])) for x in new)))
    atomic_dump(prog, prog_path)
    line("拆完", [("多出考点", "%d 个" % n_new),
                 ("本次实花", "%.3f 元" % total),
                 ("下一步", "重跑 --stage s3（新考点没讲解）再 --stage s4")])
    return {"拆": len(targets), "新增": n_new, "花费": total}


AUDIT_TPL = """下面 {n} 道{ty}，请只依据专业知识选出正确选项（{hint}）。

{qs}

输出每行「题号:字母」，如 1:AB；不要解释。"""


def stage_audit(subj, args):
    """答案复核：模型只看题干+选项作答，与题库答案比对，出对照表（不改答案）。"""
    out = os.path.join(subj, "_out")
    qs = jload(os.path.join(out, "题库.json"), [])
    if not qs:
        raise RuntimeError("先跑 S0；没读到题库")
    ty = getattr(args, "atype", "") or "多选"
    if ty == "多选":
        items = [(i, q) for i, q in enumerate(qs, 1) if q["题型"] == "多选题"]
        hint = "多选，2~4 项"
    elif ty == "判断":
        items = [(i, q) for i, q in enumerate(qs, 1) if q["题型"] == "判断题"]
        hint = "判断，A=正确 B=错误，只写一个字母"
    elif ty == "单选":
        items = [(i, q) for i, q in enumerate(qs, 1) if q["题型"] == "单选题"]
        hint = "单选，只写一个字母"
    else:
        items = [(i, q) for i, q in enumerate(qs, 1)]
        hint = "单选/多选/判断各自按题型作答"
    if not items:
        raise RuntimeError("题库里没有「%s」题" % ty)

    B = 20
    nbat = (len(items) + B - 1) // B
    est_in = sum(len(str(q["题干"])) + sum(len(o) for o in q["选项"]) + 20 for _, q in items)
    tin, tout = int(est_in / 1.5), 16 * len(items)
    line("答案复核（要花钱）",
         [("题目", "%d 道%s" % (len(items), ty)),
          ("预估 token", "输入 ~%d / 输出 ~%d（%d 批）" % (tin, tout, nbat)),
          ("预估费用", "≈ %.3f 元" % cost(tin, tout))])
    if not gate(args):
        return {"复核": 0, "跳过": True}

    ai = AI()
    rows, spend = [], 0.0
    for start in range(0, len(items), B):
        batch = items[start:start + B]
        lines = []
        for n, (gi, q) in enumerate(batch, 1):
            if q["题型"] == "判断题":
                opts = "A.正确 / B.错误"
            else:
                opts = "  ".join("%s.%s" % (LETTERS[j], o) for j, o in enumerate(q["选项"]))
            lines.append("%d. %s  %s" % (n, q["题干"], opts))
        prompt = AUDIT_TPL.format(n=len(lines), ty=ty, hint=hint, qs="\n".join(lines))
        raw, u = ai.call(prompt, temp=0, timeout=600, extra=NOTHINK)
        spend += money(u)[0]
        got = {}
        for m in re.finditer(r"(\d+)\s*[:：]\s*([A-Ga-g]+)", raw or ""):
            got[int(m.group(1))] = "".join(sorted(m.group(2).upper()))
        for n, (gi, q) in enumerate(batch, 1):
            bank = "".join(sorted(ch for ch in str(q["答案"]).upper() if ch in LETTERS))
            rows.append({"位": gi, "题干": q["题干"], "选项": q["选项"],
                         "题型": q["题型"], "题库": bank, "模型": got.get(n, "-")})
        say("  批 %d/%d 完成，累计 %.4f 元" % (start // B + 1, nbat, spend))

    same = [r for r in rows if r["题库"] and r["题库"] == r["模型"]]
    diff = [r for r in rows if r["题库"] and r["模型"] != "-" and r["题库"] != r["模型"]]
    na = [r for r in rows if r["模型"] == "-"]

    L = ["# %s · %s答案复核" % (os.path.basename(subj), ty), "",
         "模型只看题干+选项独立作答，再与题库答案对照。"
         "**一致 %d / 不一致 %d / 未取到 %d（共 %d）**，花费 %.3f 元。"
         % (len(same), len(diff), len(na), len(rows), spend), "",
         "不一致的题：先看「题库」和「模型」两列，明显是题库错的才改（改完重跑 s3/s4）。", "",
         "| 位 | 题干 | 选项 | 题库 | 模型 |", "|---|---|---|---|---|"]
    for r in sorted(diff, key=lambda x: x["位"]):
        L.append("| %d | %s | %s | %s | %s |" % (
            r["位"], str(r["题干"])[:56].replace("|", "/"),
            " / ".join(o[:16] for o in r["选项"])[:90].replace("|", "/"),
            r["题库"], r["模型"]))
    if na:
        L += ["", "## 模型没回的题", ""]
        for r in na:
            L.append("- #%d %s（题库 %s）" % (r["位"], str(r["题干"])[:50], r["题库"]))
    md = os.path.join(out, "答案复核_%s.md" % ty)
    atomic_text("\n".join(L), md)
    atomic_dump(rows, os.path.join(out, "答案复核_%s.json" % ty))
    line("复核完成", [("一致 / 不一致", "%d / %d" % (len(same), len(diff))),
                     ("未取到", "%d" % len(na)),
                     ("本次实花", "%.3f 元" % spend)])
    say("→ %s" % md)
    return {"复核": len(rows), "不一致": len(diff), "花费": spend}


# ---------------------------------------------------------------- 体检 / 预警
# 历史区间来自已经跑完的 9 门课（2026-11-22 ~ 12-03）：题数 420~685、材料 4万~33万字、
# 字题比 107~566、块 39~74、题块比 7~15、考点 70~128、题考点比 4~9、章 5~11、
# 空章 0~2、逐题全过 88%~100%、章归属不一致 5%~37%、答案复核不一致 1%~5%、页面 371~595 KB。
# 出了区间不一定是错，但一定值得看一眼 —— 写成「黄灯」，不是「不许跑」。
BENCH = [
    ("题数", 200, 1200, "道", "题库可能只解析了一部分，或混进了别科的题"),
    ("材料字", 30000, 340000, "字", "少于 3 万字，讲解只能靠模型自己编"),
    ("字题比", 40, 900, "字/题", "太低＝材料撑不住这么多题；太高＝混进了无关的书"),
    ("块数", 25, 110, "块", "太少说明切块没切开，太多说明材料很碎"),
    ("题块比", 5.0, 25.0, "题/块", "太高＝一块塞太多题，AI 会把考点拆得很粗"),
    ("块题max", 0, 40, "题", "单个块题数过多，通常是某本书没按章切；有 S2 拆分兜着，不致命"),
    ("考点数", 40, 170, "个", "太少＝拆得粗；太多＝一句话讲不完"),
    ("题考点比", 3.0, 14.0, "题/考点", "太高＝胖考点没拆；太低＝一句话一个题"),
    ("章数", 4, 12, "章", "少于 4 章多半是章名没抽到，全挤在「其他」"),
    ("空章", 0, 2, "章", "有章名但一道题都没归进去"),
    ("全过率", 0.80, 1.0, "", "逐题校验没过的考点占比，低说明要点和题对不上"),
    ("S5不一致率", 0.0, 0.40, "", "章归属被模型推翻的比例，高说明章名本身有问题"),
    ("复核不一致率", 0.0, 0.10, "", "题库答案与模型独立作答不符，高说明题库成片错"),
    ("页面KB", 200, 620, "KB", "超过 600 KB 手机打开会明显慢"),
]

RED_RULES = [
    ("没有材料", lambda m: m["材料字"] < 500, "一个字都没抽到，讲解只能瞎编 —— 先补 docx/课件"),
    ("材料太薄", lambda m: m["题数"] > 60 and m["字题比"] < 25, "每道题摊不到 25 字材料，先补资料"),
    ("逐题全过太低", lambda m: m.get("S3数") and m["全过率"] < 0.70, "讲解和题大面积对不上，别急着出页面"),
    ("题挤在几个块里", lambda m: m["块题max"] > 150 and m["有题块"] < 25,
     "一半以上的题挤在 20 个块以内，切块逻辑对这份材料不适用（多半是材料只有目录/图注）"),
]


def spent_of(subj):
    """已经花掉的钱（S2/S3/S5/自检，按记录里的 cost 累加）"""
    prog = jload(os.path.join(subj, "_out", "进度.json"), {})
    tot = 0.0
    for sec in ("s2", "s3", "s5", "s5_test"):
        for v in (prog.get(sec) or {}).values():
            try:
                tot += float(v.get("cost") or 0)
            except (TypeError, ValueError):
                pass
    return tot


def collect_metrics(subj):
    out = os.path.join(subj, "_out")
    qs = jload(os.path.join(out, "题库.json"), [])
    mat = jload(os.path.join(out, "材料.json"), {})
    blocks = jload(os.path.join(out, "模块.json"), [])
    prog = jload(os.path.join(out, "进度.json"), {})
    m = {"题数": len(qs), "块数": len(blocks),
         "材料文件": len(mat.get("材料") or []),
         "章候选": len(mat.get("章候选") or []),
         "已花": spent_of(subj)}
    m["材料字"] = sum(len(p) for f in (mat.get("材料") or []) for p in (f.get("段落") or []))
    m["字题比"] = (m["材料字"] / m["题数"]) if m["题数"] else 0
    m["有题块"] = sum(1 for b in blocks if b.get("题目"))
    m["题块比"] = (sum(len(b.get("题目") or []) for b in blocks) / len(blocks)) if blocks else 0
    m["块题max"] = max([len(b.get("题目") or []) for b in blocks], default=0)

    s2 = prog.get("s2") or {}
    kps = [k for b in s2.values() for k in (b.get("考点") or [])]
    m["考点数"] = len(kps)
    m["题考点比"] = (sum(len(k.get("题号") or []) for k in kps) / len(kps)) if kps else 0
    m["胖考点"] = sum(1 for k in kps if len(k.get("题号") or []) > 15)
    m["块题maxkp"] = max([len(k.get("题号") or []) for k in kps], default=0)
    by_ch = {}
    for k in kps:
        by_ch[k.get("章") or "未归章"] = by_ch.get(k.get("章") or "未归章", 0) + 1
    m["章数"] = len([c for c in by_ch if c != "未归章"])
    m["章分布"] = by_ch
    cand = [c for c in (mat.get("章候选") or [])]
    m["空章"] = len([c for c in cand if c not in by_ch]) if cand else 0

    s3 = prog.get("s3") or {}
    m["S3数"] = len(s3)
    ok = sum(1 for v in s3.values() if int(v.get("通过") or 0) >= int(v.get("题数") or 0) > 0)
    m["全过率"] = (ok / len(s3)) if s3 else 1.0
    m["未全过"] = len(s3) - ok

    s5 = prog.get("s5") or {}
    if s5:
        bad = sum(1 for v in s5.values() if not v.get("一致"))
        m["S5不一致率"] = bad / len(s5)
        m["S5数"] = len(s5)
    htmls = [f for f in os.listdir(out) if f.lower().endswith(".html")] if os.path.isdir(out) else []
    m["页面KB"] = max([os.path.getsize(os.path.join(out, f)) / 1024.0 for f in htmls], default=0)
    return m


def health(subj, m):
    """返回 [(级别, 项目, 实测, 区间, 说明)]，级别是 红 / 黄"""
    warns = []
    for v in m.get("_额外", []):
        warns.append(v)
    for name, lo, hi, unit, hint in BENCH:
        v = m.get(name)
        if v is None:
            continue
        if name == "复核不一致率" and not m.get("复核数"):
            continue
        if name == "S5不一致率" and not m.get("S5数"):
            continue
        if v < lo or v > hi:
            val = ("%.2f" % v) if isinstance(v, float) else "%s" % v
            rng = "%s~%s" % (("%.2f" % lo) if isinstance(lo, float) else lo,
                             ("%.2f" % hi) if isinstance(hi, float) else hi)
            warns.append(("黄", name, val + unit, rng + unit, hint))
    for name, fn, hint in RED_RULES:
        try:
            if fn(m):
                warns.append(("红", name, "—", "—", hint))
        except Exception:
            pass
    return warns


def write_health(subj, m, warns, tail=None):
    """把体检写进 _out\\体检报告.md（不进页面，给人和 AI 看）"""
    out = os.path.join(subj, "_out")
    os.makedirs(out, exist_ok=True)
    red = [w for w in warns if w[0] == "红"]
    yel = [w for w in warns if w[0] == "黄"]
    verdict = ("红 %d 条，先补资料再花钱" % len(red)) if red else \
              (("可以跑，%d 条黄灯记在下面" % len(yel)) if yel else "各项都在历史区间内")
    L = ["# %s · 体检报告" % os.path.basename(subj), "",
         "生成时间 %s" % time.strftime("%Y-%m-%d %H:%M"), "",
         "**结论：%s**" % verdict, "",
         "| 实测 | 值 |", "|---|---|"]
    for k in ("题数", "材料文件", "材料字", "字题比", "块数", "有题块", "题块比", "块题max",
              "考点数", "题考点比", "块题maxkp", "章数", "空章", "S3数", "全过率",
              "S5不一致率", "页面KB", "已花"):
        if k in m:
            v = m[k]
            L.append("| %s | %s |" % (k, ("%.3f" % v) if isinstance(v, float) else v))
    if m.get("章分布"):
        L += ["", "## 章分布", "", "| 章 | 考点 |", "|---|---|"]
        for c, n in sorted(m["章分布"].items(), key=lambda x: -x[1]):
            L.append("| %s | %d |" % (c, n))
    L += ["", "## 预警", ""]
    if not warns:
        L.append("- 无")
    for lv, name, val, rng, hint in warns:
        L.append("- **%s** `%s` 实测 %s（历史 %s）：%s" % (lv, name, val, rng, hint))
    if tail:
        L += ["", "## 说明", ""] + ["- " + t for t in tail]
    p = os.path.join(out, "体检报告.md")
    atomic_text("\n".join(L), p)
    return p, red, yel


def stage_check(subj, args):
    """只体检，不花钱，不动任何东西（--stage check）"""
    m = collect_metrics(subj)
    warns = health(subj, m)
    p, red, yel = write_health(subj, m, warns)
    line("体检", [("题数 / 材料", "%d 道 / %d 字" % (m["题数"], m["材料字"])),
                  ("块 / 考点 / 章", "%d / %d / %d" % (m["块数"], m["考点数"], m["章数"])),
                  ("已花", "%.3f 元" % m["已花"])])
    for lv, name, val, rng, hint in warns:
        say("  [%s] %s：%s（历史 %s）%s" % (lv, name, val, rng, "— " + hint if hint else ""))
    if not warns:
        say("  各项都在历史区间内")
    say("→ %s" % p)
    return {"红": len(red), "黄": len(yel), "报告": p}


def auto_chapters(subj, args):
    """没有 章.txt、材料里也抽不到章名时，让模型按题库内容给 6~10 章，写进 章.txt"""
    p = os.path.join(subj, "章.txt")
    if os.path.exists(p):
        return
    mat = jload(os.path.join(subj, "_out", "材料.json"), {})
    if len(mat.get("章候选") or []) >= 4:
        return
    qs = jload(os.path.join(subj, "_out", "题库.json"), [])
    if not qs:
        return
    step = max(1, len(qs) // 60)
    heads = "\n".join("%d. %s" % (i + 1, qs[i]["题干"][:70]) for i in range(0, len(qs), step))
    prompt = ("下面是一门课的题库题干（抽样）。按高职教材的章节体例，把它分成 6~10 章，"
              "每行只写「第N章 章名」，不要解释、不要空行、不要编号说明。\n\n" + heads)
    try:
        ai = AI()
        raw, u = ai.call(prompt, temp=0, timeout=180, extra=NOTHINK)
    except Exception as e:
        say("  [章名自动生成失败] %s" % e)
        return
    names = []
    for ln in (raw or "").splitlines():
        ln = ln.strip().lstrip("-*· ").strip()
        m = re.match(r"^第\s*[一二三四五六七八九十0-9]+\s*[章篇]\s*[、.．:：]?\s*(.+)$", ln)
        if m:
            names.append("第%s章 %s" % (re.findall(r"[一二三四五六七八九十0-9]+", ln)[0], m.group(1).strip()))
    if len(names) >= 4:
        atomic_text("\n".join(names[:12]), p)
        line("章名自动生成", [("章数", len(names[:12])), ("花费", "%.4f 元" % money(u)[0])])
        say("  → %s（觉得不对就改这个文件再跑）" % p)
    else:
        say("  [章名自动生成] 模型没按格式回，跳过（可在科目文件夹里放 章.txt）")


def gate(args):
    if getattr(args, "auto", False):
        return True
    if args.yes:
        return True
    if not sys.stdin.isatty():
        say("  （非交互环境：要花钱的段没跑。确认后加 --yes 再跑。）")
        return False
    try:
        ans = input("  确认要跑这一段？（y/N） ").strip().lower()
    except EOFError:
        return False
    return ans in ("y", "yes", "是")


def main():
    ap = argparse.ArgumentParser(description="看题版流水线 v1")
    ap.add_argument("folder")
    ap.add_argument("--stage", default="all",
                    choices=["s0", "s1", "s2", "s3", "s4", "s5", "split", "audit", "check", "all"],
                    help="check = 只体检不花钱；split = 拆胖考点；"
                         "audit = 答案复核（模型独立作答 vs 题库答案）")
    ap.add_argument("--auto", action="store_true",
                    help="一路到底：自动过闸门、自动定章、自动拆胖考点、自动复核；"
                         "只在「红」预警或超出 --budget 时停")
    ap.add_argument("--budget", type=float, default=1.5,
                    help="--auto 下的单科预算上限（元），默认 1.5；超出就停")
    ap.add_argument("--bank", default="")
    ap.add_argument("--yes", action="store_true")
    ap.add_argument("--force", action="store_true",
                    help="忽略已完成的 S2/S3，重跑（改过 prompt 或拆分规则时用）")
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--workers", type=int, default=4)
    ap.add_argument("--price-in", type=float, default=2.0, help="输入未命中缓存，元/百万 token")
    ap.add_argument("--price-cache", type=float, default=0.2, help="输入命中缓存，元/百万 token")
    ap.add_argument("--price-out", type=float, default=3.0, help="输出，元/百万 token")
    ap.add_argument("--think", action="store_true",
                    help="S3 生成开思考（默认关：输出 token 省 4/5，实测质量差不多）")
    ap.add_argument("--selftest", type=int, default=0,
                    help="S5 自检：故意把 N 个考点改成错误的章，看能不能抓出来")
    ap.add_argument("--apply", action="store_true",
                    help="S5 发现不一致且置信=高 时，直接把章改回去（改完重跑 s4）")
    ap.add_argument("--kp", default="",
                    help="split 用：只拆名称里含这几个字的考点")
    ap.add_argument("--over", type=int, default=12,
                    help="split 用：题数超过这个值的考点才自动拆（默认 12）")
    ap.add_argument("--atype", default="多选",
                    help="audit 用：复核哪类题（多选/判断/单选/全部，默认 多选）")
    ap.add_argument("--blocks", type=int, default=0,
                    help="S1 用：手动指定切几块（默认按 题数/9 自适应，20~90）。"
                         "题很散、一块塞太多题时调大，让每块更贴近一个主题")
    args = ap.parse_args()

    if args.folder.strip().lower() in ("demo", "示例", "示例科目"):
        subj = os.path.join(HERE, "示例科目")      # 自带小样本，别人不用准备任何文件
    else:
        subj = os.path.abspath(args.folder.rstrip("\\/"))
    if not os.path.isdir(subj):
        say("找不到文件夹：%s" % subj)
        return 2
    CFG["workers"] = max(1, min(8, args.workers))
    CFG["price_in"], CFG["price_out"] = args.price_in, args.price_out
    CFG["price_cache"] = args.price_cache
    say("科目：%s" % subj)

    if args.stage == "check":
        r = stage_check(subj, args)
        return 1 if r["红"] else 0

    if args.stage == "all":
        order = ["s0", "s1", "s2", "s3", "s4"]
        if args.auto:
            order = ["s0", "s1", "s2", "split", "s3", "s4"]
        if os.path.exists(os.path.join(subj, "任务.txt")):
            order.append("s5")
        else:
            say("（没有 任务.txt，跳过 S5 归属核对）")
        if args.auto:
            order.append("audit")
        if args.auto:
            auto_chapters(subj, args)
    else:
        order = [args.stage]

    paid = {"s2", "s3", "split", "s5", "audit"}
    seen = set()
    for s in order:
        if s in paid and args.auto:
            done = spent_of(subj)
            if args.budget > 0 and done >= args.budget:
                say("\n[停] 已花 %.3f 元，到预算上限 %.2f 元了。"
                    "要接着跑就加大 --budget 再执行一次。" % (done, args.budget))
                return 0
        t0 = time.time()
        say("\n===== %s =====" % s.upper())
        try:
            if s == "s0":
                stage_s0(subj, args)
            elif s == "s1":
                stage_s1(subj, args)
            elif s == "s2":
                r = stage_s2(subj, args)
                if r.get("跳过"):
                    say("S2 被闸门挡住，流程停在这里。")
                    return 0
            elif s == "s3":
                r = stage_s3(subj, args)
                if r.get("跳过"):
                    say("S3 被闸门挡住，流程停在这里。")
                    return 0
            elif s == "s4":
                stage_s4(subj, args)
            elif s == "split":
                r = stage_split(subj, args)
                if r.get("跳过"):
                    say("S2.5 被闸门挡住，流程停在这里。")
                    return 0
            elif s == "audit":
                r = stage_audit(subj, args)
                if r.get("跳过"):
                    say("答案复核被闸门挡住，流程停在这里。")
                    return 0
            else:
                r = stage_s5(subj, args)
                if r.get("跳过"):
                    say("S5 被闸门挡住，流程停在这里。")
                    return 0
        except RuntimeError as e:
            say("\n[停] %s" % e)
            return 1
        say("  （%s 用了 %.1f 秒）" % (s.upper(), time.time() - t0))

        # 每段之后体检一次：出了区间就说，但只有「红」才拦（--auto 时）
        try:
            m = collect_metrics(subj)
            if s == "audit":
                rows = jload(os.path.join(subj, "_out", "答案复核_%s.json" % args.atype), [])
                if rows:
                    bad = [r for r in rows if r.get("题库") and r.get("模型") not in ("-", None)
                           and r["题库"] != r["模型"]]
                    m["复核数"] = len([r for r in rows if r.get("模型") not in ("-", None)])
                    m["复核不一致率"] = len(bad) / max(1, m["复核数"])
            warns = health(subj, m)
            red = [w for w in warns if w[0] == "红"]
            for lv, name, val, rng, hint in warns:
                if (lv, name) in seen:
                    continue
                seen.add((lv, name))
                say("  [%s] %s：%s（历史 %s）" % (lv, name, val, rng))
            if red and args.auto:
                p, _, _ = write_health(subj, m, warns, tail=["流程在 %s 之后因红灯停下。" % s.upper()])
                say("\n[停] 有红灯 %d 条：%s\n  详见 %s"
                    % (len(red), "、".join(w[1] for w in red), p))
                return 1
        except Exception as e:
            say("  （体检跳过：%s: %s）" % (type(e).__name__, e))
    return 0


if __name__ == "__main__":
    sys.exit(main())
