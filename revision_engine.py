# -*- coding: utf-8 -*-
"""
revision_engine.py
輔英科技大學 AI 法規修正對照表與格式用語檢核引擎 (Demo 1 核心模組)

功能：
1. 解析現行條文與修正草案 (.docx / .pdf / .txt / 純文字)，同步檢測格式瑕疵 (C3)
2. 智慧條次切分 (支援「第一條」「一、」「（一）」等章程、辦法、要點格式) 與條文對齊
3. 詞句/字元級精準差異標註 (增刪比對) 與自動化「說明欄」撰寫
4. 格式與法規用語診斷 (組織舊稱 C5、底線/刪除線/雜色 C3、阿拉伯數字轉中文、公文體例用語、第一條母法授權 C6)
5. 產出符合輔英科技大學行政會議公文規格之標準橫式 A4 Word (.docx) 修正條文對照表
"""

import difflib
import io
import os
import re
import time
import unicodedata
from typing import Dict, List, Optional, Tuple

import docx
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

from audit_engine import OUTDATED_KEYWORDS, extract_doc_date

# 校內與法規常見公文用語體例檢查規則 (old_term, new_term, reason)
LEGAL_TERM_RULES: List[Tuple[str, str, str]] = [
    ("發布實施", "公布實施", "校內法規核定後施行用語宜統一為「公布實施」"),
    ("陳校長核定", "陳請校長核定", "陳核程序公文敬語宜統一為「陳請校長核定」"),
    ("應該", "應", "法規義務性用語依體例宜精簡為「應」"),
    ("並且", "並", "法規連接詞依體例宜精簡為「並」"),
    ("或者是", "或", "法規選擇性連接詞依體例宜精簡為「或」"),
    ("如果", "如", "法規條件句依體例宜精簡為「如」"),
    ("的話", "", "法規語句宜避免口語化贅詞「的話」"),
]

# 中文數字對照 (針對條文中「2名」「3年」「5人」等常見數量詞)
ARABIC_TO_ZH = {
    "0": "零", "1": "一", "2": "二", "3": "三", "4": "四",
    "5": "五", "6": "六", "7": "七", "8": "八", "9": "九",
    "10": "十", "11": "十一", "12": "十二", "15": "十五", "20": "二十", "30": "三十",
}
ZH_UNIT_PATTERN = re.compile(r"(?<![\d\.年])([1-9]|1[0-2]|15|20|30)\s*(名|人|年|個月|月|日|次|項|款|週|學期|學年)")

ARTICLE_HEADER_PATTERNS = [
    # 第一條 / 第十二條之二
    re.compile(r"^\s*(第[一二三四五六七八九十百零〇\d]+條(?:之[一二三四五六七八九十\d]+)?)\s*(.*)$"),
    # 一、 二、 十一、
    re.compile(r"^\s*([一二三四五六七八九十百]+)、\s*(.*)$"),
]


def parse_uploaded_bytes(filename: str, raw_bytes: bytes) -> Dict:
    """從上傳的檔案位元組解析純文字與格式瑕疵資訊。"""
    ext = os.path.splitext(filename or "")[1].lower()
    format_bugs: List[str] = []
    full_text = ""

    if ext == ".docx":
        doc = docx.Document(io.BytesIO(raw_bytes))
        lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        full_text = "\n".join(lines)

        has_underline = False
        has_strike = False
        has_color = False
        has_tracked = False

        for p in doc.paragraphs:
            for r in p.runs:
                if r.underline:
                    has_underline = True
                if r.font.strike:
                    has_strike = True
                if r.font.color and r.font.color.rgb:
                    c = str(r.font.color.rgb).upper()
                    if c not in ("000000", "00000000", "AUTO", "DEFAULT"):
                        has_color = True
        try:
            xml_str = doc._element.xml
            if "<w:del " in xml_str or "<w:ins " in xml_str or "<w:strike" in xml_str:
                has_tracked = True
        except Exception:
            pass

        if has_underline:
            format_bugs.append("含底線")
        if has_strike:
            format_bugs.append("含刪除線")
        if has_color:
            format_bugs.append("含各式顏色標記")
        if has_tracked:
            format_bugs.append("含修訂標籤")

    elif ext == ".pdf" and fitz is not None:
        pdf = fitz.open(stream=raw_bytes, filetype="pdf")
        chunks = []
        has_color = False
        has_annot = False
        for page in pdf:
            for _ in page.annots():
                has_annot = True
                break
            d = page.get_text("dict")
            for b in d.get("blocks", []):
                for l in b.get("lines", []):
                    for s in l.get("spans", []):
                        c = s.get("color", 0)
                        if c not in (0, 0x000000):
                            r_c, g_c, b_c = (c >> 16) & 255, (c >> 8) & 255, c & 255
                            if not (r_c < 45 and g_c < 45 and b_c < 45):
                                has_color = True
            chunks.append(page.get_text())
        full_text = "\n".join(chunks)
        if has_color:
            format_bugs.append("含各式顏色標記")
        if has_annot:
            format_bugs.append("含PDF註解標記")
    else:
        for enc in ("utf-8-sig", "utf-8", "cp950", "big5"):
            try:
                full_text = raw_bytes.decode(enc)
                break
            except Exception:
                continue

    return {
        "filename": filename,
        "text": full_text.strip(),
        "format_bugs": format_bugs,
    }


def _normalize_article_key(label: str) -> str:
    """將「一、」與「第一條」等條次標準化以便對齊。"""
    s = unicodedata.normalize("NFKC", label).strip().rstrip("、.")
    if s.startswith("第") and "條" in s:
        return s
    return f"第{s}點" if s else s


def split_articles(full_text: str) -> Dict:
    """將完整法規文字切分為標題、修訂沿革與各條條文。"""
    lines = [ln.strip() for ln in (full_text or "").splitlines() if ln.strip()]
    doc_title = ""
    history_lines: List[str] = []
    articles: List[Dict] = []

    current_art: Optional[Dict] = None
    for idx, line in enumerate(lines):
        matched = None
        for pat in ARTICLE_HEADER_PATTERNS:
            m = pat.match(line)
            if m:
                matched = (m.group(1), m.group(2).strip(), line)
                break

        if matched:
            label, body, raw_line = matched
            if current_art:
                articles.append(current_art)
            display_label = label if label.startswith("第") else f"第{label}條"
            current_art = {
                "label": display_label,
                "raw_label": label,
                "text": raw_line,
            }
        else:
            if current_art is not None:
                current_art["text"] += "\n" + line
            else:
                if not doc_title and idx < 3 and not re.search(r"通過|修正|核定|訂定", line):
                    doc_title = line
                else:
                    history_lines.append(line)

    if current_art:
        articles.append(current_art)

    # 若檔案沒有明確條次，改以段落作為條文，避免空表
    if not articles and lines:
        start_idx = 1 if doc_title and len(lines) > 1 else 0
        for i, ln in enumerate(lines[start_idx:], 1):
            articles.append({"label": f"第{i}段", "raw_label": str(i), "text": ln})

    last_year, last_date = extract_doc_date(full_text)
    return {
        "title": doc_title or "未命名法規",
        "history": history_lines,
        "articles": articles,
        "last_year": last_year,
        "last_date": last_date or "",
    }


def compute_inline_diff(old_text: str, new_text: str) -> Tuple[List[Dict], List[Dict]]:
    """產生現行條文與修正條文的精準增刪片段清單。"""
    sm = difflib.SequenceMatcher(None, old_text, new_text, autojunk=False)
    old_segs: List[Dict] = []
    new_segs: List[Dict] = []

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            txt = old_text[i1:i2]
            old_segs.append({"type": "eq", "text": txt})
            new_segs.append({"type": "eq", "text": txt})
        elif tag == "delete":
            old_segs.append({"type": "del", "text": old_text[i1:i2]})
        elif tag == "insert":
            new_segs.append({"type": "add", "text": new_text[j1:j2]})
        elif tag == "replace":
            old_segs.append({"type": "del", "text": old_text[i1:i2]})
            new_segs.append({"type": "add", "text": new_text[j1:j2]})

    return old_segs, new_segs


def generate_auto_explanation(label: str, old_text: str, new_text: str, status: str) -> str:
    """根據條文異動內容自動撰寫符合公文體例的「說明欄」文字。"""
    if status == "added":
        return "本條新增，明定相關作業規範與權責。"
    if status == "deleted":
        return "本條刪除，配合現行實務運作調整。"
    if status == "unchanged":
        return "本條未修正。"

    reasons: List[str] = []

    # 1. 檢查組織名稱更動
    for old_kw, new_kw in OUTDATED_KEYWORDS.items():
        if old_kw in old_text and old_kw not in new_text:
            reasons.append(f"配合本校組織規程修訂，將「{old_kw}」修正為「{new_kw}」")
            break

    # 2. 檢查母法授權與簡稱補齊
    if ("第一條" in label or "第一點" in label) and ("依據" in new_text or "簡稱" in new_text):
        if "簡稱" in new_text and "簡稱" not in old_text:
            reasons.append("明定上位授權母法條次並統一校內法規全稱與簡稱體例")
        elif re.search(r"第[一二三四五六七八九十百\d]+條", new_text) and not re.search(
            r"第[一二三四五六七八九十百\d]+條", old_text
        ):
            reasons.append("補齊第一條上位授權母法依據條次")

    # 3. 檢查數字中文化
    if ZH_UNIT_PATTERN.search(old_text) and not ZH_UNIT_PATTERN.search(new_text):
        reasons.append("依公文法規體例將條文中阿拉伯數字統一修正為中文數字")

    # 4. 檢查法定用語調整
    if "發布" in old_text and "公布" in new_text:
        reasons.append("將「發布」統一修正為校內法定用語「公布」")
    if "陳校長" in old_text and "陳請校長" in new_text:
        reasons.append("酌修陳核程序用語為「陳請校長」")

    if not reasons:
        reasons.append("配合現行校務運作與法規體例酌作文字修正")

    return "；".join(reasons) + "。"


def run_terminology_and_format_check(
    rows: List[Dict],
    doc_title: str,
    old_format_bugs: List[str],
    new_format_bugs: List[str],
) -> Dict:
    """針對修正條文執行組織舊稱(C5)、格式瑕疵(C3)、數字與公文用語及母法授權(C6)檢核。"""
    issues: List[Dict] = []
    issue_seq = 1

    all_bugs = sorted(set((old_format_bugs or []) + (new_format_bugs or [])))
    if all_bugs:
        issues.append({
            "id": f"iss_{issue_seq}",
            "category": "format",
            "severity": "amber",
            "badge": "🟠 格式瑕疵警示（條件三）",
            "article_label": "全文格式",
            "article_index": -1,
            "summary": f"原始檔案偵測到殘留格式標記：{'、'.join(all_bugs)}",
            "suggestion": "定稿匯出前自動清除底線、刪除線、紅藍字色與修訂標籤",
            "find": None,
            "replace": None,
            "fixed": False,
        })
        issue_seq += 1

    # 依長度由長到短檢查組織舊稱，避免「研發處」重複命中「研究暨產學發展處」
    sorted_org_keys = sorted(OUTDATED_KEYWORDS.keys(), key=len, reverse=True)

    for idx, row in enumerate(rows):
        if row["status"] == "deleted":
            continue
        text = row["new_text"] or ""
        label = row["label"]

        # 1. C5 組織舊稱檢查
        matched_spans: List[Tuple[int, int]] = []
        for old_kw in sorted_org_keys:
            new_kw = OUTDATED_KEYWORDS[old_kw]
            if old_kw in text and new_kw not in text:
                pos = text.find(old_kw)
                if any(s <= pos < e for s, e in matched_spans):
                    continue
                matched_spans.append((pos, pos + len(old_kw)))
                issues.append({
                    "id": f"iss_{issue_seq}",
                    "category": "org",
                    "severity": "red",
                    "badge": "🔴 組織舊稱檢出（條件五）",
                    "article_label": label,
                    "article_index": idx,
                    "summary": f"{label}仍使用過時單位名稱「{old_kw}」",
                    "suggestion": f"建議統一更名為「{new_kw}」",
                    "find": old_kw,
                    "replace": new_kw,
                    "fixed": False,
                })
                issue_seq += 1

        # 2. 阿拉伯數字轉中文數字檢查
        for m in ZH_UNIT_PATTERN.finditer(text):
            num_str, unit_str = m.group(1), m.group(2)
            zh_num = ARABIC_TO_ZH.get(num_str)
            if zh_num:
                old_phrase = m.group(0)
                new_phrase = f"{zh_num}{unit_str}"
                issues.append({
                    "id": f"iss_{issue_seq}",
                    "category": "term",
                    "severity": "blue",
                    "badge": "🔵 法規數字體例",
                    "article_label": label,
                    "article_index": idx,
                    "summary": f"{label}含有阿拉伯數字「{old_phrase}」",
                    "suggestion": f"依《中央法規標準法》體例建議改為中文數字「{new_phrase}」",
                    "find": old_phrase,
                    "replace": new_phrase,
                    "fixed": False,
                })
                issue_seq += 1

        # 3. 公文法定用語檢查
        for old_term, new_term, reason in LEGAL_TERM_RULES:
            if old_term in text:
                issues.append({
                    "id": f"iss_{issue_seq}",
                    "category": "term",
                    "severity": "blue",
                    "badge": "🔵 公文法規用語",
                    "article_label": label,
                    "article_index": idx,
                    "summary": f"{label}使用「{old_term}」",
                    "suggestion": f"{reason}（建議改為「{new_term or '刪除'}」）",
                    "find": old_term,
                    "replace": new_term,
                    "fixed": False,
                })
                issue_seq += 1

        # 4. 法規類型自稱一致性檢查（例如辦法卻自稱本要點）
        if "要點" in doc_title and "本辦法" in text:
            issues.append({
                "id": f"iss_{issue_seq}",
                "category": "term",
                "severity": "blue",
                "badge": "🔵 法規自稱一致性",
                "article_label": label,
                "article_index": idx,
                "summary": f"法規名稱為「要點」，但{label}出現「本辦法」",
                "suggestion": "建議統一自稱為「本要點」",
                "find": "本辦法",
                "replace": "本要點",
                "fixed": False,
            })
            issue_seq += 1
        elif "辦法" in doc_title and "本要點" in text:
            issues.append({
                "id": f"iss_{issue_seq}",
                "category": "term",
                "severity": "blue",
                "badge": "🔵 法規自稱一致性",
                "article_label": label,
                "article_index": idx,
                "summary": f"法規名稱為「辦法」，但{label}出現「本要點」",
                "suggestion": "建議統一自稱為「本辦法」",
                "find": "本要點",
                "replace": "本辦法",
                "fixed": False,
            })
            issue_seq += 1

    # 5. C6 第一條母法授權檢查
    if rows:
        art1 = rows[0].get("new_text", "")
        if not re.search(r"依據|依.+規定|準用|授權", art1):
            issues.append({
                "id": f"iss_{issue_seq}",
                "category": "hierarchy",
                "severity": "purple",
                "badge": "🟣 母法授權提醒（條件一/C6）",
                "article_label": rows[0]["label"],
                "article_index": 0,
                "summary": "第一條未明確載明上位母法授權依據",
                "suggestion": "建議於第一條補齊「依據本校組織規程／相關上位辦法訂定之」",
                "find": None,
                "replace": None,
                "fixed": False,
            })
            issue_seq += 1

        # 6. 新增圖檔規則 R1～R4：法規程序適法性、末點層級、法規命名與提案前置程序
        full_new_text = "\n".join(r.get("new_text", "") for r in rows if r.get("status") != "deleted")
        last_idx = len(rows) - 1
        last_row = rows[last_idx]
        last_txt = last_row.get("new_text", "")
        has_school_title = "輔英科技大學" in doc_title
        chuwu_only = (
            ("處務會議" in last_txt or "室務會議" in last_txt)
            and not any(m in last_txt for m in ("行政會議", "校務會議", "教務會議", "學生事務會議", "學務會議", "校教評會", "委員會"))
        )
        has_ext_rights = bool(re.search(r"獎懲|獎勵|獎助|獎學金|補助|成績|考試|學分|場地借用|收費|教職員生|本校學生|本校教師|升等|聘任|評鑑", full_new_text))
        has_budget_hr = bool(re.search(r"經費|預算|核銷|會計|支應|收費|補助|獎金|人事|考核|考評|跨單位|跨處室", full_new_text))

        # R1: 處務會議越權檢核
        if chuwu_only and (has_school_title or has_ext_rights or has_budget_hr):
            issues.append({
                "id": f"iss_{issue_seq}",
                "category": "org",
                "severity": "red",
                "badge": "🔴 處務會議程序越權（新規R1）",
                "article_label": last_row["label"],
                "article_index": last_idx,
                "summary": f"{last_row['label']}僅經處務會議通過，但冠有校名或涉及外部師生權益／經費跨單位權責",
                "suggestion": "依《法規程序之適法性參考》須提升至「行政會議」（或教務／學生事務會議）通過，陳請校長核定後公布實施",
                "find": "處務會議",
                "replace": "行政會議",
                "fixed": False,
            })
            issue_seq += 1

        # R2: 末點修正條款檢核
        if re.search(r"會議通過", last_txt) and "修正時亦同" not in last_txt and "修正亦同" not in last_txt:
            issues.append({
                "id": f"iss_{issue_seq}",
                "category": "term",
                "severity": "blue",
                "badge": "🔵 末點程序規範（新規R2）",
                "article_label": last_row["label"],
                "article_index": last_idx,
                "summary": f"{last_row['label']}未載明「修正時亦同」修訂程序",
                "suggestion": "建議依《法規訂定流程注意事項》補齊「，修正時亦同。」",
                "find": None,
                "replace": None,
                "fixed": False,
            })
            issue_seq += 1

        # R3: 非校級會議命名建議（避免全數使用「要點」）
        if (chuwu_only or any(m in last_txt for m in ("院務會議", "系務會議", "中心會議"))) and "要點" in doc_title:
            alt = "計畫" if re.search(r"教育部|專案|年度", doc_title + full_new_text[:300]) else (
                "方案" if re.search(r"因應|政策|策略|安心就學|彈性修業", doc_title + full_new_text[:300]) else "注意事項或須知"
            )
            issues.append({
                "id": f"iss_{issue_seq}",
                "category": "hierarchy",
                "severity": "purple",
                "badge": "🟣 法規命名參考（新規R3）",
                "article_label": "法規名稱",
                "article_index": 0,
                "summary": f"非校級會議通過之規範使用「要點」，恐造成與校級行政規則層級混淆",
                "suggestion": f"依《法規命名參考》建議改稱「{alt}」（且院系內規免列入全校法規網）",
                "find": None,
                "replace": None,
                "fixed": False,
            })
            issue_seq += 1

        # R4: 提案前置程序提醒（副校長／校長同意、會計室主任討論）
        if has_ext_rights or has_budget_hr:
            acct_tip = "；因涉及經費預算／核銷，務必先與會計室主任討論" if has_budget_hr else ""
            issues.append({
                "id": f"iss_{issue_seq}",
                "category": "hierarchy",
                "severity": "amber",
                "badge": "🟠 提案前置程序提醒（新規R4）",
                "article_label": "提案作業",
                "article_index": -1,
                "summary": "本案涉及教職員工生權益或經費制度，提案前須完成校內前置報告",
                "suggestion": f"依秘書處作業原則，須先由一級主管向副校長、校長報告並經同意後始得提案{acct_tip}",
                "find": None,
                "replace": None,
                "fixed": False,
            })
            issue_seq += 1

    # 計算合規評分
    penalty = 0
    for iss in issues:
        if iss["severity"] == "red":
            penalty += 18
        elif iss["severity"] == "amber":
            penalty += 14
        elif iss["severity"] == "blue":
            penalty += 8
        else:
            penalty += 6
    score = max(35, 100 - penalty)

    return {
        "score": score,
        "issues": issues,
    }


def compare_regulations(
    old_text: str,
    new_text: str,
    old_filename: str = "現行條文",
    new_filename: str = "修正草案",
    old_format_bugs: Optional[List[str]] = None,
    new_format_bugs: Optional[List[str]] = None,
) -> Dict:
    """執行完整法規新舊條文比對、修正對照表產出與用語格式診斷。"""
    t0 = time.perf_counter()

    old_parsed = split_articles(old_text)
    new_parsed = split_articles(new_text)

    doc_title = new_parsed["title"] if new_parsed["title"] != "未命名法規" else old_parsed["title"]

    old_map = {_normalize_article_key(a["raw_label"]): a for a in old_parsed["articles"]}
    new_map = {_normalize_article_key(a["raw_label"]): a for a in new_parsed["articles"]}

    # 依照新舊順序合併條次鍵
    ordered_keys: List[str] = []
    for a in new_parsed["articles"]:
        k = _normalize_article_key(a["raw_label"])
        if k not in ordered_keys:
            ordered_keys.append(k)
    for a in old_parsed["articles"]:
        k = _normalize_article_key(a["raw_label"])
        if k not in ordered_keys:
            ordered_keys.append(k)

    rows: List[Dict] = []
    changed_count = 0
    for k in ordered_keys:
        o = old_map.get(k)
        n = new_map.get(k)
        label = (n or o)["label"]
        o_txt = o["text"] if o else ""
        n_txt = n["text"] if n else ""

        if o and n:
            if o_txt.strip() == n_txt.strip():
                status = "unchanged"
            else:
                status = "modified"
                changed_count += 1
        elif n and not o:
            status = "added"
            changed_count += 1
        else:
            status = "deleted"
            changed_count += 1

        old_segs, new_segs = compute_inline_diff(o_txt, n_txt)
        explanation = generate_auto_explanation(label, o_txt, n_txt, status)

        rows.append({
            "label": label,
            "status": status,
            "old_text": o_txt,
            "new_text": n_txt,
            "old_segs": old_segs,
            "new_segs": new_segs,
            "explanation": explanation,
        })

    check_result = run_terminology_and_format_check(
        rows=rows,
        doc_title=doc_title,
        old_format_bugs=old_format_bugs or [],
        new_format_bugs=new_format_bugs or [],
    )

    elapsed_sec = round(time.perf_counter() - t0, 3)

    return {
        "doc_title": doc_title,
        "old_filename": old_filename,
        "new_filename": new_filename,
        "old_count": len(old_parsed["articles"]),
        "new_count": len(new_parsed["articles"]),
        "changed_count": changed_count,
        "elapsed_seconds": elapsed_sec,
        "rows": rows,
        "compliance_score": check_result["score"],
        "issues": check_result["issues"],
    }


def _set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, color="334155"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _apply_font(run, size_pt=12, bold=False, color_rgb: Optional[Tuple[int, int, int]] = None):
    run.font.name = "標楷體"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)


def export_revision_docx_bytes(
    doc_title: str,
    rows: List[Dict],
    only_changed: bool = True,
    clean_mode: bool = True,
    show_diff_colors: bool = False,
) -> bytes:
    """產出標準行政會議規格之橫式 A4《修正條文對照表》Word (.docx) 檔案（可選純黑定稿或顏色刪除線標記）。"""
    document = docx.Document()

    # 橫式 A4 版面
    section = document.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = Cm(29.7), Cm(21.0)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.8)

    # 標題
    p_title = document.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(6)
    r_title = p_title.add_run(f"「{doc_title}」修正條文對照表")
    _apply_font(r_title, size_pt=16, bold=True, color_rgb=(0, 32, 96))

    p_sub = document.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sub.paragraph_format.space_after = Pt(10)
    sub_txt = (
        "輔英科技大學 AI 法規檢核系統自動產出（含紅字刪除線／藍字標示差異版本）"
        if show_diff_colors
        else "輔英科技大學 AI 法規檢核系統自動產出（符合 115 學年度行政會議提案定稿格式）"
    )
    r_sub = p_sub.add_run(sub_txt)
    _apply_font(r_sub, size_pt=10, bold=False, color_rgb=(100, 116, 139))

    target_rows = [r for r in rows if (not only_changed or r.get("status") != "unchanged")]
    if not target_rows:
        target_rows = rows

    table = document.add_table(rows=1, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_borders(table)

    col_widths = [Cm(2.5), Cm(9.2), Cm(9.2), Cm(5.2)]
    headers = ["條次", "修正條文", "現行條文", "說明"]

    hdr_row = table.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for i, text in enumerate(headers):
        cell = hdr_row.cells[i]
        cell.width = col_widths[i]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, "002060")
        _set_cell_margins(cell, top=120, bottom=120, left=140, right=140)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        _apply_font(r, size_pt=12, bold=True, color_rgb=(255, 255, 255))

    for row_data in target_rows:
        row = table.add_row()
        vals = [
            row_data.get("label", ""),
            row_data.get("new_text", "") or "（本條刪除）",
            row_data.get("old_text", "") or "（本條新增）",
            row_data.get("explanation", ""),
        ]
        for i, val in enumerate(vals):
            cell = row.cells[i]
            cell.width = col_widths[i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            _set_cell_margins(cell, top=100, bottom=100, left=130, right=130)
            if i == 0:
                _set_cell_shading(cell, "F8FAFC")
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.25

            if show_diff_colors and i in (1, 2):
                segs = row_data.get("new_segs" if i == 1 else "old_segs") or []
                if segs:
                    for seg in segs:
                        seg_txt = seg.get("text", "")
                        if not seg_txt:
                            continue
                        run = p.add_run(seg_txt)
                        t = seg.get("type")
                        if t == "del":
                            _apply_font(run, size_pt=11.5, bold=False, color_rgb=(220, 38, 38))
                            run.font.strike = True
                        elif t == "add":
                            _apply_font(run, size_pt=11.5, bold=True, color_rgb=(3, 105, 161))
                            run.underline = True
                        else:
                            _apply_font(run, size_pt=11.5, bold=False, color_rgb=(0, 0, 0))
                    continue

            r = p.add_run(val)
            # clean_mode=True 確保完全純黑無底線無雜色，符合定稿規範
            _apply_font(r, size_pt=11.5, bold=(i == 0), color_rgb=(0, 0, 0) if clean_mode else (30, 41, 59))

    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()
