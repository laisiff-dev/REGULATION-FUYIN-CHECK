# -*- coding: utf-8 -*-
"""
full_compliance_pipeline.py
輔英科技大學全校法規全方位檢核、自動修正草案產製與兩檔案比對對照表生成系統

整合檢核規則：
一、原《法規檢核五個條件_更新.docx》及位階檢核指標（C1～C6）：
  - C1 最新版本與位階登錄
  - C2 法規名稱正確性與更名歷程
  - C3 格式潔淨度（無底線、刪除線、紅藍雜色、追蹤修訂、PDF註解）
  - C4 逾 2 年未更新（以 115 年為基準，<= 112 年需提案檢討）
  - C5 組織規程修訂與中央部會/校內單位舊稱檢核
  - C6 第一條上位母法授權與會議位階合規

二、新增法制作業適法性與命名規則（依提供之 2 份法規程序/命名/流程注意事項圖檔設定）：
  - R1 處務會議程序適法性（防越權檢核）：
       冠有「輔英科技大學」全銜或涉及外部師生權益、跨單位權責/全校經費/人事考評、
       法定會議職掌者，不得僅經處務會議通過，須提送法定功能會議或校級行政會議。
  - R2 末點會議層級與標準寫法檢核：
       (a) 全校性／跨處室／涉及經費或人事制度 -> 行政會議（重大章則須再提校務會議）
           「本○○經行政會議通過，陳請校長核定後公布實施，修正時亦同。」
       (b) 單一功能性處室職掌（教務、學務等不增加他單位負擔）-> 教務會議／學生事務會議
           「本○○經教務會議（或學生事務會議）通過，陳請校長核定後公布實施，修正時亦同。」
       (c) 院、系、中心內部事務 -> 院務會議／系務會議／中心會議
           「本○○經院務會議（或系務會議／中心會議）通過，陳請校長（或院長）核定後實施，修正時亦同。」
  - R3 職權命令分類、法規命名與全校法規網冠名檢核：
       - 法規命令（行政程序法§150、中央法規標準法§3）：規程、規則、細則、辦法、綱要、標準、準則
       - 行政規則（行政程序法§159）：要點、注意事項、須知、基準、表、方案、計畫、規範、處理手冊
       - 非經校級會議通過之單位內規，避免全數使用「要點」逕行發布，建議改用「計畫」（教育部專案年度執行）、
         「方案」（政策宣示/策略組合/特殊事件因應）、「注意事項」或「須知」。
       - 納入全校法規網之全校性法規，標題應冠以「輔英科技大學」；院系內規宜置於院系網頁，免入全校法規網。
  - R4 提案前內控前置程序檢核：
       - 涉及經費、新訂案或教職員工生權益 -> 須先由一級主管向副校長、校長報告並經同意始得提案；
       - 涉及經費增加預算支出 -> 務必先與會計室主任討論。

輸出：
  獨立輸出檔案夾 `全校法規檢核與修正對照表輸出/`：
    - 00_檢核規則說明書(原規+新增圖檔規則).md
    - 01_全校法規檢核總報告與修正建議.md
    - 02_全校法規檢核與修正建議總表.xlsx
    - 03_各單位檔案夾/<單位路徑>/{01_現行原檔文本, 02_建議修正草案, 03_修正條文對照表, 單位法規檢核與提案建議摘要.md}
    - 04_全校檢核與比對明細.json
"""
from __future__ import annotations

import json
import os
import re
import shutil
import unicodedata
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None
from pypdf import PdfReader
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from audit_engine import (
    OUTDATED_KEYWORDS,
    determine_hierarchy,
    extract_doc_date,
    normalize_text,
    parse_docx,
    parse_pdf,
    resolve_link_info,
)
from revision_engine import (
    ARABIC_TO_ZH,
    LEGAL_TERM_RULES,
    ZH_UNIT_PATTERN,
    compare_regulations,
    export_revision_docx_bytes,
    split_articles,
)

ROOT = Path(__file__).resolve().parent
ARCHIVE_DIR = ROOT / "輔英科大各單位法規彙整"
OUTPUT_DIR = ROOT / "全校法規檢核與修正對照表輸出"

# 職權命令分類（依圖檔一：行政程序法 §150 / §159 & 中央法規標準法 §3）
LEGAL_ORDER_TYPES = ("規程", "規則", "細則", "辦法", "綱要", "標準", "準則")
ADMIN_RULE_TYPES = ("要點", "注意事項", "須知", "基準", "表", "方案", "計畫", "規範", "處理手冊", "原則", "規約")

# 涉及外部師生權益、跨單位權責、全校經費或人事制度之關鍵字
EXTERNAL_RIGHTS_KW = (
    "獎懲", "獎勵", "獎助", "獎學金", "補助", "成績", "考試", "學分", "畢業", "退學", "休學",
    "場地借用", "借用", "收費", "費用", "學雜費", "工讀", "實習", "申訴", "性平", "教職員生",
    "全校教職員", "全校學生", "本校學生", "本校教師", "升等", "聘任", "評鑑", "考核",
)
BUDGET_HR_KW = (
    "經費", "預算", "補助", "獎金", "獎勵金", "津貼", "鐘點費", "核銷", "會計", "收費",
    "編列", "支應", "人事", "考評", "考核", "薪資", "回饋金", "空間分配", "跨單位", "跨處室",
)
MOE_PROJECT_KW = ("教育部", "專案", "年度", "行動方案", "深耕", "高教", "智慧財產權")
POLICY_SCHEME_KW = ("安心就學", "彈性修業", "因應", "策略", "宣示", "專案輔導", "危機")

# 單一功能性法定會議單位對應
FUNCTIONAL_MEETING_MAP = {
    "教務處": "教務會議",
    "學生事務處": "學生事務會議",
    "學務處": "學生事務會議",
}

ILLEGAL_FS = re.compile(r'[\\/:*?"<>|\r\n\t]+')


def safe_stem(name: str, max_len: int = 65) -> str:
    s = ILLEGAL_FS.sub("_", name).strip(" ._")
    s = re.sub(r"_+", "_", s)
    if len(s) > max_len:
        s = s[:max_len].rstrip(" ._")
    return s or "未命名法規"


def classify_unit_scope(rel_dir_posix: str, unit_name: str) -> str:
    """回傳單位層級類別：'academic_college' | 'academic_dept' | 'independent_center' | 'admin' | 'committee'"""
    if "05_高齡全程照顧人才培育中心" in rel_dir_posix or unit_name == "高齡全程照顧人才培育中心":
        return "independent_center"
    if rel_dir_posix.startswith("02_教學學術單位/"):
        parts = rel_dir_posix.split("/")
        if "05_共同教育中心" in rel_dir_posix:
            return "independent_center"
        if len(parts) >= 3:
            return "academic_dept"
        return "academic_college"
    if rel_dir_posix.startswith("03_研究與中心機構/"):
        return "independent_center"
    if rel_dir_posix.startswith("04_專門委員會與附設機構/"):
        return "committee"
    return "admin"


def infer_unit_from_relpath(rel_path: str) -> Tuple[str, str]:
    """回傳 (單位顯示名稱, 相對單位目錄)"""
    parts = rel_path.replace("\\", "/").split("/")
    rel_dir = "/".join(parts[:-1])
    leaf = parts[-2] if len(parts) >= 2 else "未分類"
    clean = re.sub(r"^\d+[\._]", "", leaf).strip()
    return clean or leaf, rel_dir


def detect_order_type(title: str) -> Tuple[str, str]:
    """回傳 (命令性質分類, 命中名稱尾詞)"""
    clean = re.sub(r"[\(（].*?[\)）]", "", title).strip()
    for kw in LEGAL_ORDER_TYPES:
        if clean.endswith(kw) or kw in clean:
            return "法規命令（行政程序法§150／中標法§3）", kw
    for kw in ADMIN_RULE_TYPES:
        if clean.endswith(kw) or kw in clean:
            return "行政規則（行政程序法§159）", kw
    return "未歸類名稱（建議確認法定稱謂）", ""


def extract_ending_clause(full_text: str) -> Tuple[str, str]:
    """擷取法規末點（最後一條／點）與該條標題。"""
    parsed = split_articles(full_text)
    if parsed["articles"]:
        last = parsed["articles"][-1]
        return last["label"], last["text"]
    lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]
    tail = "\n".join(lines[-4:]) if lines else ""
    return "末點", tail


def evaluate_image_rules(
    title: str,
    full_text: str,
    unit_name: str,
    unit_scope: str,
    in_school_law_index: bool,
) -> Dict:
    """
    依 2 張圖檔規則（R1～R4）全面診斷單部法規：
      R1: 處務會議程序適法性（防越權）
      R2: 末點會議層級與標準寫法
      R3: 法規命名、職權命令分類與全校法規網冠名
      R4: 提案前內控前置程序（副校長/校長同意、會計室主任討論）
    """
    order_category, name_suffix = detect_order_type(title)
    last_label, last_text = extract_ending_clause(full_text)
    tail_scope_text = last_text + "\n" + full_text[-600:]

    end_check_text = last_text if re.search(r"會議通過|委員會通過|董事會通過", last_text) else tail_scope_text
    has_school_prefix = "輔英科技大學" in title or "本校" in title[:12]
    is_chuwu_only = (
        ("處務會議" in end_check_text or "室務會議" in end_check_text)
        and not any(
            m in end_check_text
            for m in ("行政會議", "校務會議", "教務會議", "學生事務會議", "學務會議", "校教評會", "校教師評審委員會", "委員會", "董事會")
        )
    )
    is_college_dept_meeting_only = (
        any(m in end_check_text for m in ("院務會議", "系務會議", "中心會議", "所務會議"))
        and not any(m in end_check_text for m in ("行政會議", "校務會議", "教務會議", "學生事務會議", "校教評會", "委員會"))
    )

    hit_external = [kw for kw in EXTERNAL_RIGHTS_KW if kw in full_text]
    hit_budget_hr = [kw for kw in BUDGET_HR_KW if kw in full_text]
    hit_moe = [kw for kw in MOE_PROJECT_KW if kw in title or kw in full_text[:500]]
    hit_policy = [kw for kw in POLICY_SCHEME_KW if kw in title or kw in full_text[:500]]

    r1_issues: List[str] = []
    r2_issues: List[str] = []
    r3_issues: List[str] = []
    r4_reminders: List[str] = []

    # ---- R1: 處務會議程序適法性（防越權檢核）----
    r1_status = "V"
    if is_chuwu_only:
        reasons = []
        if has_school_prefix:
            reasons.append("標題冠有「輔英科技大學」全銜")
        if hit_external:
            reasons.append(f"涉及處室以外師生權益（{'、'.join(hit_external[:4])}）")
        if hit_budget_hr:
            reasons.append(f"涉及跨單位權責或全校經費／人事（{'、'.join(hit_budget_hr[:4])}）")
        if in_school_law_index:
            reasons.append("已列入全校法規目錄")

        if reasons:
            r1_status = "X"
            target_mtg = FUNCTIONAL_MEETING_MAP.get(unit_name, "行政會議")
            if hit_budget_hr or len(hit_external) >= 3:
                target_mtg = "行政會議"
            r1_issues.append(
                f"【R1 處務會議程序不完備（越權）】僅經處務會議通過，但{'；'.join(reasons)}。"
                f"依《法規程序之適法性參考》，須提升至「{target_mtg}」通過並陳請校長核定後公布實施。"
            )
        else:
            r1_issues.append(
                "【R1 處室內規提醒】本案屬純處室內部作業規範，經處務會議通過符合程序，但免列入全校法規網，置於單位網頁即可。"
            )

    # ---- R2: 末點會議層級與標準寫法檢核 ----
    r2_status = "V"
    # 判斷應有審議層級與標準末點寫法
    self_ref = f"本{name_suffix}" if name_suffix else "本要點"
    if name_suffix in ("規程", "學則") or "組織規程" in title:
        expected_meeting = "校務會議"
        recommended_ending = f"{self_ref}經校務會議通過，陳請校長核定後公布實施，修正時亦同。"
    elif name_suffix == "辦法" and unit_scope not in ("academic_dept",):
        expected_meeting = "校務會議" if ("委員會" not in title and unit_scope == "admin" and ("學則" in title or "聘任" in title or "評鑑" in title or "獎懲" in title)) else "行政會議"
        recommended_ending = f"{self_ref}經{expected_meeting}通過，陳請校長核定後公布實施，修正時亦同。"
    elif unit_scope in ("academic_college", "academic_dept", "independent_center") and not in_school_law_index:
        if unit_scope == "academic_college":
            expected_meeting = "院務會議"
            approver = "校長"
        elif unit_scope == "academic_dept":
            expected_meeting = "系務會議"
            approver = "院長"
        else:
            expected_meeting = "中心會議"
            approver = "校長"
        recommended_ending = f"{self_ref}經{expected_meeting}通過，陳請{approver}核定後實施，修正時亦同。"
    elif unit_name in FUNCTIONAL_MEETING_MAP and not hit_budget_hr and name_suffix in ("要點", "須知", "注意事項", "規範", "細則"):
        expected_meeting = FUNCTIONAL_MEETING_MAP[unit_name]
        recommended_ending = f"{self_ref}經{expected_meeting}通過，陳請校長核定後公布實施，修正時亦同。"
    else:
        expected_meeting = "行政會議"
        recommended_ending = f"{self_ref}經行政會議通過，陳請校長核定後公布實施，修正時亦同。"

    # 檢查末點語句缺漏與層級不符
    if r1_status == "X":
        r2_status = "X"
        r2_issues.append(f"【R2 末點會議層級不足】建議修正末點為：「{recommended_ending}」")
    else:
        if not re.search(r"會議通過|委員會通過|董事會通過", tail_scope_text):
            r2_status = "X"
            r2_issues.append(f"【R2 末點缺審議會議條款】文末未明載審議通過會議，建議補齊：「{recommended_ending}」")
        if "發布實施" in tail_scope_text or "發佈實施" in tail_scope_text:
            r2_status = "X"
            r2_issues.append("【R2 末點用語】「發布實施／發佈實施」宜依本校體例統一修正為「公布實施」。")
        if "陳校長核定" in tail_scope_text or "呈校長核定" in tail_scope_text:
            r2_status = "X"
            r2_issues.append("【R2 末點敬語】「陳校長核定／呈校長核定」宜依本校體例統一修正為「陳請校長核定」。")
        if re.search(r"會議通過", tail_scope_text) and "修正時亦同" not in tail_scope_text and "修正亦同" not in tail_scope_text:
            r2_status = "X"
            r2_issues.append("【R2 末點缺修訂條款】末點建議補齊「，修正時亦同。」以完備修正程序。")

    # ---- R3: 法規命名、職權命令分類與全校法規網冠名檢核 ----
    r3_status = "V"
    suggested_title = title
    if in_school_law_index and not has_school_prefix and unit_scope not in ("academic_college", "academic_dept"):
        r3_status = "X"
        suggested_title = f"輔英科技大學{title}"
        r3_issues.append(f"【R3 全校法規網冠名規範】已收錄於全校法規網，標題宜冠以「輔英科技大學」（建議：「{suggested_title}」）。")

    if unit_scope in ("academic_dept", "academic_college") and name_suffix == "辦法":
        r3_status = "X"
        suggested_title = re.sub(r"辦法$", "要點", title) if title.endswith("辦法") else title.replace("辦法", "要點")
        r3_issues.append(
            f"【R3 職權命令層級不符】院系單位規章使用法規命令層級「辦法」（中標法§3），層級過高；建議改稱「要點」或「注意事項／須知」（如：「{suggested_title}」）。"
        )
    elif (is_chuwu_only or is_college_dept_meeting_only) and name_suffix == "要點":
        if hit_moe:
            alt_suffix = "計畫"
            alt_reason = "屬配合教育部特定專案／年度執行規劃"
        elif hit_policy:
            alt_suffix = "方案"
            alt_reason = "內容偏重政策宣示／策略組合或特殊事件因應"
        else:
            alt_suffix = "注意事項或須知"
            alt_reason = "屬非經校級會議通過之單位內部規範"
        r3_status = "X"
        r3_issues.append(
            f"【R3 非校級會議命名建議】{alt_reason}，依《法規命名參考》避免全數使用「要點」造成法規層級混淆，建議評估改稱「{alt_suffix}」。"
        )
    elif not name_suffix:
        r3_status = "X"
        r3_issues.append("【R3 法規名稱體例不明】未見法定命令或行政規則標準名稱尾詞，建議依性質定名為「辦法／要點／注意事項／須知／計畫／方案」。")

    if is_college_dept_meeting_only and in_school_law_index:
        r3_issues.append("【R3 全校法規網收錄範圍】僅經院、系或中心會議通過之單位內規，依秘書處作業原則宜放置於各院系／中心網頁，無須列入全校法規網。")

    # ---- R4: 提案前內控前置程序提醒 ----
    needs_vp_approval = bool(hit_budget_hr or hit_external)
    needs_accounting = bool(hit_budget_hr)
    if needs_vp_approval:
        msg = "【R4 提案前置程序】本案涉及教職員工生權益或經費制度，依秘書處作業原則須先由一級主管向副校長、校長報告並經同意後始得提案"
        if needs_accounting:
            msg += "；因涉及經費預算／核銷，務必先與會計室主任討論。"
        else:
            msg += "。"
        r4_reminders.append(msg)

    return {
        "order_category": order_category,
        "name_suffix": name_suffix,
        "expected_meeting": expected_meeting,
        "recommended_ending": recommended_ending,
        "suggested_title": suggested_title,
        "r1_status": r1_status,
        "r2_status": r2_status,
        "r3_status": r3_status,
        "r4_needs_vp_approval": needs_vp_approval,
        "r4_needs_accounting": needs_accounting,
        "r1_issues": r1_issues,
        "r2_issues": r2_issues,
        "r3_issues": r3_issues,
        "r4_reminders": r4_reminders,
        "last_article_label": last_label,
        "last_article_text": last_text,
    }


def apply_rule_based_revisions(
    title: str,
    full_text: str,
    img_rules: Dict,
    c6_status: str,
    outdated_found: List[str],
) -> Tuple[str, List[str]]:
    """
    依據原規（C3/C5/C6）與圖檔規則（R1/R2/R3）自動產生乾淨的「建議修正草案」全文，
    並回傳 (revised_text, applied_changes_summary)。
    """
    revised = full_text
    changes: List[str] = []

    # 1. C5 過時組織與中央部會名稱替換（依長度由長到短避免誤取代）
    for old_kw in sorted(OUTDATED_KEYWORDS.keys(), key=len, reverse=True):
        new_kw = OUTDATED_KEYWORDS[old_kw]
        if old_kw in revised:
            # 清理括號簡稱以免冗贅
            clean_new = new_kw.replace("(國科會)", "")
            if old_kw == "研發處" and "研發與永續發展處" in revised:
                # 避免重複替換已經正確的字串
                revised_tmp = re.sub(r"(?<!與永續發展)研發處", clean_new, revised)
            else:
                revised_tmp = revised.replace(old_kw, clean_new)
            if revised_tmp != revised:
                revised = revised_tmp
                changes.append(f"C5組織更名：「{old_kw}」→「{clean_new}」")

    # 2. 公文法定用語統一（R2 + LEGAL_TERM_RULES）
    term_pairs = [
        ("發佈實施", "公布實施", "公文用語統一為「公布實施」"),
        ("發布實施", "公布實施", "公文用語統一為「公布實施」"),
        ("呈校長核定", "陳請校長核定", "陳核敬語統一為「陳請校長核定」"),
        ("陳校長核定", "陳請校長核定", "陳核敬語統一為「陳請校長核定」"),
        ("應該", "應", "法規義務用語精簡為「應」"),
        ("並且", "並", "法規連接詞精簡為「並」"),
        ("或者是", "或", "法規連接詞精簡為「或」"),
    ]
    for old_t, new_t, reason in term_pairs:
        if old_t in revised:
            revised = revised.replace(old_t, new_t)
            changes.append(f"R2/體例用語：{reason}")

    # 3. 阿拉伯數字轉中文數字（針對條文數量詞）
    def _num_repl(m):
        num = m.group(1)
        unit = m.group(2)
        return f"{ARABIC_TO_ZH.get(num, num)}{unit}"

    revised_num = ZH_UNIT_PATTERN.sub(_num_repl, revised)
    if revised_num != revised:
        revised = revised_num
        changes.append("體例統一：條文數量詞阿拉伯數字轉中文數字")

    # 4. R1/R2 末點會議程序適法性修正
    parsed = split_articles(revised)
    articles = parsed["articles"]
    if articles:
        last_art = articles[-1]
        last_orig = last_art["text"]
        last_new = last_orig

        if img_rules["r1_status"] == "X":
            # 將處務會議／室務會議提升至對應法定／校級會議
            last_new = re.sub(
                r"(處務會議|室務會議)",
                img_rules["expected_meeting"],
                last_new,
            )
            if "公布實施" not in last_new and "核定後實施" in last_new:
                last_new = last_new.replace("核定後實施", "核定後公布實施")
            if "修正時亦同" not in last_new and "修正亦同" not in last_new:
                last_new = last_new.rstrip("。") + "，修正時亦同。"
            if last_new != last_orig:
                revised = revised.replace(last_orig, last_new, 1)
                changes.append(f"R1/R2末點程序提升：處務會議→{img_rules['expected_meeting']}並完備公布實施條款")
        elif img_rules["r2_status"] == "X":
            if re.search(r"會議通過", last_new) and "修正時亦同" not in last_new and "修正亦同" not in last_new:
                last_new = last_new.rstrip("。") + "，修正時亦同。"
                revised = revised.replace(last_orig, last_new, 1)
                changes.append("R2末點補齊：「修正時亦同」程序條款")

        # 5. C6 第一條授權母法依據補強（僅於第一條明確缺乏「依/依據/準用/授權」時標註建議補齊句）
        if c6_status == "X":
            art1_orig = articles[0]["text"]
            if not re.search(r"依據|依.+規定|準用|授權", art1_orig):
                # 在第一條條號後插入「依據本校組織規程及相關法規規定，」
                m_head = re.match(r"^(\s*(?:第[一二三四五六七八九十百零〇\d]+條|[一二三四五六七八九十百]+、)\s*)(.*)$", art1_orig, re.S)
                if m_head:
                    art1_new = f"{m_head.group(1)}依據本校組織規程及相關上位法規規定，{m_head.group(2)}"
                    revised = revised.replace(art1_orig, art1_new, 1)
                    changes.append("C6母法授權補強：第一條增列「依據本校組織規程及相關上位法規規定」")

    # 6. R3 標題冠名或命名建議（若全文首行即標題且建議更名）
    if img_rules["suggested_title"] != title:
        lines = revised.splitlines()
        if lines and normalize_text(title)[:8] in normalize_text(lines[0]):
            lines[0] = img_rules["suggested_title"]
            revised = "\n".join(lines)
            changes.append(f"R3命名規範：標題建議調整為「{img_rules['suggested_title']}」")

    return revised, changes


def write_clean_regulation_docx(out_path: Path, title: str, text: str, subtitle: str = ""):
    """輸出純黑無底線無雜色之標準標楷體 Word (.docx) 法規文本。"""
    doc = docx.Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)

    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_after = Pt(6)
    r_t = p_t.add_run(title)
    r_t.font.name = "標楷體"
    r_t._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    r_t.font.size = Pt(16)
    r_t.bold = True
    r_t.font.color.rgb = RGBColor(0, 0, 0)

    if subtitle:
        p_s = doc.add_paragraph()
        p_s.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_s.paragraph_format.space_after = Pt(10)
        r_s = p_s.add_run(subtitle)
        r_s.font.name = "標楷體"
        r_s._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
        r_s.font.size = Pt(9.5)
        r_s.font.color.rgb = RGBColor(71, 85, 105)

    for line in text.splitlines():
        ln = line.strip()
        if not ln:
            continue
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.3
        r = p.add_run(ln)
        r.font.name = "標楷體"
        r._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(0, 0, 0)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


def parse_pdf_universal(file_path: Path) -> Dict:
    """使用 PyMuPDF（優先）或 pypdf 擷取 PDF 全文、日期、修訂沿革與格式瑕疵（雜色／註解）。"""
    if fitz is not None:
        info = parse_pdf(str(file_path))
        info["file_type"] = "PDF"
        return info

    reader = PdfReader(str(file_path))
    texts: List[str] = []
    has_annot = False
    has_color = False
    rgb_pat = re.compile(rb"([01](?:\.\d+)?)\s+([01](?:\.\d+)?)\s+([01](?:\.\d+)?)\s+rg\b")

    for page in reader.pages:
        try:
            txt = page.extract_text() or ""
            texts.append(txt)
        except Exception:
            pass
        try:
            annots = page.get("/Annots")
            if annots:
                has_annot = True
        except Exception:
            pass
        if not has_color:
            try:
                content = page.get_contents()
                raw = content.get_data() if content is not None else b""
                for m in rgb_pat.finditer(raw):
                    r_v, g_v, b_v = float(m.group(1)), float(m.group(2)), float(m.group(3))
                    # 非黑非白非灰（如紅、藍、綠等修訂標記色）
                    if max(r_v, g_v, b_v) - min(r_v, g_v, b_v) > 0.18:
                        has_color = True
                        break
            except Exception:
                pass

    full_text = "\n".join(texts)
    last_year, last_date_str = extract_doc_date(full_text)
    paras = [p.strip() for p in full_text.splitlines() if p.strip()]
    rev_notes = [p for p in paras[:15] if any(kw in p for kw in ("通過", "修正", "訂定", "制定", "核備", "會議"))]

    return {
        "doc_title": paras[0] if paras else "",
        "has_underline": False,
        "has_strike": False,
        "has_color": has_color,
        "has_tracked_changes": False,
        "has_annot": has_annot,
        "last_year": last_year,
        "last_date_str": last_date_str,
        "rev_notes": rev_notes,
        "full_text": full_text,
        "file_type": "PDF",
    }


def parse_file_universal(file_path: Path) -> Optional[Dict]:
    ext = file_path.suffix.lower()
    try:
        if ext == ".docx":
            info = parse_docx(str(file_path))
            info["file_type"] = "DOCX"
            return info
        if ext == ".pdf":
            return parse_pdf_universal(file_path)
    except Exception:
        return None
    return None


def clean_title_from_filename(file_path: Path) -> str:
    stem = file_path.stem
    stem = re.sub(r"_law\d+$", "", stem, flags=re.I)
    stem = re.sub(r"^\d+[\._\-\s]*", "", stem)
    return stem.strip() or file_path.stem


def write_rules_documentation(out_dir: Path):
    doc_md = """# 輔英科技大學全校法規檢核規則說明書（原規 + 法制作業新規整合版）

> **建立時間**：民國 115 年（2026 年）  
> **適用範圍**：輔英科技大學全校行政單位、四大學院及所屬學系、獨立單位（含高齡全程照顧人才培育中心）、研究中心與專門委員會之所有規程、辦法、細則、規則、準則、要點、注意事項、須知、計畫、方案等法規文件。

---

## 一、原有檢核指標（C1～C6，依《法規檢核五個條件_更新.docx》）

| 指標 | 名稱 | 檢核標準 |
| :---: | :--- | :--- |
| **C1** | 最新版本與位階登錄 | 確認為現行最新版本並具明確法規位階與修訂沿革 |
| **C2** | 法規名稱正確性 | 確認法規名稱符合法定類型與更名歷程標註 |
| **C3** | 格式完整潔淨度 | 不得含底線、刪除線、紅藍等雜色標記、Word 追蹤修訂或 PDF 註解 |
| **C4** | 逾 2 年未更新提案 | 以 115 年為基準，最後修訂年度 ≤ 112 年者標註逾期並排入 115 學年度提案 |
| **C5** | 組織規程與機關舊稱 | 檢出過時中央部會（科技部→國科會、衛生署→衛福部、環保署→環境部）及校內舊稱（研究發展處／研發處／研究暨產學發展處／校務發展辦公室→研發與永續發展處、電算中心→圖書暨資訊處、體育室→健康與體育發展處、軍訓室→生輔組／校安中心） |
| **C6** | 母子法位階授權合規 | 第一條明確援引授權母法，且審議會議層級與法規位階相符 |

---

## 二、新增法制作業適法性與命名規則（R1～R4，依提供之 2 份法規指引圖檔設定）

### 【R1】法規程序之適法性（處務會議越權檢核）
- **純屬處室內規（符合規定）**：僅規範「本處同仁」內部行政作業（分工、公文傳遞、輪值、內部檔案），末點寫法為「本要點經處務會議通過，陳請一級主管（或校長）核定後實施，修正時亦同。」此類免列入全校法規網，放處室網頁即可。
- **涉及外部對象或全校事務（僅經處務會議＝程序不完備／越權）**：凡冠有「輔英科技大學」全銜，或內容涉及「處室以外師生權益（獎懲、補助、成績考試、場地借用、收費標準）」、「跨單位權責／全校經費／會計核銷／人事考評」或「依法應經教務／學務／校務會議審議事項」，**不得僅經處務會議通過**，須往上提送法定功能會議或校級行政會議。

### 【R2】決定「要點」末點會議層級與標準寫法
1. **全校性、跨處室或涉及經費／人事制度** → 須經**校級會議（行政會議為主；重大章則再提校務會議）**
   - 標準寫法：`本要點經行政會議通過，陳請校長核定後公布實施，修正時亦同。`
2. **單一功能性處室職掌（如教務、學務業務，未增加他單位負擔）** → 可僅經該**法定功能會議（教務會議、學生事務會議等）**
   - 標準寫法：`本要點經教務會議（或學生事務會議）通過，陳請校長核定後公布實施，修正時亦同。`
3. **院、系、中心內部事務（不影響院外或系外單位）** → 可僅經**院務會議、系務會議或中心會議**
   - 標準寫法：`本要點經院務會議（或系務會議）通過，陳請校長（或院長）核定後實施，修正時亦同。`

### 【R3】職權命令分類、法規命名與全校法規網冠名
- **法規命令**（《行政程序法》§150、《中央法規標準法》§3）：`規程`、`規則`、`細則`、`辦法`、`綱要`、`標準`、`準則`。
- **行政規則**（《行政程序法》§159）：`要點`、`注意事項`、`須知`、`基準`、`表`、`方案`、`計畫`、`規範`、`處理手冊`。
- **避免濫用「要點」**：非經校級會議通過之單位規範，建議改用「計畫」（配合教育部特定專案年度執行）、「方案」（政策宣示、策略組合、特殊事件因應）、「注意事項」或「須知」，避免法規層級混淆。
- **全校法規網冠名與收錄**：納入全校法規網之全校性要點，標題應冠以「輔英科技大學」；僅經院、系會議通過之單位內規，置於各學院或系所網頁，不列入全校法規網。

### 【R4】秘書處法規提案內控前置程序提醒
- 涉及**經費、新訂案或教職員工生權益**：須先由一級主管向副校長、校長報告並經同意後，始得提案。
- 涉及**經費增加預算支出**：務必先與會計室主任討論。
"""
    (out_dir / "00_檢核規則說明書(原規+新增圖檔規則).md").write_text(doc_md.strip() + "\n", encoding="utf-8")


def write_excel_report(out_path: Path, records: List[Dict], unit_summary: List[Dict]):
    wb = openpyxl.Workbook()

    hdr_fill = PatternFill("solid", fgColor="002060")
    hdr_font = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="微軟正黑體", size=10)
    red_fill = PatternFill("solid", fgColor="FEE2E2")
    amber_fill = PatternFill("solid", fgColor="FEF3C7")
    green_fill = PatternFill("solid", fgColor="DCFCE7")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Sheet 1: 各單位統計總覽
    ws_sum = wb.active
    ws_sum.title = "01_各單位檢核統計"
    sum_headers = [
        "單位歸屬路徑", "單位名稱", "受檢法規數",
        "C3格式瑕疵", "C4逾2年未修", "C5組織舊稱", "C6位階待整改",
        "R1處務越權", "R2末點待修", "R3命名建議", "R4須先報校長/會計室",
        "已產製對照表數"
    ]
    ws_sum.append(sum_headers)
    for col_i in range(1, len(sum_headers) + 1):
        c = ws_sum.cell(1, col_i)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    for u in unit_summary:
        ws_sum.append([
            u["rel_dir"], u["unit"], u["total"],
            u["c3_fail"], u["c4_overdue"], u["c5_org"], u["c6_fail"],
            u["r1_fail"], u["r2_fail"], u["r3_fail"], u["r4_need"],
            u["comparison_generated"]
        ])
    for r in range(2, ws_sum.max_row + 1):
        for c_i in range(1, len(sum_headers) + 1):
            cell = ws_sum.cell(r, c_i)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if c_i >= 3 else "left", vertical="center")
    ws_sum.freeze_panes = "A2"

    # Sheet 2: 全校法規檢核與修正建議明細
    ws_all = wb.create_sheet("02_全校法規檢核明細")
    all_headers = [
        "序號", "單位名稱", "法規名稱", "職權命令分類", "最後修訂日期",
        "C3格式", "C4逾期", "C5舊稱", "C6位階",
        "R1程序適法", "R2末點規範", "R3命名規範", "R4提案前置提醒",
        "建議審議會議", "綜合修正建議摘要", "修正條文對照表路徑", "原始檔案路徑"
    ]
    ws_all.append(all_headers)
    for col_i in range(1, len(all_headers) + 1):
        c = ws_all.cell(1, col_i)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    for idx, rec in enumerate(records, 1):
        ws_all.append([
            idx, rec["unit"], rec["reg_name"], rec["order_category"], rec["last_date"],
            rec["c3"], rec["c4"], rec["c5"], rec["c6"],
            rec["r1"], rec["r2"], rec["r3"],
            "須報副校長/校長" + ("＋會計室" if rec["r4_needs_accounting"] else "") if rec["r4_needs_vp_approval"] else "一般程序",
            rec["expected_meeting"], rec["revision_advice"], rec["comparison_docx_rel"] or "無須文字變更", rec["source_rel"]
        ])
        row_idx = ws_all.max_row
        for c_i in range(1, len(all_headers) + 1):
            cell = ws_all.cell(row_idx, c_i)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if c_i in (1, 5, 6, 7, 8, 9, 10, 11, 12, 14) else "left", vertical="top", wrap_text=True)
            val = cell.value
            if c_i in (6, 9, 10, 11, 12) and val == "X":
                cell.fill = red_fill
            elif c_i in (7, 8) and val == "V":
                cell.fill = amber_fill
            elif c_i in (6, 9, 10, 11, 12) and val == "V":
                cell.fill = green_fill

    ws_all.freeze_panes = "D2"

    # Sheet 3: R1-R3 適法性與命名優先修正清冊
    ws_prio = wb.create_sheet("03_優先提案修正清冊(R1-R3+C5)")
    prio_headers = [
        "單位名稱", "法規名稱", "異常項目", "建議審議會議", "建議修正末點／標題",
        "R4提案前置程序", "對照表檔案"
    ]
    ws_prio.append(prio_headers)
    for col_i in range(1, len(prio_headers) + 1):
        c = ws_prio.cell(1, col_i)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for rec in records:
        flags = []
        if rec["r1"] == "X":
            flags.append("R1處務越權")
        if rec["r2"] == "X":
            flags.append("R2末點待修")
        if rec["r3"] == "X":
            flags.append("R3命名待修")
        if rec["c5"] == "V":
            flags.append("C5組織舊稱")
        if not flags:
            continue
        ws_prio.append([
            rec["unit"], rec["reg_name"], "、".join(flags), rec["expected_meeting"],
            rec["recommended_ending"],
            "；".join(rec["r4_reminders"]) or "依一般程序提案",
            rec["comparison_docx_rel"] or ""
        ])
        r_idx = ws_prio.max_row
        for c_i in range(1, len(prio_headers) + 1):
            cell = ws_prio.cell(r_idx, c_i)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    ws_prio.freeze_panes = "A2"

    # 設定欄寬
    for ws in (ws_sum, ws_all, ws_prio):
        for col in ws.columns:
            col_letter = col[0].column_letter
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 48)

    wb.save(str(out_path))


def main():
    print("=== 輔英科技大學全校法規全方位檢核與兩檔案比對對照表產製作業啟動 ===", flush=True)

    # 載入官網法規索引，以便辨識是否列入「全校法規網」
    law_index_norms = set()
    idx_json = ARCHIVE_DIR / "法規彙整索引.json"
    if idx_json.exists():
        for it in json.loads(idx_json.read_text(encoding="utf-8")):
            law_index_norms.add(normalize_text(it.get("法規名稱", "")))
            if it.get("存放路徑"):
                law_index_norms.add(Path(it["存放路徑"]).name.lower())

    # 清理並重建獨立輸出檔案夾
    if OUTPUT_DIR.exists():
        shutil.rmtree(OUTPUT_DIR)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    write_rules_documentation(OUTPUT_DIR)

    # 掃描全校彙整資料夾下所有 PDF 與 DOCX（去除同單位完全重複檔名）
    all_files = sorted(
        [
            p for p in ARCHIVE_DIR.rglob("*")
            if p.is_file() and p.suffix.lower() in (".pdf", ".docx") and not p.name.startswith("~$")
        ]
    )
    print(f"[1/4] 掃描內定法規彙整資料夾，共發現 {len(all_files)} 份法規文件（PDF/DOCX）", flush=True)

    records: List[Dict] = []
    by_unit: Dict[str, List[Dict]] = defaultdict(list)
    comparison_count = 0

    for i, fpath in enumerate(all_files, 1):
        rel_from_archive = str(fpath.relative_to(ARCHIVE_DIR)).replace("\\", "/")
        rel_from_root = str(fpath.relative_to(ROOT)).replace("\\", "/")
        unit_name, rel_dir = infer_unit_from_relpath(rel_from_archive)
        unit_scope = classify_unit_scope(rel_dir, unit_name)

        info = parse_file_universal(fpath)
        if not info or not info.get("full_text", "").strip():
            continue

        full_text = info["full_text"]
        reg_name = clean_title_from_filename(fpath)
        in_school_index = (
            fpath.name.lower() in law_index_norms
            or normalize_text(reg_name) in law_index_norms
            or bool(re.search(r"_law\d+\.", fpath.name, re.I))
        )

        # 原規 C3 格式檢查
        format_bugs = []
        if info.get("has_underline"):
            format_bugs.append("含底線")
        if info.get("has_strike"):
            format_bugs.append("含刪除線")
        if info.get("has_color"):
            format_bugs.append("含各式顏色標記")
        if info.get("has_tracked_changes"):
            format_bugs.append("含追蹤修訂標籤")
        if info.get("has_annot"):
            format_bugs.append("含PDF註解標記")
        c3 = "X" if format_bugs else "V"

        # 原規 C4 逾 2 年未更新檢查（以 115 年為基準，<= 112 年）
        last_year = info.get("last_year")
        last_date = info.get("last_date_str") or "未載明"
        is_overdue = bool(last_year and last_year <= 112)
        c4 = "V" if is_overdue else "X"

        # 原規 C5 組織舊稱檢查
        org_detected = [kw for kw in OUTDATED_KEYWORDS if kw in full_text]
        c5 = "V" if org_detected else "X"

        # 原規 C6 母子法位階檢查
        rank, approving_body, mother_laws, art1_summary, c6, hier_status, hier_desc, hier_action = determine_hierarchy(
            reg_name, info.get("rev_notes", []), full_text, sheet_name=unit_name
        )

        # 圖檔新規 R1～R4 檢查
        img_rules = evaluate_image_rules(
            title=reg_name,
            full_text=full_text,
            unit_name=unit_name,
            unit_scope=unit_scope,
            in_school_law_index=in_school_index,
        )

        # 自動產製建議修正草案 & 兩檔案比對
        revised_text, applied_changes = apply_rule_based_revisions(
            title=reg_name,
            full_text=full_text,
            img_rules=img_rules,
            c6_status=c6,
            outdated_found=org_detected,
        )

        needs_revision_doc = bool(
            applied_changes
            or c3 == "X"
            or img_rules["r1_status"] == "X"
            or img_rules["r2_status"] == "X"
            or img_rules["r3_status"] == "X"
        )

        # 彙整所有修正建議文字
        all_advices: List[str] = []
        if format_bugs:
            all_advices.append(f"【C3格式】清除{'、'.join(format_bugs)}並以純黑標楷體重新定稿")
        if is_overdue:
            all_advices.append(f"【C4逾期】最後修訂 {last_date}（逾2年），建議排入115學年度提案檢討")
        if org_detected:
            mapped = [f"{k}→{OUTDATED_KEYWORDS[k]}" for k in org_detected[:4]]
            all_advices.append(f"【C5組織舊稱】修正{'；'.join(mapped)}")
        if c6 == "X":
            all_advices.append(f"【C6位階】{hier_action}")
        all_advices.extend(img_rules["r1_issues"])
        all_advices.extend(img_rules["r2_issues"])
        all_advices.extend(img_rules["r3_issues"])
        all_advices.extend(img_rules["r4_reminders"])

        old_docx_rel = ""
        new_docx_rel = ""
        comp_docx_rel = ""
        changed_articles_count = 0

        if needs_revision_doc:
            unit_out_dir = OUTPUT_DIR / "03_各單位檔案夾" / rel_dir
            stem = safe_stem(reg_name)
            old_docx_path = unit_out_dir / "01_現行原檔文本" / f"{stem}_現行原檔.docx"
            new_docx_path = unit_out_dir / "02_建議修正草案" / f"{stem}_建議修正草案.docx"
            comp_docx_path = unit_out_dir / "03_修正條文對照表" / f"{stem}_修正條文對照表.docx"

            # 1) 輸出兩份檔案（現行原檔文本 vs 建議修正草案）
            write_clean_regulation_docx(
                old_docx_path,
                reg_name,
                full_text,
                subtitle=f"原始來源：{rel_from_archive}（現行條文基準檔）",
            )
            write_clean_regulation_docx(
                new_docx_path,
                img_rules["suggested_title"],
                revised_text,
                subtitle="依原檢核規則（C1～C6）及法制作業適法性規範（R1～R4）自動生成之建議修正草案（純黑定稿格式）",
            )

            # 2) 進行兩檔案條文比對並產製標準橫式 A4《修正條文對照表》
            comp = compare_regulations(
                old_text=full_text,
                new_text=revised_text,
                old_filename=old_docx_path.name,
                new_filename=new_docx_path.name,
                old_format_bugs=format_bugs,
                new_format_bugs=[],
            )
            changed_articles_count = comp["changed_count"]

            rows_for_docx = list(comp["rows"])
            # 若屬於純標題/格式/命名/提案前置程序建議（條文本體無異動列），加入一列總說明供提案討論
            if changed_articles_count == 0 or img_rules["suggested_title"] != reg_name or img_rules["r4_reminders"]:
                extra_rows = []
                if img_rules["suggested_title"] != reg_name:
                    extra_rows.append({
                        "label": "法規名稱",
                        "status": "modified",
                        "old_text": reg_name,
                        "new_text": img_rules["suggested_title"],
                        "explanation": "；".join(img_rules["r3_issues"]) or "依《法規命名參考》修正法規名稱。",
                    })
                if changed_articles_count == 0:
                    extra_rows.append({
                        "label": "全案檢核說明",
                        "status": "modified",
                        "old_text": f"（現行原檔：{fpath.name}）",
                        "new_text": "（依檢核意見清理格式並確認程序適法性後重新定稿）",
                        "explanation": "\n".join(all_advices) if all_advices else "定期檢討確認。",
                    })
                if img_rules["r4_reminders"]:
                    extra_rows.append({
                        "label": "提案前置備註",
                        "status": "modified",
                        "old_text": "—",
                        "new_text": "提案前內控程序確認",
                        "explanation": "\n".join(img_rules["r4_reminders"]),
                    })
                rows_for_docx = extra_rows + [r for r in rows_for_docx if r.get("status") != "unchanged"]

            docx_bytes = export_revision_docx_bytes(
                doc_title=img_rules["suggested_title"],
                rows=rows_for_docx,
                only_changed=True,
                clean_mode=True,
            )
            comp_docx_path.parent.mkdir(parents=True, exist_ok=True)
            comp_docx_path.write_bytes(docx_bytes)

            old_docx_rel = str(old_docx_path.relative_to(OUTPUT_DIR)).replace("\\", "/")
            new_docx_rel = str(new_docx_path.relative_to(OUTPUT_DIR)).replace("\\", "/")
            comp_docx_rel = str(comp_docx_path.relative_to(OUTPUT_DIR)).replace("\\", "/")
            comparison_count += 1

        rec = {
            "unit": unit_name,
            "rel_dir": rel_dir,
            "unit_scope": unit_scope,
            "reg_name": reg_name,
            "suggested_title": img_rules["suggested_title"],
            "file_type": info["file_type"],
            "source_rel": rel_from_root,
            "last_date": last_date,
            "last_year": last_year,
            "order_category": img_rules["order_category"],
            "expected_meeting": img_rules["expected_meeting"],
            "recommended_ending": img_rules["recommended_ending"],
            "c1": "V",
            "c2": "V" if img_rules["r3_status"] == "V" else "X",
            "c3": c3,
            "c4": c4,
            "c5": c5,
            "c6": c6,
            "r1": img_rules["r1_status"],
            "r2": img_rules["r2_status"],
            "r3": img_rules["r3_status"],
            "r4_needs_vp_approval": img_rules["r4_needs_vp_approval"],
            "r4_needs_accounting": img_rules["r4_needs_accounting"],
            "r1_issues": img_rules["r1_issues"],
            "r2_issues": img_rules["r2_issues"],
            "r3_issues": img_rules["r3_issues"],
            "r4_reminders": img_rules["r4_reminders"],
            "format_bugs": format_bugs,
            "org_detected": org_detected,
            "hierarchy_status": hier_status,
            "applied_changes": applied_changes,
            "changed_articles_count": changed_articles_count,
            "revision_advice": " ｜ ".join(all_advices) if all_advices else "各項檢核皆符合規範，維持現行條文",
            "old_docx_rel": old_docx_rel,
            "new_docx_rel": new_docx_rel,
            "comparison_docx_rel": comp_docx_rel,
        }
        records.append(rec)
        by_unit[rel_dir].append(rec)

        if i % 100 == 0 or i == len(all_files):
            print(f"  進度：{i}/{len(all_files)}（已產製 {comparison_count} 組兩檔案比對與修正條文對照表）", flush=True)

    # 3) 各單位產出「單位法規檢核與提案建議摘要.md」
    unit_summary = []
    for rel_dir in sorted(by_unit.keys()):
        u_recs = by_unit[rel_dir]
        u_name = u_recs[0]["unit"]
        u_stat = {
            "rel_dir": rel_dir,
            "unit": u_name,
            "total": len(u_recs),
            "c3_fail": sum(1 for r in u_recs if r["c3"] == "X"),
            "c4_overdue": sum(1 for r in u_recs if r["c4"] == "V"),
            "c5_org": sum(1 for r in u_recs if r["c5"] == "V"),
            "c6_fail": sum(1 for r in u_recs if r["c6"] == "X"),
            "r1_fail": sum(1 for r in u_recs if r["r1"] == "X"),
            "r2_fail": sum(1 for r in u_recs if r["r2"] == "X"),
            "r3_fail": sum(1 for r in u_recs if r["r3"] == "X"),
            "r4_need": sum(1 for r in u_recs if r["r4_needs_vp_approval"]),
            "comparison_generated": sum(1 for r in u_recs if r["comparison_docx_rel"]),
        }
        unit_summary.append(u_stat)

        unit_out_dir = OUTPUT_DIR / "03_各單位檔案夾" / rel_dir
        unit_out_dir.mkdir(parents=True, exist_ok=True)
        lines = [
            f"# {u_name} — 法規檢核結果與修正提案建議摘要",
            "",
            f"- **單位路徑**：`{rel_dir}`",
            f"- **受檢法規總數**：{u_stat['total']} 件",
            f"- **原規異常統計**：C3 格式瑕疵 {u_stat['c3_fail']} 件｜C4 逾2年未修 {u_stat['c4_overdue']} 件｜C5 組織舊稱 {u_stat['c5_org']} 件｜C6 位階待整改 {u_stat['c6_fail']} 件",
            f"- **法制作業新規統計（圖檔 R1～R4）**：R1 處務會議越權 {u_stat['r1_fail']} 件｜R2 末點待修正 {u_stat['r2_fail']} 件｜R3 命名待調整 {u_stat['r3_fail']} 件｜R4 須先報副校長／校長同意 {u_stat['r4_need']} 件",
            f"- **已產製兩檔案比對與《修正條文對照表》**：{u_stat['comparison_generated']} 組",
            "",
            "| 序號 | 法規名稱 | 命令分類 | 最後修訂 | C3格式 | C4逾期 | C5舊稱 | R1程序 | R2末點 | R3命名 | 建議審議會議 | 修正條文對照表 |",
            "| :---: | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |",
        ]
        for idx, r in enumerate(u_recs, 1):
            comp_link = f"[對照表]({Path(r['comparison_docx_rel']).relative_to(Path('03_各單位檔案夾') / rel_dir).as_posix()})" if r["comparison_docx_rel"] else "無須文字異動"
            lines.append(
                f"| {idx} | **{r['reg_name']}** | {r['order_category'].split('（')[0]} | {r['last_date']} | "
                f"{'🟢' if r['c3']=='V' else '🔴'} | {'🟡' if r['c4']=='V' else '⚪'} | {'🔴' if r['c5']=='V' else '⚪'} | "
                f"{'🟢' if r['r1']=='V' else '🔴越權'} | {'🟢' if r['r2']=='V' else '🔴'} | {'🟢' if r['r3']=='V' else '🟡'} | "
                f"{r['expected_meeting']} | {comp_link} |"
            )
        lines.append("")
        lines.append("## 詳細修正建議與提案注意事項")
        for idx, r in enumerate(u_recs, 1):
            if r["comparison_docx_rel"] or r["r4_reminders"]:
                lines.append(f"### {idx}. {r['reg_name']}")
                lines.append(f"- **檢核意見**：{r['revision_advice']}")
                lines.append(f"- **建議審議層級與標準末點**：`{r['recommended_ending']}`")
                if r["applied_changes"]:
                    lines.append(f"- **草案已自動套用修正**：{'；'.join(r['applied_changes'])}")
                lines.append("")
        (unit_out_dir / "單位法規檢核與提案建議摘要.md").write_text("\n".join(lines), encoding="utf-8")

    # 4) 輸出全校總表 Excel、JSON 與 Markdown 總報告
    print("[2/4] 產製全校檢核與修正建議總表 Excel ...", flush=True)
    write_excel_report(OUTPUT_DIR / "02_全校法規檢核與修正建議總表.xlsx", records, unit_summary)

    print("[3/4] 產製全校檢核明細 JSON 與總報告 Markdown ...", flush=True)
    (OUTPUT_DIR / "04_全校檢核與比對明細.json").write_text(
        json.dumps({"generated_at": datetime.now().isoformat(), "summary": unit_summary, "records": records}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    tot = len(records)
    c3_f = sum(1 for r in records if r["c3"] == "X")
    c4_o = sum(1 for r in records if r["c4"] == "V")
    c5_o = sum(1 for r in records if r["c5"] == "V")
    c6_f = sum(1 for r in records if r["c6"] == "X")
    r1_f = sum(1 for r in records if r["r1"] == "X")
    r2_f = sum(1 for r in records if r["r2"] == "X")
    r3_f = sum(1 for r in records if r["r3"] == "X")
    r4_n = sum(1 for r in records if r["r4_needs_vp_approval"])
    r4_acc = sum(1 for r in records if r["r4_needs_accounting"])

    md_lines = [
        "# 輔英科技大學全校法規檢核總報告與修正建議（含兩檔案比對對照表總覽）",
        "",
        f"> **檢核時間**：{datetime.now().strftime('%Y-%m-%d %H:%M')}  ",
        f"> **受檢單位數**：{len(unit_summary)} 個單位目錄  ",
        f"> **受檢法規總數**：{tot} 份有效全文文件（PDF / DOCX）  ",
        f"> **產製兩檔案比對與《修正條文對照表》**：{comparison_count} 組（含現行原檔文本、建議修正草案、橫式 A4 修正條文對照表）",
        "",
        "## 一、全校核心檢核 KPI 摘要",
        "",
        "| 檢核構面 | 檢核項目 | 檢出件數 | 占比 | 處置建議 |",
        "| :--- | :--- | :---: | :---: | :--- |",
        f"| **原規 C3** | 格式瑕疵（底線／刪除線／雜色／註解） | **{c3_f}** | {c3_f/tot*100:.1f}% | 清理格式後以純黑標楷體重新定稿 |",
        f"| **原規 C4** | 逾 2 年未更新（≤ 112 年） | **{c4_o}** | {c4_o/tot*100:.1f}% | 列入 115 學年度會議檢討修訂 |",
        f"| **原規 C5** | 組織規程與部會舊稱 | **{c5_o}** | {c5_o/tot*100:.1f}% | 優先提案全面更正為現行組織名稱 |",
        f"| **原規 C6** | 第一條缺母法授權／位階錯置 | **{c6_f}** | {c6_f/tot*100:.1f}% | 補齊第一條上位法源或調整審議位階 |",
        f"| **新規 R1** | 處務會議程序不完備（越權） | **{r1_f}** | {r1_f/tot*100:.1f}% | 提升至教務／學務會議或校級行政會議 |",
        f"| **新規 R2** | 末點審議層級或公文寫法待補正 | **{r2_f}** | {r2_f/tot*100:.1f}% | 統一「經○○會議通過，陳請校長核定後公布實施，修正時亦同」 |",
        f"| **新規 R3** | 職權命令命名／全校法規網冠名建議 | **{r3_f}** | {r3_f/tot*100:.1f}% | 非校級內規改稱注意事項／須知／計畫／方案；全校性法規補冠校名 |",
        f"| **新規 R4** | 提案前須報副校長及校長同意 | **{r4_n}**（含須會商會計室 **{r4_acc}** 件） | {r4_n/tot*100:.1f}% | 由一級主管先簽報同意，涉預算支出須先與會計室主任討論 |",
        "",
        "## 二、各單位檢核統計與對照表產製一覽",
        "",
        "| 單位名稱 | 歸屬目錄 | 受檢件數 | C3格式 | C4逾期 | C5舊稱 | C6位階 | R1越權 | R2末點 | R3命名 | R4前置 | 已產對照表 | 單位摘要 |",
        "| :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |",
    ]
    for u in unit_summary:
        rel_md = f"03_各單位檔案夾/{u['rel_dir']}/單位法規檢核與提案建議摘要.md"
        md_lines.append(
            f"| **{u['unit']}** | `{u['rel_dir']}` | {u['total']} | {u['c3_fail']} | {u['c4_overdue']} | "
            f"{u['c5_org']} | {u['c6_fail']} | {u['r1_fail']} | {u['r2_fail']} | {u['r3_fail']} | "
            f"{u['r4_need']} | {u['comparison_generated']} | [開啟摘要]({rel_md}) |"
        )

    md_lines.extend([
        "",
        "## 三、重點優先修正案例（R1 處務會議程序不完備／越權清單）",
        "",
    ])
    r1_list = [r for r in records if r["r1"] == "X"]
    if r1_list:
        for idx, r in enumerate(r1_list, 1):
            md_lines.append(f"{idx}. **【{r['unit']}】{r['reg_name']}** — {' '.join(r['r1_issues'])}（對照表：`{r['comparison_docx_rel']}`）")
    else:
        md_lines.append("全校受檢文件中未檢出僅經處務會議卻涉及外部權益之越權案件。")

    (OUTPUT_DIR / "01_全校法規檢核總報告與修正建議.md").write_text("\n".join(md_lines) + "\n", encoding="utf-8")
    print(f"[4/4] 全部完成！受檢 {tot} 件，產製 {comparison_count} 組兩檔案比對與《修正條文對照表》，輸出於：{OUTPUT_DIR}", flush=True)


if __name__ == "__main__":
    main()
