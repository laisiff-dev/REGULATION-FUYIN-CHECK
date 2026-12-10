# -*- coding: utf-8 -*-
"""
consolidate_rd_unit.py
將「研發處」、「研究暨產學發展處」、「研究發展處」全面整合併入統一單位「研發與永續發展處」：
  1. 以「研發與永續發展處」為基礎單位，整合兩邊所有法規條文
  2. 相同法規自動去重（僅保留資訊最完整、最新且具官方 PDF／對照表之唯一一筆），保留所有不相同之法規
  3. 同步更新 audit_results.json / full_audit_data.json / deep_analysis.json
  4. 同步更新 115年法規清單檢核表_已完成檢核.xlsx 與 115年法規清單檢核表.xlsx
  5. 同步更新 accounts.json（FY-A06 統一為 研發與永續發展處）
  6. 同步更新 全校法規檢核與修正對照表輸出/ 內 研發與永續發展處 去重明細、Excel 與總報告
"""
from __future__ import annotations

import json
import re
import unicodedata
from collections import defaultdict
from pathlib import Path
from typing import Dict, List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from audit_engine import normalize_text

ROOT = Path(__file__).resolve().parent
RD_ALIASES = {"研發處", "研發與永續發展處", "研究暨產學發展處", "研究發展處"}
TARGET_UNIT = "研發與永續發展處"


def canonical_law_key(name: str) -> str:
    s = unicodedata.normalize("NFKC", str(name or ""))
    s = re.sub(r"_law\d+[a-z]*$", "", s, flags=re.I)
    s = re.sub(r"[\(（]原[：:].*?([\)）]|$)", "", s)
    s = re.sub(r"[\(（].*?附件.*?[\)）]", "", s)
    s = re.sub(r"[\(（].*?[\)）]", "", s)
    s = s.replace("輔英科技大學", "").replace("本校", "")
    s = re.sub(r"[\s_\-\.\d、，。：:;；]+", "", s)
    return s.strip()


def clean_display_title(name: str) -> str:
    s = unicodedata.normalize("NFKC", str(name or "")).strip()
    s = re.sub(r"_law\d+[a-z]*$", "", s, flags=re.I).strip()
    # 補齊截斷之右括號
    if ("(" in s and ")" not in s) or ("（" in s and "）" not in s):
        s = s + (")" if "(" in s else "）")
    return s


def score_record(item: Dict) -> tuple:
    """評分決定同部法規中應保留哪一筆作為主要代表（分數高者勝出）。"""
    fm = str(item.get("file_matched") or "")
    has_pdf = 1 if fm.lower().endswith(".pdf") and "att.pdf" not in fm.lower() else 0
    has_docx = 1 if fm.lower().endswith(".docx") else 0
    has_law_code = 1 if re.search(r"_law\d+\.pdf$", fm, re.I) else 0
    last_yr = item.get("last_year") or 0
    try:
        last_yr = int(last_yr)
    except Exception:
        last_yr = 0
    has_date = 1 if (item.get("last_date") and str(item.get("last_date")) not in ("N/A", "未載明", "None")) else 0
    has_comp = 1 if item.get("comparison_docx_rel") else 0
    has_r = 1 if item.get("r1") in ("V", "X") else 0
    is_base_unit = 1 if item.get("sheet") == TARGET_UNIT else 0
    not_att = 0 if "附件" in str(item.get("reg_name") or "") else 1
    return (not_att, has_date, has_law_code, has_pdf, has_comp, has_r, last_yr, has_docx, is_base_unit)


def merge_duplicate_group(group: List[Dict]) -> Dict:
    """以最佳代表為基礎，自其餘重複筆補齊缺漏欄位，並統一歸屬為 研發與永續發展處。"""
    ordered = sorted(group, key=score_record, reverse=True)
    best = dict(ordered[0])

    # 挑選最完整、乾淨的法規正式名稱（優先具完整 (原：...) 且無附件/無截斷者）
    candidate_names = [clean_display_title(x.get("reg_name", "")) for x in ordered if x.get("reg_name")]
    non_att_names = [n for n in candidate_names if "附件" not in n]
    if non_att_names:
        # 選最長且無不平衡括號的正式全銜
        good_names = [n for n in non_att_names if n.count("(") == n.count(")") and n.count("（") == n.count("）")]
        best["reg_name"] = max(good_names or non_att_names, key=len)
    elif candidate_names:
        best["reg_name"] = candidate_names[0]

    # 自同組其他筆補齊欄位（如 web_url, comparison_docx_rel, r1~r3, art1_summary, mother_laws, category）
    for other in ordered[1:]:
        for field in (
            "web_url", "comparison_docx_rel", "r1", "r2", "r3",
            "order_category", "expected_meeting", "art1_summary",
            "hierarchy_status", "hierarchy_defect_desc", "suggested_action",
        ):
            if not best.get(field) and other.get(field):
                best[field] = other[field]
        if (not best.get("mother_laws")) and other.get("mother_laws"):
            best["mother_laws"] = other["mother_laws"]
        if (not best.get("category") or best.get("category") == "法規") and other.get("category") and other.get("category") != "法規":
            best["category"] = other["category"]

    best["sheet"] = TARGET_UNIT
    best["unit"] = TARGET_UNIT
    return best


def consolidate_audit_json():
    p = ROOT / "audit_results.json"
    data = json.loads(p.read_text(encoding="utf-8"))

    non_rd = []
    rd_items = []
    for item in data:
        if item.get("sheet") in RD_ALIASES:
            rd_items.append(item)
        else:
            # 確保其他單位內若 unit 欄位誤寫為舊稱「研發處／研究暨產學發展處」也一併正名
            if item.get("unit") in RD_ALIASES:
                item["unit"] = TARGET_UNIT
            non_rd.append(item)

    groups: Dict[str, List[Dict]] = defaultdict(list)
    order_keys: List[str] = []
    for it in rd_items:
        k = canonical_law_key(it.get("reg_name", ""))
        if k not in groups:
            order_keys.append(k)
        groups[k].append(it)

    merged_rd = []
    for idx, k in enumerate(order_keys, 1):
        rec = merge_duplicate_group(groups[k])
        rec["seq"] = idx
        merged_rd.append(rec)

    final_data = non_rd + merged_rd
    payload = json.dumps(final_data, ensure_ascii=False, indent=2)
    for fname in ("audit_results.json", "full_audit_data.json", "deep_analysis.json"):
        (ROOT / fname).write_text(payload, encoding="utf-8")

    print(f"[1/4] audit_results.json 整合完成：原 {len(rd_items)} 筆（研發處＋研發與永續發展處）→ 去重後統一為「{TARGET_UNIT}」共 {len(merged_rd)} 筆（全校總計 {len(final_data)} 筆）")
    return merged_rd


def update_excel_workbooks(merged_rd: List[Dict]):
    """更新 115年法規清單檢核表*.xlsx：以 研發與永續發展處 取代 研發處 並寫入去重後法規清單。"""
    hdr_fill = PatternFill("solid", fgColor="002060")
    hdr_font = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="微軟正黑體", size=10)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for fname in ("115年法規清單檢核表_已完成檢核.xlsx", "115年法規清單檢核表.xlsx"):
        fp = ROOT / fname
        if not fp.exists():
            continue
        wb = openpyxl.load_workbook(fp)
        insert_idx = None
        for old_name in ("研發處", "研發與永續發展處"):
            if old_name in wb.sheetnames:
                if insert_idx is None:
                    insert_idx = wb.sheetnames.index(old_name)
                del wb[old_name]

        ws = wb.create_sheet(title=TARGET_UNIT, index=insert_idx if insert_idx is not None else 0)
        ws.append([f"輔英科技大學 {TARGET_UNIT} 115 學年度法規清單檢核表（整合原研發處與研發與永續發展處）"])
        ws.append([])
        headers = ["序號", "類別", "法規名稱", "C1最新", "C2名稱", "C3格式", "C4逾期", "C5組織", "業管單位", "最後修訂時間", "檢核備註"]
        ws.append(headers)
        for ci in range(1, len(headers) + 1):
            c = ws.cell(3, ci)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border

        for r in merged_rd:
            ws.append([
                r.get("seq"), r.get("category") or "研發法規", r.get("reg_name"),
                r.get("c1"), r.get("c2"), r.get("c3"), r.get("c4"), r.get("c5"),
                TARGET_UNIT, r.get("last_date"), r.get("notes") or ""
            ])
            ri = ws.max_row
            for ci in range(1, len(headers) + 1):
                cell = ws.cell(ri, ci)
                cell.font = body_font
                cell.border = border
                cell.alignment = Alignment(horizontal="center" if ci in (1, 4, 5, 6, 7, 8, 10) else "left", vertical="center")
        wb.save(fp)
    print(f"[2/4] Excel 檢核總表更新完成：已移除「研發處」分頁，統一建立「{TARGET_UNIT}」分頁（{len(merged_rd)} 筆）。")


def update_accounts_json():
    ap = ROOT / "accounts.json"
    if not ap.exists():
        return
    accs = json.loads(ap.read_text(encoding="utf-8"))
    for a in accs:
        if a.get("staff_id") == "FY-A06":
            a["name"] = TARGET_UNIT
            a["allowed_sheets"] = [TARGET_UNIT]
    ap.write_text(json.dumps(accs, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[3/4] accounts.json 更新完成：FY-A06 管轄單位統一為 [{TARGET_UNIT}]。")


def deduplicate_pipeline_outputs():
    """同步整理 全校法規檢核與修正對照表輸出/ 中 研發與永續發展處 之重複文件紀錄與報表。"""
    out_dir = ROOT / "全校法規檢核與修正對照表輸出"
    detail_p = out_dir / "04_全校檢核與比對明細.json"
    if not detail_p.exists():
        return

    from full_compliance_pipeline import write_excel_report

    data = json.loads(detail_p.read_text(encoding="utf-8"))
    non_rd = [r for r in data["records"] if r.get("unit") not in RD_ALIASES]
    rd_recs = [r for r in data["records"] if r.get("unit") in RD_ALIASES]

    groups: Dict[str, List[Dict]] = defaultdict(list)
    order_keys: List[str] = []
    for r in rd_recs:
        k = canonical_law_key(r.get("reg_name", ""))
        if k not in groups:
            order_keys.append(k)
        groups[k].append(r)

    dedup_rd = []
    for k in order_keys:
        grp = sorted(
            groups[k],
            key=lambda x: (
                0 if "附件" in x.get("reg_name", "") else 1,
                1 if re.search(r"_law\d+\.pdf$", x.get("source_rel", ""), re.I) else 0,
                1 if x.get("last_date") not in ("未載明", "N/A", None) else 0,
                int(x.get("last_year") or 0),
                1 if x.get("file_type") == "DOCX" else 0,
            ),
            reverse=True,
        )
        best = dict(grp[0])
        best["unit"] = TARGET_UNIT
        best["reg_name"] = clean_display_title(best["reg_name"])
        dedup_rd.append(best)

    all_recs = non_rd + dedup_rd
    by_dir = defaultdict(list)
    for r in all_recs:
        by_dir[r["rel_dir"]].append(r)

    new_sum = []
    for rel_dir in sorted(by_dir):
        u_recs = by_dir[rel_dir]
        new_sum.append({
            "rel_dir": rel_dir,
            "unit": u_recs[0]["unit"],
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
        })

    data["records"] = all_recs
    data["summary"] = new_sum
    detail_p.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    write_excel_report(out_dir / "02_全校法規檢核與修正建議總表.xlsx", all_recs, new_sum)

    # 更新 06_研發與永續發展處 單位摘要 Markdown
    rd_rel_dir = "01_行政單位/06_研發與永續發展處"
    u_stat = [u for u in new_sum if u["rel_dir"] == rd_rel_dir][0]
    lines = [
        f"# {TARGET_UNIT} — 法規檢核結果與修正提案建議摘要（已整合原研發處並去重）",
        "",
        f"- **單位路徑**：`{rd_rel_dir}`",
        f"- **去重後受檢法規總數**：{u_stat['total']} 件（原兩邊重複件已合併去除）",
        f"- **原規異常統計**：C3 格式瑕疵 {u_stat['c3_fail']} 件｜C4 逾2年未修 {u_stat['c4_overdue']} 件｜C5 組織舊稱 {u_stat['c5_org']} 件｜C6 位階待整改 {u_stat['c6_fail']} 件",
        f"- **法制作業新規統計（圖檔 R1～R4）**：R1 處務會議越權 {u_stat['r1_fail']} 件｜R2 末點待修正 {u_stat['r2_fail']} 件｜R3 命名待調整 {u_stat['r3_fail']} 件｜R4 須先報副校長／校長同意 {u_stat['r4_need']} 件",
        "",
        "| 序號 | 法規名稱 | 命令分類 | 最後修訂 | C3格式 | C4逾期 | C5舊稱 | R1程序 | R2末點 | R3命名 | 建議審議會議 | 修正條文對照表 |",
        "| :---: | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |",
    ]
    for idx, r in enumerate(dedup_rd, 1):
        comp_link = f"[對照表]({Path(r['comparison_docx_rel']).relative_to(Path('03_各單位檔案夾') / rd_rel_dir).as_posix()})" if r["comparison_docx_rel"] else "無須文字異動"
        lines.append(
            f"| {idx} | **{r['reg_name']}** | {r['order_category'].split('（')[0]} | {r['last_date']} | "
            f"{'🟢' if r['c3']=='V' else '🔴'} | {'🟡' if r['c4']=='V' else '⚪'} | {'🔴' if r['c5']=='V' else '⚪'} | "
            f"{'🟢' if r['r1']=='V' else '🔴越權'} | {'🟢' if r['r2']=='V' else '🔴'} | {'🟢' if r['r3']=='V' else '🟡'} | "
            f"{r['expected_meeting']} | {comp_link} |"
        )
    (out_dir / "03_各單位檔案夾" / rd_rel_dir / "單位法規檢核與提案建議摘要.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    # 更新總報告 Markdown 該列數字
    md_p = out_dir / "01_全校法規檢核總報告與修正建議.md"
    if md_p.exists():
        md = md_p.read_text(encoding="utf-8")
        md = re.sub(
            r"\| \*\*研發與永續發展處\*\* \| `01_行政單位/06_研發與永續發展處` \|.*",
            f"| **{TARGET_UNIT}** | `{rd_rel_dir}` | {u_stat['total']} | {u_stat['c3_fail']} | {u_stat['c4_overdue']} | {u_stat['c5_org']} | {u_stat['c6_fail']} | {u_stat['r1_fail']} | {u_stat['r2_fail']} | {u_stat['r3_fail']} | {u_stat['r4_need']} | {u_stat['comparison_generated']} | [開啟摘要](03_各單位檔案夾/{rd_rel_dir}/單位法規檢核與提案建議摘要.md) |",
            md,
        )
        md_p.write_text(md, encoding="utf-8")

    print(f"[4/4] 輸出報表同步去重完成：研發與永續發展處由 {len(rd_recs)} 件去重整併為 {len(dedup_rd)} 件。")


if __name__ == "__main__":
    merged = consolidate_audit_json()
    update_excel_workbooks(merged)
    update_accounts_json()
    deduplicate_pipeline_outputs()
    print("\n=== 合併後「研發與永續發展處」完整去重清冊 ===")
    for r in merged:
        print(f"  {r['seq']:02d}. {r['reg_name']}  ({r.get('last_date')})")
