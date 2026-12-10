# -*- coding: utf-8 -*-
"""
sync_pipeline_to_web.py
將 full_compliance_pipeline.py 產出之全校最新檢核結果（含官網補抓之高齡全程照顧人才培育中心、
物理治療系、應用化學及材料科學系、環境與生命學院、健康與體育發展處等新法規，以及圖檔新規 R1～R4）
同步整合至 audit_results.json / full_audit_data.json / deep_analysis.json，
再重新編譯 index.html 與 audit_report.html。
"""
from __future__ import annotations

import json
import re
from pathlib import Path

from audit_engine import normalize_text, resolve_link_info

ROOT = Path(__file__).resolve().parent
PIPELINE_JSON = ROOT / "全校法規檢核與修正對照表輸出" / "04_全校檢核與比對明細.json"
AUDIT_JSON = ROOT / "audit_results.json"

# 將資料夾單位名稱對應至前端下拉選單既有 sheet 名稱
UNIT_TO_SHEET = {
    "研發處": "研發與永續發展處",
    "研究發展處": "研發與永續發展處",
    "研究暨產學發展處": "研發與永續發展處",
    "健康與體育發展處": "體育暨健康促進中心",
    "學生事務處": "學務處",
    "校長室與秘書處": "秘書室",
    "圖書暨資訊處": "圖資處",
    "醫學檢驗生物技術系(科)": "醫學檢驗生物技術系暨碩士班",
    "生物科技系": "生物科技與綠色產業系暨碩士班",
}


def main():
    if not PIPELINE_JSON.exists():
        raise FileNotFoundError(f"找不到 {PIPELINE_JSON}，請先執行 full_compliance_pipeline.py")

    pipeline_data = json.loads(PIPELINE_JSON.read_text(encoding="utf-8"))
    records = pipeline_data["records"]

    existing = json.loads(AUDIT_JSON.read_text(encoding="utf-8"))

    # 建立既有清冊索引（依檔名與正規化名稱）
    by_file = {}
    by_norm = {}
    max_seq_by_sheet = {}
    for item in existing:
        s = item.get("sheet", "")
        try:
            seq_i = int(item.get("seq", 0) or 0)
        except Exception:
            seq_i = 0
        max_seq_by_sheet[s] = max(max_seq_by_sheet.get(s, 0), seq_i)

        fm = (item.get("file_matched") or "").replace("\\", "/")
        if fm:
            by_file[Path(fm).name.lower()] = item
            by_file[fm.lower()] = item
        rn = normalize_text(item.get("reg_name", ""))
        if rn:
            by_norm[(s, rn)] = item
            by_norm[("*", rn)] = item

    enriched_count = 0
    added_count = 0

    for rec in records:
        src_rel = rec["source_rel"].replace("\\", "/")
        fname_l = Path(src_rel).name.lower()
        sheet_name = UNIT_TO_SHEET.get(rec["unit"], rec["unit"])
        rn = normalize_text(rec["reg_name"])

        matched = by_file.get(src_rel.lower()) or by_file.get(fname_l) or by_norm.get((sheet_name, rn))

        # 組合 R1~R4 精簡規則備註
        r_tags = []
        if rec["r1"] == "X":
            r_tags.append("【R1處務越權】")
        if rec["r2"] == "X":
            r_tags.append("【R2末點待修】")
        if rec["r3"] == "X":
            r_tags.append("【R3命名建議】")
        if rec["r4_needs_vp_approval"]:
            r_tags.append("【R4先報副校長/校長" + ("+會計室" if rec["r4_needs_accounting"] else "") + "】")
        r_summary = "".join(r_tags)

        if matched:
            matched["r1"] = rec["r1"]
            matched["r2"] = rec["r2"]
            matched["r3"] = rec["r3"]
            matched["order_category"] = rec["order_category"]
            matched["expected_meeting"] = rec["expected_meeting"]
            matched["comparison_docx_rel"] = rec["comparison_docx_rel"]
            if r_summary:
                old_notes = str(matched.get("notes") or "").strip()
                if "【R1" not in old_notes and "【R2" not in old_notes and "【R3" not in old_notes and "【R4" not in old_notes:
                    matched["notes"] = (f"{old_notes}；{r_summary}" if old_notes and old_notes != "無特別說明" else r_summary)
            enriched_count += 1
        else:
            # 僅新增確實屬於本輪補抓或尚未登錄清冊的新單位/新法規（排除重複檔名）
            if ("*", rn) in by_norm and sheet_name in ("研發處", "研發與永續發展處", "人事室"):
                continue
            next_seq = max_seq_by_sheet.get(sheet_name, 0) + 1
            max_seq_by_sheet[sheet_name] = next_seq
            rel_path, web_url = resolve_link_info(src_rel)

            new_item = {
                "sheet": sheet_name,
                "seq": next_seq,
                "category": rec["order_category"].split("（")[0],
                "reg_name": rec["reg_name"],
                "file_matched": rel_path,
                "web_url": web_url,
                "file_type": rec["file_type"],
                "c1": rec["c1"],
                "c2": rec["c2"],
                "c3": rec["c3"],
                "c4": rec["c4"],
                "c5": rec["c5"],
                "c6": rec["c6"],
                "r1": rec["r1"],
                "r2": rec["r2"],
                "r3": rec["r3"],
                "order_category": rec["order_category"],
                "expected_meeting": rec["expected_meeting"],
                "comparison_docx_rel": rec["comparison_docx_rel"],
                "unit": sheet_name,
                "last_date": rec["last_date"],
                "last_year": rec["last_year"],
                "notes": r_summary or rec["revision_advice"][:120],
                "format_bugs": rec["format_bugs"],
                "is_over_2_years": rec["c4"] == "V",
                "has_org_change": rec["c5"] == "V",
                "org_detected": rec["org_detected"],
                "rank": f"{rec['order_category'].split('（')[0]} ({rec['expected_meeting']})",
                "approving_body": rec["expected_meeting"],
                "mother_laws": [],
                "art1_summary": "",
                "hierarchy_status": rec["hierarchy_status"],
                "hierarchy_defect_desc": rec["revision_advice"][:180],
                "suggested_action": f"建議審議會議：{rec['expected_meeting']}；標準末點：{rec['recommended_ending']}",
            }
            existing.append(new_item)
            by_file[src_rel.lower()] = new_item
            by_file[fname_l] = new_item
            by_norm[(sheet_name, rn)] = new_item
            added_count += 1

    # 同步寫回三個 JSON 檔
    payload = json.dumps(existing, ensure_ascii=False, indent=2)
    for target in ("audit_results.json", "full_audit_data.json", "deep_analysis.json"):
        (ROOT / target).write_text(payload, encoding="utf-8")

    print(f"同步完成！原有清冊更新 R1-R4 診斷 {enriched_count} 筆，新增補抓法規 {added_count} 筆，總計 {len(existing)} 筆。")


if __name__ == "__main__":
    main()
