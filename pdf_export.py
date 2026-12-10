# -*- coding: utf-8 -*-
"""
pdf_export.py
輔英科技大學法規檢核系統 — 向量中文 PDF 產製模組（支援標楷體、顏色與刪除線修正標記）

支援四類標準行政會議公文 PDF 產製：
  1. 原法律 PDF（由匯入之 Word 轉換而來，A4 直式）
  2. 依規則修正標記版 PDF（紅字刪除線標示刪除原文＋藍字底色標示修正新增，A4 直式）
  3. 修正前後對照表 PDF（四欄式：條次｜修正條文｜現行條文｜說明，A4 橫式，含顏色刪除線標記）
  4. 最後法律確認版 PDF（純黑標楷體、無顏色無刪除線無底線，100% 符合 C3 定稿潔淨規範，A4 直式）
"""
from __future__ import annotations

import html
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Dict, List, Optional


def find_browser_binary() -> Optional[str]:
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    for cmd in ("msedge", "chrome", "google-chrome", "chromium"):
        found = shutil.which(cmd)
        if found:
            return found
    return None


def html_to_pdf_bytes(html_content: str) -> bytes:
    """使用無頭瀏覽器（Edge/Chrome）將含標楷體與 @page 版面設定之 HTML 轉為真正向量中文 PDF。"""
    browser = find_browser_binary()
    if not browser:
        raise RuntimeError("找不到系統瀏覽器 (Edge/Chrome) 以執行無頭 PDF 轉檔")

    with tempfile.TemporaryDirectory() as tmpdir:
        html_path = Path(tmpdir) / "doc.html"
        pdf_path = Path(tmpdir) / "doc.pdf"
        html_path.write_text(html_content, encoding="utf-8")

        file_uri = html_path.resolve().as_uri()
        cmd = [
            browser,
            "--headless=new",
            "--disable-gpu",
            "--no-sandbox",
            "--no-pdf-header-footer",
            f"--print-to-pdf={str(pdf_path)}",
            file_uri,
        ]
        proc = subprocess.run(cmd, capture_output=True, timeout=45)
        if not pdf_path.exists() or pdf_path.stat().st_size < 100:
            # 退回舊版 --headless 旗標相容性重試
            cmd[1] = "--headless"
            subprocess.run(cmd, capture_output=True, timeout=45)
        if not pdf_path.exists() or pdf_path.stat().st_size < 100:
            err = (proc.stderr or b"").decode("utf-8", errors="replace")[:300]
            raise RuntimeError(f"PDF 轉換失敗：{err}")
        return pdf_path.read_bytes()


def _esc(s: str) -> str:
    return html.escape(str(s or "")).replace("\n", "<br>")


def _render_inline_diff_html(old_segs: List[Dict], new_segs: List[Dict]) -> str:
    """將同條文之增刪片段融合為單一「紅字刪除線＋藍字底色新增」修訂追蹤段落。"""
    # 若單純整段相同，直接回傳原文
    if not any(s.get("type") != "eq" for s in (old_segs or [])) and not any(s.get("type") != "eq" for s in (new_segs or [])):
        return _esc("".join(s.get("text", "") for s in (new_segs or old_segs or [])))

    # 依序交錯合併 eq / del / add 片段
    out: List[str] = []
    oi, ni = 0, 0
    o_list = old_segs or []
    n_list = new_segs or []
    while oi < len(o_list) or ni < len(n_list):
        if oi < len(o_list) and o_list[oi].get("type") == "del":
            out.append(f'<span class="mk-del">{_esc(o_list[oi].get("text", ""))}</span>')
            oi += 1
        elif ni < len(n_list) and n_list[ni].get("type") == "add":
            out.append(f'<span class="mk-add">{_esc(n_list[ni].get("text", ""))}</span>')
            ni += 1
        elif oi < len(o_list) and ni < len(n_list):
            out.append(_esc(n_list[ni].get("text", "")))
            oi += 1
            ni += 1
        elif oi < len(o_list):
            t = o_list[oi].get("type")
            txt = _esc(o_list[oi].get("text", ""))
            out.append(f'<span class="mk-del">{txt}</span>' if t == "del" else txt)
            oi += 1
        else:
            t = n_list[ni].get("type")
            txt = _esc(n_list[ni].get("text", ""))
            out.append(f'<span class="mk-add">{txt}</span>' if t == "add" else txt)
            ni += 1
    return "".join(out)


def _render_side_segs(segs: List[Dict]) -> str:
    parts = []
    for seg in segs or []:
        txt = _esc(seg.get("text", ""))
        t = seg.get("type")
        if t == "del":
            parts.append(f'<span class="mk-del">{txt}</span>')
        elif t == "add":
            parts.append(f'<span class="mk-add">{txt}</span>')
        else:
            parts.append(txt)
    return "".join(parts)


BASE_CSS_PORTRAIT = """
@page { size: A4 portrait; margin: 20mm 18mm; }
body {
    font-family: "DFKai-SB", "標楷體", "BiauKai", "Noto Serif TC", serif;
    color: #000000;
    font-size: 12pt;
    line-height: 1.65;
    margin: 0;
}
h1 {
    text-align: center;
    font-size: 16pt;
    margin: 0 0 8pt 0;
    color: #000000;
}
.meta-bar {
    text-align: right;
    font-size: 9.5pt;
    color: #475569;
    margin-bottom: 12pt;
    border-bottom: 1px solid #cbd5e1;
    padding-bottom: 6pt;
}
.legend-box {
    background: #f8fafc;
    border: 1px solid #94a3b8;
    border-radius: 4px;
    padding: 8pt 10pt;
    margin-bottom: 14pt;
    font-size: 10pt;
    line-height: 1.5;
}
.mk-del {
    color: #dc2626;
    text-decoration: line-through;
    background-color: #fee2e2;
    padding: 0 2px;
}
.mk-add {
    color: #0369a1;
    font-weight: bold;
    background-color: #e0f2fe;
    border-bottom: 1.5px solid #0284c7;
    padding: 0 2px;
}
.art-block {
    margin-bottom: 9pt;
    page-break-inside: avoid;
}
.art-note {
    margin-top: 3pt;
    margin-left: 16pt;
    padding: 4pt 8pt;
    font-size: 9.5pt;
    color: #334155;
    background: #f1f5f9;
    border-left: 3px solid #0284c7;
}
.issue-summary {
    margin-top: 16pt;
    padding: 10pt 12pt;
    border: 1px solid #cbd5e1;
    background: #fffbeb;
    font-size: 10pt;
    page-break-inside: avoid;
}
.issue-summary h3 {
    margin: 0 0 6pt 0;
    font-size: 11.5pt;
    color: #92400e;
}
p.clean-para {
    margin: 0 0 6pt 0;
    color: #000000;
}
"""


def build_original_pdf_bytes(doc_title: str, original_text: str, source_filename: str = "") -> bytes:
    """① 匯入之 Word 轉換為原法律 PDF。"""
    lines = [ln.strip() for ln in (original_text or "").splitlines() if ln.strip()]
    body_lines = lines[1:] if (lines and doc_title and doc_title in lines[0]) else lines
    paras = "\n".join(f'<p class="clean-para">{_esc(ln)}</p>' for ln in body_lines)
    subtitle = f"原始檔案：{source_filename}（Word 轉 PDF 原法律基準版）" if source_filename else "輔英科技大學法規檢核系統 — 原法律 PDF 版"
    doc_html = f"""<!DOCTYPE html><html lang="zh-TW"><head><meta charset="utf-8"><style>{BASE_CSS_PORTRAIT}</style></head>
<body>
<h1>{_esc(doc_title)}</h1>
<div class="meta-bar">{_esc(subtitle)}</div>
{paras}
</body></html>"""
    return html_to_pdf_bytes(doc_html)


def build_marked_revision_pdf_bytes(doc_title: str, rows: List[Dict], issues: Optional[List[Dict]] = None) -> bytes:
    """② 依規則修正標記版 PDF（以紅字刪除線＋藍字底色標示所有修正處）。"""
    blocks = []
    for r in rows:
        status = r.get("status", "unchanged")
        if status == "unchanged":
            blocks.append(f'<div class="art-block">{_esc(r.get("new_text") or r.get("old_text") or "")}</div>')
        elif status == "deleted":
            blocks.append(
                f'<div class="art-block"><span class="mk-del">{_esc(r.get("old_text", ""))}</span>'
                f'<div class="art-note">【刪除說明】{_esc(r.get("explanation", ""))}</div></div>'
            )
        elif status == "added":
            blocks.append(
                f'<div class="art-block"><span class="mk-add">{_esc(r.get("new_text", ""))}</span>'
                f'<div class="art-note">【新增說明】{_esc(r.get("explanation", ""))}</div></div>'
            )
        else:
            merged = _render_inline_diff_html(r.get("old_segs", []), r.get("new_segs", []))
            blocks.append(
                f'<div class="art-block">{merged}'
                f'<div class="art-note">【修正說明】{_esc(r.get("explanation", ""))}</div></div>'
            )

    issue_html = ""
    if issues:
        items_li = "".join(
            f'<li><b>{_esc(i.get("badge", ""))}</b>（{_esc(i.get("article_label", ""))}）：{_esc(i.get("summary", ""))} → {_esc(i.get("suggestion", ""))}</li>'
            for i in issues
        )
        issue_html = f'<div class="issue-summary"><h3>規則檢核與提案前置摘要（原規 C1～C6 ＋ 法制作業新規 R1～R4）</h3><ol style="margin:0;padding-left:18pt;">{items_li}</ol></div>'

    doc_html = f"""<!DOCTYPE html><html lang="zh-TW"><head><meta charset="utf-8"><style>{BASE_CSS_PORTRAIT}</style></head>
<body>
<h1>{_esc(doc_title)}（依規則修正標記版）</h1>
<div class="meta-bar">輔英科技大學法規檢核系統自動產出 — 修正處以顏色及刪除線標示</div>
<div class="legend-box">
  <b>標示圖例：</b>
  <span class="mk-del">紅字刪除線</span> 代表刪除之原法律文字 ／
  <span class="mk-add">藍字粗體底線</span> 代表依原規（C1～C6）及新增法制作業新規（R1～R4）修正或新增之文字。
</div>
{''.join(blocks)}
{issue_html}
</body></html>"""
    return html_to_pdf_bytes(doc_html)


def build_comparison_pdf_bytes(
    doc_title: str,
    rows: List[Dict],
    only_changed: bool = True,
    show_diff_colors: bool = True,
) -> bytes:
    """③ 修正前後對照表 PDF（A4 橫式四欄，支援顏色與刪除線差異標示）。"""
    target_rows = [r for r in rows if (not only_changed or r.get("status") != "unchanged")]
    if not target_rows:
        target_rows = rows

    tr_html = []
    for r in target_rows:
        if show_diff_colors:
            new_cell = _render_side_segs(r.get("new_segs", [])) if r.get("new_text") else "（本條刪除）"
            old_cell = _render_side_segs(r.get("old_segs", [])) if r.get("old_text") else "（本條新增）"
        else:
            new_cell = _esc(r.get("new_text") or "（本條刪除）")
            old_cell = _esc(r.get("old_text") or "（本條新增）")
        tr_html.append(f"""<tr>
            <td class="col-lbl">{_esc(r.get("label", ""))}</td>
            <td class="col-txt">{new_cell}</td>
            <td class="col-txt">{old_cell}</td>
            <td class="col-exp">{_esc(r.get("explanation", ""))}</td>
        </tr>""")

    legend = (
        '<div class="legend-inline">標示說明：<span class="mk-add">藍字粗體底線</span> 為修正／新增處；<span class="mk-del">紅字刪除線</span> 為刪除處。</div>'
        if show_diff_colors
        else '<div class="legend-inline">格式說明：純黑標楷體行政會議定稿對照表格式（C3 潔淨模式）。</div>'
    )

    doc_html = f"""<!DOCTYPE html><html lang="zh-TW"><head><meta charset="utf-8"><style>
@page {{ size: A4 landscape; margin: 15mm 14mm; }}
body {{ font-family: "DFKai-SB", "標楷體", "BiauKai", "Noto Serif TC", serif; color: #000; font-size: 11.5pt; line-height: 1.5; margin: 0; }}
h1 {{ text-align: center; font-size: 16pt; margin: 0 0 6pt 0; color: #002060; }}
.legend-inline {{ text-align: right; font-size: 9.5pt; color: #334155; margin-bottom: 8pt; }}
table {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
thead {{ display: table-header-group; }}
tr {{ page-break-inside: avoid; }}
th, td {{ border: 1px solid #334155; padding: 6pt 8pt; vertical-align: top; word-wrap: break-word; }}
th {{ background: #002060; color: #ffffff; text-align: center; font-size: 11.5pt; }}
.col-lbl {{ width: 10%; text-align: center; font-weight: bold; background: #f8fafc; }}
.col-txt {{ width: 34%; }}
.col-exp {{ width: 22%; }}
.mk-del {{ color: #dc2626; text-decoration: line-through; background: #fee2e2; padding: 0 1px; }}
.mk-add {{ color: #0369a1; font-weight: bold; background: #e0f2fe; border-bottom: 1px solid #0284c7; padding: 0 1px; }}
</style></head><body>
<h1>「{_esc(doc_title)}」修正條文對照表</h1>
{legend}
<table>
  <thead><tr><th style="width:10%;">條次</th><th style="width:34%;">修正條文</th><th style="width:34%;">現行條文</th><th style="width:22%;">說明</th></tr></thead>
  <tbody>{''.join(tr_html)}</tbody>
</table>
</body></html>"""
    return html_to_pdf_bytes(doc_html)


def build_final_confirmed_pdf_bytes(doc_title: str, final_text: str) -> bytes:
    """④ 最後法律確認版 PDF（純黑標楷體、無顏色、無刪除線、無底線，100% 符合 C3 定稿規範）。"""
    lines = [ln.strip() for ln in (final_text or "").splitlines() if ln.strip()]
    body_lines = lines[1:] if (lines and doc_title and doc_title in lines[0]) else lines
    paras = "\n".join(f'<p class="clean-para">{_esc(ln)}</p>' for ln in body_lines)
    doc_html = f"""<!DOCTYPE html><html lang="zh-TW"><head><meta charset="utf-8"><style>{BASE_CSS_PORTRAIT}</style></head>
<body>
<h1>{_esc(doc_title)}</h1>
<div class="meta-bar">最後法律確認版（純黑標楷體定稿・符合 C3 潔淨規範）</div>
{paras}
</body></html>"""
    return html_to_pdf_bytes(doc_html)
