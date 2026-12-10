# -*- coding: utf-8 -*-
"""
crawl_all_unit_regulations.py
針對輔英科技大學各學院、學系、獨立中心（含高齡全程照顧人才培育中心）及行政單位官網，
透過多種途徑（各單位網站選單巡檢、次頁法規專區追蹤、PDF/DOCX/DOC 檔案偵測與 curl 下載），
自動補足下載現行規章、辦法、要點、準則、細則、須知、注意事項、計畫與方案至
「輔英科大各單位法規彙整/」內定資料夾。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
import urllib.parse
from html import unescape
from pathlib import Path
from typing import Dict, List, Set, Tuple

ROOT = Path(__file__).resolve().parent
ARCHIVE = ROOT / "輔英科大各單位法規彙整"

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36"
)

# 目標網站清單：(單位名稱, 官網網址, 歸檔相對路徑)
TARGET_SITES: List[Tuple[str, str, str]] = [
    # 獨立單位
    ("高齡全程照顧人才培育中心", "https://pec.fy.edu.tw/?Lang=zh-tw", "03_研究與中心機構/05_高齡全程照顧人才培育中心"),
    # 醫學與健康學院（補齊 0 案系所與院級）
    ("醫學與健康學院", "https://emed-health.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/02_醫學與健康學院"),
    ("醫學檢驗生物技術系暨碩士班", "https://emlsb.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/02_醫學與健康學院/醫學檢驗生物技術系(科)"),
    ("物理治療系", "https://edpt.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/02_醫學與健康學院/物理治療系"),
    # 環境與生命學院（補齊 0 案系所與院級）
    ("環境與生命學院", "https://eenvi-life.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/03_環境與生命學院"),
    ("職業安全衛生系", "https://eosh.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/03_環境與生命學院/職業安全衛生系"),
    ("應用化學及材料科學系", "https://ecm.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/03_環境與生命學院/應用化學及材料科學系"),
    ("生物科技與綠色產業系暨碩士班", "https://edbt.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/03_環境與生命學院/生物科技系"),
    ("化學工程與生物科技系", "https://ceb.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/03_環境與生命學院/化學工程與生物科技系"),
    # 人文與管理學院（補齊件數較少系所）
    ("休閒與遊憩事業管理系", "https://elr.fy.edu.tw/?Lang=zh-tw", "02_教學學術單位/04_人文與管理學院/休閒與遊憩事業管理系"),
    # 行政與研究單位（檢視有無新增公開內規）
    ("老化及疾病預防研究中心", "https://adprc.fy.edu.tw/?Lang=zh-tw", "03_研究與中心機構/01_老化及疾病預防研究中心"),
    ("推廣教育中心", "https://education.fy.edu.tw/?Lang=zh-tw", "01_行政單位/14_推廣教育中心"),
    ("健康與體育發展處", "https://efi.fy.edu.tw/?Lang=zh-tw", "01_行政單位/13_健康與體育發展處"),
]

# 導覽頁關鍵字（判定是否進入該次頁尋找法規）
NAV_KEYWORDS = re.compile(
    r"(法規|規章|辦法|要點|準則|細則|規定|規則|須知|章程|注意事項|計畫|方案|規範|下載|表單|委員會|評鑑|修業|實習|獎學金|獎助|安全|管理)"
)

# 檔案判定關鍵字（判定 PDF/DOCX/DOC 確實屬於法規／規定／準則／要點／須知／注意事項／計畫／方案）
REG_FILE_KEYWORDS = re.compile(
    r"(法規|規章|辦法|要點|準則|細則|規定|規則|須知|章程|注意事項|計畫|方案|規範|條例|通則|規約|原則|標準|作業程序|管理)"
)

# 排除非規章類檔案（如海報、課表、招生簡章、講義、申請表單空白檔等）
EXCLUDE_KEYWORDS = re.compile(
    r"(海報|DM|課表|行事曆|簡章|招生|講義|簡報|名單|榜單|錄取|報名表|申請書|申請表|切結書|同意書|簽到|會議紀錄|成果報告|課程地圖|科目表|課綱)"
)

ILLEGAL_FS = re.compile(r'[\\/:*?"<>|\r\n\t]+')


def curl_bin() -> str:
    for name in ("curl.exe", "curl"):
        p = shutil.which(name)
        if p:
            return p
    raise RuntimeError("找不到 curl 執行檔")


def fetch_bytes(url: str, referer: str = "", timeout: int = 25) -> Tuple[int, bytes]:
    fd, tmp_name = tempfile.mkstemp(suffix=".tmp")
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        cmd = [
            curl_bin(), "-sS", "-L", "-k", "--max-time", str(timeout),
            "-A", UA,
            "-H", "Accept: text/html,application/xhtml+xml,application/pdf,*/*;q=0.8",
        ]
        if referer:
            cmd.extend(["-H", f"Referer: {referer}"])
        cmd.extend(["-o", str(tmp), "-w", "%{http_code}", url])
        proc = subprocess.run(cmd, capture_output=True)
        out_str = (proc.stdout or b"").decode("ascii", errors="ignore").strip()
        code = int(out_str) if out_str.isdigit() else 0
        data = tmp.read_bytes() if tmp.exists() else b""
        return code, data
    except Exception:
        return 0, b""
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass


def decode_html(raw: bytes) -> str:
    for enc in ("utf-8", "cp950", "big5"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def strip_html(s: str) -> str:
    s = re.sub(r"<[^>]+>", " ", s)
    s = unescape(s)
    return re.sub(r"\s+", " ", s).strip()


def extract_links(html: str, base_url: str) -> List[Tuple[str, str]]:
    """回傳 [(absolute_url, label_text)]"""
    results: List[Tuple[str, str]] = []
    seen: Set[str] = set()
    for m in re.finditer(r'<a\b([^>]*)>([\s\S]*?)</a>', html, re.I):
        attrs, inner = m.group(1), m.group(2)
        href_m = re.search(r'href=["\']([^"\']+)["\']', attrs, re.I)
        if not href_m:
            continue
        href = unescape(href_m.group(1)).strip()
        if not href or href.startswith(("javascript:", "mailto:", "tel:", "#")):
            continue
        abs_url = urllib.parse.urljoin(base_url, href)
        if abs_url in seen:
            continue
        seen.add(abs_url)

        title_m = re.search(r'title=["\']([^"\']+)["\']', attrs, re.I)
        label = strip_html(inner)
        if not label and title_m:
            label = unescape(title_m.group(1)).strip()
        elif title_m and len(unescape(title_m.group(1)).strip()) > len(label):
            t_clean = re.sub(r"\(另開新視窗\)|\(另開視窗\)|Click to go\s*", "", unescape(title_m.group(1))).strip()
            if len(t_clean) > len(label):
                label = t_clean
        results.append((abs_url, label))
    return results


def is_doc_url(url: str) -> bool:
    path = urllib.parse.urlparse(url).path.lower()
    if any(path.endswith(ext) for ext in (".pdf", ".docx", ".doc")):
        return True
    # RPage download endpoints e.g. /app/index.php?Action=downloadfile...
    if "downloadfile" in url.lower():
        return True
    return False


def safe_filename(name: str, ext: str) -> str:
    name = ILLEGAL_FS.sub("_", name).strip(" ._")
    name = re.sub(r"_+", "_", name)
    if len(name) > 90:
        name = name[:90].rstrip(" ._")
    if not name:
        name = "未命名法規"
    if not name.lower().endswith(ext.lower()):
        name += ext
    return name


def infer_ext(url: str, data: bytes) -> str:
    path = urllib.parse.urlparse(url).path.lower()
    for ext in (".pdf", ".docx", ".doc"):
        if path.endswith(ext):
            return ext
    if data.startswith(b"%PDF"):
        return ".pdf"
    if data.startswith(b"PK\x03\x04"):
        return ".docx"
    if data.startswith(b"\xd0\xcf\x11\xe0"):
        return ".doc"
    return ""


def crawl_unit(unit_name: str, start_url: str, rel_dir: str, max_pages: int = 18, max_files: int = 40, dry_run: bool = False) -> Dict:
    host = urllib.parse.urlparse(start_url).netloc
    dest_dir = ARCHIVE / rel_dir
    dest_dir.mkdir(parents=True, exist_ok=True)

    existing_names = {p.name.lower() for p in dest_dir.glob("*") if p.is_file()}
    existing_norm = {re.sub(r"[\W_]+", "", p.stem) for p in dest_dir.glob("*") if p.is_file()}

    visited_pages: Set[str] = set()
    queue: List[Tuple[str, int]] = [(start_url, 0)]
    found_docs: Dict[str, str] = {}  # url -> label

    while queue and len(visited_pages) < max_pages:
        url, depth = queue.pop(0)
        if url in visited_pages:
            continue
        visited_pages.add(url)

        code, raw = fetch_bytes(url, referer=start_url, timeout=18)
        if code != 200 or not raw or b"Request Rejected" in raw[:400]:
            continue
        html = decode_html(raw)
        links = extract_links(html, url)

        for link_url, label in links:
            parsed = urllib.parse.urlparse(link_url)
            if not parsed.netloc.endswith("fy.edu.tw"):
                continue

            if is_doc_url(link_url):
                url_name = urllib.parse.unquote(os.path.basename(parsed.path))
                check_text = f"{label} {url_name}"
                if REG_FILE_KEYWORDS.search(check_text) and not EXCLUDE_KEYWORDS.search(label):
                    if link_url not in found_docs:
                        found_docs[link_url] = label or os.path.splitext(url_name)[0]
                continue

            # 同站次頁才納入探索
            if depth < 2 and parsed.netloc == host:
                if "/p/" in parsed.path or "/app/" in parsed.path:
                    if NAV_KEYWORDS.search(label) and link_url not in visited_pages:
                        # 優先探索明確含「法規/規章/辦法/要點」的頁面
                        if re.search(r"(法規|規章|辦法|要點|規定|準則)", label):
                            queue.insert(0, (link_url, depth + 1))
                        else:
                            queue.append((link_url, depth + 1))
        time.sleep(0.25)

    downloaded: List[Dict] = []
    skipped = 0

    for doc_url, label in list(found_docs.items())[:max_files]:
        norm_lbl = re.sub(r"[\W_]+", "", label)
        if norm_lbl and any(norm_lbl in en or en in norm_lbl for en in existing_norm if len(en) >= 5):
            skipped += 1
            continue

        if dry_run:
            downloaded.append({"title": label, "url": doc_url, "saved": "(dry-run)"})
            continue

        code, data = fetch_bytes(doc_url, referer=start_url, timeout=25)
        if code != 200 or len(data) < 1024 or b"Request Rejected" in data[:400]:
            continue
        ext = infer_ext(doc_url, data)
        if ext not in (".pdf", ".docx", ".doc"):
            continue

        # 過濾掉假 PDF / HTML 錯誤頁
        if ext == ".pdf" and not data.lstrip().startswith(b"%PDF"):
            continue

        fname = safe_filename(label, ext)
        if fname.lower() in existing_names:
            skipped += 1
            continue

        out_path = dest_dir / fname
        out_path.write_bytes(data)
        existing_names.add(fname.lower())
        if norm_lbl:
            existing_norm.add(norm_lbl)
        downloaded.append({
            "unit": unit_name,
            "title": label,
            "url": doc_url,
            "saved": str(out_path.relative_to(ROOT)).replace("\\", "/"),
            "size": len(data),
        })
        time.sleep(0.3)

    return {
        "unit": unit_name,
        "site": start_url,
        "pages_scanned": len(visited_pages),
        "candidates_found": len(found_docs),
        "downloaded": len(downloaded),
        "skipped_existing": skipped,
        "files": downloaded,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--max-pages", type=int, default=18)
    args = ap.parse_args()

    print("=== 輔英科技大學各院系所與中心官網法規補抓作業啟動 ===")
    summary = []
    total_dl = 0
    for unit_name, url, rel_dir in TARGET_SITES:
        print(f"[巡檢] {unit_name} ({url}) ...", flush=True)
        res = crawl_unit(unit_name, url, rel_dir, max_pages=args.max_pages, dry_run=args.dry_run)
        summary.append(res)
        total_dl += res["downloaded"]
        print(
            f"  -> 掃描 {res['pages_scanned']} 頁 | 發現法規連結 {res['candidates_found']} 件 | "
            f"新下載 {res['downloaded']} 件 | 略過重複 {res['skipped_existing']} 件",
            flush=True,
        )

    log_path = ARCHIVE / "官網補抓下載紀錄.json"
    log_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"=== 補抓完成！總計新下載 {total_dl} 份法規文件，紀錄已寫入 {log_path} ===")


if __name__ == "__main__":
    main()
