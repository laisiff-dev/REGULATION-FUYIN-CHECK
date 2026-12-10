import io
import os
import json
import secrets
from functools import wraps
import openpyxl
from flask import Flask, render_template, jsonify, request, send_file, session
from audit_engine import run_compliance_audit, parse_docx
from auth_accounts import (
    authenticate,
    can_access_sheet,
    hash_password,
    load_accounts,
    sanitize_account,
    save_accounts,
    verify_password,
)
from revision_engine import (
    parse_uploaded_bytes,
    compare_regulations,
    export_revision_docx_bytes,
)
from pdf_export import (
    build_original_pdf_bytes,
    build_marked_revision_pdf_bytes,
    build_comparison_pdf_bytes,
    build_final_confirmed_pdf_bytes,
)

app = Flask(__name__)
app.secret_key = os.environ.get('FY_SECRET_KEY', 'fyu-regulation-check-115-secret-key')

DB_FILE = 'audit_results.json'
EXCEL_FILE = '115年法規清單檢核表_已完成檢核.xlsx'
DEMO_VIDEO_FILE = 'Demo1_法規檢核操作說明短片.mp4'


def load_db():
    if not os.path.exists(DB_FILE):
        run_compliance_audit()
    with open(DB_FILE, 'r', encoding='utf-8') as f:
        return json.load(f)


def save_db(data):
    payload = json.dumps(data, ensure_ascii=False, indent=2)
    for fname in (DB_FILE, 'full_audit_data.json', 'deep_analysis.json'):
        if fname == DB_FILE or os.path.exists(fname):
            with open(fname, 'w', encoding='utf-8') as f:
                f.write(payload)


def current_user():
    return session.get('user')


def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not current_user():
            return jsonify({'status': 'error', 'message': '請先以單位職編帳號登入系統'}), 401
        return fn(*args, **kwargs)
    return wrapper


def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        u = current_user()
        if not u:
            return jsonify({'status': 'error', 'message': '請先登入系統'}), 401
        if u.get('role') != 'admin':
            return jsonify({'status': 'error', 'message': '此功能僅限系統管理者（研發長、主任秘書）操作'}), 403
        return fn(*args, **kwargs)
    return wrapper


@app.route('/')
def index():
    return render_template('index.html')


# ==================== 職編帳號登入與權限管理 API ====================

@app.route('/api/auth/login', methods=['POST'])
def api_login():
    payload = request.get_json(silent=True) or {}
    staff_id = (payload.get('staff_id') or '').strip()
    password = payload.get('password') or ''
    user = authenticate(staff_id, password)
    if not user:
        return jsonify({'status': 'error', 'message': '職編帳號或密碼錯誤，或帳號已停用'}), 401
    session['user'] = user
    return jsonify({'status': 'success', 'user': user})


@app.route('/api/auth/logout', methods=['POST'])
def api_logout():
    session.pop('user', None)
    return jsonify({'status': 'success'})


@app.route('/api/auth/me', methods=['GET'])
def api_me():
    u = current_user()
    if not u:
        return jsonify({'logged_in': False, 'user': None})
    return jsonify({'logged_in': True, 'user': u})


@app.route('/api/auth/change-password', methods=['POST'])
@login_required
def api_change_password():
    u = current_user()
    payload = request.get_json(silent=True) or {}
    old_pw = payload.get('old_password') or ''
    new_pw = payload.get('new_password') or ''
    if len(new_pw) < 6:
        return jsonify({'status': 'error', 'message': '新密碼長度至少需 6 個字元'}), 400

    accounts = load_accounts()
    for acc in accounts:
        if acc['staff_id'].upper() == u['staff_id'].upper():
            if not verify_password(old_pw, acc['password_hash']):
                return jsonify({'status': 'error', 'message': '原密碼驗證失敗'}), 400
            acc['password_hash'] = hash_password(new_pw)
            save_accounts(accounts)
            return jsonify({'status': 'success', 'message': '密碼變更成功'})
    return jsonify({'status': 'error', 'message': '找不到對應帳號'}), 404


@app.route('/api/admin/accounts', methods=['GET'])
@admin_required
def api_admin_list_accounts():
    accounts = [sanitize_account(a) for a in load_accounts()]
    return jsonify({'status': 'success', 'accounts': accounts})


@app.route('/api/admin/accounts', methods=['POST'])
@admin_required
def api_admin_manage_accounts():
    payload = request.get_json(silent=True) or {}
    action = payload.get('action', 'create')
    accounts = load_accounts()

    if action == 'create':
        sid = (payload.get('staff_id') or '').strip().upper()
        name = (payload.get('name') or '').strip()
        category = (payload.get('category') or '行政單位').strip()
        role = payload.get('role', 'unit')
        allowed_sheets = payload.get('allowed_sheets') or []
        password = payload.get('password') or ''
        if not sid or not name or len(password) < 6:
            return jsonify({'status': 'error', 'message': '請完整填寫職編、單位名稱，且密碼至少 6 碼'}), 400
        if any(a['staff_id'].upper() == sid for a in accounts):
            return jsonify({'status': 'error', 'message': f'職編帳號 {sid} 已存在'}), 409
        if role == 'admin':
            allowed_sheets = ['*']
        new_acc = {
            'staff_id': sid,
            'name': name,
            'category': category,
            'role': role,
            'allowed_sheets': allowed_sheets,
            'password_hash': hash_password(password),
            'active': True,
            'protected': role == 'admin',
        }
        accounts.append(new_acc)
        save_accounts(accounts)
        return jsonify({'status': 'success', 'account': sanitize_account(new_acc)})

    sid = (payload.get('staff_id') or '').strip().upper()
    target = next((a for a in accounts if a['staff_id'].upper() == sid), None)
    if not target:
        return jsonify({'status': 'error', 'message': f'找不到職編帳號 {sid}'}), 404

    if action == 'reset_password':
        new_pw = payload.get('new_password') or ''
        if len(new_pw) < 6:
            return jsonify({'status': 'error', 'message': '重設密碼長度至少需 6 個字元'}), 400
        target['password_hash'] = hash_password(new_pw)
        save_accounts(accounts)
        return jsonify({'status': 'success', 'message': f'已重設 {sid} 之密碼'})

    if action == 'toggle_active':
        if target.get('protected'):
            return jsonify({'status': 'error', 'message': '系統管理者帳號（研發長、主任秘書）受保護不可停用'}), 403
        target['active'] = not target.get('active', True)
        save_accounts(accounts)
        return jsonify({'status': 'success', 'account': sanitize_account(target)})

    if action == 'delete':
        if target.get('protected'):
            return jsonify({'status': 'error', 'message': '系統管理者帳號（研發長、主任秘書）受保護不可刪除'}), 403
        accounts = [a for a in accounts if a['staff_id'].upper() != sid]
        save_accounts(accounts)
        return jsonify({'status': 'success', 'message': f'已刪除帳號 {sid}'})

    return jsonify({'status': 'error', 'message': '不支援的操作類型'}), 400


# ==================== 單位權限控管之法規 CRUD API ====================

@app.route('/api/audit-results', methods=['GET'])
@login_required
def get_audit_results():
    u = current_user()
    all_data = load_db()
    data = [d for d in all_data if can_access_sheet(u, d.get('sheet', ''))]
    sheets = list(set(d['sheet'] for d in data))

    total = len(data)
    c3_pass = sum(1 for d in data if d.get('c3') == 'V')
    c3_fail = sum(1 for d in data if d.get('c3') == 'X')
    c4_proposals = sum(1 for d in data if d.get('c4') == 'V')
    c5_proposals = sum(1 for d in data if d.get('c5') == 'V')

    stats = {
        'total': total,
        'c3_pass': c3_pass,
        'c3_fail': c3_fail,
        'c3_pass_rate': round((c3_pass / total * 100), 1) if total else 0,
        'c4_proposals': c4_proposals,
        'c5_proposals': c5_proposals,
    }

    return jsonify({
        'user': u,
        'stats': stats,
        'sheets': sheets,
        'data': data,
    })


@app.route('/api/update-item', methods=['POST'])
@login_required
def update_item():
    u = current_user()
    req = request.get_json(silent=True) or {}
    sheet_name = req.get('sheet', '')
    seq = req.get('seq')

    if not can_access_sheet(u, sheet_name):
        return jsonify({'status': 'error', 'message': f'權限不足：您無權編修「{sheet_name}」之資料'}), 403

    db = load_db()
    updated_item = None
    for item in db:
        if item.get('sheet') == sheet_name and str(item.get('seq')) == str(seq):
            item['c1'] = req.get('c1', item.get('c1'))
            item['c2'] = req.get('c2', item.get('c2'))
            item['c3'] = req.get('c3', item.get('c3'))
            item['c4'] = req.get('c4', item.get('c4'))
            item['c5'] = req.get('c5', item.get('c5'))
            item['c6'] = req.get('c6', item.get('c6', 'V'))
            item['unit'] = req.get('unit', item.get('unit'))
            item['last_date'] = req.get('last_date', item.get('last_date'))
            item['notes'] = req.get('notes', item.get('notes'))
            if req.get('reg_name'):
                item['reg_name'] = req['reg_name']
            updated_item = item
            break

    if not updated_item:
        # 若為前端剛新增項目，自動寫入資料庫
        updated_item = dict(req)
        db.insert(0, updated_item)

    save_db(db)

    if os.path.exists(EXCEL_FILE):
        try:
            wb = openpyxl.load_workbook(EXCEL_FILE)
            if sheet_name in wb.sheetnames:
                sheet = wb[sheet_name]
                for r in range(4, sheet.max_row + 1):
                    if str(sheet.cell(r, 1).value) == str(seq):
                        sheet.cell(r, 4, updated_item.get('c1'))
                        sheet.cell(r, 5, updated_item.get('c2'))
                        sheet.cell(r, 6, updated_item.get('c3'))
                        sheet.cell(r, 7, updated_item.get('c4'))
                        sheet.cell(r, 8, updated_item.get('c5'))
                        sheet.cell(r, 9, updated_item.get('unit'))
                        sheet.cell(r, 10, updated_item.get('last_date'))
                        sheet.cell(r, 11, updated_item.get('notes'))
                        break
                wb.save(EXCEL_FILE)
                wb.save('115年法規清單檢核表.xlsx')
        except Exception:
            pass

    return jsonify({'status': 'success', 'item': updated_item})


@app.route('/api/add-item', methods=['POST'])
@login_required
def add_item():
    u = current_user()
    req = request.get_json(silent=True) or {}
    sheet_name = req.get('sheet', '')
    if not sheet_name or not can_access_sheet(u, sheet_name):
        return jsonify({'status': 'error', 'message': f'權限不足：您無權於「{sheet_name}」新增資料'}), 403

    db = load_db()
    db.insert(0, req)
    save_db(db)
    return jsonify({'status': 'success', 'item': req})


@app.route('/api/delete-item', methods=['POST'])
@login_required
def delete_item():
    u = current_user()
    req = request.get_json(silent=True) or {}
    sheet_name = req.get('sheet', '')
    seq = req.get('seq')

    if not can_access_sheet(u, sheet_name):
        return jsonify({'status': 'error', 'message': f'權限不足：您無權刪除「{sheet_name}」之資料'}), 403

    db = load_db()
    before = len(db)
    db = [d for d in db if not (d.get('sheet') == sheet_name and str(d.get('seq')) == str(seq))]
    if len(db) == before:
        return jsonify({'status': 'error', 'message': '找不到欲刪除之法規項目'}), 404

    save_db(db)
    return jsonify({'status': 'success', 'message': f'已刪除 {sheet_name} 序號 {seq}'})


@app.route('/api/re-audit', methods=['POST'])
@admin_required
def re_audit():
    run_compliance_audit()
    return jsonify({'status': 'success', 'message': '重新檢核完成！'})


@app.route('/api/doc-detail', methods=['GET'])
@login_required
def get_doc_detail():
    file_name = request.args.get('filename')
    if not file_name:
        return jsonify({'status': 'error', 'message': '未提供檔名'}), 400

    if not os.path.exists(file_name):
        if os.path.exists(file_name + 'x'):
            file_name = file_name + 'x'
        else:
            return jsonify({'status': 'error', 'message': f'找不到文件 {file_name}'}), 404

    try:
        doc_info = parse_docx(file_name)
        return jsonify({'status': 'success', 'filename': file_name, 'info': doc_info})
    except Exception as e:
        return jsonify({'status': 'error', 'message': str(e)}), 500


@app.route('/api/download-excel', methods=['GET'])
@login_required
def download_excel():
    u = current_user()
    if u.get('role') == 'admin' and os.path.exists(EXCEL_FILE):
        return send_file(
            EXCEL_FILE,
            as_attachment=True,
            download_name='115年法規清單檢核表_已完成檢核.xlsx',
        )

    # 非系統管理者僅匯出所屬單位資料
    data = [d for d in load_db() if can_access_sheet(u, d.get('sheet', ''))]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '所屬單位法規檢核清冊'
    ws.append(['序號', '單位', '類別', '法規名稱', 'C1最新', 'C2名稱', 'C3格式', 'C4逾期', 'C5組織', 'C6位階', '業管單位', '最後修訂時間', '檢核備註'])
    for d in data:
        ws.append([
            d.get('seq'), d.get('sheet'), d.get('category'), d.get('reg_name'),
            d.get('c1'), d.get('c2'), d.get('c3'), d.get('c4'), d.get('c5'), d.get('c6'),
            d.get('unit'), d.get('last_date'), d.get('notes'),
        ])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f"{u['staff_id']}_所屬單位法規檢核清冊.xlsx",
    )


@app.route('/api/compare-regulations', methods=['POST'])
@login_required
def api_compare_regulations():
    """Demo 1 核心 API：上傳新舊條文檔案或文字，30 秒內產出修正對照表並檢核格式與用語。"""
    try:
        old_format_bugs = []
        new_format_bugs = []

        if request.content_type and 'multipart/form-data' in request.content_type:
            old_file = request.files.get('old_file')
            new_file = request.files.get('new_file')
            old_text = request.form.get('old_text', '')
            new_text = request.form.get('new_text', '')
            old_filename = request.form.get('old_filename', '現行條文')
            new_filename = request.form.get('new_filename', '修正草案')

            if old_file and old_file.filename:
                parsed_old = parse_uploaded_bytes(old_file.filename, old_file.read())
                old_text = parsed_old['text']
                old_filename = parsed_old['filename']
                old_format_bugs = parsed_old['format_bugs']

            if new_file and new_file.filename:
                parsed_new = parse_uploaded_bytes(new_file.filename, new_file.read())
                new_text = parsed_new['text']
                new_filename = parsed_new['filename']
                new_format_bugs = parsed_new['format_bugs']
        else:
            payload = request.get_json(silent=True) or {}
            old_text = payload.get('old_text', '')
            new_text = payload.get('new_text', '')
            old_filename = payload.get('old_filename', '現行條文')
            new_filename = payload.get('new_filename', '修正草案')
            old_format_bugs = payload.get('old_format_bugs', [])
            new_format_bugs = payload.get('new_format_bugs', [])

        if not old_text.strip() or not new_text.strip():
            return jsonify({'status': 'error', 'message': '請同時提供「現行條文」與「修正草案」內容'}), 400

        result = compare_regulations(
            old_text=old_text,
            new_text=new_text,
            old_filename=old_filename,
            new_filename=new_filename,
            old_format_bugs=old_format_bugs,
            new_format_bugs=new_format_bugs,
        )
        return jsonify({'status': 'success', 'result': result})
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'比對解析失敗：{str(e)}'}), 500


@app.route('/api/export-revision-docx', methods=['POST'])
@login_required
def api_export_revision_docx():
    """匯出標準行政會議規格之橫式 A4 Word (.docx) 修正條文對照表。"""
    try:
        payload = request.get_json(silent=True) or {}
        doc_title = payload.get('doc_title', '法規')
        rows = payload.get('rows', [])
        only_changed = bool(payload.get('only_changed', True))
        show_diff_colors = bool(payload.get('show_diff_colors', False))

        if not rows:
            return jsonify({'status': 'error', 'message': '無可匯出的條文資料'}), 400

        docx_bytes = export_revision_docx_bytes(
            doc_title=doc_title,
            rows=rows,
            only_changed=only_changed,
            clean_mode=not show_diff_colors,
            show_diff_colors=show_diff_colors,
        )
        safe_title = ''.join(ch for ch in doc_title if ch not in '\\/:*?"<>|')[:40] or '法規'
        return send_file(
            io.BytesIO(docx_bytes),
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=f'{safe_title}_修正條文對照表_定稿.docx',
        )
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'Word 匯出失敗：{str(e)}'}), 500


@app.route('/api/export-draft-docx', methods=['POST'])
@login_required
def api_export_draft_docx():
    """匯出純黑標楷體、無底線無雜色之《修正草案》Word (.docx) 定稿檔，供留存或下一輪再匯入比對。"""
    try:
        import docx as py_docx
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.shared import Cm, Pt, RGBColor

        payload = request.get_json(silent=True) or {}
        doc_title = (payload.get('doc_title') or '法規修正草案').strip()
        draft_text = (payload.get('draft_text') or '').strip()
        if not draft_text:
            return jsonify({'status': 'error', 'message': '無可匯出的修正草案內容'}), 400

        document = py_docx.Document()
        sec = document.sections[0]
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.2)
        sec.right_margin = Cm(2.2)

        p_t = document.add_paragraph()
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.paragraph_format.space_after = Pt(8)
        r_t = p_t.add_run(doc_title)
        r_t.font.name = '標楷體'
        r_t._element.rPr.rFonts.set(qn('w:eastAsia'), '標楷體')
        r_t.font.size = Pt(16)
        r_t.bold = True
        r_t.font.color.rgb = RGBColor(0, 0, 0)

        for line in draft_text.splitlines():
            ln = line.strip()
            if not ln:
                continue
            p = document.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.3
            r = p.add_run(ln)
            r.font.name = '標楷體'
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '標楷體')
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)

        buf = io.BytesIO()
        document.save(buf)
        buf.seek(0)
        safe_title = ''.join(ch for ch in doc_title if ch not in '\\/:*?"<>|')[:40] or '法規'
        return send_file(
            buf,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=f'{safe_title}_修正草案_純淨定稿.docx',
        )
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'修正草案 Word 匯出失敗：{str(e)}'}), 500


@app.route('/api/word-to-pdf', methods=['POST'])
@login_required
def api_word_to_pdf():
    """① 將匯入之 Word 轉換成原法律 PDF。"""
    try:
        source_filename = ''
        if request.content_type and 'multipart/form-data' in request.content_type:
            f = request.files.get('file')
            if not f or not f.filename:
                return jsonify({'status': 'error', 'message': '請上傳 Word 檔案'}), 400
            parsed = parse_uploaded_bytes(f.filename, f.read())
            original_text = parsed['text']
            source_filename = f.filename
            lines = [ln.strip() for ln in original_text.splitlines() if ln.strip()]
            doc_title = request.form.get('doc_title') or (lines[0] if lines else os.path.splitext(f.filename)[0])
        else:
            payload = request.get_json(silent=True) or {}
            original_text = (payload.get('original_text') or '').strip()
            doc_title = (payload.get('doc_title') or '原法律全文').strip()
            source_filename = payload.get('source_filename', '')

        if not original_text.strip():
            return jsonify({'status': 'error', 'message': '無可轉換之原法律文字內容'}), 400

        pdf_bytes = build_original_pdf_bytes(doc_title, original_text, source_filename)
        safe_title = ''.join(ch for ch in doc_title if ch not in '\\/:*?"<>|')[:40] or '原法律'
        return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf', as_attachment=True, download_name=f'{safe_title}_01_原法律.pdf')
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'Word 轉 PDF 失敗：{str(e)}'}), 500


@app.route('/api/export-marked-pdf', methods=['POST'])
@login_required
def api_export_marked_pdf():
    """② 依規則產出修正標記版 PDF（以紅字刪除線＋藍字底色標示修正處）。"""
    try:
        payload = request.get_json(silent=True) or {}
        doc_title = (payload.get('doc_title') or '法規修正標記版').strip()
        rows = payload.get('rows', [])
        issues = payload.get('issues', [])
        if not rows:
            return jsonify({'status': 'error', 'message': '請先執行比對以產生修正資料'}), 400
        pdf_bytes = build_marked_revision_pdf_bytes(doc_title, rows, issues)
        safe_title = ''.join(ch for ch in doc_title if ch not in '\\/:*?"<>|')[:40] or '法規'
        return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf', as_attachment=True, download_name=f'{safe_title}_02_依規則修正標記版(含紅線顏色).pdf')
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'修正標記版 PDF 產製失敗：{str(e)}'}), 500


@app.route('/api/export-comparison-pdf', methods=['POST'])
@login_required
def api_export_comparison_pdf():
    """③ 產出修正前後對照表 PDF（橫式 A4，可選含紅字刪除線／藍字顏色標示）。"""
    try:
        payload = request.get_json(silent=True) or {}
        doc_title = (payload.get('doc_title') or '法規').strip()
        rows = payload.get('rows', [])
        only_changed = bool(payload.get('only_changed', True))
        show_diff_colors = bool(payload.get('show_diff_colors', True))
        if not rows:
            return jsonify({'status': 'error', 'message': '無可匯出的對照表資料'}), 400
        pdf_bytes = build_comparison_pdf_bytes(doc_title, rows, only_changed=only_changed, show_diff_colors=show_diff_colors)
        safe_title = ''.join(ch for ch in doc_title if ch not in '\\/:*?"<>|')[:40] or '法規'
        return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf', as_attachment=True, download_name=f'{safe_title}_03_修正前後對照表.pdf')
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'對照表 PDF 產製失敗：{str(e)}'}), 500


@app.route('/api/export-final-pdf', methods=['POST'])
@login_required
def api_export_final_pdf():
    """④ 產出最後法律確認版 PDF（純黑標楷體定稿，無顏色無刪除線，符合 C3 潔淨規範）。"""
    try:
        payload = request.get_json(silent=True) or {}
        doc_title = (payload.get('doc_title') or '法規確認版').strip()
        final_text = (payload.get('final_text') or '').strip()
        if not final_text:
            return jsonify({'status': 'error', 'message': '無可匯出的最後確認版條文'}), 400
        pdf_bytes = build_final_confirmed_pdf_bytes(doc_title, final_text)
        safe_title = ''.join(ch for ch in doc_title if ch not in '\\/:*?"<>|')[:40] or '法規'
        return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf', as_attachment=True, download_name=f'{safe_title}_04_最後法律確認版(定稿).pdf')
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'最後確認版 PDF 產製失敗：{str(e)}'}), 500


@app.route('/api/demo-video', methods=['GET'])
def api_demo_video():
    """串流播放 Demo 1 操作說明短片 (支援進度條跳轉)。"""
    if os.path.exists(DEMO_VIDEO_FILE):
        return send_file(DEMO_VIDEO_FILE, mimetype='video/mp4', conditional=True)
    return jsonify({'status': 'error', 'message': '操作說明影片檔不存在'}), 404


if __name__ == '__main__':
    print("啟動 輔英科技大學 全校法規檢核與權限管理 Web 系統 [http://127.0.0.1:5000]")
    app.run(host='0.0.0.0', port=5000, debug=True)
