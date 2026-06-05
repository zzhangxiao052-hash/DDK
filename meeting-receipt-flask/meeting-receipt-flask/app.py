#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""会议回执统计 - Flask应用（Oracle Cloud可部署）"""

import json, os, io, threading, time, re
from flask import Flask, render_template, request, jsonify, send_file
import qrcode
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
CONFIG_FILE = os.path.join(DATA_DIR, 'config.json')
RECEIPTS_FILE = os.path.join(DATA_DIR, 'receipts.json')

app = Flask(__name__)
lock = threading.Lock()

# ===== Data Helpers =====
def load_config():
    if not os.path.exists(CONFIG_FILE):
        default = {"password": "admin", "departments": []}
        save_config(default)
        return default
    with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
        return json.load(f)

def save_config(cfg):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

def load_receipts():
    if not os.path.exists(RECEIPTS_FILE):
        return {}
    with open(RECEIPTS_FILE, 'r', encoding='utf-8') as f:
        return json.load(f)

def save_receipts(data):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(RECEIPTS_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def verify_password(pw):
    cfg = load_config()
    return pw == cfg.get('password', 'admin')

# ===== Name Formatting =====
def add_space(name):
    name = re.sub(r'\s+', '', name)
    if len(name) == 2 and re.match(r'^[\u4e00-\u9fff]+$', name):
        return name[0] + ' ' + name[1]
    return name

# ===== Routes: Pages =====
@app.route('/')
def index():
    return render_template('admin.html')

@app.route('/fill')
def fill_page():
    return render_template('fill.html')

# ===== Routes: APIs =====
@app.route('/api/departments', methods=['GET'])
def api_get_departments():
    cfg = load_config()
    return jsonify(cfg.get('departments', []))

@app.route('/api/departments', methods=['PUT'])
def api_update_departments():
    data = request.get_json(force=True)
    if not verify_password(data.get('password', '')):
        return jsonify({'error': '密码错误'}), 403
    departments = data.get('departments', [])
    if not isinstance(departments, list):
        return jsonify({'error': '数据格式错误'}), 400
    with lock:
        cfg = load_config()
        cfg['departments'] = departments
        save_config(cfg)
        # 清理已删除部门的回执
        dept_names = [d['dept'] for d in departments]
        receipts = load_receipts()
        receipts = {k: v for k, v in receipts.items() if k in dept_names}
        save_receipts(receipts)
    return jsonify({'ok': True, 'count': len(departments)})

@app.route('/api/departments/import', methods=['POST'])
def api_import_departments():
    pw = request.form.get('password', '')
    if not verify_password(pw):
        return jsonify({'error': '密码错误'}), 403
    mode = request.form.get('mode', 'replace')  # replace or append
    file = request.files.get('file')
    if not file:
        return jsonify({'error': '未上传文件'}), 400
    try:
        import openpyxl
        wb = openpyxl.load_workbook(file, data_only=True)
        ws = wb.active
        rows = []
        for row in ws.iter_rows(values_only=True):
            cells = [str(c).strip() if c is not None else '' for c in row]
            rows.append(cells)
    except Exception:
        # Try CSV
        try:
            file.seek(0)
            content = file.read().decode('utf-8-sig')
            rows = [line.split(',') for line in content.strip().split('\n')]
        except Exception as e:
            return jsonify({'error': f'文件解析失败: {str(e)}'}), 400

    HEADER_KW = {'部门','单位','科室','处室','部门名称','单位名称','负责人','姓名','领导','序号','编号'}
    valid = []
    for row in rows:
        non_empty = [c for c in row if c.strip()]
        if not non_empty:
            continue
        if any(c.strip() in HEADER_KW for c in row):
            continue
        dept = non_empty[0].strip() if len(non_empty) > 0 else ''
        leader = non_empty[1].strip() if len(non_empty) > 1 else ''
        if dept and leader:
            valid.append({'dept': dept, 'leader': leader})

    with lock:
        cfg = load_config()
        if mode == 'replace' or not cfg.get('departments'):
            cfg['departments'] = valid
        else:
            existing = {d['dept'] for d in cfg['departments']}
            added = 0
            for item in valid:
                if item['dept'] not in existing:
                    cfg['departments'].append(item)
                    existing.add(item['dept'])
                    added += 1
        save_config(cfg)
        # 清理回执
        dept_names = [d['dept'] for d in cfg['departments']]
        receipts = load_receipts()
        receipts = {k: v for k, v in receipts.items() if k in dept_names}
        save_receipts(receipts)

    return jsonify({'ok': True, 'count': len(cfg['departments'])})

@app.route('/api/receipts', methods=['GET'])
def api_get_receipts():
    return jsonify(load_receipts())

@app.route('/api/receipt/<dept>', methods=['POST'])
def api_submit_receipt(dept):
    data = request.get_json(force=True)
    attend = data.get('attend', '')
    reason = data.get('reason', '')
    substitute = data.get('substitute', '')
    if attend not in ('yes', 'no'):
        return jsonify({'error': '请选择参会或请假'}), 400
    if attend == 'no' and not reason.strip():
        return jsonify({'error': '请填写请假原因'}), 400
    entry = {'attend': attend, 'reason': reason.strip(), 'substitute': substitute.strip()}
    with lock:
        receipts = load_receipts()
        receipts[dept] = entry
        save_receipts(receipts)
    return jsonify({'ok': True})

@app.route('/api/receipts', methods=['DELETE'])
def api_clear_receipts():
    data = request.get_json(force=True)
    if not verify_password(data.get('password', '')):
        return jsonify({'error': '密码错误'}), 403
    with lock:
        save_receipts({})
    return jsonify({'ok': True})

@app.route('/api/word', methods=['POST'])
def api_generate_word():
    data = request.get_json(force=True)
    if not verify_password(data.get('password', '')):
        return jsonify({'error': '密码错误'}), 403

    cfg = load_config()
    departments = cfg.get('departments', [])
    receipts = load_receipts()

    attendees = []
    leave_list = []
    for d in departments:
        r = receipts.get(d['dept'])
        if not r:
            continue
        if r['attend'] == 'yes':
            attendees.append(d['leader'])
        else:
            leave_list.append({
                'name': d['leader'],
                'reason': r.get('reason', ''),
                'substitute': r.get('substitute', '')
            })

    attend_text = '\u3001'.join(add_space(n) for n in attendees)
    leave_parts = []
    for e in leave_list:
        name = add_space(e['name'])
        if e.get('substitute'):
            leave_parts.append(f"{name}\uff08{e['reason']}\uff0c{e['substitute']}代会\uff09")
        else:
            leave_parts.append(f"{name}\uff08{e['reason']}\uff09")
    leave_text = '\u3001'.join(leave_parts)

    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(7.87)
    section.page_height = Inches(11.02)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(0.79)
    section.right_margin = Inches(0.79)

    table = doc.add_table(rows=2, cols=2)
    table.autofit = True

    # 设置表格样式
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else tbl._add_tblPr()
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = tblPr.makeelement(qn('w:tblW'), {})
        tblPr.append(tblW)
    tblW.set(qn('w:w'), '5000')
    tblW.set(qn('w:type'), 'pct')

    # 无外边框，仅中间竖线
    def set_cell_border(cell, **kwargs):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = tcPr.find(qn('w:tcBorders'))
        if tcBorders is None:
            tcBorders = tcPr.makeelement(qn('w:tcBorders'), {})
            tcPr.append(tcBorders)
        for edge, val in kwargs.items():
            element = tcBorders.find(qn(f'w:{edge}'))
            if element is None:
                element = tcBorders.makeelement(qn(f'w:{edge}'), {})
                tcBorders.append(element)
            for tag in ['sz', 'val', 'color', 'space']:
                if tag in val:
                    element.set(qn(f'w:{tag}'), val[tag])

    no_border = {'val': 'none', 'sz': '0', 'color': 'FFFFFF', 'space': '0'}
    v_line = {'val': 'single', 'sz': '4', 'color': '000000', 'space': '0'}

    for row in table.rows:
        for i, cell in enumerate(row.cells):
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            borders = {
                'top': no_border, 'bottom': no_border,
                'left': no_border, 'right': no_border,
                'insideH': no_border, 'insideV': no_border
            }
            if i == 0:
                borders['right'] = v_line
            set_cell_border(cell, **borders)

    # 表头行
    for i, text in enumerate(['固定列席', '请假']):
        p = table.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        run.bold = True
        run.font.name = 'Microsoft YaHei'
        run.font.size = Pt(12)
        run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')

    # 内容行
    for i, text in enumerate([attend_text, leave_text]):
        p = table.rows[1].cells[i].paragraphs[0]
        run = p.add_run(text)
        run.font.name = 'Microsoft YaHei'
        run.font.size = Pt(12)
        run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='参会名单.docx',
                     mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

@app.route('/api/qrcode', methods=['GET'])
def api_qrcode():
    base_url = request.host_url.rstrip('/')
    fill_url = base_url + '/fill'
    qr = qrcode.QRCode(box_size=8, border=2)
    qr.add_data(fill_url)
    qr.make(fit=True)
    img = qr.make_image(fill_color='black', back_color='white')
    buf = io.BytesIO()
    img.save(buf, format='PNG')
    buf.seek(0)
    return send_file(buf, mimetype='image/png')

@app.route('/api/progress', methods=['GET'])
def api_progress():
    cfg = load_config()
    departments = cfg.get('departments', [])
    receipts = load_receipts()
    submitted = []
    not_submitted = []
    for d in departments:
        if receipts.get(d['dept']):
            submitted.append({'dept': d['dept'], 'leader': d['leader'], 'receipt': receipts[d['dept']]})
        else:
            not_submitted.append({'dept': d['dept'], 'leader': d['leader']})
    return jsonify({
        'total': len(departments),
        'submitted': submitted,
        'notSubmitted': not_submitted
    })

# ===== Main =====
if __name__ == '__main__':
    os.makedirs(DATA_DIR, exist_ok=True)
    if not os.path.exists(CONFIG_FILE):
        save_config({
            "password": "admin",
            "departments": [
                {"dept":"办公室","leader":"曾  禹"},{"dept":"组织部","leader":"张加顺"},
                {"dept":"党风室","leader":"赖文良"},{"dept":"信访室","leader":"蒋梦茵"},
                {"dept":"案管室","leader":"邓道平"},{"dept":"第一纪检监察室","leader":"邱  艳"},
                {"dept":"第二纪检监察室","leader":"蒲晓嵩"},{"dept":"第三纪检监察室","leader":"蔡  森"},
                {"dept":"第四纪检监察室","leader":"邓坤博"},{"dept":"第五纪检监察室","leader":"熊  明"},
                {"dept":"第六纪检监察室","leader":"陶正伟"},{"dept":"第七纪检监察室","leader":"孙  闯"},
                {"dept":"审理室","leader":"吴乐萌"},{"dept":"干监室","leader":"吴树洪"},
                {"dept":"宣教中心","leader":"蒋治中"},{"dept":"派出监察一室","leader":"王  德"},
                {"dept":"派出监察二室","leader":"杜桂栎"},{"dept":"区委巡察办","leader":"汪新波"},
                {"dept":"驻区委办公室纪检监察组","leader":"周征臻"},
                {"dept":"驻区委组织部纪检监察组","leader":"雷  艳"},
                {"dept":"驻区委宣传部纪检监察组","leader":"邹  凤"},
                {"dept":"驻区委统战部纪检监察组","leader":"周友祥"},
                {"dept":"驻区委政法委纪检监察组","leader":"付红梅"},
                {"dept":"驻区财政局纪检监察组","leader":"刘  扬"},
                {"dept":"驻区教委纪检监察组","leader":"陈雪峰"},
                {"dept":"驻区卫生健康委纪检监察组","leader":"宋丽平"},
                {"dept":"新山村街道纪工委","leader":"尹国权"},
                {"dept":"跃进村街道纪工委","leader":"徐国英"},
                {"dept":"九宫庙街道纪工委","leader":"刘  君"},
                {"dept":"春晖路街道纪工委","leader":"吉  睿"},
                {"dept":"茄子溪街道纪工委","leader":"张红英"},
                {"dept":"八桥镇纪委","leader":"刘  洋"},
                {"dept":"建胜镇纪委","leader":"曾  睿"},
                {"dept":"跳磴镇纪委","leader":"程阿满"},
                {"dept":"城运公司纪委","leader":"赵莉华"},
                {"dept":"三十七中纪委","leader":"陈俊利"},
                {"dept":"商务学校纪委","leader":"方  晟"},
                {"dept":"九十五中纪委","leader":"李  娇"},
                {"dept":"旅游学校纪委","leader":"徐  璐"},
                {"dept":"区人民医院纪委","leader":"廖静园"},
                {"dept":"区中医院纪委","leader":"胡  正"}
            ]
        })
    print("会议回执统计系统启动: http://0.0.0.0:5000")
    app.run(host='0.0.0.0', port=5000, debug=False)
