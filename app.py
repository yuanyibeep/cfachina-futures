"""中国期货业协会期货公司基本信息一键抓取 - Flask 后端"""

import io
import os
import threading
import time
import uuid

import requests
import urllib3
from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

app = Flask(__name__)

SEARCH_URL = "https://www.cfachina.org/orc-report/api/basic/companyBaseInfo"
DETAIL_URL = "https://www.cfachina.org/orc-report/api/basic/baseInfo"

JSON_HEADERS = {
    "Content-Type": "application/json",
    "Accept": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
}

FORM_HEADERS = {
    "Content-Type": "application/x-www-form-urlencoded",
    "Accept": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
}

FIELD_MAP = [
    ("compId", "公司编号"),
    ("name", "公司名称"),
    ("permissionCode", "许可证号"),
    ("businessRange", "经营范围"),
    ("isFfSettler", "金融期货业务资格类别"),
    ("exchange", "取得会员资格的期货交易所名称"),
    ("registryCapital", "注册资本(元)"),
    ("postAddress", "公司住所"),
    ("principal", "法定代表人"),
    ("businessAddress", "办公地址和邮编"),
    ("telephone", "客户服务及投诉电话"),
    ("website", "公司网址"),
    ("email", "公司电子邮箱"),
]
FIELDS = [f[0] for f in FIELD_MAP]

COL_CONFIG_FULL = [
    ("序号", 8),
    ("公司编号", 10),
    ("公司名称", 24),
    ("许可证号", 18),
    ("经营范围", 45),
    ("金融期货业务资格类别", 22),
    ("取得会员资格的期货交易所名称", 35),
    ("注册资本(元)", 18),
    ("公司住所", 40),
    ("法定代表人", 12),
    ("办公地址和邮编", 40),
    ("客户服务及投诉电话", 25),
    ("公司网址", 30),
    ("公司电子邮箱", 30),
]

COL_CONFIG_CAPITAL = [
    ("公司名称", 24),
    ("注册资本(元)", 18),
]

MODE_FULL = "full"
MODE_CAPITAL = "capital"
VALID_MODES = {MODE_FULL, MODE_CAPITAL}
FILENAME_BY_MODE = {
    MODE_FULL: "期货公司基本信息.xlsx",
    MODE_CAPITAL: "期货公司注册资本.xlsx",
}


def col_config_for(mode):
    return COL_CONFIG_CAPITAL if mode == MODE_CAPITAL else COL_CONFIG_FULL

LIST_PAGE_SIZE = 20
LIST_DELAY = 0.4
DETAIL_DELAY = 0.3
MAX_RETRIES = 4
REQUEST_TIMEOUT = 15

tasks = {}
tasks_lock = threading.Lock()


class Task:
    def __init__(self, task_id, mode=MODE_FULL):
        self.task_id = task_id
        self.mode = mode
        self.status = "running"
        self.current = 0
        self.total = 0
        self.message = ""
        self.success = 0
        self.fail = 0
        self.error = None
        self.buffer = None
        self.buffer_bytes = None
        self.filename = FILENAME_BY_MODE.get(mode, "期货公司基本信息.xlsx")
        self.cancel_requested = False


def http_post(url, data, form):
    headers = FORM_HEADERS if form else JSON_HEADERS
    if form:
        resp = requests.post(url, data=data, headers=headers, verify=False, timeout=REQUEST_TIMEOUT)
    else:
        resp = requests.post(url, json=data, headers=headers, verify=False, timeout=REQUEST_TIMEOUT)
    resp.raise_for_status()
    return resp.json()


def http_post_with_retry(url, data, form=True):
    last_err = None
    for attempt in range(MAX_RETRIES):
        try:
            return http_post(url, data, form)
        except Exception as e:
            last_err = e
            if attempt < MAX_RETRIES - 1:
                time.sleep(2 ** attempt + 0.5)
    raise last_err

def fetch_all_company_list():
    all_companies = []
    seen = set()
    page = 1
    while True:
        payload = {
            "pageNo": page,
            "pageSize": LIST_PAGE_SIZE,
            "agencyName": "",
            "keyword": "",
            "flag": "1",
        }
        data = http_post_with_retry(SEARCH_URL, payload, form=True)
        if data.get("errcode") != 0:
            raise RuntimeError(f"列表接口异常: {data.get('msg', data)}")
        items = data.get("data", {}).get("dataList", [])
        for item in items:
            comp_id = item.get("compId")
            name = item.get("name")
            if comp_id and comp_id not in seen:
                seen.add(comp_id)
                all_companies.append({"compId": comp_id, "name": name})
        total = data.get("data", {}).get("total", 0)
        if not items or len(all_companies) >= total or len(items) < LIST_PAGE_SIZE:
            break
        page += 1
        time.sleep(LIST_DELAY)
    return all_companies


def fetch_detail(comp_id):
    url = f"{DETAIL_URL}/{comp_id}"
    data = http_post_with_retry(url, {}, form=False)
    if data and data.get("errcode") == 0:
        return data.get("data", {})
    raise RuntimeError(f"详情接口异常: {data.get('msg', data)}")


def build_excel(rows, col_config):
    wb = Workbook()
    ws = wb.active
    ws.title = "基本信息"
    ws.append([c[0] for c in col_config])

    for row in rows:
        ws.append(row)

    max_row = ws.max_row
    max_col = ws.max_column

    for i, (_, width) in enumerate(col_config, 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    wrap_top = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2, max_row=max_row, min_col=1, max_col=max_col):
        for cell in row:
            cell.alignment = wrap_top

    header_font = Font(bold=True, size=11)
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30

    capital_col = None
    for i, (header, _) in enumerate(col_config, 1):
        if header == "注册资本(元)":
            capital_col = i
            break
    if capital_col:
        for row in ws.iter_rows(min_row=2, max_row=max_row, min_col=capital_col, max_col=capital_col):
            cell = row[0]
            if cell.value:
                try:
                    cell.value = float(str(cell.value).replace(",", "").strip())
                    cell.number_format = "#,##0.00"
                except (ValueError, TypeError):
                    pass

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def scrape_task(task):
    try:
        task.message = "正在获取期货公司列表..."
        companies = fetch_all_company_list()
        task.total = len(companies)

        rows = []
        for idx, company in enumerate(companies, 1):
            if task.cancel_requested:
                task.status = "cancelled"
                task.message = "任务已取消"
                return
            task.current = idx
            task.message = f"正在抓取第 {idx}/{task.total} 家：{company['name']}"
            try:
                detail = fetch_detail(company["compId"])
                if task.mode == MODE_CAPITAL:
                    rows.append([company["name"], detail.get("registryCapital", "")])
                else:
                    row = [idx, company["compId"]]
                    for field in FIELDS[1:]:
                        val = detail.get(field, "")
                        if val is None:
                            val = ""
                        row.append(val)
                    rows.append(row)
                task.success += 1
            except Exception as e:
                if task.mode == MODE_CAPITAL:
                    rows.append([company["name"], ""])
                else:
                    row = [idx, company["compId"], company["name"]] + [""] * (len(FIELDS) - 1)
                    rows.append(row)
                task.fail += 1
            time.sleep(DETAIL_DELAY)

        task.message = "正在生成 Excel 文件..."
        col_config = col_config_for(task.mode)
        task.buffer = build_excel(rows, col_config)
        task.buffer_bytes = task.buffer.getvalue()
        task.status = "done"
        task.message = f"抓取完成：成功 {task.success} 家，失败 {task.fail} 家"
    except Exception as e:
        task.status = "error"
        task.error = str(e)
        task.message = f"任务失败：{e}"


@app.route("/")
def index():
    return render_template("index.html")


@app.post("/api/start")
def start():
    data = request.get_json(silent=True) or {}
    mode = data.get("mode", MODE_FULL)
    if mode not in VALID_MODES:
        return jsonify({"error": f"无效模式：{mode}，可选 {sorted(VALID_MODES)}"}), 400
    task_id = uuid.uuid4().hex[:8]
    task = Task(task_id, mode=mode)
    with tasks_lock:
        tasks[task_id] = task
    threading.Thread(target=scrape_task, args=(task,), daemon=True).start()
    return jsonify({"task_id": task_id, "mode": mode})


@app.get("/api/progress/<task_id>")
def progress(task_id):
    with tasks_lock:
        task = tasks.get(task_id)
    if not task:
        return jsonify({"error": "任务不存在"}), 404
    return jsonify(
        {
            "status": task.status,
            "current": task.current,
            "total": task.total,
            "message": task.message,
            "success": task.success,
            "fail": task.fail,
            "error": task.error,
        }
    )


@app.post("/api/cancel/<task_id>")
def cancel(task_id):
    with tasks_lock:
        task = tasks.get(task_id)
    if not task:
        return jsonify({"error": "任务不存在"}), 404
    task.cancel_requested = True
    return jsonify({"ok": True})


@app.get("/api/download/<task_id>")
def download(task_id):
    with tasks_lock:
        task = tasks.get(task_id)
    if not task:
        return jsonify({"error": "任务不存在"}), 404
    if task.status != "done" or task.buffer_bytes is None:
        return jsonify({"error": "文件尚未生成"}), 400
    return send_file(
        io.BytesIO(task.buffer_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=task.filename,
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5001))
    app.run(host="0.0.0.0", port=port, debug=False, threaded=True)
