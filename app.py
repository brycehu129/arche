"""
材料价格对比系统 - Flask Web Application
功能：PDF材料数据采集 → Excel工程用料匹配 → 价格对比高亮
"""

import os
import json
import re
from flask import Flask, request, jsonify, send_from_directory, send_file
from werkzeug.utils import secure_filename
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from difflib import SequenceMatcher

app = Flask(__name__, static_folder="static")
app.config["UPLOAD_FOLDER"] = os.path.join(os.path.dirname(__file__), "uploads")
app.config["MAPPING_FILE"] = os.path.join(os.path.dirname(__file__), "mappings.json")
os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)

# ──────────────────────────────────────────────
# Persistence: mapping rules
# ──────────────────────────────────────────────

def load_mappings() -> dict:
    path = app.config["MAPPING_FILE"]
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_mappings(mappings: dict):
    with open(app.config["MAPPING_FILE"], "w", encoding="utf-8") as f:
        json.dump(mappings, f, ensure_ascii=False, indent=2)


# ──────────────────────────────────────────────
# PDF Parsing
# ──────────────────────────────────────────────

def parse_pdf(filepath: str) -> list[dict]:
    """从电子PDF中提取材料表格数据"""
    rows = []
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            for table in tables:
                if not table:
                    continue
                # 尝试检测表头行
                header_idx = _find_header_row(table)
                if header_idx is None:
                    continue
                headers = [str(c).strip() if c else "" for c in table[header_idx]]
                col_map = _map_pdf_columns(headers)
                if not col_map:
                    continue
                for row in table[header_idx + 1:]:
                    if not row or all(c is None or str(c).strip() == "" for c in row):
                        continue
                    cell = lambda key: str(row[col_map[key]]).strip() if col_map.get(key) is not None and col_map[key] < len(row) and row[col_map[key]] else ""
                    name = cell("name")
                    if not name:
                        continue
                    rows.append({
                        "seq": cell("seq"),
                        "name": name,
                        "spec": cell("spec"),
                        "unit": cell("unit"),
                        "price_with_tax": _to_float(cell("price_with_tax")),
                        "price_no_tax": _to_float(cell("price_no_tax")),
                    })
    return rows


def _find_header_row(table):
    keywords = ["材料名称", "名称", "规格", "含税", "除税", "单位"]
    for i, row in enumerate(table):
        text = "".join(str(c) for c in row if c)
        if sum(1 for kw in keywords if kw in text) >= 2:
            return i
    return None


def _map_pdf_columns(headers: list[str]) -> dict | None:
    col = {}
    for i, h in enumerate(headers):
        h_clean = h.replace("\n", "").replace(" ", "")
        if "序号" in h_clean:
            col["seq"] = i
        elif "材料名称" in h_clean or (h_clean == "名称"):
            col["name"] = i
        elif "规格" in h_clean or "型号" in h_clean:
            col["spec"] = i
        elif "单位" in h_clean:
            col["unit"] = i
        elif "含税" in h_clean:
            col["price_with_tax"] = i
        elif "除税" in h_clean:
            col["price_no_tax"] = i
    if "name" not in col:
        return None
    return col


# ──────────────────────────────────────────────
# Excel Parsing
# ──────────────────────────────────────────────

def parse_excel(filepath: str) -> list[dict]:
    """从Excel中提取工程用料数据"""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    rows = []
    for ws in wb.worksheets:
        header_row_idx, col_map = _find_excel_headers(ws)
        if col_map is None:
            continue
        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=False):
            vals = [c.value for c in row]
            if all(v is None for v in vals):
                continue
            cell = lambda key: str(vals[col_map[key]]).strip() if col_map.get(key) is not None and col_map[key] < len(vals) and vals[col_map[key]] is not None else ""
            name_spec = cell("name_spec")
            if not name_spec:
                continue
            rows.append({
                "seq": cell("seq"),
                "name_spec": name_spec,
                "unit": cell("unit"),
                "quantity": _to_float(cell("quantity")),
                "market_price": _to_float(cell("market_price")),
                "total": _to_float(cell("total")),
            })
    return rows


def _find_excel_headers(ws):
    keywords_map = {
        "seq": ["序号"],
        "name_spec": ["名称及规格", "名称", "材料"],
        "unit": ["单位"],
        "quantity": ["数量"],
        "market_price": ["市场价", "单价"],
        "total": ["合计", "金额"],
    }
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=min(20, ws.max_row), values_only=True), start=1):
        text_row = [str(c).replace("\n", "").replace(" ", "") if c else "" for c in row]
        joined = "".join(text_row)
        if sum(1 for kws in keywords_map.values() for kw in kws if kw in joined) >= 3:
            col_map = {}
            for i, h in enumerate(text_row):
                for key, kws in keywords_map.items():
                    if any(kw in h for kw in kws) and key not in col_map:
                        col_map[key] = i
            if "name_spec" in col_map:
                return row_idx, col_map
    return None, None


# ──────────────────────────────────────────────
# Matching Logic
# ──────────────────────────────────────────────

def _normalize(s: str) -> str:
    """标准化字符串用于匹配"""
    s = s.lower().strip()
    s = re.sub(r'[（(）)\s\-\*×xX]', '', s)
    # 全角转半角
    s = s.translate(str.maketrans('０１２３４５６７８９', '0123456789'))
    return s


def _similarity(a: str, b: str) -> float:
    return SequenceMatcher(None, a, b).ratio()


def auto_match(pdf_rows: list[dict], excel_rows: list[dict], saved_mappings: dict) -> dict:
    """
    返回:
    {
      "matched": [{ excel_idx, pdf_idx, excel_row, pdf_row, source, price_match }],
      "unmatched": [{ excel_idx, excel_row, candidates: [{ pdf_idx, pdf_row, score }] }]
    }
    """
    matched = []
    unmatched = []
    used_pdf = set()

    for ei, erow in enumerate(excel_rows):
        e_key = erow["name_spec"]

        # 1) 先查已保存的映射
        if e_key in saved_mappings:
            mapped_name = saved_mappings[e_key].get("pdf_name", "")
            mapped_spec = saved_mappings[e_key].get("pdf_spec", "")
            for pi, prow in enumerate(pdf_rows):
                if prow["name"] == mapped_name and prow["spec"] == mapped_spec and pi not in used_pdf:
                    matched.append(_make_match(ei, pi, erow, prow, "saved"))
                    used_pdf.add(pi)
                    break
            else:
                pass  # saved mapping not found in this pdf, fall through
            if any(m["excel_idx"] == ei for m in matched):
                continue

        # 2) 自动模糊匹配
        e_norm = _normalize(e_key)
        best_score = 0
        best_pi = None
        candidates = []

        for pi, prow in enumerate(pdf_rows):
            if pi in used_pdf:
                continue
            p_combined = prow["name"] + prow["spec"]
            p_norm = _normalize(p_combined)

            # 名称包含匹配
            name_norm = _normalize(prow["name"])
            spec_norm = _normalize(prow["spec"])

            score = _similarity(e_norm, p_norm)

            # 如果excel名称完全包含在pdf名称中，或反过来，加分
            if name_norm and (name_norm in e_norm or e_norm in name_norm):
                score = max(score, 0.5)
                # 再检查规格
                if spec_norm and spec_norm in e_norm:
                    score = max(score, 0.85)
            
            if score > 0.25:
                candidates.append({"pdf_idx": pi, "pdf_row": prow, "score": round(score, 3)})
            if score > best_score:
                best_score = score
                best_pi = pi

        if best_score >= 0.75 and best_pi is not None:
            matched.append(_make_match(ei, best_pi, erow, pdf_rows[best_pi], "auto"))
            used_pdf.add(best_pi)
        else:
            candidates.sort(key=lambda c: c["score"], reverse=True)
            unmatched.append({
                "excel_idx": ei,
                "excel_row": erow,
                "candidates": candidates[:10],
            })

    return {"matched": matched, "unmatched": unmatched}


def _make_match(ei, pi, erow, prow, source) -> dict:
    e_price = erow["market_price"] or 0
    p_price = prow["price_no_tax"] or 0
    return {
        "excel_idx": ei,
        "pdf_idx": pi,
        "excel_row": erow,
        "pdf_row": prow,
        "source": source,
        "price_match": abs(e_price - p_price) < 0.01,
        "price_diff": round(e_price - p_price, 2),
    }


def _to_float(s) -> float | None:
    if s is None or s == "":
        return None
    try:
        return float(str(s).replace(",", ""))
    except ValueError:
        return None


# ──────────────────────────────────────────────
# API Routes
# ──────────────────────────────────────────────

@app.route("/")
def index():
    return send_from_directory("static", "index.html")


@app.route("/api/upload", methods=["POST"])
def upload():
    pdf_file = request.files.get("pdf")
    excel_file = request.files.get("excel")
    if not pdf_file or not excel_file:
        return jsonify({"error": "请上传PDF和Excel文件"}), 400

    pdf_path = os.path.join(app.config["UPLOAD_FOLDER"], secure_filename(pdf_file.filename))
    excel_path = os.path.join(app.config["UPLOAD_FOLDER"], secure_filename(excel_file.filename))
    pdf_file.save(pdf_path)
    excel_file.save(excel_path)

    try:
        pdf_rows = parse_pdf(pdf_path)
        excel_rows = parse_excel(excel_path)
    except Exception as e:
        return jsonify({"error": f"文件解析失败: {str(e)}"}), 500

    mappings = load_mappings()
    result = auto_match(pdf_rows, excel_rows, mappings)
    result["pdf_rows"] = pdf_rows
    result["excel_rows"] = excel_rows

    return jsonify(result)


@app.route("/api/manual_match", methods=["POST"])
def manual_match():
    """手动建立匹配关系并保存"""
    data = request.json
    excel_key = data.get("excel_name_spec")
    pdf_name = data.get("pdf_name")
    pdf_spec = data.get("pdf_spec")

    if not excel_key or not pdf_name:
        return jsonify({"error": "参数不完整"}), 400

    mappings = load_mappings()
    mappings[excel_key] = {"pdf_name": pdf_name, "pdf_spec": pdf_spec or ""}
    save_mappings(mappings)

    return jsonify({"ok": True, "message": f"已保存映射: {excel_key} → {pdf_name} {pdf_spec}"})


@app.route("/api/mappings", methods=["GET"])
def get_mappings():
    return jsonify(load_mappings())


@app.route("/api/mappings/<key>", methods=["DELETE"])
def delete_mapping(key):
    mappings = load_mappings()
    if key in mappings:
        del mappings[key]
        save_mappings(mappings)
    return jsonify({"ok": True})


@app.route("/api/export", methods=["POST"])
def export_excel():
    """将匹配结果导出为 Excel 文件"""
    data = request.json
    rows = data.get("rows", [])
    if not rows:
        return jsonify({"error": "无数据可导出"}), 400

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "匹配结果"

    # Styles
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
    diff_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    ok_font = Font(color="16A34A")
    bad_font = Font(color="DC2626", bold=True)
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    headers = ["项目名称", "规格型号", "信息价", "市场价", "价差"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

    for i, r in enumerate(rows, 2):
        pdf = r.get("pdf_row", {})
        excel = r.get("excel_row", {})
        price_match = r.get("price_match", True)
        values = [
            excel.get("name_spec", ""),
            pdf.get("spec", ""),
            pdf.get("price_no_tax"),
            excel.get("market_price"),
            r.get("price_diff"),
        ]
        for col, v in enumerate(values, 1):
            cell = ws.cell(row=i, column=col, value=v)
            cell.border = thin_border
            if not price_match:
                cell.fill = diff_fill
        # Price diff cell color
        diff_cell = ws.cell(row=i, column=5)
        diff_cell.font = ok_font if price_match else bad_font

    # Auto column width
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 4, 40)

    filepath = os.path.join(app.config["UPLOAD_FOLDER"], "匹配结果.xlsx")
    wb.save(filepath)
    return send_file(filepath, as_attachment=True, download_name="匹配结果.xlsx")


if __name__ == "__main__":
    app.run(debug=True, port=5000)
