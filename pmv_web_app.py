from __future__ import annotations

import argparse
import json
import mimetypes
import re
import shutil
import sys
import threading
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


APP_TITLE = "PMV多中心随访数据录入软件"
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", APP_DIR))
DATA_DIR = APP_DIR / "data"
EXPORT_DIR = APP_DIR / "exports"
WEB_DIR = APP_DIR / "web"
RECORDS_FILE = DATA_DIR / "records.json"
TEMPLATE_NAME = "PMV多中心随访表单.xlsx"


def clean_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\n", " / ")).strip()


def parse_choices(text: str) -> list[tuple[str, str]]:
    text = clean_text(text)
    choices: list[tuple[str, str]] = []
    pattern = re.compile(r"(?<!\d)(\d+)\s*[=＝]\s*([^，,；;、/]+)")
    for code, label in pattern.findall(text):
        label = label.strip()
        if label:
            choices.append((code, f"{code} - {label}"))
    if choices:
        return choices

    if "4" in text and "3" in text and "2" in text and "1" in text and "0" in text:
        labels = {4: "最高/无问题", 3: "较好", 2: "一般", 1: "较差", 0: "最差/经常"}
        return [(str(i), f"{i} - {labels[i]}") for i in (4, 3, 2, 1, 0)]
    if "2" in text and "1" in text and "0" in text:
        return [("2", "2 - 较好/没有"), ("1", "1 - 偶尔/一般"), ("0", "0 - 较差/经常")]
    return []


def looks_numeric(text: str) -> bool:
    keys = ("年龄", "时间", "费用", "收入", "数量", "得分", "时长", "天", "月", "年")
    return any(key in text for key in keys)


def public_host() -> str:
    import socket

    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
            sock.connect(("8.8.8.8", 80))
            return sock.getsockname()[0]
    except OSError:
        return "127.0.0.1"


class PMVStore:
    def __init__(self):
        DATA_DIR.mkdir(exist_ok=True)
        EXPORT_DIR.mkdir(exist_ok=True)
        self.lock = threading.Lock()
        self.template_path = self._find_template()
        self.schema = self._load_schema()
        self.records = self._load_records()

    def _find_template(self) -> Path:
        for root in (APP_DIR, RESOURCE_DIR):
            direct = root / TEMPLATE_NAME
            if direct.exists():
                return direct
            files = list(root.glob("*.xlsx"))
            if files:
                return files[0]
        raise FileNotFoundError("未找到 PMV Excel 模板，请将 xlsx 文件放在程序同一目录。")

    def _load_schema(self) -> dict:
        wb = load_workbook(self.template_path, data_only=False)
        return {
            "main": self._main_fields(),
            "pmv": self._extract_pmv_fields(wb["PMV家庭随访量表"]),
            "生活质量1-5": self._extract_life_fields(wb["生活质量1-5"], 3),
            "生活质量6-15": self._extract_life_fields(wb["生活质量6-15"], 2),
            "bi": self._extract_bi_fields(wb["BI生活自理能力量表"]),
            "zarit": self._extract_zarit_fields(wb["照顾者负担量表"]),
        }

    def _main_fields(self) -> list[dict]:
        return [
            {"key": "record_id", "label": "编号/住院号", "group": "主量表", "required": True},
            {"key": "patient_name", "label": "姓名", "group": "主量表"},
            {"key": "gender", "label": "性别", "group": "主量表", "choices": [("1", "1 - 男"), ("2", "2 - 女")]},
            {"key": "birth_month", "label": "出生年月（YYYY-MM）", "group": "主量表", "kind": "month"},
            {"key": "visit_date", "label": "随访日期（YYYY-MM-DD）", "group": "主量表", "kind": "date"},
            {"key": "center", "label": "中心/医院", "group": "主量表"},
            {
                "key": "followup_time",
                "label": "评估时机",
                "group": "主量表",
                "choices": [("出院时", "出院时"), ("出院后90天", "出院后90天"), ("出院后1年", "出院后1年")],
            },
            {"key": "notes", "label": "备注", "group": "主量表", "kind": "text"},
        ]

    def _extract_pmv_fields(self, ws) -> list[dict]:
        fields = []
        for col in range(1, ws.max_column + 1):
            label = clean_text(ws.cell(5, col).value)
            if not label:
                continue
            choices = parse_choices(label)
            fields.append(
                {
                    "key": f"c{col}",
                    "label": label,
                    "group": clean_text(ws.cell(4, col).value) or clean_text(ws.cell(3, col).value),
                    "choices": choices,
                    "kind": "number" if looks_numeric(label) and not choices else "entry",
                    "required": col == 1,
                    "column": col,
                }
            )
        return fields

    def _extract_life_fields(self, ws, header_row: int) -> list[dict]:
        fields = []
        for col in range(1, ws.max_column + 1):
            label = clean_text(ws.cell(header_row, col).value)
            if not label:
                continue
            if col <= (4 if header_row == 3 else 6):
                continue
            fields.append(
                {
                    "key": f"c{col}",
                    "label": label,
                    "group": self._question_group(label),
                    "choices": parse_choices(label),
                    "kind": "entry",
                    "required": False,
                    "column": col,
                }
            )
        return fields

    def _question_group(self, label: str) -> str:
        match = re.search(r"([一二三四五六七八九十]+、[^/]+)", label)
        return match.group(1) if match else "题目"

    def _extract_bi_fields(self, ws) -> list[dict]:
        fields = []
        for row in range(3, 13):
            item = clean_text(ws.cell(row, 3).value)
            if not item:
                continue
            scores = []
            for col in range(4, 9):
                text = clean_text(ws.cell(row, col).value).replace("√", "").strip()
                nums = re.findall(r"\d+", text)
                if nums:
                    score = nums[0]
                    if score not in [code for code, _ in scores]:
                        header = clean_text(ws.cell(2, col).value) or "选项"
                        scores.append((score, f"{score} - {header}"))
            fields.append({"key": f"r{row}", "label": item, "group": "Barthel指数评定量表", "choices": scores, "row": row})
        return fields

    def _extract_zarit_fields(self, ws) -> list[dict]:
        headers = [clean_text(ws.cell(2, col).value) for col in range(2, 7)]
        fields = []
        for row in range(3, 25):
            item = clean_text(ws.cell(row, 1).value)
            if not item:
                continue
            choices = [(str(idx), f"{idx} - {re.sub(r'/', '', header).strip()}") for idx, header in enumerate(headers)]
            fields.append({"key": f"r{row}", "label": item, "group": "Zarit照顾者负担量表", "choices": choices, "row": row})
        return fields

    def _load_records(self) -> dict:
        if not RECORDS_FILE.exists():
            return {}
        try:
            return json.loads(RECORDS_FILE.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            shutil.copy2(RECORDS_FILE, RECORDS_FILE.with_suffix(".broken.json"))
            return {}

    def _write_records(self):
        RECORDS_FILE.write_text(json.dumps(self.records, ensure_ascii=False, indent=2), encoding="utf-8")

    def list_records(self) -> list[dict]:
        with self.lock:
            items = []
            for key, record in sorted(self.records.items()):
                main = record.get("main", {})
                items.append(
                    {
                        "key": key,
                        "name": main.get("patient_name", ""),
                        "center": main.get("center", ""),
                        "visit_date": main.get("visit_date", ""),
                        "updated_at": record.get("updated_at", ""),
                    }
                )
            return items

    def get_record(self, key: str) -> dict | None:
        with self.lock:
            return self.records.get(key)

    def save_record(self, record: dict, previous_key: str | None = None) -> str:
        errors = self.validate(record)
        if errors:
            raise ValueError("\n".join(errors[:12]))
        main = record.setdefault("main", {})
        key = str(main.get("record_id", "")).strip() or datetime.now().strftime("record_%Y%m%d_%H%M%S")
        record["updated_at"] = datetime.now().isoformat(timespec="seconds")
        with self.lock:
            if previous_key and previous_key != key and previous_key in self.records:
                self.records.pop(previous_key)
            self.records[key] = record
            self._write_records()
        return key

    def validate(self, record: dict) -> list[str]:
        errors: list[str] = []
        for area, fields in (
            ("main", self.schema["main"]),
            ("pmv", self.schema["pmv"]),
            ("life", self.schema["生活质量1-5"] if record.get("life", {}).get("age_group") != "6-15" else self.schema["生活质量6-15"]),
        ):
            values = record.get(area, {}).get("answers", {}) if area == "life" else record.get(area, {})
            errors.extend(self._validate_fields(fields, values))
        errors.extend(self._validate_fields(self.schema["bi"], record.get("bi", {}).get("answers", {})))
        errors.extend(self._validate_fields(self.schema["zarit"], record.get("zarit", {}).get("answers", {})))
        return errors

    def _validate_fields(self, fields: list[dict], values: dict) -> list[str]:
        errors = []
        for field in fields:
            value = str(values.get(field["key"], "") or "").strip()
            if field.get("required") and not value:
                errors.append(f"{field['label']} 为必填项")
            if value and field.get("kind") == "number":
                try:
                    float(value)
                except ValueError:
                    errors.append(f"{field['label']} 必须填写数字")
            if value and field.get("kind") == "date":
                try:
                    datetime.strptime(value, "%Y-%m-%d")
                except ValueError:
                    errors.append(f"{field['label']} 必须为 YYYY-MM-DD 格式")
            if value and field.get("kind") == "month":
                try:
                    datetime.strptime(value, "%Y-%m")
                except ValueError:
                    errors.append(f"{field['label']} 必须为 YYYY-MM 格式")
            choices = {code for code, _ in field.get("choices", [])}
            if value and choices and value not in choices:
                errors.append(f"{field['label']} 必须从下拉选项中选择")
        return errors

    def export_records(self, current_key: str | None = None) -> Path:
        with self.lock:
            if current_key:
                if current_key not in self.records:
                    raise KeyError("未找到当前记录")
                records = {current_key: self.records[current_key]}
            else:
                records = dict(self.records)
        if not records:
            raise ValueError("请先保存至少一条记录")

        wb = Workbook()
        wb.remove(wb.active)
        self._write_sheet(wb, "主量表", self._main_headers(), [r.get("main", {}) for r in records.values()])
        self._write_sheet(wb, "PMV家庭随访量表", self.schema["pmv"], [r.get("pmv", {}) for r in records.values()])
        for group, sheet_name in (("1-5", "生活质量1-5"), ("6-15", "生活质量6-15")):
            rows = [r.get("life", {}).get("answers", {}) for r in records.values() if r.get("life", {}).get("age_group") == group]
            self._write_sheet(wb, sheet_name, self.schema[sheet_name], rows)
        self._write_score_sheet(wb, "BI生活自理能力量表", self.schema["bi"], [r.get("bi", {}) for r in records.values()])
        self._write_score_sheet(wb, "照顾者负担量表", self.schema["zarit"], [r.get("zarit", {}) for r in records.values()])
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = EXPORT_DIR / f"PMV_followup_export_{stamp}.xlsx"
        wb.save(path)
        return path

    def _main_headers(self) -> list[dict]:
        return [
            {"key": "record_id", "label": "编号/住院号"},
            {"key": "patient_name", "label": "姓名"},
            {"key": "gender", "label": "性别"},
            {"key": "birth_month", "label": "出生年月"},
            {"key": "visit_date", "label": "随访日期"},
            {"key": "center", "label": "中心/医院"},
            {"key": "followup_time", "label": "评估时机"},
            {"key": "notes", "label": "备注"},
        ]

    def _write_sheet(self, wb, name: str, fields: list[dict], rows: list[dict]):
        ws = wb.create_sheet(name)
        ws.append([field["label"] for field in fields])
        for row in rows:
            ws.append([row.get(field["key"], "") for field in fields])
        self._format_sheet(ws)

    def _write_score_sheet(self, wb, name: str, fields: list[dict], rows: list[dict]):
        ws = wb.create_sheet(name)
        ws.append([*(field["label"] for field in fields), "总分", "分级"])
        for row in rows:
            answers = row.get("answers", {})
            ws.append([*(answers.get(field["key"], "") for field in fields), row.get("total", ""), row.get("level", "")])
        self._format_sheet(ws)

    def _format_sheet(self, ws):
        header_fill = PatternFill("solid", fgColor="0F766E")
        for cell in ws[1]:
            cell.font = Font(color="FFFFFF", bold=True)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 18 if col <= 6 else 26
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.auto_filter.ref = ws.dimensions


class PMVRequestHandler(BaseHTTPRequestHandler):
    store: PMVStore

    def log_message(self, fmt, *args):
        print(f"{self.address_string()} - {fmt % args}")

    def do_GET(self):
        path = urlparse(self.path).path
        try:
            if path == "/api/schema":
                self._json({"title": APP_TITLE, "schema": self.store.schema})
            elif path == "/api/records":
                self._json({"records": self.store.list_records()})
            elif path.startswith("/api/records/"):
                key = unquote(path.removeprefix("/api/records/"))
                record = self.store.get_record(key)
                if record is None:
                    self._json({"error": "记录不存在"}, HTTPStatus.NOT_FOUND)
                else:
                    self._json({"key": key, "record": record})
            elif path in ("", "/"):
                self._file(WEB_DIR / "index.html")
            else:
                self._file(WEB_DIR / path.lstrip("/"))
        except Exception as exc:
            self._json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            if path == "/api/records":
                payload = self._read_json()
                key = self.store.save_record(payload.get("record", {}), payload.get("previous_key"))
                self._json({"ok": True, "key": key})
            elif path == "/api/export":
                payload = self._read_json()
                export_path = self.store.export_records(payload.get("key"))
                self._download(export_path)
            else:
                self._json({"error": "接口不存在"}, HTTPStatus.NOT_FOUND)
        except ValueError as exc:
            self._json({"error": str(exc)}, HTTPStatus.BAD_REQUEST)
        except KeyError as exc:
            self._json({"error": str(exc)}, HTTPStatus.NOT_FOUND)
        except Exception as exc:
            self._json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            return {}
        return json.loads(self.rfile.read(length).decode("utf-8"))

    def _json(self, data: dict, status: HTTPStatus = HTTPStatus.OK):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _file(self, path: Path):
        resolved = path.resolve()
        if not str(resolved).startswith(str(WEB_DIR.resolve())) or not resolved.exists() or not resolved.is_file():
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        body = resolved.read_bytes()
        mime = mimetypes.guess_type(resolved.name)[0] or "application/octet-stream"
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", f"{mime}; charset=utf-8" if mime.startswith("text/") else mime)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _download(self, path: Path):
        body = path.read_bytes()
        filename = path.name.encode("utf-8").decode("latin-1", "ignore")
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def main():
    parser = argparse.ArgumentParser(description=APP_TITLE)
    parser.add_argument("--host", default="0.0.0.0")
    parser.add_argument("--port", default=8000, type=int)
    args = parser.parse_args()

    PMVRequestHandler.store = PMVStore()
    server = ThreadingHTTPServer((args.host, args.port), PMVRequestHandler)
    local = f"http://127.0.0.1:{args.port}"
    lan = f"http://{public_host()}:{args.port}"
    print(f"{APP_TITLE} Web版已启动")
    print(f"本机访问：{local}")
    print(f"同一局域网电脑/手机访问：{lan}")
    print("按 Ctrl+C 停止服务")
    server.serve_forever()


if __name__ == "__main__":
    main()
