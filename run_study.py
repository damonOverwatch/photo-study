import argparse
import base64
import csv
from datetime import datetime, timezone
import hashlib
import json
import mimetypes
import os
from pathlib import Path
import sqlite3
import sys
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen


ROOT = Path(__file__).resolve().parent
PAYLOAD_VERSION = 1


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def read_local_keys(path):
    values = {}
    if path.is_file():
        for line in path.read_text(encoding="utf-8-sig").splitlines():
            if not line.strip() or line.lstrip().startswith("#"):
                continue
            name, separator, value = line.partition("=")
            if separator and name.strip():
                values[name.strip()] = value.strip()
    return values


def unique_object(items):
    result = {}
    for key, value in items:
        if key in result:
            raise ValueError(f"Duplicate response key: {key}")
        result[key] = value
    return result


def parse_scores(raw, question_ids):
    scores = json.loads(raw, object_pairs_hook=unique_object)
    if not isinstance(scores, dict) or scores.keys() != set(question_ids):
        raise ValueError("Response must contain exactly the configured question IDs")
    for question, score in scores.items():
        if type(score) is not int or not 1 <= score <= 7:
            raise ValueError(f"{question} must be an integer from 1 to 7")
    return scores


def image_input(path):
    mime = mimetypes.guess_type(path)[0]
    if mime not in {"image/jpeg", "image/png", "image/webp"}:
        raise ValueError(f"Expected JPEG, PNG or WebP: {path}")
    data = path.read_bytes()
    if not data:
        raise ValueError(f"Image is empty: {path}")
    encoded = base64.b64encode(data).decode("ascii")
    part = {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{encoded}"}}
    return part, hashlib.sha256(data).hexdigest()


def request_scores(model, key, content):
    body = {"model": model["model"], "messages": [{"role": "user", "content": content}]}
    endpoint = model["base_url"].rstrip("/") + "/chat/completions"
    request = Request(endpoint, data=json.dumps(body).encode("utf-8"), headers={
        "Authorization": f"Bearer {key}", "Content-Type": "application/json"
    })
    with urlopen(request, timeout=120) as response:
        result = json.load(response)
    choice = result["choices"][0]
    raw = choice["message"].get("content")
    return result.get("model"), result.get("id"), choice.get("finish_reason"), raw, result.get("usage") or {}


def evaluate(model, key, content, question_ids, mock):
    result = {"timestamp_utc": datetime.now(timezone.utc).isoformat()}
    try:
        if mock:
            raw = json.dumps({question: 1 + (index + len(model["name"])) % 7
                              for index, question in enumerate(question_ids)})
            returned_model, request_id, finish, usage = "mock", None, "stop", {}
        else:
            returned_model, request_id, finish, raw, usage = request_scores(model, key, content)
        result.update(returned_model=returned_model, request_id=request_id,
                      finish_reason=finish, raw=raw, usage=usage)
    except HTTPError as error:
        return dict(result, status="api_error", error=f"HTTP {error.code}")
    except (URLError, TimeoutError, ValueError, TypeError, KeyError, IndexError) as error:
        return dict(result, status="api_error", error=type(error).__name__)

    try:
        if finish != "stop":
            raise ValueError(f"Completion finish reason: {finish}")
        if not isinstance(raw, str):
            raise ValueError("Response contained no text")
        return dict(result, status="ok", scores=parse_scores(raw, question_ids))
    except ValueError as error:
        return dict(result, status="invalid_response", error=str(error))


def write_csv(path, header, rows):
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(header)
        writer.writerows(rows)


def write_workbook(path, tables, counts, models, questions, mock):
    try:
        from openpyxl import Workbook
        from openpyxl.chart import BarChart, Reference
        from openpyxl.chart.label import DataLabelList
        from openpyxl.chart.data_source import AxDataSource, StrData, StrRef, StrVal
        from openpyxl.formatting.rule import ColorScaleRule
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ModuleNotFoundError as error:
        if error.name != "openpyxl":
            raise
        print("Excel export skipped. Install dependencies with python -m pip install -r requirements.txt.",
              file=sys.stderr)
        return

    book = Workbook()
    dashboard = book.active
    dashboard.title = "Charts"
    dashboard.sheet_view.showGridLines = False
    dashboard["A1"] = "Photo pair ratings"
    dashboard["A1"].font = Font(bold=True, size=16, color="344559")
    dashboard["A2"] = ("Simulated scores" if mock else "API scores") +         " | Valid ratings only. Each photo pair contributes up to 10 ratings per model."

    dashboard.append([])
    dashboard["N4"] = "Model"
    dashboard["O4"] = "Black-and-white higher"
    dashboard["P4"] = "Tie"
    dashboard["Q4"] = "Color higher"
    largest_total = 0
    for row, model in enumerate(models, 5):
        name = model["name"]
        all_scores = [score for question in questions for score in counts.get((name, question), [])]
        largest_total = max(largest_total, len(all_scores))
        label = dashboard.cell(row, 14, name)
        label.data_type = "s"
        for column, total in enumerate(
            (sum(score < 4 for score in all_scores), all_scores.count(4),
             sum(score > 4 for score in all_scores)), 15
        ):
            dashboard.cell(row, column, total)

    chart = BarChart()
    chart.type = "bar"
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.title = "Rating direction by model (count)"
    chart.width = 25
    chart.height = max(10, 4 + 0.7 * len(models))
    chart.legend = None
    chart.x_axis.scaling.orientation = "maxMin"
    chart.x_axis.tickLblPos = "none"
    chart.y_axis.axPos = "b"
    chart.y_axis.crosses = "max"
    data_end = len(models) + 4
    # Reserve a transparent segment after each bar so Excel can place its text
    # beside the colored segments, including when the last score category is zero.
    label_padding = max(1, largest_total * 0.55)
    for row in range(5, data_end + 1):
        dashboard.cell(row, 18, label_padding)
    chart.add_data(Reference(dashboard, min_col=15, max_col=17, min_row=4, max_row=data_end),
                   titles_from_data=True)
    chart.add_data(Reference(dashboard, min_col=18, min_row=5, max_row=data_end))
    category_range = Reference(dashboard, min_col=14, min_row=5, max_row=data_end)
    labels = [StrVal(idx=index, v=model["name"]) for index, model in enumerate(models)]
    categories = AxDataSource(strRef=StrRef(f=str(category_range),
                                           strCache=StrData(ptCount=len(labels), pt=labels)))
    for series, color in zip(chart.series, ("64748B", "D8DEE7", "0E8074")):
        series.cat = categories
        series.graphicalProperties.solidFill = color
        series.graphicalProperties.line.noFill = True
    label_series = chart.series[-1]
    label_series.cat = categories
    label_series.graphicalProperties.noFill = True
    label_series.graphicalProperties.line.noFill = True
    label_series.dLbls = DataLabelList(dLblPos="ctr", showCatName=True, showVal=False,
                                      showSerName=False, showLegendKey=False)
    for address, text, color in (
        ("A3", "Black-and-white higher", "64748B"),
        ("D3", "Tie", "8995A6"),
        ("F3", "Color higher", "0E8074"),
    ):
        cell = dashboard[address]
        cell.value = "? " + text
        cell.font = Font(bold=True, color=color)
    dashboard.add_chart(chart, "A4")

    heatmap_row = 6 + int(chart.height * 2)
    dashboard.cell(heatmap_row, 1, "Average score by model and question (1 to 7)").font = Font(bold=True)
    dashboard.cell(heatmap_row + 1, 1, "1?3: black-and-white higher   4: tie   5?7: color higher   Blank: no usable scores")
    header_row = heatmap_row + 2
    for column, value in enumerate(("Model", *questions), 1):
        cell = dashboard.cell(header_row, column, value)
        cell.data_type = "s"
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="344559")
    for row, model in enumerate(models, header_row + 1):
        name = model["name"]
        dashboard.cell(row, 1, name).data_type = "s"
        for column, question in enumerate(questions, 2):
            scores = counts.get((name, question), [])
            if scores:
                cell = dashboard.cell(row, column, sum(scores) / len(scores))
                cell.number_format = "0.0"
    heatmap_end = get_column_letter(len(questions) + 1)
    dashboard.conditional_formatting.add(
        f"B{header_row + 1}:{heatmap_end}{header_row + len(models)}",
        ColorScaleRule(start_type="num", start_value=1, start_color="8190A6",
                       mid_type="num", mid_value=4, mid_color="F4F6F8",
                       end_type="num", end_value=7, end_color="4DB8A8"),
    )
    for column, width in (("A", 29), ("N", 28), ("O", 26), ("P", 12), ("Q", 18)):
        dashboard.column_dimensions[column].width = width

    for title, header, rows in tables:
        sheet = book.create_sheet(title)
        sheet.append(header)
        widths = [len(label) for label in header]
        for row in rows:
            sheet.append(row)
            for column, (cell, value) in enumerate(zip(sheet[sheet.max_row], row)):
                if isinstance(value, str):
                    cell.data_type = "s"
                    width = sum(2 if ord(char) > 0xFF else 1 for char in value)
                    widths[column] = max(widths[column], width)
        for column, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(column)].width = min(width + 4, 64)
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="344559")
            cell.alignment = Alignment(vertical="center")
        sheet.row_dimensions[1].height = 22
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
    book.save(path)


def export_results(directory, records, models, questions, pair_count):
    rows = []
    counts = {}
    for record in records:
        for question, score in record.get("scores", {}).items():
            rows.append((record["pair_id"], record["model_name"], record["model_id"],
                         record.get("returned_model"), question, score))
            counts.setdefault((record["model_name"], question), []).append(score)
    score_header = ["pair_id", "model_name", "model_id", "returned_model", "question_id", "score"]
    write_csv(directory / "scores.csv", score_header, rows)
    summary = []
    for model in models:
        for question, text in questions.items():
            scores = counts.get((model["name"], question), [])
            summary.append((model["name"], question, text, pair_count, len(scores),
                            sum(score < 4 for score in scores), scores.count(4),
                            sum(score > 4 for score in scores),
                            *(scores.count(value) for value in range(1, 8))))
    summary_header = ["model_name", "question_id", "question", "n_expected", "n_valid",
                      "bw_higher", "tie", "color_higher", *(f"score_{n}" for n in range(1, 8))]
    write_csv(directory / "summary.csv", summary_header, summary)
    with (directory / "results.jsonl").open("w", encoding="utf-8") as stream:
        for record in records:
            stream.write(json.dumps(record, ensure_ascii=False) + "\n")
    status_header = ["pair_id", "model_name", "model_id", "returned_model", "status",
                     "error", "mock", "prompt_tokens", "completion_tokens", "total_tokens"]
    statuses = [tuple(record.get(field, record.get("usage", {}).get(field)) for field in status_header) for record in records]
    write_workbook(directory / "results.xlsx", [
        ("Model Summary", summary_header, summary),
        ("Question Scores", score_header, rows),
        ("Run Status", status_header, statuses),
    ], counts, models, questions, records[0]["mock"])


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--pairs", type=Path, default=ROOT / "pairs.csv")
    parser.add_argument("--models", type=Path, default=ROOT / "models.json")
    parser.add_argument("--questionnaire", type=Path, default=ROOT / "questionnaire.json")
    parser.add_argument("--out", type=Path)
    parser.add_argument("--mock", action="store_true")
    args = parser.parse_args()

    questionnaire = read_json(args.questionnaire)
    questions = questionnaire["questions"]
    expected_ids = {f"Q{index:02}" for index in range(1, 11)}
    if questions.keys() != expected_ids or set(questionnaire["scale"]) != set("1234567"):
        parser.error("Questionnaire must define Q01–Q10 and scale anchors 1–7")

    models = read_json(args.models)
    names = [model["name"] for model in models]
    if not names or len(names) != len(set(names)):
        parser.error("Provide at least one model with a unique name")
    local_keys = {} if args.mock else read_local_keys(ROOT / ".env")
    keys = {}
    for model in models:
        variable = model["key_env"]
        keys[model["name"]] = os.environ.get(variable) or local_keys.get(variable)
    missing = [model["key_env"] for model in models if not keys[model["name"]]]
    if missing and not args.mock:
        parser.error("Missing environment variables: " + ", ".join(missing))
    with args.pairs.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        if not {"pair_id", "bw_path", "color_path"}.issubset(reader.fieldnames or []):
            parser.error("pairs.csv requires pair_id,bw_path,color_path")
        pairs = list(reader)
    ids = [pair["pair_id"] for pair in pairs]
    if not ids or not all(ids) or len(ids) != len(set(ids)):
        parser.error("Provide at least one pair with a unique nonempty pair_id")

    directory = args.out or ROOT / ("mock-results" if args.mock else "results")
    directory.mkdir(parents=True, exist_ok=True)
    prompt = (
        questionnaire["perspective"] + "\nA 是黑白版，B 是彩色版。\n"
        "量表：" + json.dumps(questionnaire["scale"], ensure_ascii=False) + "\n"
        "题目：" + json.dumps(questions, ensure_ascii=False) + "\n"
        "只返回一个 JSON 对象，键为全部题号，值为 1 至 7 的整数。"
        "不要输出解释或 Markdown。"
    )
    records = []
    with sqlite3.connect(directory / "checkpoint.sqlite3") as database:
        database.execute("CREATE TABLE IF NOT EXISTS results (key TEXT PRIMARY KEY, record TEXT)")
        for pair in pairs:
            paths = [args.pairs.parent / pair[column] for column in ("bw_path", "color_path")]
            parts = [{"type": "text", "text": prompt}]
            hashes = []
            for label, path in zip(("A", "B"), paths):
                image, digest = image_input(path)
                parts.extend([{"type": "text", "text": label}, image])
                hashes.append(digest)
            for model in models:
                metadata = {
                    "pair_id": pair["pair_id"], "model_name": model["name"],
                    "model_id": model["model"], "base_url": model["base_url"],
                    "questionnaire_version": questionnaire["version"], "order": "bw,color",
                    "bw_sha256": hashes[0], "color_sha256": hashes[1], "mock": args.mock,
                    "prompt_sha256": hashlib.sha256(prompt.encode("utf-8")).hexdigest(),
                    "payload_version": PAYLOAD_VERSION,
                }
                signature = json.dumps(metadata, sort_keys=True)
                saved = database.execute("SELECT record FROM results WHERE key=?", (signature,)).fetchone()
                record = json.loads(saved[0]) if saved else None
                if record is None or record["status"] != "ok":
                    record = metadata | evaluate(model, keys[model["name"]], parts, questions, args.mock)
                    database.execute("INSERT OR REPLACE INTO results VALUES (?, ?)",
                                     (signature, json.dumps(record, ensure_ascii=False)))
                    database.commit()
                records.append(record)
                print(f'{pair["pair_id"]} / {model["name"]}: {record["status"]}', flush=True)
    export_results(directory, records, models, questions, len(pairs))
    return int(any(record["status"] != "ok" for record in records))


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (OSError, ValueError, KeyError, TypeError) as error:
        sys.exit(f"Input/output error: {error}")
