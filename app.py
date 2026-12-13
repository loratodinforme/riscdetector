"""Веб-интерфейс RiskDetector (Flask).

Запуск:  python app.py   ->  http://127.0.0.1:5000
"""
import os
import secrets
from collections import OrderedDict
from io import BytesIO

import pandas as pd
from flask import Flask, abort, flash, redirect, render_template, request, send_file, url_for

from risk_core import (
    DataError, STATUS_BAD_DATA, STATUS_HIGH, STATUS_MID, STATUS_OK,
    build_excel, demo_dataframe, prepare_dataframe, read_table, summarize,
)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024  # 5 МБ
app.secret_key = secrets.token_hex(16)  # нужен только для flash-сообщений

MAX_ROWS = 20000
_REPORTS: "OrderedDict[str, bytes]" = OrderedDict()  # token -> final_report.xlsx
_MAX_STORED = 20

STATUS_CSS = {
    STATUS_OK: "ok", STATUS_MID: "mid", STATUS_HIGH: "high", STATUS_BAD_DATA: "nodata",
}


@app.template_filter("money")
def money(v):
    return "—" if v is None or pd.isna(v) else f"{v:,.0f}".replace(",", " ")


@app.template_filter("pct")
def pct(v, digits=1):
    return "—" if v is None or pd.isna(v) else f"{v * 100:.{digits}f}".replace(".", ",") + "%"


def _render_result(df: pd.DataFrame, source: str):
    if len(df) > MAX_ROWS:
        raise DataError(f"Слишком много строк (максимум {MAX_ROWS}).")
    df = prepare_dataframe(df)
    token = secrets.token_urlsafe(16)
    _REPORTS[token] = build_excel(df)
    while len(_REPORTS) > _MAX_STORED:
        _REPORTS.popitem(last=False)

    rows = df.to_dict("records")
    points = [
        {"name": str(r["Компания"]), "d": r["Закредитованность"], "r": r["ROA"], "s": STATUS_CSS[r["Статус_здоровья"]]}
        for r in rows if pd.notna(r["Закредитованность"])
    ]
    return render_template(
        "result.html", rows=rows, summary=summarize(df), token=token, source=source,
        points=points, status_css=STATUS_CSS,
        has_extra=[c for c in ("Оборотный_капитал", "Выручка") if c in df.columns],
        statuses=[STATUS_OK, STATUS_MID, STATUS_HIGH, STATUS_BAD_DATA],
    )


@app.get("/")
def index():
    return render_template("index.html")


@app.post("/analyze")
def analyze():
    f = request.files.get("file")
    if not f or not f.filename:
        flash("Выберите файл .xlsx или .csv.")
        return redirect(url_for("index"))
    try:
        df = read_table(f.stream, f.filename)
        return _render_result(df, f.filename)
    except DataError as e:
        flash(str(e))
        return redirect(url_for("index"))


@app.get("/demo")
def demo():
    return _render_result(demo_dataframe(), "демо-данные (companies.xlsx из проекта)")


@app.post("/check")
def check_one():
    """Экспресс-проверка одной компании по введённым вручную числам."""
    try:
        def num(name):
            raw = request.form.get(name, "").replace(" ", "").replace(",", ".")
            return float(raw)

        df = pd.DataFrame([{
            "Компания": request.form.get("name", "").strip()[:100] or "Без названия",
            "Активы": num("assets"), "Прибыль": num("profit"), "Обязательства": num("debt"),
        }])
    except ValueError:
        flash("Проверьте числа: активы, прибыль и обязательства должны быть числами.")
        return redirect(url_for("index"))
    try:
        return _render_result(df, "ручной ввод")
    except DataError as e:
        flash(str(e))
        return redirect(url_for("index"))


@app.get("/download/<token>")
def download(token):
    data = _REPORTS.get(token)
    if data is None:
        abort(404)
    return send_file(
        BytesIO(data), as_attachment=True, download_name="final_report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/template")
def template():
    buf = BytesIO()
    demo_dataframe().to_excel(buf, index=False)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name="companies.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.errorhandler(413)
def too_big(_):
    flash("Файл слишком большой (максимум 5 МБ).")
    return redirect(url_for("index"))


@app.errorhandler(404)
def not_found(_):
    return render_template("index.html"), 404



if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
