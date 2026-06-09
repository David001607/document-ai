from __future__ import annotations

import csv
import datetime as dt
import html
import io
import json
import math
import re
import tempfile
import unicodedata
from collections import Counter
from pathlib import Path
from typing import Any
from urllib import error, request

from flask import Flask, jsonify, render_template, request as flask_request, send_file
from openpyxl import load_workbook
from pypdf import PdfReader
from werkzeug.utils import secure_filename


BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
MAX_UPLOAD_MB = 10
MAX_FILE_SIZE = MAX_UPLOAD_MB * 1024 * 1024
ALLOWED_EXTENSIONS = {"pdf", "txt", "csv", "xlsx"}
OLLAMA_URL = "http://localhost:11434"
OLLAMA_MODEL = "llama3.2:3b"
APP_VERSION = "v1.5"
STOP_WORDS = {
    "de", "la", "el", "los", "las", "y", "a", "en", "que", "del", "se", "por", "con", "para",
    "una", "un", "al", "es", "su", "sus", "como", "más", "mas", "o", "si", "sin", "entre",
    "sobre", "este", "esta", "estos", "estas", "desde", "hasta", "pero", "porque", "también",
    "tambien", "cuando", "donde", "archivo", "documento", "datos", "valor", "valores", "fila",
    "filas", "columna", "columnas", "tabla", "texto", "pagina", "página", "linea", "línea",
    "tipo", "total", "nombre", "size", "that", "with", "from", "into", "your", "have",
}


app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_FILE_SIZE
UPLOAD_DIR.mkdir(exist_ok=True)


def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def format_size(size_bytes: int) -> str:
    units = ["B", "KB", "MB", "GB"]
    size = float(size_bytes)
    for unit in units:
        if size < 1024 or unit == units[-1]:
            return f"{size:.1f} {unit}"
        size /= 1024
    return f"{size_bytes} B"


def clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def extract_key_sentences(text: str, limit: int = 3) -> str:
    normalized = clean_text(text)
    if not normalized:
        return "No se encontró contenido suficiente para resumir."

    sentences = re.split(r"(?<=[.!?])\s+", normalized)
    scored: list[tuple[int, str]] = []

    for sentence in sentences:
        stripped = sentence.strip()
        if len(stripped) < 40:
            continue
        score = len(stripped)
        if re.search(r"\d", stripped):
            score += 20
        if any(keyword in stripped.lower() for keyword in ("conclus", "result", "total", "objet", "resumen")):
            score += 25
        scored.append((score, stripped))

    if not scored:
        fallback = normalized[:350]
        return fallback if len(normalized) <= 350 else f"{fallback}..."

    top_sentences = [sentence for _, sentence in sorted(scored, reverse=True)[:limit]]
    return " ".join(top_sentences)


def summarize_table(headers: list[str], rows: list[list[Any]]) -> str:
    row_count = len(rows)
    empty_cells = 0
    sample_rows = rows[:5]

    for row in rows:
        empty_cells += sum(1 for cell in row if cell in (None, ""))

    parts = [
        f"Columnas detectadas: {len(headers)}.",
        f"Filas analizadas: {row_count}.",
        f"Celdas vacías estimadas: {empty_cells}.",
    ]

    if headers:
        parts.append(f"Encabezados: {', '.join(headers[:10])}.")

    if sample_rows:
        preview = " | ".join(", ".join(str(cell) for cell in row[:5]) for row in sample_rows[:3])
        parts.append(f"Primeras filas: {preview}.")

    return " ".join(parts)


def normalize_header(header: str) -> str:
    return re.sub(r"\s+", " ", header.strip().lower())


def looks_like_date_string(value: str) -> bool:
    stripped = value.strip()
    if not stripped:
        return False

    date_patterns = (
        r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$",
        r"^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$",
        r"^\d{1,2}\s+[A-Za-z]{3,12}\s+\d{2,4}$",
    )
    return any(re.match(pattern, stripped) for pattern in date_patterns)


def is_date_value(value: Any) -> bool:
    if isinstance(value, dt.datetime):
        return True
    if isinstance(value, dt.date):
        return True
    if isinstance(value, str):
        return looks_like_date_string(value)
    return False


def is_numeric_value(value: Any) -> bool:
    if isinstance(value, bool) or value is None or is_date_value(value):
        return False
    if isinstance(value, (int, float)):
        return not isinstance(value, float) or math.isfinite(value)
    if isinstance(value, str):
        cleaned = value.strip().replace(",", "")
        if not cleaned:
            return False
        try:
            parsed = float(cleaned)
            return math.isfinite(parsed)
        except ValueError:
            return False
    return False


def to_float(value: Any) -> float | None:
    if not is_numeric_value(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = str(value).strip().replace(",", "")
    return float(cleaned)


def stringify_cell(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, dt.date):
        return value.isoformat()
    return str(value).strip()


def mean(values: list[float]) -> float:
    return sum(values) / len(values) if values else 0.0


def normalize_text_token(value: str) -> str:
    normalized = unicodedata.normalize("NFKD", value.lower())
    return "".join(char for char in normalized if not unicodedata.combining(char))


def format_datetime(value: str | dt.datetime | None = None) -> str:
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, str) and value.strip():
        return value
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def extract_keywords(text: str, limit: int = 8) -> list[str]:
    words = re.findall(r"[A-Za-zÁÉÍÓÚáéíóúÑñ0-9]{4,}", text)
    counter: Counter[str] = Counter()

    for word in words:
        normalized = normalize_text_token(word)
        if normalized in STOP_WORDS or normalized.isdigit():
            continue
        counter[normalized] += 1

    return [word for word, _count in counter.most_common(limit)]


def parse_date_candidate(value: Any) -> dt.datetime | None:
    if isinstance(value, dt.datetime):
        return value
    if isinstance(value, dt.date):
        return dt.datetime.combine(value, dt.time.min)
    if not isinstance(value, str):
        return None

    stripped = value.strip()
    if not stripped:
        return None

    patterns = ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y", "%d/%m/%y", "%d-%m-%y")
    for pattern in patterns:
        try:
            return dt.datetime.strptime(stripped, pattern)
        except ValueError:
            continue
    return None


def choose_primary_numeric_column(visual_analysis: dict[str, Any]) -> str | None:
    default_selection = visual_analysis.get("default_selection") or {}
    if default_selection.get("y_axis"):
        return str(default_selection["y_axis"])

    numeric_columns = visual_analysis.get("numeric_columns") or []
    if not numeric_columns:
        return None

    preferred = next((column for column in numeric_columns if column.get("preferred")), numeric_columns[0])
    return str(preferred.get("name", "")).strip() or None


def choose_primary_categorical_column(visual_analysis: dict[str, Any]) -> str | None:
    default_selection = visual_analysis.get("default_selection") or {}
    if default_selection.get("x_axis"):
        return str(default_selection["x_axis"])

    categorical_columns = visual_analysis.get("categorical_columns") or []
    if not categorical_columns:
        return None

    preferred = next((column for column in categorical_columns if column.get("preferred")), categorical_columns[0])
    return str(preferred.get("name", "")).strip() or None


def aggregate_chart_points(records: list[dict[str, Any]], x_axis: str, y_axis: str, limit: int = 8) -> list[dict[str, Any]]:
    grouped: dict[str, float] = {}
    for record in records:
        x_value = str(record.get(x_axis, "")).strip()
        y_value = to_float(record.get(y_axis))
        if not x_value or y_value is None:
            continue
        grouped[x_value] = grouped.get(x_value, 0.0) + y_value

    sorted_points = sorted(grouped.items(), key=lambda item: item[1], reverse=True)[:limit]
    return [{"label": label, "value": round(value, 4)} for label, value in sorted_points]


def build_table_trend(search_entries: list[dict[str, Any]], numeric_column: str | None) -> str:
    if not numeric_column or not search_entries:
        return "No se detectó una serie temporal suficiente para estimar tendencias."

    dated_rows: list[tuple[dt.datetime, float]] = []
    for entry in search_entries[:500]:
        values = entry.get("values") or {}
        numeric_value = to_float(values.get(numeric_column))
        if numeric_value is None:
            continue
        for key, raw_value in values.items():
            header_name = normalize_header(str(key))
            parsed_date = parse_date_candidate(raw_value)
            if parsed_date and any(token in header_name for token in ("fecha", "date", "periodo", "mes", "ano", "año")):
                dated_rows.append((parsed_date, numeric_value))
                break

    if len(dated_rows) < 3:
        return "No se detectó una serie temporal suficiente para estimar tendencias."

    dated_rows.sort(key=lambda item: item[0])
    first_value = dated_rows[0][1]
    last_value = dated_rows[-1][1]
    if first_value == 0:
        return "La serie temporal existe, pero el punto inicial es cero y no permite calcular variación relativa fiable."

    change = ((last_value - first_value) / abs(first_value)) * 100
    direction = "creciente" if change > 4 else "descendente" if change < -4 else "estable"
    return (
        f"Tendencia {direction} en {numeric_column}: variación aproximada del {round(change, 2)}% "
        f"entre {dated_rows[0][0].strftime('%Y-%m-%d')} y {dated_rows[-1][0].strftime('%Y-%m-%d')}."
    )


def build_table_insights(data: dict[str, Any]) -> dict[str, Any]:
    visual_analysis = data.get("visual_analysis") or {}
    headers = [str(header) for header in data.get("table_headers") or [] if str(header).strip()]
    records = visual_analysis.get("records") or []
    numeric_columns = visual_analysis.get("numeric_columns") or []
    search_entries = data.get("search_entries") or []
    x_axis = choose_primary_categorical_column(visual_analysis)
    y_axis = choose_primary_numeric_column(visual_analysis)
    top_points = aggregate_chart_points(records, x_axis, y_axis) if x_axis and y_axis else []
    main_numeric = next((column for column in numeric_columns if column.get("name") == y_axis), numeric_columns[0] if numeric_columns else {})
    main_stats = main_numeric.get("stats") or {}

    totals = [
        f"{column.get('name')}: total {format_number_for_report((column.get('stats') or {}).get('sum', 0))}"
        for column in numeric_columns[:5]
    ]
    maxima_minima = [
        (
            f"{column.get('name')}: máximo {format_number_for_report((column.get('stats') or {}).get('max', 0))}, "
            f"mínimo {format_number_for_report((column.get('stats') or {}).get('min', 0))}"
        )
        for column in numeric_columns[:5]
    ]

    product_label = "Productos más vendidos" if x_axis and "producto" in normalize_header(x_axis) else "Categorías destacadas"
    findings = []
    if top_points:
        best = top_points[0]
        findings.append(
            f"{product_label[:-1] if product_label.endswith('s') else product_label}: "
            f"{best['label']} lidera con {format_number_for_report(best['value'])}."
        )
    if y_axis and main_stats:
        findings.append(
            f"La métrica principal {y_axis} suma {format_number_for_report(main_stats.get('sum', 0))} "
            f"y alcanza un máximo de {format_number_for_report(main_stats.get('max', 0))}."
        )

    recommendations = []
    if top_points:
        recommendations.append(
            f"Priorizar seguimiento sobre {top_points[0]['label']} y comparar su peso frente al resto de categorías."
        )
    if len(numeric_columns) > 1:
        recommendations.append("Cruzar las columnas numéricas principales para detectar márgenes, costes o desvíos.")
    recommendations.append("Revisar outliers en los máximos y mínimos antes de tomar decisiones operativas.")

    relevant_values = [
        f"{point['label']}: {format_number_for_report(point['value'])}"
        for point in top_points[:6]
    ]
    if not relevant_values:
        relevant_values = [str((entry.get("text") or "")[:180]) for entry in search_entries[:5] if entry.get("text")]

    return {
        "columns": headers,
        "rows_analyzed": len(search_entries) or int(data.get("approx_count", 0) or 0),
        "product_label": product_label,
        "top_points": top_points,
        "maxima_minima": maxima_minima,
        "totals": totals,
        "trend": build_table_trend(search_entries, y_axis),
        "relevant_values": relevant_values,
        "findings": findings,
        "recommendations": recommendations,
    }


def build_text_insights(data: dict[str, Any]) -> dict[str, Any]:
    content = str(data.get("content") or data.get("raw_text") or data.get("preview") or "")
    summary = str(data.get("summary") or "").strip()
    keywords = extract_keywords(content, limit=8)
    topics = keywords[:4]
    findings = []
    if summary:
        findings.append(summary)
    if topics:
        findings.append(f"Temas dominantes detectados: {', '.join(topics)}.")

    recommendations = []
    if topics:
        recommendations.append(f"Profundizar en las secciones relacionadas con {topics[0]}.")
    recommendations.append("Validar manualmente los fragmentos más relevantes antes de compartir conclusiones externas.")

    relevant_values = [str(entry.get("text", ""))[:220] for entry in (data.get("search_entries") or [])[:5] if entry.get("text")]

    return {
        "topics": topics,
        "keywords": keywords,
        "executive_summary": summary or extract_key_sentences(content, limit=2),
        "relevant_values": relevant_values,
        "findings": findings,
        "recommendations": recommendations,
    }


def format_number_for_report(value: Any) -> str:
    number = to_float(value)
    if number is None:
        return str(value)
    return f"{number:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def build_report_model(document_data: dict[str, Any], chart_data: dict[str, Any] | None = None) -> dict[str, Any]:
    file_type = str(document_data.get("type", "")).upper()
    chart_data = chart_data or {}
    summary_source = str(document_data.get("summary_source") or "local")
    general_stats = [
        f"{document_data.get('approx_count_label', 'Elementos')}: {document_data.get('approx_count', 'N/D')}",
        f"Tamaño: {document_data.get('size_human', 'N/D')}",
        f"Tipo: {file_type}",
    ]

    report: dict[str, Any] = {
        "app_name": "Document AI Local",
        "version": APP_VERSION,
        "metadata": {
            "name": document_data.get("name", "Documento"),
            "analyzed_at": format_datetime(document_data.get("analyzed_at")),
            "type": file_type,
            "size": document_data.get("size_human", "N/D"),
        },
        "summary": {
            "ai_summary": str(document_data.get("summary") or "").strip(),
            "summary_source": summary_source,
            "stats": general_stats,
        },
        "data": {
            "columns": [str(column) for column in document_data.get("table_headers") or [] if str(column).strip()],
            "rows_analyzed": int(document_data.get("approx_count", 0) or 0),
            "relevant_values": [],
        },
        "charts": {
            "type": str(chart_data.get("type") or "").lower(),
            "meta": str(chart_data.get("meta") or "").strip(),
            "svg": str(chart_data.get("svg") or "").strip(),
            "series": chart_data.get("series") or [],
        },
        "conclusions": {
            "findings": [],
            "recommendations": [],
        },
    }

    if file_type in {"CSV", "XLSX"}:
        table_insights = build_table_insights(document_data)
        report["summary"]["stats"].extend(table_insights["totals"][:3])
        report["data"].update(
            {
                "columns": table_insights["columns"],
                "rows_analyzed": table_insights["rows_analyzed"],
                "relevant_values": table_insights["relevant_values"],
                "table_insights": table_insights,
            }
        )
        report["conclusions"]["findings"].extend(table_insights["findings"])
        report["conclusions"]["findings"].append(table_insights["trend"])
        report["conclusions"]["recommendations"].extend(table_insights["recommendations"])
    else:
        text_insights = build_text_insights(document_data)
        report["summary"].update(
            {
                "topics": text_insights["topics"],
                "keywords": text_insights["keywords"],
                "executive_summary": text_insights["executive_summary"],
            }
        )
        report["data"]["relevant_values"] = text_insights["relevant_values"]
        report["conclusions"]["findings"].extend(text_insights["findings"])
        report["conclusions"]["recommendations"].extend(text_insights["recommendations"])

    if report["charts"]["series"] and not report["data"]["relevant_values"]:
        report["data"]["relevant_values"] = [
            f"{point.get('label', 'Dato')}: {format_number_for_report(point.get('value', 0))}"
            for point in report["charts"]["series"][:6]
        ]

    return report


def render_report_txt(report: dict[str, Any]) -> str:
    metadata = report["metadata"]
    summary = report["summary"]
    data = report["data"]
    conclusions = report["conclusions"]
    lines = [
        f"{report['app_name']} {report['version']}",
        "=" * 72,
        "",
        "CABECERA",
        f"- Nombre del archivo: {metadata['name']}",
        f"- Fecha y hora del análisis: {metadata['analyzed_at']}",
        f"- Tipo de archivo: {metadata['type']}",
        f"- Tamaño: {metadata['size']}",
        "",
        "RESUMEN",
        f"- Resumen generado por IA/local: {summary.get('ai_summary') or 'No disponible.'}",
    ]
    for item in summary.get("stats", []):
        lines.append(f"- {item}")

    lines.extend(["", "DATOS"])
    if data.get("columns"):
        lines.append(f"- Columnas detectadas: {', '.join(data['columns'])}")
    lines.append(f"- Filas analizadas: {data.get('rows_analyzed', 'N/D')}")
    for value in data.get("relevant_values", []):
        lines.append(f"- Valor relevante: {value}")

    table_insights = data.get("table_insights") or {}
    if table_insights:
        lines.append(f"- {table_insights.get('product_label', 'Categorías')}:")
        for point in table_insights.get("top_points", [])[:5]:
            lines.append(f"  {point['label']}: {format_number_for_report(point['value'])}")
        for item in table_insights.get("maxima_minima", []):
            lines.append(f"- {item}")
        for item in table_insights.get("totals", []):
            lines.append(f"- {item}")
        lines.append(f"- Tendencias detectadas: {table_insights.get('trend')}")
    else:
        if summary.get("topics"):
            lines.append(f"- Temas principales: {', '.join(summary['topics'])}")
        if summary.get("keywords"):
            lines.append(f"- Palabras clave: {', '.join(summary['keywords'])}")
        if summary.get("executive_summary"):
            lines.append(f"- Resumen ejecutivo: {summary['executive_summary']}")

    lines.extend(["", "GRAFICOS"])
    if report["charts"].get("series"):
        lines.append(f"- Exportación del gráfico actual ({report['charts'].get('type') or 'visual'}):")
        for point in report["charts"]["series"][:8]:
            lines.append(f"  {point.get('label', 'Dato')}: {format_number_for_report(point.get('value', 0))}")
        if report["charts"].get("meta"):
            lines.append(f"- Contexto: {report['charts']['meta']}")
    else:
        lines.append("- No hay gráficos disponibles para este informe.")

    lines.extend(["", "CONCLUSIONES"])
    for finding in conclusions.get("findings", []):
        lines.append(f"- Hallazgo: {finding}")
    for recommendation in conclusions.get("recommendations", []):
        lines.append(f"- Recomendación: {recommendation}")

    return "\n".join(lines)


def render_report_html(report: dict[str, Any]) -> str:
    metadata = report["metadata"]
    summary = report["summary"]
    data = report["data"]
    conclusions = report["conclusions"]
    chart_svg = report["charts"].get("svg") if report["charts"].get("svg") else ""
    stats_html = "".join(f"<li>{html.escape(item)}</li>" for item in summary.get("stats", []))
    columns_html = "".join(f"<span class='pill'>{html.escape(column)}</span>" for column in data.get("columns", []))
    values_html = "".join(f"<li>{html.escape(value)}</li>" for value in data.get("relevant_values", []))
    findings_html = "".join(f"<li>{html.escape(item)}</li>" for item in conclusions.get("findings", []))
    recommendations_html = "".join(f"<li>{html.escape(item)}</li>" for item in conclusions.get("recommendations", []))
    series_html = "".join(
        f"<li><strong>{html.escape(str(point.get('label', 'Dato')))}</strong>: {html.escape(format_number_for_report(point.get('value', 0)))}</li>"
        for point in report["charts"].get("series", [])[:8]
    )

    table_block = ""
    if data.get("table_insights"):
        insights = data["table_insights"]
        top_points_html = "".join(
            f"<li><strong>{html.escape(point['label'])}</strong>: {html.escape(format_number_for_report(point['value']))}</li>"
            for point in insights.get("top_points", [])[:8]
        )
        maxima_html = "".join(f"<li>{html.escape(item)}</li>" for item in insights.get("maxima_minima", []))
        totals_html = "".join(f"<li>{html.escape(item)}</li>" for item in insights.get("totals", []))
        table_block = f"""
        <section class="section">
          <h2>Datos tabulares</h2>
          <div class="grid two">
            <div class="card"><h3>{html.escape(insights.get('product_label', 'Categorías destacadas'))}</h3><ul>{top_points_html}</ul></div>
            <div class="card"><h3>Tendencias detectadas</h3><p>{html.escape(insights.get('trend', ''))}</p></div>
            <div class="card"><h3>Máximos y mínimos</h3><ul>{maxima_html}</ul></div>
            <div class="card"><h3>Totales</h3><ul>{totals_html}</ul></div>
          </div>
        </section>
        """
    else:
        topics = ", ".join(summary.get("topics", [])) or "No detectados"
        keywords = ", ".join(summary.get("keywords", [])) or "No detectadas"
        table_block = f"""
        <section class="section">
          <h2>Análisis textual</h2>
          <div class="grid two">
            <div class="card"><h3>Temas principales</h3><p>{html.escape(topics)}</p></div>
            <div class="card"><h3>Palabras clave</h3><p>{html.escape(keywords)}</p></div>
          </div>
          <div class="card"><h3>Resumen ejecutivo</h3><p>{html.escape(summary.get('executive_summary', ''))}</p></div>
        </section>
        """

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Informe {html.escape(metadata['name'])}</title>
  <style>
    :root {{
      --bg: #f4f7fb;
      --ink: #10203a;
      --muted: #5e6e87;
      --panel: #ffffff;
      --line: #d5e0ef;
      --brand: #2d5bff;
      --brand-2: #14a0ff;
      --accent: #0f7b6c;
    }}
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; font-family: Aptos, Segoe UI, sans-serif; color: var(--ink); background: linear-gradient(180deg, #edf3fb, #f7f9fc 32%, #eef4fa); }}
    .report {{ width: min(1100px, calc(100% - 48px)); margin: 24px auto 40px; }}
    .cover {{
      padding: 36px; border-radius: 28px; color: white;
      background: linear-gradient(135deg, #15346f, #2d5bff 58%, #14a0ff);
      box-shadow: 0 24px 70px rgba(20, 46, 95, 0.18);
    }}
    .logo {{ display: inline-flex; align-items: center; gap: 12px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; }}
    .logo-mark {{ width: 38px; height: 38px; border-radius: 12px; background: rgba(255,255,255,.18); display: inline-flex; align-items: center; justify-content: center; border: 1px solid rgba(255,255,255,.28); }}
    .cover h1 {{ margin: 18px 0 10px; font-size: clamp(2.1rem, 4vw, 3.4rem); }}
    .cover p {{ margin: 6px 0; max-width: 62ch; color: rgba(255,255,255,.86); }}
    .meta-grid, .grid.two {{ display: grid; gap: 16px; grid-template-columns: repeat(2, minmax(0,1fr)); }}
    .section {{ margin-top: 22px; padding: 28px; border-radius: 24px; background: var(--panel); box-shadow: 0 14px 42px rgba(18, 33, 64, 0.08); }}
    .section h2 {{ margin: 0 0 18px; }}
    .card {{ padding: 18px; border-radius: 20px; border: 1px solid var(--line); background: #fbfdff; }}
    .card h3 {{ margin-top: 0; }}
    .pill {{ display: inline-flex; margin: 0 10px 10px 0; padding: 8px 12px; border-radius: 999px; background: #eaf2ff; color: #1741aa; font-size: .92rem; }}
    ul {{ margin: 0; padding-left: 18px; line-height: 1.7; }}
    p {{ line-height: 1.75; }}
    .chart-frame {{ margin-top: 14px; padding: 18px; border-radius: 22px; border: 1px solid var(--line); background: linear-gradient(180deg, #f9fbff, #f4f8fd); overflow: auto; }}
    .chart-frame svg {{ width: 100%; height: auto; min-width: 720px; }}
    .meta-item strong {{ display:block; font-size:.8rem; color: var(--muted); text-transform: uppercase; letter-spacing: .08em; }}
    .meta-item span {{ display:block; margin-top:6px; font-weight:700; }}
    @media print {{ body {{ background: white; }} .report {{ width: 100%; margin: 0; }} .section, .cover {{ box-shadow: none; }} }}
    @media (max-width: 760px) {{ .report {{ width: calc(100% - 24px); }} .meta-grid, .grid.two {{ grid-template-columns: 1fr; }} }}
  </style>
</head>
<body>
  <div class="report">
    <section class="cover">
      <div class="logo"><span class="logo-mark">DA</span> Document AI Local</div>
      <h1>Informe de análisis</h1>
      <p>Reporte profesional descargable con resumen, datos relevantes, visualizaciones y conclusiones automáticas.</p>
      <p>Versión {html.escape(report['version'])}</p>
    </section>

    <section class="section">
      <h2>Cabecera</h2>
      <div class="meta-grid">
        <div class="meta-item"><strong>Nombre del archivo</strong><span>{html.escape(metadata['name'])}</span></div>
        <div class="meta-item"><strong>Fecha y hora del análisis</strong><span>{html.escape(metadata['analyzed_at'])}</span></div>
        <div class="meta-item"><strong>Tipo de archivo</strong><span>{html.escape(metadata['type'])}</span></div>
        <div class="meta-item"><strong>Tamaño</strong><span>{html.escape(metadata['size'])}</span></div>
      </div>
    </section>

    <section class="section">
      <h2>Resumen</h2>
      <div class="card"><h3>Resumen generado</h3><p>{html.escape(summary.get('ai_summary') or 'No disponible.')}</p></div>
      <div class="card" style="margin-top:16px"><h3>Estadísticas principales</h3><ul>{stats_html}</ul></div>
    </section>

    <section class="section">
      <h2>Datos</h2>
      <div class="card"><h3>Columnas detectadas</h3><div>{columns_html or '<p>No aplica para este tipo de archivo.</p>'}</div></div>
      <div class="grid two" style="margin-top:16px">
        <div class="card"><h3>Filas analizadas</h3><p>{data.get('rows_analyzed', 'N/D')}</p></div>
        <div class="card"><h3>Valores relevantes</h3><ul>{values_html or '<li>No se detectaron valores destacados.</li>'}</ul></div>
      </div>
    </section>

    {table_block}

    <section class="section">
      <h2>Gráficos</h2>
      <div class="card"><h3>Exportación del gráfico actual</h3><p>{html.escape(report['charts'].get('meta') or 'Sin contexto adicional.')}</p></div>
      <div class="chart-frame">{chart_svg if chart_svg else '<p>No hay un gráfico disponible para este informe.</p>'}</div>
      <div class="card" style="margin-top:16px"><h3>Serie exportada</h3><ul>{series_html or '<li>No hay serie disponible.</li>'}</ul></div>
    </section>

    <section class="section">
      <h2>Conclusiones</h2>
      <div class="grid two">
        <div class="card"><h3>Hallazgos importantes</h3><ul>{findings_html}</ul></div>
        <div class="card"><h3>Recomendaciones automáticas</h3><ul>{recommendations_html}</ul></div>
      </div>
    </section>
  </div>
</body>
</html>"""


class SimplePDFReport:
    page_width = 595.0
    page_height = 842.0
    margin = 48.0

    def __init__(self) -> None:
        self.pages: list[list[str]] = []
        self.current_page: list[str] = []
        self.cursor_y = self.page_height - self.margin
        self.start_page()

    def start_page(self) -> None:
        if self.current_page:
            self.pages.append(self.current_page)
        self.current_page = []
        self.cursor_y = self.page_height - self.margin

    def finish(self) -> bytes:
        if self.current_page:
            self.pages.append(self.current_page)
            self.current_page = []

        objects: list[bytes] = []

        def add_object(content: bytes) -> int:
            objects.append(content)
            return len(objects)

        catalog_id = add_object(b"<< /Type /Catalog /Pages 2 0 R >>")
        pages_id = add_object(b"<< /Type /Pages /Count 0 /Kids [] >>")
        font_regular_id = add_object(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
        font_bold_id = add_object(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>")

        page_ids: list[int] = []
        for commands in self.pages:
            stream = "\n".join(commands).encode("latin-1", "replace")
            content_id = add_object(b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream")
            page_id = add_object(
                (
                    f"<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 {self.page_width} {self.page_height}] "
                    f"/Resources << /Font << /F1 {font_regular_id} 0 R /F2 {font_bold_id} 0 R >> >> "
                    f"/Contents {content_id} 0 R >>"
                ).encode("ascii")
            )
            page_ids.append(page_id)

        kids = " ".join(f"{page_id} 0 R" for page_id in page_ids)
        objects[pages_id - 1] = f"<< /Type /Pages /Count {len(page_ids)} /Kids [{kids}] >>".encode("ascii")
        objects[catalog_id - 1] = f"<< /Type /Catalog /Pages {pages_id} 0 R >>".encode("ascii")

        buffer = io.BytesIO()
        buffer.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets = [0]
        for index, obj in enumerate(objects, start=1):
            offsets.append(buffer.tell())
            buffer.write(f"{index} 0 obj\n".encode("ascii"))
            buffer.write(obj)
            buffer.write(b"\nendobj\n")

        xref_start = buffer.tell()
        buffer.write(f"xref\n0 {len(objects) + 1}\n".encode("ascii"))
        buffer.write(b"0000000000 65535 f \n")
        for offset in offsets[1:]:
            buffer.write(f"{offset:010d} 00000 n \n".encode("ascii"))
        buffer.write(
            (
                f"trailer << /Size {len(objects) + 1} /Root {catalog_id} 0 R >>\nstartxref\n{xref_start}\n%%EOF"
            ).encode("ascii")
        )
        return buffer.getvalue()

    def _escape(self, text: str) -> str:
        safe = text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        return safe.encode("latin-1", "replace").decode("latin-1")

    def _add(self, command: str) -> None:
        self.current_page.append(command)

    def _ensure_space(self, height: float) -> None:
        if self.cursor_y - height < self.margin:
            self.start_page()

    def rect(self, x: float, y: float, width: float, height: float, fill: tuple[float, float, float]) -> None:
        self._add(f"q {fill[0]} {fill[1]} {fill[2]} rg {x:.2f} {y:.2f} {width:.2f} {height:.2f} re f Q")

    def line(self, x1: float, y1: float, x2: float, y2: float, stroke: tuple[float, float, float], width: float = 1.0) -> None:
        self._add(f"q {stroke[0]} {stroke[1]} {stroke[2]} RG {width:.2f} w {x1:.2f} {y1:.2f} m {x2:.2f} {y2:.2f} l S Q")

    def text(self, x: float, y: float, text: str, size: float = 12.0, font: str = "F1", color: tuple[float, float, float] = (0.07, 0.13, 0.23)) -> None:
        self._add(f"BT /{font} {size:.2f} Tf {color[0]} {color[1]} {color[2]} rg {x:.2f} {y:.2f} Td ({self._escape(text)}) Tj ET")

    def wrap_text(self, text: str, max_width: float, font_size: float) -> list[str]:
        words = text.split()
        if not words:
            return [""]
        lines = []
        current = words[0]
        max_chars = max(20, int(max_width / max(font_size * 0.52, 1)))
        for word in words[1:]:
            candidate = f"{current} {word}"
            if len(candidate) <= max_chars:
                current = candidate
            else:
                lines.append(current)
                current = word
        lines.append(current)
        return lines

    def paragraph(self, text: str, size: float = 11.0, font: str = "F1", color: tuple[float, float, float] = (0.07, 0.13, 0.23), gap_after: float = 8.0) -> None:
        if not text:
            return
        lines = self.wrap_text(text, self.page_width - (self.margin * 2), size)
        required = len(lines) * (size + 4) + gap_after
        self._ensure_space(required)
        for line in lines:
            self.text(self.margin, self.cursor_y, line, size=size, font=font, color=color)
            self.cursor_y -= size + 4
        self.cursor_y -= gap_after

    def bullet_list(self, items: list[str], size: float = 11.0) -> None:
        for item in items:
            lines = self.wrap_text(item, self.page_width - (self.margin * 2) - 18, size)
            self._ensure_space(len(lines) * (size + 4) + 4)
            self.text(self.margin, self.cursor_y, "-", size=size, font="F2", color=(0.18, 0.36, 1.0))
            first_line = True
            for line in lines:
                self.text(self.margin + 14, self.cursor_y, line, size=size)
                self.cursor_y -= size + 4
                if first_line:
                    first_line = False
            self.cursor_y -= 2

    def section_title(self, title: str) -> None:
        self._ensure_space(34)
        self.text(self.margin, self.cursor_y, title, size=15, font="F2", color=(0.09, 0.23, 0.52))
        self.cursor_y -= 10
        self.line(self.margin, self.cursor_y, self.page_width - self.margin, self.cursor_y, (0.82, 0.87, 0.94), 1.2)
        self.cursor_y -= 18

    def cover(self, report: dict[str, Any]) -> None:
        self.rect(0, 0, self.page_width, self.page_height, (0.95, 0.97, 0.99))
        self.rect(self.margin, self.page_height - 270, self.page_width - (self.margin * 2), 190, (0.09, 0.2, 0.44))
        self.text(self.margin + 24, self.page_height - 128, "Document AI Local", size=15, font="F2", color=(1, 1, 1))
        self.text(self.margin + 24, self.page_height - 168, "Informe de analisis", size=30, font="F2", color=(1, 1, 1))
        self.text(self.margin + 24, self.page_height - 198, report["version"], size=14, font="F1", color=(0.84, 0.92, 1))
        self.text(self.margin, self.page_height - 320, "Archivo", size=10, font="F2", color=(0.14, 0.33, 0.74))
        self.text(self.margin, self.page_height - 342, str(report["metadata"]["name"]), size=16, font="F2")
        self.text(self.margin, self.page_height - 390, f"Fecha del analisis: {report['metadata']['analyzed_at']}", size=12)
        self.text(self.margin, self.page_height - 412, f"Tipo: {report['metadata']['type']}  |  Tamano: {report['metadata']['size']}", size=12)
        self.text(self.margin, self.page_height - 470, "Resumen", size=10, font="F2", color=(0.14, 0.33, 0.74))
        summary_lines = self.wrap_text(report["summary"].get("ai_summary") or "No disponible.", self.page_width - (self.margin * 2), 12)
        y = self.page_height - 494
        for line in summary_lines[:6]:
            self.text(self.margin, y, line, size=12)
            y -= 18
        self.start_page()

    def draw_chart(self, series: list[dict[str, Any]], title: str) -> None:
        if not series:
            self.paragraph("No hay gráficos disponibles para este informe.")
            return
        self._ensure_space(240)
        self.text(self.margin, self.cursor_y, title, size=12, font="F2", color=(0.09, 0.23, 0.52))
        self.cursor_y -= 18
        chart_height = min(180, 20 * len(series) + 26)
        chart_width = self.page_width - (self.margin * 2)
        self.rect(self.margin, self.cursor_y - chart_height, chart_width, chart_height, (0.97, 0.98, 1))
        max_value = max(float(point.get("value", 0) or 0) for point in series) or 1
        bar_x = self.margin + 160
        bar_max_width = chart_width - 190
        y = self.cursor_y - 24
        for point in series[:8]:
            label = str(point.get("label", "Dato"))[:22]
            value = float(point.get("value", 0) or 0)
            width = (value / max_value) * bar_max_width
            self.text(self.margin + 12, y + 3, label, size=9)
            self.rect(bar_x, y, width, 11, (0.18, 0.36, 1.0))
            self.text(bar_x + width + 8, y + 2, format_number_for_report(value), size=9)
            y -= 20
        self.cursor_y -= chart_height + 18


def render_report_pdf(report: dict[str, Any]) -> bytes:
    pdf = SimplePDFReport()
    pdf.cover(report)

    metadata = report["metadata"]
    summary = report["summary"]
    data = report["data"]
    conclusions = report["conclusions"]

    pdf.section_title("Cabecera")
    pdf.bullet_list([
        f"Nombre del archivo: {metadata['name']}",
        f"Fecha y hora del análisis: {metadata['analyzed_at']}",
        f"Tipo de archivo: {metadata['type']}",
        f"Tamaño: {metadata['size']}",
    ])

    pdf.section_title("Resumen")
    pdf.paragraph(summary.get("ai_summary") or "No disponible.", size=11.5)
    pdf.bullet_list(summary.get("stats", []))
    if summary.get("executive_summary"):
        pdf.paragraph(f"Resumen ejecutivo: {summary['executive_summary']}", size=11)
    if summary.get("topics"):
        pdf.paragraph(f"Temas principales: {', '.join(summary['topics'])}", size=11)
    if summary.get("keywords"):
        pdf.paragraph(f"Palabras clave: {', '.join(summary['keywords'])}", size=11)

    pdf.section_title("Datos")
    if data.get("columns"):
        pdf.paragraph(f"Columnas detectadas: {', '.join(data['columns'][:20])}", size=11)
    pdf.paragraph(f"Filas analizadas: {data.get('rows_analyzed', 'N/D')}", size=11)
    pdf.bullet_list(data.get("relevant_values", [])[:8])

    if data.get("table_insights"):
        insights = data["table_insights"]
        pdf.paragraph(insights.get("product_label", "Categorías destacadas"), size=11.5, font="F2")
        pdf.bullet_list([
            f"{point['label']}: {format_number_for_report(point['value'])}"
            for point in insights.get("top_points", [])[:6]
        ])
        pdf.bullet_list(insights.get("maxima_minima", [])[:4])
        pdf.bullet_list(insights.get("totals", [])[:4])
        pdf.paragraph(f"Tendencias detectadas: {insights.get('trend', '')}", size=11)

    pdf.section_title("Gráficos")
    if report["charts"].get("meta"):
        pdf.paragraph(report["charts"]["meta"], size=11)
    pdf.draw_chart(report["charts"].get("series", [])[:8], "Exportación del gráfico actual")

    pdf.section_title("Conclusiones")
    pdf.paragraph("Hallazgos importantes", size=11.5, font="F2")
    pdf.bullet_list(conclusions.get("findings", [])[:8])
    pdf.paragraph("Recomendaciones automáticas", size=11.5, font="F2")
    pdf.bullet_list(conclusions.get("recommendations", [])[:8])

    return pdf.finish()


def build_report_filename(name: str, extension: str) -> str:
    stem = Path(name).stem or "informe"
    safe_stem = secure_filename(stem) or "informe"
    return f"{safe_stem}_informe_{APP_VERSION.lower()}.{extension}"


def detect_date_columns(headers: list[str], rows: list[list[Any]]) -> set[int]:
    date_columns: set[int] = set()

    for index, header in enumerate(headers):
        header_name = normalize_header(header)
        non_empty_values = [row[index] for row in rows if index < len(row) and row[index] not in (None, "")]
        if not non_empty_values:
            continue

        date_like_count = sum(1 for value in non_empty_values if is_date_value(value))
        ratio = date_like_count / len(non_empty_values)

        if ratio >= 0.6 or any(token in header_name for token in ("fecha", "date", "periodo", "mes", "ano", "año")):
            date_columns.add(index)

    return date_columns


def detect_categorical_columns(headers: list[str], rows: list[list[Any]], date_columns: set[int]) -> list[dict[str, Any]]:
    categorical_columns: list[dict[str, Any]] = []
    preferred_terms = ("producto", "region", "región", "vendedor", "categoria", "categoría", "cliente", "equipo")

    for index, header in enumerate(headers):
        if index in date_columns:
            continue

        values = [stringify_cell(row[index]) for row in rows if index < len(row) and row[index] not in (None, "")]
        if len(values) < 2:
            continue

        unique_values = list(dict.fromkeys(values))
        unique_ratio = len(unique_values) / len(values)
        header_name = normalize_header(header)
        preferred = any(term in header_name for term in preferred_terms)
        mostly_text = sum(1 for value in values if not is_numeric_value(value)) / len(values) >= 0.7

        if preferred or (mostly_text and len(unique_values) <= max(15, len(values) * 0.8) and unique_ratio <= 0.9):
            categorical_columns.append(
                {
                    "name": header or f"Columna {index + 1}",
                    "index": index,
                    "unique_count": len(unique_values),
                    "preferred": preferred,
                }
            )

    return categorical_columns


def detect_numeric_columns(headers: list[str], rows: list[list[Any]], date_columns: set[int]) -> list[dict[str, Any]]:
    numeric_columns: list[dict[str, Any]] = []
    preferred_terms = ("ingres", "benef", "cost", "unidad", "venta", "total", "precio", "margen")

    for index, header in enumerate(headers):
        if index in date_columns:
            continue

        values = [row[index] for row in rows if index < len(row) and row[index] not in (None, "")]
        if len(values) < 2:
            continue

        numeric_values = [to_float(value) for value in values if is_numeric_value(value)]
        numeric_values = [value for value in numeric_values if value is not None]
        if len(numeric_values) < 2 or len(numeric_values) / len(values) < 0.8:
            continue

        header_name = normalize_header(header)
        numeric_columns.append(
            {
                "name": header or f"Columna {index + 1}",
                "index": index,
                "preferred": any(term in header_name for term in preferred_terms),
                "stats": {
                    "mean": round(mean(numeric_values), 4),
                    "max": round(max(numeric_values), 4),
                    "min": round(min(numeric_values), 4),
                    "sum": round(sum(numeric_values), 4),
                    "count": len(numeric_values),
                },
            }
        )

    return numeric_columns


def build_chart_records(
    rows: list[list[Any]],
    categorical_columns: list[dict[str, Any]],
    numeric_columns: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    column_indexes = {column["index"] for column in categorical_columns + numeric_columns}
    records: list[dict[str, Any]] = []

    for row in rows:
        record: dict[str, Any] = {}
        has_value = False
        for column in categorical_columns:
            value = stringify_cell(row[column["index"]]) if column["index"] < len(row) else ""
            record[column["name"]] = value
            has_value = has_value or bool(value)
        for column in numeric_columns:
            value = to_float(row[column["index"]]) if column["index"] < len(row) else None
            record[column["name"]] = round(value, 4) if value is not None else None
            has_value = has_value or value is not None
        if has_value and column_indexes:
            records.append(record)

    return records


def build_visual_suggestions(
    categorical_columns: list[dict[str, Any]],
    numeric_columns: list[dict[str, Any]],
) -> list[dict[str, str]]:
    suggestions: list[dict[str, str]] = []
    seen: set[tuple[str, str]] = set()

    preferred_pairs = [
        ("producto", "ingres"),
        ("region", "benef"),
        ("región", "benef"),
        ("vendedor", "venta"),
        ("categoria", "ingres"),
        ("categoría", "ingres"),
    ]

    for x_term, y_term in preferred_pairs:
        for x_column in categorical_columns:
            for y_column in numeric_columns:
                x_name = normalize_header(x_column["name"])
                y_name = normalize_header(y_column["name"])
                if x_term in x_name and y_term in y_name:
                    key = (x_column["name"], y_column["name"])
                    if key not in seen:
                        seen.add(key)
                        suggestions.append(
                            {
                                "x_axis": x_column["name"],
                                "y_axis": y_column["name"],
                                "label": f"{x_column['name']} vs {y_column['name']}",
                            }
                        )

    sorted_x = sorted(categorical_columns, key=lambda item: (not item["preferred"], item["unique_count"]))
    sorted_y = sorted(numeric_columns, key=lambda item: not item["preferred"])

    for x_column in sorted_x[:4]:
        for y_column in sorted_y[:4]:
            key = (x_column["name"], y_column["name"])
            if key in seen:
                continue
            seen.add(key)
            suggestions.append(
                {
                    "x_axis": x_column["name"],
                    "y_axis": y_column["name"],
                    "label": f"{x_column['name']} vs {y_column['name']}",
                }
            )

    return suggestions[:8]


def build_excel_visual_analysis(headers: list[str], rows: list[list[Any]]) -> dict[str, Any]:
    if not headers or not rows:
        return {"available": False, "message": "No hay suficientes datos para el análisis visual."}

    normalized_rows: list[list[Any]] = []
    total_columns = len(headers)

    for row in rows:
        padded = list(row[:total_columns]) + [None] * max(0, total_columns - len(row))
        normalized_rows.append(padded[:total_columns])

    date_columns = detect_date_columns(headers, normalized_rows)
    categorical_columns = detect_categorical_columns(headers, normalized_rows, date_columns)
    numeric_columns = detect_numeric_columns(headers, normalized_rows, date_columns)

    if not categorical_columns or not numeric_columns:
        return {
            "available": False,
            "message": "No se detectaron combinaciones útiles de columnas categóricas y numéricas para generar gráficos.",
        }

    chart_records = build_chart_records(normalized_rows, categorical_columns, numeric_columns)
    suggestions = build_visual_suggestions(categorical_columns, numeric_columns)
    default_selection = suggestions[0] if suggestions else {
        "x_axis": categorical_columns[0]["name"],
        "y_axis": numeric_columns[0]["name"],
        "label": f"{categorical_columns[0]['name']} vs {numeric_columns[0]['name']}",
    }

    return {
        "available": True,
        "message": (
            f"Columnas categóricas detectadas: {', '.join(column['name'] for column in categorical_columns[:4])}. "
            f"Columnas numéricas detectadas: {', '.join(column['name'] for column in numeric_columns[:4])}."
        ),
        "categorical_columns": [
            {"name": column["name"], "unique_count": column["unique_count"], "preferred": column["preferred"]}
            for column in categorical_columns
        ],
        "numeric_columns": [
            {"name": column["name"], "preferred": column["preferred"], "stats": column["stats"]}
            for column in numeric_columns
        ],
        "records": chart_records,
        "suggestions": suggestions,
        "default_selection": default_selection,
        "excluded_date_columns": [headers[index] or f"Columna {index + 1}" for index in sorted(date_columns)],
    }


def parse_txt(file_path: Path) -> dict[str, Any]:
    content = file_path.read_text(encoding="utf-8", errors="replace")
    lines = content.splitlines()
    preview = "\n".join(lines[:20]).strip()
    search_entries = []
    for index, line in enumerate(lines, start=1):
        stripped = line.strip()
        if stripped:
            search_entries.append({"text": stripped[:500], "line": index})
    return {
        "approx_count_label": "Líneas aproximadas",
        "approx_count": len(lines),
        "preview": preview or "Archivo vacío.",
        "summary": extract_key_sentences(content),
        "raw_text": content,
        "search_entries": search_entries[:2000],
    }


def parse_pdf(file_path: Path) -> dict[str, Any]:
    reader = PdfReader(str(file_path))
    pages_text: list[str] = []
    search_entries: list[dict[str, Any]] = []

    for page_number, page in enumerate(reader.pages, start=1):
        page_text = page.extract_text() or ""
        pages_text.append(page_text)
        paragraphs = [clean_text(chunk) for chunk in page_text.split("\n") if clean_text(chunk)]
        for paragraph in paragraphs[:200]:
            search_entries.append({"text": paragraph[:700], "page": page_number})

    combined = "\n".join(pages_text)
    preview = clean_text(combined)[:1800]
    return {
        "approx_count_label": "Páginas",
        "approx_count": len(reader.pages),
        "preview": preview or "No se pudo extraer texto del PDF.",
        "summary": extract_key_sentences(combined),
        "raw_text": combined,
        "search_entries": search_entries[:2500],
    }


def parse_csv_file(file_path: Path) -> dict[str, Any]:
    with file_path.open("r", encoding="utf-8", errors="replace", newline="") as csv_file:
        sample = csv_file.read(4096)
        csv_file.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample) if sample else csv.excel
        except csv.Error:
            dialect = csv.excel
        reader = csv.reader(csv_file, dialect)
        rows = list(reader)

    headers = rows[0] if rows else []
    data_rows = rows[1:] if len(rows) > 1 else []
    preview_lines = [", ".join(str(cell) for cell in row) for row in rows[:10]]
    search_entries = []

    for row_number, row in enumerate(data_rows, start=2):
        row_values = {}
        row_text_parts = []
        for column_index, cell in enumerate(row):
            column_name = headers[column_index] if column_index < len(headers) else f"Columna {column_index + 1}"
            cell_text = "" if cell is None else str(cell).strip()
            row_values[column_name] = cell_text
            if cell_text:
                row_text_parts.append(f"{column_name}: {cell_text}")
        if row_text_parts:
            search_entries.append(
                {
                    "text": " | ".join(row_text_parts)[:800],
                    "row": row_number,
                    "values": row_values,
                }
            )

    return {
        "approx_count_label": "Filas",
        "approx_count": len(rows),
        "preview": "\n".join(preview_lines) or "Archivo vacío.",
        "summary": summarize_table(headers, data_rows),
        "raw_text": "\n".join(preview_lines),
        "table_headers": headers,
        "table_rows": rows[:5],
        "search_entries": search_entries[:2000],
    }


def parse_xlsx(file_path: Path) -> dict[str, Any]:
    workbook = load_workbook(filename=file_path, read_only=True, data_only=True)
    sheet = workbook.active
    rows = list(sheet.iter_rows(values_only=True))
    workbook.close()

    headers = [str(cell) if cell is not None else "" for cell in rows[0]] if rows else []
    data_rows = [list(row) for row in rows[1:]] if len(rows) > 1 else []
    preview_lines = []
    search_entries = []

    for row in rows[:10]:
        preview_lines.append(" | ".join("" if cell is None else str(cell) for cell in row))

    for row_number, row in enumerate(data_rows, start=2):
        row_values = {}
        row_text_parts = []
        for column_index, cell in enumerate(row):
            column_name = headers[column_index] if column_index < len(headers) else f"Columna {column_index + 1}"
            cell_text = "" if cell is None else str(cell).strip()
            row_values[column_name] = cell_text
            if cell_text:
                row_text_parts.append(f"{column_name}: {cell_text}")
        if row_text_parts:
            search_entries.append(
                {
                    "text": " | ".join(row_text_parts)[:800],
                    "row": row_number,
                    "values": row_values,
                }
            )

    visual_analysis = build_excel_visual_analysis(headers, data_rows)

    return {
        "approx_count_label": "Filas",
        "approx_count": len(rows),
        "preview": "\n".join(preview_lines) or "Archivo vacío.",
        "summary": summarize_table(headers, data_rows),
        "raw_text": "\n".join(preview_lines),
        "table_headers": headers,
        "table_rows": [list(row) for row in rows[:5]],
        "visual_analysis": visual_analysis,
        "search_entries": search_entries[:2000],
    }


def analyze_file(file_path: Path, filename: str) -> dict[str, Any]:
    extension = file_path.suffix.lower().lstrip(".")

    parsers = {
        "txt": parse_txt,
        "pdf": parse_pdf,
        "csv": parse_csv_file,
        "xlsx": parse_xlsx,
    }

    if extension not in parsers:
        raise ValueError("Tipo de archivo no soportado.")

    parsed = parsers[extension](file_path)
    return {
        "name": filename,
        "type": extension.upper(),
        "size_bytes": file_path.stat().st_size,
        "size_human": format_size(file_path.stat().st_size),
        "analyzed_at": format_datetime(),
        **parsed,
    }


def ollama_available() -> bool:
    try:
        req = request.Request(f"{OLLAMA_URL}/api/tags", method="GET")
        with request.urlopen(req, timeout=1.5) as response:
            return response.status == 200
    except (error.URLError, TimeoutError, OSError):
        return False


def ollama_summary(text: str) -> str:
    prompt = (
        "Resume el siguiente documento en espanol con foco en ideas principales, "
        "datos relevantes y conclusiones. Usa un parrafo breve.\n\n"
        f"Documento:\n{text[:12000]}"
    )
    payload = json.dumps(
        {
            "model": OLLAMA_MODEL,
            "prompt": prompt,
            "stream": False,
        }
    ).encode("utf-8")

    req = request.Request(
        f"{OLLAMA_URL}/api/generate",
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )

    with request.urlopen(req, timeout=30) as response:
        body = json.loads(response.read().decode("utf-8"))

    if "response" not in body:
        raise ValueError("Respuesta de Ollama no valida.")

    return clean_text(str(body["response"]))


def ollama_generate(prompt: str, timeout: int = 45) -> str:
    payload = json.dumps(
        {
            "model": OLLAMA_MODEL,
            "prompt": prompt,
            "stream": False,
        }
    ).encode("utf-8")

    req = request.Request(
        f"{OLLAMA_URL}/api/generate",
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )

    with request.urlopen(req, timeout=timeout) as response:
        body = json.loads(response.read().decode("utf-8"))

    if "response" not in body:
        raise ValueError("Respuesta de Ollama no valida.")

    return clean_text(str(body["response"]))


def build_document_chat_context(data: dict[str, Any]) -> str:
    file_type = str(data.get("type", "")).upper()
    summary = str(data.get("summary", "")).strip()
    preview = str(data.get("preview", "")).strip()
    content = str(data.get("content", "")).strip()
    visual_analysis = data.get("visual_analysis") or {}

    parts = [
        f"Nombre: {data.get('name', 'Documento')}",
        f"Tipo: {file_type}",
    ]

    if summary:
        parts.append(f"Resumen base: {summary[:1800]}")

    if file_type in {"CSV", "XLSX"}:
        table_headers = data.get("table_headers") or []
        table_rows = data.get("table_rows") or []
        if table_headers:
            parts.append(f"Columnas: {', '.join(str(header) for header in table_headers[:20])}")
        if table_rows:
            sample_rows = []
            for row in table_rows[:5]:
                sample_rows.append(" | ".join("" if cell is None else str(cell) for cell in row[:8]))
            parts.append(f"Primeras filas:\n" + "\n".join(sample_rows))
        if visual_analysis and visual_analysis.get("numeric_columns"):
            numeric_columns = [
                str(column.get("name", ""))
                for column in visual_analysis.get("numeric_columns", [])[:10]
            ]
            if numeric_columns:
                parts.append(f"Columnas numericas detectadas: {', '.join(numeric_columns)}")

    if content:
        parts.append(f"Contenido extraido:\n{content[:12000]}")
    elif preview:
        parts.append(f"Vista previa:\n{preview[:6000]}")

    return "\n\n".join(parts)


@app.route("/")
def index() -> str:
    return render_template(
        "index.html",
        ollama_available=ollama_available(),
        ollama_model=OLLAMA_MODEL,
        max_upload_mb=MAX_UPLOAD_MB,
        app_version=APP_VERSION,
    )


@app.route("/api/status")
def api_status():
    return jsonify({"ollama_available": ollama_available(), "model": OLLAMA_MODEL})


@app.route("/api/analyze", methods=["POST"])
def api_analyze():
    if "file" not in flask_request.files:
        return jsonify({"error": "No se recibió ningún archivo."}), 400

    file = flask_request.files["file"]
    if not file or not file.filename:
        return jsonify({"error": "Selecciona un archivo válido."}), 400

    if not allowed_file(file.filename):
        return jsonify({"error": "Formato no permitido. Usa PDF, TXT, CSV o XLSX."}), 400

    filename = secure_filename(file.filename)
    suffix = Path(filename).suffix.lower()

    try:
        with tempfile.NamedTemporaryFile(delete=False, dir=UPLOAD_DIR, suffix=suffix) as tmp:
            temp_path = Path(tmp.name)
            file_bytes = file.read()
            if len(file_bytes) > MAX_FILE_SIZE:
                return jsonify({"error": "El archivo supera el límite de 10 MB."}), 400
            tmp.write(file_bytes)

        result = analyze_file(temp_path, filename)
        result["ollama_available"] = ollama_available()
        result["ollama_model"] = OLLAMA_MODEL
        return jsonify(result)
    except Exception as exc:
        return jsonify({"error": f"No se pudo analizar el archivo: {exc}"}), 500
    finally:
        if "temp_path" in locals() and temp_path.exists():
            temp_path.unlink(missing_ok=True)


@app.route("/api/ai-summary", methods=["POST"])
def api_ai_summary():
    data = flask_request.get_json(silent=True) or {}
    content = str(data.get("content", "")).strip()

    if not content:
        return jsonify({"error": "No hay contenido disponible para resumir."}), 400

    if not ollama_available():
        return jsonify({"error": "Ollama no está disponible en localhost:11434."}), 503

    try:
        summary = ollama_summary(content)
        return jsonify({"summary": summary, "model": OLLAMA_MODEL})
    except Exception as exc:
        return jsonify({"error": f"No se pudo generar el resumen con IA: {exc}"}), 500


@app.route("/api/chat", methods=["POST"])
def api_chat():
    data = flask_request.get_json(silent=True) or {}
    question = str(data.get("question", "")).strip()
    document_data = data.get("document") or {}

    if not question:
        return jsonify({"error": "Escribe una pregunta antes de continuar."}), 400

    if not document_data:
        return jsonify({"error": "No hay documento cargado para consultar."}), 400

    if not ollama_available():
        return jsonify({"error": "Ollama no está disponible en localhost:11434."}), 503

    try:
        context = build_document_chat_context(document_data)
        prompt = (
            "Eres un asistente que responde preguntas sobre un documento cargado localmente. "
            "Responde siempre en espanol claro, preciso y directo. "
            "Si la respuesta no aparece en el documento, dilo de forma explicita.\n\n"
            f"Contexto del documento:\n{context}\n\n"
            f"Pregunta del usuario:\n{question}\n\n"
            "Respuesta en espanol:"
        )
        answer = ollama_generate(prompt, timeout=60)
        return jsonify({"answer": answer, "model": OLLAMA_MODEL})
    except Exception as exc:
        return jsonify({"error": f"No se pudo responder la pregunta: {exc}"}), 500


@app.route("/api/ai-search", methods=["POST"])
def api_ai_search():
    data = flask_request.get_json(silent=True) or {}
    query = str(data.get("query", "")).strip()
    document_data = data.get("document") or {}

    if not query:
        return jsonify({"error": "Escribe algo para buscar con IA."}), 400

    if not document_data:
        return jsonify({"error": "No hay documento cargado para consultar."}), 400

    if not ollama_available():
        return jsonify({"error": "Ollama no está disponible en localhost:11434."}), 503

    try:
        context = build_document_chat_context(document_data)
        prompt = (
            "Eres un asistente de busqueda documental. "
            "Busca informacion relacionada con la consulta aunque no aparezca literalmente. "
            "Responde en espanol claro y, si es posible, indica de que parte del documento sale la respuesta "
            "(pagina, seccion, fila, columna o fragmento).\n\n"
            f"Contexto del documento:\n{context}\n\n"
            f"Consulta del usuario:\n{query}\n\n"
            "Respuesta de busqueda:"
        )
        answer = ollama_generate(prompt, timeout=60)
        return jsonify({"answer": answer, "model": OLLAMA_MODEL})
    except Exception as exc:
        return jsonify({"error": f"No se pudo completar la búsqueda con IA: {exc}"}), 500


@app.route("/api/report", methods=["POST"])
def api_report():
    data = flask_request.get_json(silent=True) or {}
    report_format = str(data.get("format", "")).strip().lower()
    document_data = data.get("document") or {}
    chart_data = data.get("chart") or {}

    if report_format not in {"pdf", "txt", "html"}:
        return jsonify({"error": "Formato de informe no soportado. Usa PDF, TXT o HTML."}), 400

    if not document_data:
        return jsonify({"error": "No hay análisis cargado para generar el informe."}), 400

    try:
        report = build_report_model(document_data, chart_data)
        filename = build_report_filename(str(document_data.get("name", "documento")), report_format)

        if report_format == "txt":
            buffer = io.BytesIO(render_report_txt(report).encode("utf-8"))
            return send_file(buffer, mimetype="text/plain; charset=utf-8", as_attachment=True, download_name=filename)

        if report_format == "html":
            buffer = io.BytesIO(render_report_html(report).encode("utf-8"))
            return send_file(buffer, mimetype="text/html; charset=utf-8", as_attachment=True, download_name=filename)

        buffer = io.BytesIO(render_report_pdf(report))
        return send_file(buffer, mimetype="application/pdf", as_attachment=True, download_name=filename)
    except Exception as exc:
        return jsonify({"error": f"No se pudo generar el informe: {exc}"}), 500


@app.errorhandler(413)
def too_large(_error):
    return jsonify({"error": "El archivo supera el límite máximo de 10 MB."}), 413


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
