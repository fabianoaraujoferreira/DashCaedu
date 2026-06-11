from __future__ import annotations

import calendar
import io
import json
import math
import os
import re
import tempfile
import unicodedata
import uuid
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote, unquote
import pandas as pd
from flask import Flask, Response, jsonify, redirect, render_template_string, request, send_file, send_from_directory, url_for


APP_TITLE = "Painel BI - Caedu"
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
DEFAULT_XLSX = Path(r"C:\Users\User\Downloads\glpi0906.xlsx")
DEFAULT_BOOK = Path(r"C:\Users\User\Downloads\Book mensal - Caedu AMS Março 2026.pdf")
DEFAULT_MODEL_IMAGE = Path(r"C:\Users\User\Downloads\imagem-dash-CAEDU.png")
PHOTOS_DIR = BASE_DIR / "fotos"

DATA_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)


app = Flask(__name__)


def strip_accents(value: str) -> str:
    value = unicodedata.normalize("NFKD", str(value))
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    return value.lower().strip()


def norm(value: Any) -> str:
    return " ".join(strip_accents(str(value)).replace("_", " ").replace("-", " ").split())


def pick_column(df: pd.DataFrame, aliases: list[str]) -> str | None:
    normalized = {norm(col): col for col in df.columns}
    for alias in aliases:
        alias_n = norm(alias)
        if alias_n in normalized:
            return normalized[alias_n]
    for alias in aliases:
        alias_n = norm(alias)
        for key, col in normalized.items():
            if alias_n in key:
                return col
    return None


ALIASES = {
    "id": ["id", "numero", "n chamado", "chamado", "ticket", "protocolo"],
    "status": ["status", "situacao", "estado"],
    "opened_at": ["data de abertura", "abertura", "criado em", "data criacao", "creation date"],
    "closed_at": ["data de fechamento", "fechado em", "solucionado em", "data solucao", "resolvedate"],
    "priority": ["prioridade", "urgencia", "impacto", "criticidade"],
    "type": ["tipo", "tipo ticket", "tipo de chamado", "request type"],
    "group": ["grupo solucionador", "grupo tecnico", "grupo atribuido", "grupo", "assigned group"],
    "analyst": ["tecnico", "atribuido a", "analista", "responsavel", "assigned to"],
    "requester": ["requerente", "solicitante", "usuario", "opened by", "requester"],
    "location": ["localizacao", "localidade", "loja", "unidade", "location"],
    "offender": ["ofensor", "categoria", "categoria completa", "titulo", "assunto", "descricao"],
    "sla": ["tempo para resolver excedido", "sla", "tempo para solucionar", "vencimento", "due date"],
}


def read_workbook(path: Path) -> pd.DataFrame:
    sheets = pd.read_excel(path, sheet_name=None)
    best = max(sheets.values(), key=lambda item: len(item.index))
    best = best.dropna(how="all").copy()
    best.columns = [str(col).strip() for col in best.columns]
    return best


def to_datetime(series: pd.Series | None) -> pd.Series:
    if series is None:
        return pd.Series(dtype="datetime64[ns]")
    return pd.to_datetime(series, errors="coerce", dayfirst=True)


def status_kind(value: Any) -> str:
    text = norm(value)
    closed_markers = ["fechado", "solucionado", "resolvido", "closed", "solved"]
    if any(marker in text for marker in closed_markers):
        return "closed"
    return "open"


def bool_from_yes_no(value: Any) -> bool | None:
    text = norm(value)
    if text in {"sim", "s", "yes", "y", "true", "1"}:
        return True
    if text in {"nao", "não", "n", "no", "false", "0"}:
        return False
    return None


@dataclass
class Dataset:
    path: Path
    raw: pd.DataFrame
    cols: dict[str, str | None]


def load_dataset() -> Dataset | None:
    candidates = sorted(DATA_DIR.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    path = candidates[0] if candidates else DEFAULT_XLSX
    if not path.exists():
        return None
    raw = read_workbook(path)
    cols = {key: pick_column(raw, aliases) for key, aliases in ALIASES.items()}
    return Dataset(path=path, raw=raw, cols=cols)


def month_name_pt(month: int) -> str:
    names = [
        "",
        "Janeiro",
        "Fevereiro",
        "Marco",
        "Abril",
        "Maio",
        "Junho",
        "Julho",
        "Agosto",
        "Setembro",
        "Outubro",
        "Novembro",
        "Dezembro",
    ]
    return names[month]


def safe_text(value: Any, fallback: str = "(Em branco)") -> str:
    if pd.isna(value) or str(value).strip() == "":
        return fallback
    return str(value).strip()


def prepare_frame(dataset: Dataset) -> pd.DataFrame:
    df = dataset.raw.copy()
    cols = dataset.cols
    opened = to_datetime(df[cols["opened_at"]]) if cols["opened_at"] else pd.Series(pd.NaT, index=df.index)
    closed = to_datetime(df[cols["closed_at"]]) if cols["closed_at"] else pd.Series(pd.NaT, index=df.index)
    status = df[cols["status"]].map(status_kind) if cols["status"] else pd.Series("open", index=df.index)
    if not cols["status"]:
        status = status.where(~closed.notna(), "closed")
    analyst_source = df[cols["analyst"]] if cols["analyst"] else pd.Series(pd.NA, index=df.index)
    analyst_blank = analyst_source.isna() | (analyst_source.astype(str).str.strip() == "")
    sla_source = df[cols["sla"]].map(bool_from_yes_no) if cols["sla"] else pd.Series(pd.NA, index=df.index)

    out = pd.DataFrame(
        {
            "id": df[cols["id"]] if cols["id"] else df.index + 1,
            "status": status,
            "opened_at": opened,
            "closed_at": closed,
            "priority": df[cols["priority"]].map(safe_text) if cols["priority"] else "Medio",
            "type": df[cols["type"]].map(safe_text) if cols["type"] else "Todos",
            "group": df[cols["group"]].map(safe_text) if cols["group"] else "Sem grupo",
            "analyst": analyst_source.map(lambda value: safe_text(value, "Não atribuído")),
            "unassigned": analyst_blank,
            "sla_lost_source": sla_source,
            "requester": df[cols["requester"]].map(safe_text) if cols["requester"] else "Sem solicitante",
            "location": df[cols["location"]].map(safe_text) if cols["location"] else "(Em branco)",
            "offender": df[cols["offender"]].map(safe_text) if cols["offender"] else "Sem categoria",
        }
    )
    out["month"] = out["opened_at"].dt.month
    out["year"] = out["opened_at"].dt.year
    out["day"] = out["opened_at"].dt.day
    out["age_days"] = (pd.Timestamp.now().normalize() - out["opened_at"]).dt.days.clip(lower=0)
    out["resolution_days"] = (out["closed_at"] - out["opened_at"]).dt.total_seconds() / 86400
    fallback_hit = out["resolution_days"].fillna(9999) <= 5
    out["sla_hit"] = out["sla_lost_source"].map(lambda lost: not lost if lost is not None and not pd.isna(lost) else pd.NA)
    out["sla_hit"] = out["sla_hit"].fillna(fallback_hit).astype(bool)
    return out


def apply_filters(df: pd.DataFrame, args: dict[str, Any], include_date: bool = True) -> pd.DataFrame:
    result = df.copy()
    if include_date:
        for field in ["year", "month", "day"]:
            value = args.get(field)
            if value not in (None, "", "Todos"):
                result = result[result[field] == int(value)]
    for field in ["type", "group"]:
        value = args.get(field)
        if value not in (None, "", "Todos"):
            result = result[result[field] == value]
    return result


def count_by(series: pd.Series, limit: int = 10) -> list[dict[str, Any]]:
    counts = series.fillna("(Em branco)").astype(str).value_counts().head(limit)
    return [{"name": idx, "value": int(value)} for idx, value in counts.items()]


def monthly_counts(df: pd.DataFrame) -> list[dict[str, Any]]:
    rows = []
    for month in range(1, 13):
        chunk = df[df["month"] == month]
        if chunk.empty:
            continue
        closed = int((chunk["status"] == "closed").sum())
        opened = int(len(chunk))
        backlog = int((chunk["status"] == "open").sum())
        rows.append({"label": calendar.month_abbr[month], "abertos": opened, "fechados": closed, "backlog": backlog})
    return rows


def daily_counts(df: pd.DataFrame) -> list[dict[str, Any]]:
    max_day = int(df["day"].dropna().max()) if df["day"].notna().any() else 31
    rows = []
    for day in range(1, max_day + 1):
        chunk = df[df["day"] == day]
        rows.append(
            {
                "label": str(day),
                "abertos": int(len(chunk)),
                "fechados": int((chunk["status"] == "closed").sum()),
                "backlog": int((chunk["status"] == "open").sum()),
            }
        )
    return rows


def same_month_year_compare(df: pd.DataFrame, month: int, year: int) -> list[dict[str, Any]]:
    rows = []
    for target_year in [year - 1, year]:
        chunk = df[(df["month"] == month) & (df["year"] == target_year)]
        rows.append(
            {
                "label": f"{month_name_pt(month)}/{target_year}",
                "abertos": int(len(chunk)),
                "fechados": int((chunk["status"] == "closed").sum()),
            }
        )
    return rows


def aging(df: pd.DataFrame) -> list[dict[str, Any]]:
    open_df = df[df["status"] == "open"]
    if open_df.empty:
        return []
    grouped = open_df.groupby("group")
    rows = []
    for group, chunk in grouped:
        one_to_seven = int(((chunk["age_days"] >= 0) & (chunk["age_days"] <= 7)).sum())
        eight_to_fifteen = int(((chunk["age_days"] >= 8) & (chunk["age_days"] <= 15)).sum())
        over_fifteen = int((chunk["age_days"] > 15).sum())
        total = int(len(chunk))
        rows.append({"group": group, "d1_7": one_to_seven, "d8_15": eight_to_fifteen, "d16_plus": over_fifteen, "total": total})
    return sorted(rows, key=lambda item: item["total"], reverse=True)[:8]


def analyst_productivity(df: pd.DataFrame, backlog_df: pd.DataFrame) -> list[dict[str, Any]]:
    rows = []
    analysts = sorted(set(df["analyst"].dropna().astype(str)) | set(backlog_df["analyst"].dropna().astype(str)))
    for analyst in analysts:
        chunk = df[df["analyst"] == analyst]
        backlog_chunk = backlog_df[backlog_df["analyst"] == analyst]
        backlog_items = [
            {"id": str(row["id"]), "category": str(row["offender"])}
            for _, row in backlog_chunk[["id", "offender"]].iterrows()
        ]
        rows.append(
            {
                "name": analyst,
                "resolved": int((chunk["status"] == "closed").sum()),
                "backlog": int(len(backlog_chunk)),
                "backlog_items": backlog_items,
                "photo": analyst_photo_url(str(analyst)),
            }
        )
    return sorted(rows, key=lambda item: (item["resolved"], item["backlog"]), reverse=True)[:8]


def priority_bucket(value: str) -> str:
    text = norm(value)
    if "critic" in text or "criti" in text:
        return "critico"
    if "alto" in text or "high" in text:
        return "alto"
    if "baixo" in text or "low" in text:
        return "baixo"
    return "medio"


def meaningful_name_tokens(value: Any) -> set[str]:
    ignored = {"analista", "de", "da", "das", "do", "dos", "e", "em", "a", "o", "os", "as"}
    text = norm(value).replace(".", " ")
    tokens = [token for token in text.split() if len(token) > 1 and token not in ignored]
    return set(tokens)


def analyst_photo_url(name: str) -> str | None:
    if not PHOTOS_DIR.exists():
        return None
    if norm(name) in {"", "em branco", "sem analista", "nao atribuido", "não atribuído"}:
        ghost = PHOTOS_DIR / "fantasma.png"
        return "/fotos/fantasma.png" if ghost.exists() else None

    analyst_tokens = meaningful_name_tokens(name)
    if not analyst_tokens:
        return None

    best_file: Path | None = None
    best_score = 0
    for photo in PHOTOS_DIR.iterdir():
        if not photo.is_file() or photo.suffix.lower() != ".png":
            continue
        if norm(photo.stem) == "fantasma":
            continue
        stem = photo.stem
        if norm(stem).startswith("analista "):
            stem = stem.split("_", 1)[1] if "_" in stem else stem
        photo_tokens = meaningful_name_tokens(stem.replace("_", " "))
        if not photo_tokens:
            continue
        common = analyst_tokens & photo_tokens
        score = len(common)
        subset_match = photo_tokens.issubset(analyst_tokens) or analyst_tokens.issubset(photo_tokens)
        if subset_match:
            score += 10
        if score > best_score and (score >= 2 or subset_match):
            best_file = photo
            best_score = score

    if best_file is None:
        return None
    return f"/fotos/{quote(best_file.name)}"


def find_person_photo_url(name: str) -> str | None:
    return analyst_photo_url(name)


def photo_url_from_text(text: str) -> str | None:
    if not PHOTOS_DIR.exists():
        return None
    source_tokens = meaningful_name_tokens(text)
    if not source_tokens:
        return None

    best_file: Path | None = None
    best_score = 0
    for photo in PHOTOS_DIR.iterdir():
        if not photo.is_file() or photo.suffix.lower() != ".png":
            continue
        if norm(photo.stem) in {"fantasma", "escalonamento"}:
            continue
        stem = photo.stem
        if norm(stem).startswith("analista "):
            stem = stem.split("_", 1)[1] if "_" in stem else stem
        photo_tokens = meaningful_name_tokens(stem.replace("_", " "))
        if not photo_tokens:
            continue
        common = source_tokens & photo_tokens
        score = len(common)
        if photo_tokens.issubset(source_tokens):
            score += 10
        if score > best_score and score >= 2:
            best_file = photo
            best_score = score

    if best_file is None:
        return None
    return f"/fotos/{quote(best_file.name)}"


def clean_photo_person_name(photo_url: str | None) -> str:
    if not photo_url:
        return ""
    filename = unquote(photo_url.rsplit("/", 1)[-1])
    stem = Path(filename).stem
    words = stem.replace("_", " ").split()
    if words and norm(words[0]) in {"analista", "coordenador", "gerente", "manager"}:
        words = words[1:]
    return " ".join(words).strip()


def escalation_item_from_values(values: list[str]) -> dict[str, Any] | None:
    line_text = " ".join(values)
    email = extract_email(line_text)
    photo = photo_url_from_text(line_text)
    if not photo and email:
        email_user = email.split("@", 1)[0].replace(".", " ").replace("_", " ")
        photo = photo_url_from_text(email_user)
    if not photo:
        return None

    clean_values = []
    for value in values:
        found_email = extract_email(value)
        if found_email:
            value = value.replace(found_email, "")
        value = value.strip(" -;|")
        if not value:
            continue
        if re.fullmatch(r"\d+", value):
            continue
        if norm(value) in {"nivel", "nível", "nome", "cargo", "email", "e mail"}:
            continue
        clean_values.append(value)

    name = ""
    role = ""
    if len(clean_values) >= 2:
        name = clean_values[0].replace("_", " ")
        role = clean_values[1].replace("_", " ")
    elif len(clean_values) == 1:
        name = clean_values[0].replace("_", " ")

    photo_name = clean_photo_person_name(photo)
    if not name or len(meaningful_name_tokens(name) & meaningful_name_tokens(photo_name)) == 0:
        name = photo_name or name

    return {"name": name, "role": role, "email": email, "photo": photo}


def parse_numbered_escalation(lines: list[str]) -> list[dict[str, Any]]:
    grouped: dict[int, list[str]] = {}
    order: list[int] = []
    for line in lines:
        match = re.match(r"^\s*(\d+)\s*[-–]\s*(.+?)\s*$", line)
        if not match:
            continue
        level = int(match.group(1))
        value = match.group(2).strip()
        if level not in grouped:
            grouped[level] = []
            order.append(level)
        grouped[level].append(value)

    rows: list[dict[str, Any]] = []
    for level in order:
        item = escalation_item_from_values(grouped[level])
        if item:
            rows.append(item)
    return rows


def find_escalation_file() -> Path | None:
    if not PHOTOS_DIR.exists():
        return None
    for file in PHOTOS_DIR.iterdir():
        file_name = norm(file.stem)
        if file.is_file() and (file_name.startswith("escalonamento") or file_name.startswith("escalation")):
            return file
    return None


def row_value(row: pd.Series, aliases: list[str]) -> Any:
    for alias in aliases:
        col = pick_column(pd.DataFrame(columns=row.index), [alias])
        if col and col in row.index:
            return row[col]
    return None


def extract_email(text: str) -> str:
    match = re.search(r"[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}", text)
    return match.group(0) if match else ""


def read_escalation() -> list[dict[str, Any]]:
    file = find_escalation_file()
    if file is None:
        return []

    rows: list[dict[str, Any]] = []
    try:
        if file.suffix.lower() in {".xlsx", ".xls"}:
            df = pd.read_excel(file, header=None).dropna(how="all")
        elif file.suffix.lower() == ".csv":
            df = pd.read_csv(file, sep=None, engine="python", header=None).dropna(how="all")
        elif file.suffix.lower() == ".txt":
            lines = file.read_text(encoding="utf-8", errors="ignore").splitlines()
            numbered_rows = parse_numbered_escalation(lines)
            if numbered_rows:
                return numbered_rows
            for line in lines:
                values = [part.strip() for part in re.split(r"[;|\t]", line) if part.strip()]
                if len(values) == 1:
                    values = [part.strip() for part in line.split(" - ") if part.strip()]
                item = escalation_item_from_values(values)
                if item:
                    rows.append(item)
            return rows
        else:
            return []
    except Exception:
        return []

    for _, row in df.dropna(how="all").iterrows():
        values = [str(value).strip() for value in row.values if not pd.isna(value) and str(value).strip()]
        if not values:
            continue
        item = escalation_item_from_values(values)
        if item:
            rows.append(item)
    return rows


def count_operation_analysts() -> int:
    if not PHOTOS_DIR.exists():
        return 0
    total = 0
    for photo in PHOTOS_DIR.iterdir():
        if not photo.is_file() or photo.suffix.lower() != ".png":
            continue
        if norm(photo.stem).startswith("analista "):
            total += 1
    return total


def build_payload(args: dict[str, Any] | None = None) -> dict[str, Any]:
    dataset = load_dataset()
    if dataset is None:
        return {"ready": False, "message": f"Envie a planilha XLSX ou coloque o arquivo em {DEFAULT_XLSX}"}

    full = prepare_frame(dataset)
    args = args or {}
    default_month = int(full["month"].dropna().mode().iloc[0]) if full["month"].notna().any() else datetime.now().month
    default_year = int(full["year"].dropna().mode().iloc[0]) if full["year"].notna().any() else datetime.now().year
    args = dict(args)
    args.setdefault("month", str(default_month))
    args.setdefault("year", str(default_year))
    filtered = apply_filters(full, args)
    backlog_filtered = apply_filters(full, args, include_date=False)
    open_df = backlog_filtered[backlog_filtered["status"] == "open"]
    aging_open_df = full[full["status"] == "open"]
    closed_df = filtered[filtered["status"] == "closed"]
    priority_counts = open_df["priority"].map(priority_bucket).value_counts()
    sla_closed = closed_df
    sla_hit = int(sla_closed["sla_hit"].sum()) if not sla_closed.empty else 0
    sla_miss = int(len(sla_closed) - sla_hit) if not sla_closed.empty else 0
    current_month = int(args.get("month") or default_month)
    current_year = int(args.get("year") or default_year)

    payload = {
        "ready": True,
        "source": str(dataset.path),
        "updated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "filters": {
            "years": sorted([int(x) for x in full["year"].dropna().unique()]),
            "months": [{"value": i, "label": month_name_pt(i)} for i in range(1, 13)],
            "days": sorted([int(x) for x in full["day"].dropna().unique()]),
            "types": sorted(full["type"].dropna().astype(str).unique()),
            "groups": sorted(full["group"].dropna().astype(str).unique()),
            "currentMonth": current_month,
            "currentYear": current_year,
        },
        "cards": {
            "open": int(len(filtered)),
            "closed": int(len(closed_df)),
            "backlog": int(len(open_df)),
            "operation": count_operation_analysts(),
            "unassigned": int(filtered["unassigned"].sum()),
            "critico": int(priority_counts.get("critico", 0)),
            "alto": int(priority_counts.get("alto", 0)),
            "medio": int(priority_counts.get("medio", 0)),
            "baixo": int(priority_counts.get("baixo", 0)),
        },
        "charts": {
            "monthly": monthly_counts(full[full["year"] == current_year]),
            "year_compare": same_month_year_compare(full, current_month, current_year),
            "daily": daily_counts(filtered),
            "sla": [{"label": "Atingido", "value": sla_hit}, {"label": "Perdido", "value": sla_miss}],
            "sla_group": [
                {
                    "name": group,
                    "hit": int(chunk["sla_hit"].sum()),
                    "miss": int(len(chunk) - chunk["sla_hit"].sum()),
                }
                for group, chunk in closed_df.groupby("group")
            ],
            "analysts": analyst_productivity(filtered, open_df),
            "locations": count_by(open_df["location"], 8),
            "requesters": count_by(filtered["requester"], 12),
            "offenders": count_by(filtered["offender"], 12),
        },
        "aging": aging(aging_open_df),
        "escalation": read_escalation(),
    }
    return payload


@app.route("/", methods=["GET"])
def index() -> str:
    return render_template_string(TEMPLATE, app_title=APP_TITLE)


@app.route("/favicon.ico")
def favicon() -> Response:
    svg = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64"><rect width="64" height="64" rx="12" fill="#233142"/><path d="M14 44h36v8H14zM18 32h8v8h-8zM30 22h8v18h-8zM42 12h8v28h-8z" fill="#f36b2d"/></svg>"""
    return Response(svg, mimetype="image/svg+xml")


@app.route("/fotos/<path:filename>")
def fotos(filename: str) -> Response:
    return send_from_directory(PHOTOS_DIR, filename)


@app.route("/api/dashboard")
def api_dashboard() -> Response:
    payload = build_payload(request.args.to_dict())
    return jsonify(payload)


@app.route("/upload", methods=["POST"])
def upload() -> Response:
    file = request.files.get("xlsx")
    if not file or not file.filename:
        return redirect(url_for("index"))
    target = DATA_DIR / f"glpi_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    file.save(target)
    return redirect(url_for("index"))


def add_textbox(slide: Any, left: float, top: float, width: float, height: float, text: str, size: int = 18, bold: bool = False) -> None:
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    run = frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = "Aptos"
    run.font.color.rgb = RGBColor(245, 248, 252)


def create_book(payload: dict[str, Any]) -> Path:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    bg = RGBColor(139, 139, 137)
    panel = RGBColor(116, 116, 114)
    panel_dark = RGBColor(92, 92, 90)
    blue = RGBColor(30, 149, 255)
    red = RGBColor(230, 73, 45)
    orange = RGBColor(243, 107, 45)
    purple = RGBColor(85, 71, 201)
    muted = RGBColor(235, 235, 235)
    white = RGBColor(245, 248, 252)

    current_month = payload.get("filters", {}).get("currentMonth", datetime.now().month)
    current_year = payload.get("filters", {}).get("currentYear", datetime.now().year)
    period_label = f"{month_name_pt(int(current_month))} {current_year}"
    month_cover_names = {
        1: "Janeiro",
        2: "Fevereiro",
        3: "Março",
        4: "Abril",
        5: "Maio",
        6: "Junho",
        7: "Julho",
        8: "Agosto",
        9: "Setembro",
        10: "Outubro",
        11: "Novembro",
        12: "Dezembro",
    }
    cover_period = f"{month_cover_names.get(int(current_month), month_name_pt(int(current_month)))}/{current_year}"

    def set_text(shape: Any, text: str, size: int = 14, bold: bool = False, color: RGBColor = white, align: Any | None = None, font: str = "Aptos") -> None:
        frame = shape.text_frame
        frame.clear()
        frame.margin_left = Inches(0.08)
        frame.margin_right = Inches(0.08)
        paragraph = frame.paragraphs[0]
        if align is not None:
            paragraph.alignment = align
        run = paragraph.add_run()
        run.text = text
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color

    def text(slide: Any, left: float, top: float, width: float, height: float, value: str, size: int = 14, bold: bool = False, color: RGBColor = white, align: Any | None = None, font: str = "Aptos") -> Any:
        shape = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        set_text(shape, value, size, bold, color, align, font)
        return shape

    def panel_box(slide: Any, left: float, top: float, width: float, height: float, fill: RGBColor = panel) -> Any:
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
        shape.line.color.rgb = RGBColor(86, 103, 123)
        return shape

    def logo_file(name: str) -> Path | None:
        path = PHOTOS_DIR / name
        return path if path.exists() else None

    def image_by_stem(stem: str) -> Path | None:
        if not PHOTOS_DIR.exists():
            return None
        wanted = norm(stem)
        for image in PHOTOS_DIR.iterdir():
            if image.is_file() and image.suffix.lower() == ".png" and norm(image.stem) == wanted:
                return image
        return None

    def add_logos(slide: Any, cover: bool = False, caedu: bool = False) -> None:
        stefanini = logo_file("Logo_Stefanini.png")
        caedu_logo = logo_file("Logo_Caedu.png")
        if cover:
            if stefanini:
                slide.shapes.add_picture(str(stefanini), Inches(0.48), Inches(0.52), width=Inches(2.65))
            else:
                text(slide, 0.52, 0.52, 2.65, 0.52, "stefanini", 27, True, white)
            if caedu_logo:
                slide.shapes.add_picture(str(caedu_logo), Inches(2.68), Inches(1.68), width=Inches(1.48))
            else:
                caedu = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(2.6), Inches(1.55), Inches(1.72), Inches(1.72))
                caedu.fill.background()
                caedu.line.color.rgb = caedu_lime
                caedu.line.width = Pt(3)
                text(slide, 2.77, 2.15, 1.35, 0.36, "caedu", 20, True, caedu_lime, PP_ALIGN.CENTER)
            return

        if stefanini:
            slide.shapes.add_picture(str(stefanini), Inches(0.42), Inches(0.28), width=Inches(1.35))
        if caedu and caedu_logo:
            slide.shapes.add_picture(str(caedu_logo), Inches(11.55), Inches(0.27), width=Inches(1.05))

    def pill(slide: Any, left: float, top: float, label: str, width: float = 2.0) -> None:
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.34))
        shape.fill.solid()
        shape.fill.fore_color.rgb = orange
        shape.line.color.rgb = orange
        set_text(shape, label, 10, True, white, PP_ALIGN.CENTER)

    def style_slide(slide: Any, title: str, subtitle: str | None = None) -> None:
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = bg
        top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.18))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = orange
        top_bar.line.color.rgb = orange
        add_logos(slide)
        text(slide, 1.95, 0.34, 7.3, 0.34, title, 19, True)
        if subtitle:
            text(slide, 1.97, 0.72, 7.5, 0.24, subtitle, 9, False, muted)
        text(slide, 10.35, 0.38, 2.5, 0.24, f"Atualizado: {payload.get('updated_at', '')}", 8, False, muted, PP_ALIGN.RIGHT)

    def add_chart(slide: Any, chart_type: Any, x: float, y: float, w: float, h: float, categories: list[str], series: list[tuple[str, list[int], RGBColor]]) -> Any:
        if not categories:
            categories = ["Sem dados"]
            series = [(name, [0], color) for name, _, color in series]
        chart_data = CategoryChartData()
        chart_data.categories = categories
        for name, values, _ in series:
            chart_data.add_series(name, values)
        chart = slide.shapes.add_chart(chart_type, Inches(x), Inches(y), Inches(w), Inches(h), chart_data).chart
        chart.has_legend = True
        chart.legend.include_in_layout = False
        plot = chart.plots[0]
        plot.has_data_labels = True
        labels = plot.data_labels
        labels.show_value = True
        labels.position = XL_LABEL_POSITION.OUTSIDE_END
        labels.font.size = Pt(8)
        labels.font.color.rgb = white
        for idx, serie in enumerate(chart.series):
            serie.format.fill.solid()
            serie.format.fill.fore_color.rgb = series[idx][2]
        chart.category_axis.tick_labels.font.size = Pt(8)
        chart.value_axis.tick_labels.font.size = Pt(8)
        chart.category_axis.tick_labels.font.color.rgb = white
        chart.value_axis.tick_labels.font.color.rgb = white
        chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(90, 106, 124)
        return chart

    def metric_card(slide: Any, left: float, top: float, label: str, value: Any, fill: RGBColor) -> None:
        panel_box(slide, left, top, 2.25, 1.02, panel_dark)
        accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(0.08), Inches(1.02))
        accent.fill.solid()
        accent.fill.fore_color.rgb = fill
        accent.line.color.rgb = fill
        text(slide, left + 0.18, top + 0.16, 1.9, 0.34, str(value), 24, True, white)
        text(slide, left + 0.18, top + 0.62, 1.9, 0.24, label, 9, True, muted)

    slide = prs.slides.add_slide(blank)
    caedu_lime = RGBColor(205, 211, 20)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = bg
    border = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.04), Inches(0.04), Inches(13.25), Inches(7.42))
    border.fill.background()
    border.line.color.rgb = RGBColor(235, 235, 235)
    border.line.width = Pt(1)

    add_logos(slide, cover=True)

    text(slide, 1.02, 3.55, 6.2, 0.68, "BOOK MENSAL", 43, False, white, None, "Aptos Light")
    text(slide, 1.05, 4.45, 2.3, 0.5, "AMS", 32, False, white, None, "Bahnschrift Condensed")
    period_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.95), Inches(5.35), Inches(3.22), Inches(0.7))
    period_box.fill.solid()
    period_box.fill.fore_color.rgb = white
    period_box.line.color.rgb = white
    set_text(period_box, cover_period, 18, True, RGBColor(0, 0, 0), PP_ALIGN.LEFT, "Bahnschrift Condensed")

    book_image = image_by_stem("Imagem_book_Caedu")
    if book_image:
        slide.shapes.add_picture(str(book_image), Inches(7.25), Inches(0.85), width=Inches(5.35))

    slide = prs.slides.add_slide(blank)
    style_slide(slide, f"Book mensal - Caedu AMS", f"Resumo executivo de chamados | {period_label}")
    cards = payload["cards"]
    text(slide, 0.65, 1.12, 7.4, 0.62, period_label, 34, True)
    text(slide, 0.68, 1.76, 8.2, 0.38, "Visão consolidada da operação AMS, backlog, produtividade e recorrências do período.", 13, False, muted)
    summary = [
        ("Abertos", cards["open"], orange),
        ("Fechados", cards["closed"], blue),
        ("Backlog", cards["backlog"], red),
        ("Analistas", cards["operation"], blue),
    ]
    for i, (label, value, color) in enumerate(summary):
        metric_card(slide, 0.7 + i * 2.55, 2.45, label, value, color)
    metric_card(slide, 0.7, 3.85, "Não atribuídos", cards.get("unassigned", 0), orange)
    metric_card(slide, 3.25, 3.85, "Crítico", cards.get("critico", 0), red)
    metric_card(slide, 5.8, 3.85, "Alto", cards.get("alto", 0), orange)
    metric_card(slide, 8.35, 3.85, "Médio/Baixo", int(cards.get("medio", 0)) + int(cards.get("baixo", 0)), purple)
    panel_box(slide, 0.65, 5.55, 12.05, 0.78, panel_dark)
    text(slide, 0.88, 5.78, 11.55, 0.24, f"Fonte: {payload.get('source', '')}", 9, False, muted)

    slide = prs.slides.add_slide(blank)
    style_slide(slide, "Abertos x Fechados x Backlog", f"Evolução mensal | {current_year}")
    panel_box(slide, 0.45, 1.08, 12.45, 5.9)
    pill(slide, 0.72, 1.33, "Mensal", 1.25)
    data = payload["charts"]["monthly"][:12]
    add_chart(
        slide,
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        0.8,
        1.78,
        11.7,
        4.8,
        [item["label"] for item in data],
        [
            ("Abertos", [item["abertos"] for item in data], blue),
            ("Fechados", [item["fechados"] for item in data], orange),
            ("Backlog", [item["backlog"] for item in data], purple),
        ],
    )

    slide = prs.slides.add_slide(blank)
    style_slide(slide, "Comparativo e SLA", f"Mesmo mês ano atual x ano anterior | SLA geral")
    panel_box(slide, 0.45, 1.08, 6.1, 5.85)
    panel_box(slide, 6.78, 1.08, 6.1, 5.85)
    pill(slide, 0.72, 1.33, "Ano atual x anterior", 2.0)
    compare = payload["charts"].get("year_compare", [])
    add_chart(
        slide,
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        0.82,
        1.85,
        5.35,
        4.55,
        [item["label"] for item in compare],
        [
            ("Abertos", [item["abertos"] for item in compare], blue),
            ("Fechados", [item["fechados"] for item in compare], orange),
        ],
    )
    pill(slide, 7.05, 1.33, "SLA Geral", 1.25)
    sla = payload["charts"]["sla"]
    add_chart(
        slide,
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        7.15,
        1.85,
        5.35,
        4.55,
        [item["label"] for item in sla],
        [("Total", [item["value"] for item in sla], blue)],
    )

    slide = prs.slides.add_slide(blank)
    style_slide(slide, "Top solicitantes e ofensores", "Principais origens e recorrências de chamados")
    panel_box(slide, 0.45, 1.08, 6.1, 5.85)
    panel_box(slide, 6.78, 1.08, 6.1, 5.85)
    for title, items, x in [
        ("Top solicitantes", payload["charts"]["requesters"][:8], 0.7),
        ("Top ofensores", payload["charts"]["offenders"][:8], 6.8),
    ]:
        pill(slide, x, 1.33, title, 1.7)
        for idx, item in enumerate(items):
            y = 1.9 + idx * 0.48
            text(slide, x, y, 4.75, 0.22, item["name"][:54], 9, False, white)
            bar_w = min(4.2, 0.55 + (float(item["value"]) / max([i["value"] for i in items] or [1])) * 3.65)
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.25), Inches(bar_w), Inches(0.12))
            bar.fill.solid()
            bar.fill.fore_color.rgb = blue
            bar.line.color.rgb = blue
            text(slide, x + 4.95, y + 0.05, 0.5, 0.18, str(item["value"]), 8, True, orange, PP_ALIGN.RIGHT)

    slide = prs.slides.add_slide(blank)
    style_slide(slide, "Produtividade por analista", "Resolvidos no período e backlog atual por responsável")
    panel_box(slide, 0.45, 1.08, 12.45, 5.9)
    pill(slide, 0.72, 1.33, "Analistas", 1.25)
    analysts = payload["charts"]["analysts"][:8]
    add_chart(
        slide,
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        0.78,
        1.8,
        11.75,
        4.75,
        [item["name"][:22] for item in analysts],
        [
            ("Resolvidos", [item["resolved"] for item in analysts], blue),
            ("Backlog", [item["backlog"] for item in analysts], orange),
        ],
    )

    slide = prs.slides.add_slide(blank)
    style_slide(slide, "Backlog e SLA por grupo", "Aging completo e performance por grupo solucionador")
    panel_box(slide, 0.45, 1.08, 6.1, 5.85)
    panel_box(slide, 6.78, 1.08, 6.1, 5.85)
    pill(slide, 0.72, 1.33, "Aging Backlog", 1.45)
    aging_rows = payload.get("aging", [])[:6]
    table = slide.shapes.add_table(len(aging_rows) + 1, 5, Inches(0.75), Inches(1.85), Inches(5.45), Inches(3.7)).table
    headers = ["Grupo", "0-7", "8-15", "+15", "Total"]
    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        cell.fill.solid()
        cell.fill.fore_color.rgb = red
        set_text(cell, header, 7, True, white, PP_ALIGN.CENTER)
    for row_idx, item in enumerate(aging_rows, start=1):
        values = [item["group"][:24], str(item["d1_7"]), str(item["d8_15"]), str(item["d16_plus"]), str(item["total"])]
        for col, value in enumerate(values):
            cell = table.cell(row_idx, col)
            cell.fill.solid()
            cell.fill.fore_color.rgb = panel_dark
            set_text(cell, value, 7, col == 0, white if col == 0 else muted, PP_ALIGN.CENTER if col else None)

    pill(slide, 7.05, 1.33, "SLA por grupo", 1.5)
    sla_group = payload["charts"].get("sla_group", [])[:6]
    add_chart(
        slide,
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        7.1,
        1.85,
        5.35,
        4.55,
        [item["name"][:20] for item in sla_group],
        [
            ("Atingido", [item["hit"] for item in sla_group], blue),
            ("Perdido", [item["miss"] for item in sla_group], purple),
        ],
    )

    slide = prs.slides.add_slide(blank)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = bg
    border = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.04), Inches(0.04), Inches(13.25), Inches(7.42))
    border.fill.background()
    border.line.color.rgb = RGBColor(235, 235, 235)
    border.line.width = Pt(1)
    if book_image:
        slide.shapes.add_picture(str(book_image), Inches(4.05), Inches(0.45), width=Inches(4.35))
    stefanini = logo_file("Logo_Stefanini.png")
    caedu_logo = logo_file("Logo_Caedu.png")
    if stefanini:
        slide.shapes.add_picture(str(stefanini), Inches(2.75), Inches(4.18), width=Inches(2.95))
    else:
        text(slide, 2.85, 4.25, 2.7, 0.5, "stefanini", 28, True, white)
    if caedu_logo:
        slide.shapes.add_picture(str(caedu_logo), Inches(6.25), Inches(4.05), width=Inches(1.0))
    text(slide, 3.2, 5.1, 6.9, 0.75, "OBRIGADO!", 45, False, white, PP_ALIGN.CENTER, "Aptos Light")

    out = OUTPUT_DIR / f"book_mensal_caedu_{datetime.now():%Y%m%d_%H%M%S}.pptx"
    prs.save(out)
    return out


@app.route("/book")
def book() -> Response:
    payload = build_payload(request.args.to_dict())
    if not payload.get("ready"):
        return jsonify(payload), 400
    output = create_book(payload)
    return send_file(output, as_attachment=True, download_name=output.name)


TEMPLATE = r"""
<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{{ app_title }}</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.7/dist/chart.umd.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js"></script>
  <style>
    :root {
      --bg: #233142;
      --panel: rgba(75, 91, 108, .78);
      --panel-strong: rgba(33, 42, 55, .9);
      --line: #607286;
      --text: #f5f8fc;
      --muted: #b7c2cf;
      --blue: #1e95ff;
      --red: #e6492d;
      --orange: #f36b2d;
      --purple: #5547c9;
      --green: #46b37a;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      color: var(--text);
      font-family: Inter, "Segoe UI", Arial, sans-serif;
      background:
        linear-gradient(135deg, rgba(35,49,66,.96), rgba(57,71,89,.92)),
        radial-gradient(circle at 85% 15%, rgba(246,107,45,.12), transparent 34%),
        #233142;
      letter-spacing: 0;
    }
    .page { width: min(1540px, 100%); margin: 0 auto; padding: 18px; }
    header {
      display: grid;
      grid-template-columns: 300px 300px minmax(0, 1fr) 160px;
      gap: 14px;
      align-items: stretch;
      margin-bottom: 14px;
    }
    .brand, .criticality, .filters, .ops-card, .section {
      background: var(--panel);
      border: 1px solid rgba(255,255,255,.08);
      box-shadow: inset 0 0 0 1px rgba(255,255,255,.03);
      border-radius: 8px;
    }
    .brand, .criticality { padding: 10px 12px; }
    h1 { font-size: 20px; margin: 0 0 8px; }
    h1 span { color: var(--orange); }
    .criticality h2 {
      margin: 0 0 8px;
      text-align: center;
      font-size: 18px;
      line-height: 1.05;
    }
    .mini-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 8px; }
    .metric {
      border: 2px solid var(--orange);
      border-radius: 7px;
      min-height: 70px;
      display: grid;
      place-items: center;
      background: rgba(26,33,43,.8);
      text-align: center;
    }
    .metric.hot { background: linear-gradient(180deg, #f05b31, #de3f28); }
    .metric b { font-size: 32px; line-height: 1; }
    .metric span { font-size: 12px; font-weight: 700; }
    .filters {
      padding: 10px;
      display: grid;
      min-width: 0;
      overflow: hidden;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      grid-template-areas:
        "day day month month year year"
        "type type type group group group";
      gap: 8px 10px;
      align-items: end;
    }
    .filter-day { grid-area: day; }
    .filter-month { grid-area: month; }
    .filter-year { grid-area: year; }
    .filter-type { grid-area: type; }
    .filter-group { grid-area: group; }
    .filters label {
      min-width: 0;
      width: 100%;
      justify-self: stretch;
    }
    .filters select {
      min-width: 0;
      width: 100%;
      max-width: 100%;
    }
    label { display: grid; gap: 5px; color: var(--muted); font-weight: 700; font-size: 12px; }
    select, input[type=file] {
      display: block;
      width: 100%;
      max-width: 100%;
      min-height: 40px;
      border: 1px solid #b87552;
      color: var(--text);
      background: #344252;
      border-radius: 4px;
      padding: 0 10px;
    }
    button, .button {
      min-height: 40px;
      border: 0;
      border-radius: 6px;
      color: white;
      background: linear-gradient(180deg, #f5793f, #dc3f2b);
      font-weight: 800;
      padding: 0 14px;
      cursor: pointer;
      text-decoration: none;
      display: inline-grid;
      place-items: center;
      white-space: nowrap;
    }
    .ops-card {
      min-width: 0;
      padding: 12px;
      display: grid;
      place-items: center;
      border: 2px solid var(--orange);
      text-align: center;
    }
    .ops-card b { font-size: 46px; }
    .ops-card span { color: white; background: var(--red); border-radius: 6px; padding: 5px; font-size: 12px; font-weight: 800; }
    .ops-card .button {
      width: 100%;
      min-height: 34px;
      margin-top: 8px;
      padding: 0 8px;
      font-size: 12px;
    }
    main { display: grid; gap: 14px; }
    .grid-2 { display: grid; grid-template-columns: 1.15fr 1fr; gap: 14px; }
    .section { padding: 14px; min-height: 230px; }
    .section h2 {
      display: inline-block;
      margin: -2px 0 12px;
      padding: 5px 12px;
      border-radius: 999px;
      background: linear-gradient(90deg, var(--orange), var(--red));
      font-size: 13px;
      line-height: 1;
    }
    .chart-wrap { position: relative; height: 220px; }
    .chart-tall { height: 380px; }
    .aging table { width: 100%; border-collapse: collapse; font-weight: 700; }
    .aging th { background: var(--red); color: white; padding: 8px; font-size: 12px; }
    .aging td { border: 1px solid #326398; padding: 8px; background: rgba(42,62,84,.72); }
    .cards {
      display: grid;
      grid-template-columns: repeat(3, minmax(220px, 1fr));
      gap: 12px;
    }
    .escalation {
      min-height: 118px;
      display: grid;
      grid-template-columns: auto 1fr;
      gap: 18px;
      align-items: center;
    }
    .escalation h2 { margin: 0; }
    .escalation-list {
      display: flex;
      gap: 18px;
      align-items: center;
      overflow-x: auto;
      padding: 4px 2px;
    }
    .escalation-card {
      min-width: 72px;
      display: grid;
      justify-items: center;
      gap: 6px;
      text-align: center;
      color: var(--text);
    }
    .escalation-card .avatar {
      width: 64px;
      height: 64px;
      border: 2px solid var(--orange);
    }
    .avatar-wrap {
      position: relative;
      display: grid;
      place-items: center;
    }
    .email-popover {
      position: absolute;
      left: 50%;
      top: calc(100% + 6px);
      transform: translateX(-50%);
      z-index: 10;
      min-width: 172px;
      max-width: 190px;
      display: none;
      grid-template-columns: 1fr auto;
      gap: 5px;
      align-items: center;
      padding: 5px;
      border: 1px solid rgba(255,255,255,.14);
      border-radius: 6px;
      background: #18212d;
      box-shadow: 0 10px 28px rgba(0,0,0,.35);
      color: var(--text);
      font-size: 9px;
      line-height: 1.1;
    }
    .email-popover strong {
      min-width: 0;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }
    .avatar-wrap:hover .email-popover,
    .avatar-wrap:focus-within .email-popover {
      display: grid;
    }
    .copy-email {
      min-height: 20px;
      border-radius: 4px;
      padding: 0 5px;
      font-size: 9px;
    }
    .escalation-card b {
      max-width: 150px;
      min-height: 30px;
      font-size: 12px;
      line-height: 1.2;
      overflow-wrap: anywhere;
    }
    .escalation-card span {
      max-width: 150px;
      min-height: 26px;
      color: var(--muted);
      font-size: 11px;
      line-height: 1.15;
      overflow-wrap: anywhere;
    }
    .person {
      min-height: 155px;
      background: #202833;
      border: 1px solid #4c5868;
      border-radius: 8px;
      padding: 16px;
      display: grid;
      grid-template-columns: 58px 1fr;
      gap: 12px;
      align-items: start;
    }
    .avatar {
      width: 58px;
      height: 58px;
      border-radius: 50%;
      background: linear-gradient(135deg, var(--blue), var(--orange));
      display: grid;
      place-items: center;
      font-weight: 900;
      overflow: hidden;
      flex: 0 0 auto;
    }
    .avatar img {
      width: 100%;
      height: 100%;
      object-fit: cover;
      display: block;
    }
    .person b { font-size: 14px; }
    .person dl { margin: 16px 0 0; display: grid; gap: 4px; color: var(--muted); }
    .person dd, .person dt { margin: 0; font-size: 12px; }
    .backlog-link {
      width: fit-content;
      border: 0;
      background: transparent;
      color: var(--text);
      padding: 0;
      font: inherit;
      text-decoration: underline;
      cursor: pointer;
    }
    .modal {
      position: fixed;
      inset: 0;
      z-index: 50;
      display: none;
      place-items: center;
      padding: 24px;
      background: rgba(9, 14, 21, .62);
    }
    .modal.open { display: grid; }
    .modal-panel {
      width: min(760px, 100%);
      max-height: min(680px, 86vh);
      display: grid;
      grid-template-rows: auto 1fr auto;
      gap: 12px;
      padding: 16px;
      border: 1px solid rgba(255,255,255,.12);
      border-radius: 8px;
      background: #202a36;
      box-shadow: 0 24px 70px rgba(0,0,0,.42);
    }
    .modal-head {
      display: flex;
      justify-content: space-between;
      gap: 12px;
      align-items: center;
    }
    .modal-head h3 { margin: 0; font-size: 18px; }
    .modal-body { overflow: auto; }
    .modal table { width: 100%; border-collapse: collapse; }
    .modal th, .modal td {
      padding: 8px;
      border-bottom: 1px solid rgba(255,255,255,.08);
      text-align: left;
      font-size: 13px;
    }
    .modal th { color: var(--muted); }
    .modal-actions { display: flex; justify-content: flex-end; gap: 8px; }
    .upload {
      display: flex;
      gap: 8px;
      align-items: end;
      margin-top: 12px;
      justify-content: space-between;
      flex-wrap: wrap;
    }
    .upload-fields {
      display: flex;
      gap: 8px;
      align-items: end;
      flex-wrap: wrap;
    }
    .empty { padding: 40px; text-align: center; color: var(--muted); }
    body.exporting-pdf .upload,
    body.exporting-pdf .modal {
      display: none !important;
    }
    @media (max-width: 1000px) {
      header, .grid-2 { grid-template-columns: 1fr; }
      .filters {
        grid-template-columns: repeat(2, 1fr);
        grid-template-areas:
          "day month"
          "year type"
          "group group"
          "book book";
      }
      .cards { grid-template-columns: 1fr; }
    }
    @media print {
      body {
        background: #233142;
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }
      .page { width: 100%; padding: 8px; }
      .upload, .modal { display: none !important; }
      .section, .brand, .criticality, .filters, .ops-card {
        break-inside: avoid;
        box-shadow: none;
      }
      button, .button { display: none !important; }
      .backlog-link {
        display: inline !important;
        color: var(--text);
        text-decoration: none;
      }
    }
  </style>
</head>
<body>
  <div class="page">
    <header>
      <section class="brand">
        <h1>Painel BI - <span>Caedu</span></h1>
        <div class="mini-grid">
          <div class="metric hot"><b id="m-open">0</b><span>Abertos</span></div>
          <div class="metric hot"><b id="m-closed">0</b><span>Fechados</span></div>
          <div class="metric"><b id="m-old">0</b><span>Não Atribuídos</span></div>
          <div class="metric"><b id="m-backlog">0</b><span>Backlog</span></div>
        </div>
      </section>
      <section class="criticality">
        <h2>Criticidades Backlog</h2>
        <div class="mini-grid">
          <div class="metric"><b id="m-critical">0</b><span>Crítico</span></div>
          <div class="metric"><b id="m-high">0</b><span>Alto</span></div>
          <div class="metric"><b id="m-medium">0</b><span>Médio</span></div>
          <div class="metric"><b id="m-low">0</b><span>Baixo</span></div>
        </div>
      </section>
      <section class="filters">
        <label class="filter-day">Dia<select id="day"></select></label>
        <label class="filter-month">Mês<select id="month"></select></label>
        <label class="filter-year">Ano<select id="year"></select></label>
        <label class="filter-type">Tipo Ticket<select id="type"></select></label>
        <label class="filter-group">Grupo Solucionador<select id="group"></select></label>
      </section>
      <aside class="ops-card"><b id="m-operation">0</b><span>Analistas em Operação</span><a class="button" id="book" href="/book">Criar book</a></aside>
    </header>
    <main id="dashboard">
      <section class="grid-2">
        <div class="section"><h2>Abertos x Fechados x Backlog Mensal</h2><div class="chart-wrap"><canvas id="monthly"></canvas></div></div>
        <div class="section"><h2>Comparativo Mesmo Mês Ano Atual x Ano Anterior</h2><div class="chart-wrap"><canvas id="yearCompare"></canvas></div></div>
      </section>
      <section class="grid-2">
        <div class="section"><h2>SLA Geral</h2><div class="chart-wrap"><canvas id="sla"></canvas></div></div>
        <div class="section"><h2>Produtividade Analista no Período</h2><div class="chart-wrap"><canvas id="analysts"></canvas></div></div>
      </section>
      <section class="grid-2">
        <div class="section aging"><h2>Aging Backlog</h2><table><thead><tr><th>Grupo Solucionador</th><th>0-7 dias</th><th>8-15 dias</th><th>+15 dias</th><th>Total</th></tr></thead><tbody id="aging"></tbody></table></div>
        <div class="section"><h2>SLA Por Grupo Solucionador</h2><div class="chart-wrap"><canvas id="slaGroup"></canvas></div></div>
      </section>
      <section class="section escalation"><h2>Escalonamento AMS CAEDU</h2><div class="escalation-list" id="escalation"></div></section>
      <section class="section"><h2>Produtividade Detalhe</h2><div class="cards" id="people"></div></section>
      <section class="section"><h2>Abertos por Dia</h2><div class="chart-wrap"><canvas id="daily"></canvas></div></section>
      <section class="section"><h2>Abertos por Localidade</h2><div class="chart-wrap"><canvas id="locations"></canvas></div></section>
      <section class="section"><h2>Top Solicitantes</h2><div class="chart-wrap chart-tall"><canvas id="requesters"></canvas></div></section>
      <section class="section"><h2>Top Ofensores</h2><div class="chart-wrap chart-tall"><canvas id="offenders"></canvas></div></section>
    </main>
    <form class="upload" method="post" action="/upload" enctype="multipart/form-data">
      <div class="upload-fields">
        <label>Atualizar planilha<input type="file" name="xlsx" accept=".xlsx,.xls"></label>
        <button type="submit">Enviar XLSX</button>
      </div>
      <button type="button" id="pdfScreen">Gerar PDF da tela atual</button>
    </form>
  </div>
  <div class="modal" id="backlogModal" aria-hidden="true">
    <section class="modal-panel">
      <div class="modal-head">
        <h3 id="backlogTitle">Backlog</h3>
        <button type="button" id="closeBacklog">Fechar</button>
      </div>
      <div class="modal-body">
        <table>
          <thead><tr><th>Chamado</th><th>Categoria</th></tr></thead>
          <tbody id="backlogRows"></tbody>
        </table>
      </div>
      <div class="modal-actions">
        <button type="button" id="copyBacklog">Copiar todos</button>
      </div>
    </section>
  </div>
  <script>
    const charts = {};
    let analystBacklog = {};
    let currentBacklogItems = [];
    const colors = { blue: '#1e95ff', red: '#e6492d', orange: '#f36b2d', purple: '#5547c9', text: '#f5f8fc', grid: 'rgba(255,255,255,.12)' };
    Chart.defaults.color = colors.text;
    Chart.defaults.font.family = 'Inter, Segoe UI, Arial, sans-serif';

    function esc(value) {
      return String(value || '').replace(/[&<>"']/g, char => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[char]));
    }
    function params() {
      const p = new URLSearchParams();
      for (const id of ['day', 'month', 'year', 'type', 'group']) {
        const v = document.getElementById(id)?.value;
        if (v && v !== 'Todos') p.set(id, v);
      }
      return p;
    }
    function setOptions(id, values, selected) {
      const el = document.getElementById(id);
      const current = el.value || selected;
      el.innerHTML = '<option>Todos</option>' + values.map(v => {
        const value = typeof v === 'object' ? v.value : v;
        const label = typeof v === 'object' ? v.label : v;
        return `<option value="${value}">${label}</option>`;
      }).join('');
      if ([...el.options].some(o => o.value == current)) el.value = current;
    }
    function makeChart(id, type, labels, datasets, indexAxis) {
      charts[id]?.destroy();
      charts[id] = new Chart(document.getElementById(id), {
        type,
        data: { labels, datasets },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          indexAxis: indexAxis || 'x',
          plugins: { legend: { labels: { boxWidth: 10 } } },
          scales: {
            x: { grid: { color: colors.grid } },
            y: { beginAtZero: true, grid: { color: colors.grid } }
          }
        }
      });
    }
    function barData(items, color) {
      return [{ label: 'Total', data: items.map(i => i.value), backgroundColor: color, borderRadius: 2 }];
    }
    async function load() {
      const response = await fetch('/api/dashboard?' + params().toString());
      const data = await response.json();
      if (!data.ready) {
        document.getElementById('dashboard').innerHTML = `<section class="section empty">${data.message}</section>`;
        return;
      }
      setOptions('year', data.filters.years, data.filters.currentYear);
      setOptions('month', data.filters.months, data.filters.currentMonth);
      setOptions('day', data.filters.days);
      setOptions('type', data.filters.types);
      setOptions('group', data.filters.groups);
      document.getElementById('m-open').textContent = data.cards.open;
      document.getElementById('m-closed').textContent = data.cards.closed;
      document.getElementById('m-backlog').textContent = data.cards.backlog;
      document.getElementById('m-old').textContent = data.cards.unassigned;
      document.getElementById('m-operation').textContent = data.cards.operation;
      document.getElementById('m-critical').textContent = data.cards.critico;
      document.getElementById('m-high').textContent = data.cards.alto;
      document.getElementById('m-medium').textContent = data.cards.medio;
      document.getElementById('m-low').textContent = data.cards.baixo;
      document.getElementById('book').href = '/book?' + params().toString();

      makeChart('monthly', 'bar', data.charts.monthly.map(i => i.label), [
        { label: 'Abertos', data: data.charts.monthly.map(i => i.abertos), backgroundColor: colors.blue },
        { label: 'Fechados', data: data.charts.monthly.map(i => i.fechados), backgroundColor: colors.orange },
        { label: 'Backlog', data: data.charts.monthly.map(i => i.backlog), backgroundColor: colors.purple }
      ]);
      makeChart('yearCompare', 'bar', data.charts.year_compare.map(i => i.label), [
        { label: 'Abertos', data: data.charts.year_compare.map(i => i.abertos), backgroundColor: colors.blue },
        { label: 'Fechados', data: data.charts.year_compare.map(i => i.fechados), backgroundColor: colors.orange }
      ]);
      makeChart('sla', 'bar', data.charts.sla.map(i => i.label), barData(data.charts.sla, colors.blue));
      makeChart('analysts', 'bar', data.charts.analysts.map(i => i.name), [
        { label: 'Resolvidos', data: data.charts.analysts.map(i => i.resolved), backgroundColor: colors.blue },
        { label: 'Backlog', data: data.charts.analysts.map(i => i.backlog), backgroundColor: colors.orange }
      ]);
      makeChart('slaGroup', 'bar', data.charts.sla_group.map(i => i.name), [
        { label: 'Atingido', data: data.charts.sla_group.map(i => i.hit), backgroundColor: colors.blue },
        { label: 'Perdido', data: data.charts.sla_group.map(i => i.miss), backgroundColor: colors.purple }
      ]);
      makeChart('daily', 'bar', data.charts.daily.map(i => i.label), [
        { label: 'Abertos', data: data.charts.daily.map(i => i.abertos), backgroundColor: colors.blue },
        { label: 'Fechados', data: data.charts.daily.map(i => i.fechados), backgroundColor: colors.orange },
        { label: 'Backlog', data: data.charts.daily.map(i => i.backlog), type: 'line', borderColor: colors.purple, backgroundColor: colors.purple }
      ]);
      makeChart('locations', 'bar', data.charts.locations.map(i => i.name), barData(data.charts.locations, colors.blue));
      makeChart('requesters', 'bar', data.charts.requesters.map(i => i.name), barData(data.charts.requesters, colors.blue), 'y');
      makeChart('offenders', 'bar', data.charts.offenders.map(i => i.name), barData(data.charts.offenders, colors.blue), 'y');

      document.getElementById('aging').innerHTML = data.aging.map(i => `<tr><td>${i.group}</td><td>${i.d1_7}</td><td>${i.d8_15}</td><td>${i.d16_plus}</td><td>${i.total}</td></tr>`).join('');
      analystBacklog = {};
      document.getElementById('people').innerHTML = data.charts.analysts.map(i => {
        analystBacklog[i.name] = i.backlog_items || [];
        const avatar = i.photo
          ? '<img src="' + i.photo + '" alt="">'
          : i.name.slice(0,1).toUpperCase();
        return '<article class="person"><div class="avatar">' + avatar + '</div><div><b>' + i.name + '</b><dl><dt>Tickets Resolvidos</dt><dd>' + i.resolved + '</dd><dt><button class="backlog-link" type="button" data-analyst="' + esc(i.name) + '">Backlog</button></dt><dd>' + i.backlog + '</dd></dl></div></article>';
      }).join('');
      document.getElementById('escalation').innerHTML = (data.escalation || []).map(i => {
        if (!i.photo) return '';
        const avatar = '<img src="' + esc(i.photo) + '" alt="">';
        const email = esc(i.email || '');
        const name = esc(i.name || '');
        const role = esc(i.role || '');
        const popover = email ? '<div class="email-popover"><strong>' + email + '</strong><button class="button copy-email" type="button" data-email="' + email + '">Copiar</button></div>' : '';
        return '<article class="escalation-card"><b>' + name + '</b><div class="avatar-wrap"><div class="avatar">' + avatar + '</div>' + popover + '</div><span>' + role + '</span></article>';
      }).join('');
    }
    document.addEventListener('click', async event => {
      const button = event.target.closest('.copy-email');
      if (!button) return;
      try {
        await navigator.clipboard.writeText(button.dataset.email || '');
        button.textContent = 'Copiado';
        setTimeout(() => button.textContent = 'Copiar', 1200);
      } catch {
        button.textContent = 'Erro';
        setTimeout(() => button.textContent = 'Copiar', 1200);
      }
    });
    document.addEventListener('click', event => {
      const link = event.target.closest('.backlog-link');
      if (!link) return;
      const analyst = link.dataset.analyst || '';
      currentBacklogItems = analystBacklog[analyst] || [];
      document.getElementById('backlogTitle').textContent = 'Backlog - ' + analyst;
      document.getElementById('backlogRows').innerHTML = currentBacklogItems.length
        ? currentBacklogItems.map(item => '<tr><td>' + esc(item.id) + '</td><td>' + esc(item.category) + '</td></tr>').join('')
        : '<tr><td colspan="2">Sem chamados em backlog</td></tr>';
      document.getElementById('backlogModal').classList.add('open');
      document.getElementById('backlogModal').setAttribute('aria-hidden', 'false');
    });
    document.getElementById('closeBacklog').addEventListener('click', () => {
      document.getElementById('backlogModal').classList.remove('open');
      document.getElementById('backlogModal').setAttribute('aria-hidden', 'true');
    });
    document.getElementById('copyBacklog').addEventListener('click', async event => {
      const text = currentBacklogItems.map(item => item.id + ' - ' + item.category).join('\n');
      try {
        await navigator.clipboard.writeText(text);
        event.target.textContent = 'Copiado';
        setTimeout(() => event.target.textContent = 'Copiar todos', 1200);
      } catch {
        event.target.textContent = 'Erro';
        setTimeout(() => event.target.textContent = 'Copiar todos', 1200);
      }
    });
    document.getElementById('pdfScreen').addEventListener('click', async event => {
      const button = event.currentTarget;
      button.textContent = 'Gerando PDF...';
      button.disabled = true;
      document.body.classList.add('exporting-pdf');
      await new Promise(resolve => requestAnimationFrame(resolve));
      try {
        const target = document.querySelector('.page');
        const canvas = await html2canvas(target, {
          scale: 2,
          backgroundColor: '#233142',
          useCORS: true,
          logging: false,
          windowWidth: document.documentElement.scrollWidth,
          windowHeight: document.documentElement.scrollHeight
        });
        const imgData = canvas.toDataURL('image/png');
        const { jsPDF } = window.jspdf;
        const pdf = new jsPDF('p', 'mm', 'a4');
        const pageWidth = pdf.internal.pageSize.getWidth();
        const pageHeight = pdf.internal.pageSize.getHeight();
        const imgWidth = pageWidth;
        const imgHeight = canvas.height * imgWidth / canvas.width;
        let heightLeft = imgHeight;
        let position = 0;

        pdf.addImage(imgData, 'PNG', 0, position, imgWidth, imgHeight);
        heightLeft -= pageHeight;
        while (heightLeft > 0) {
          position = heightLeft - imgHeight;
          pdf.addPage();
          pdf.addImage(imgData, 'PNG', 0, position, imgWidth, imgHeight);
          heightLeft -= pageHeight;
        }
        const now = new Date();
        const stamp = now.toISOString().slice(0, 19).replace(/[-:T]/g, '');
        pdf.save('painel_bi_caedu_' + stamp + '.pdf');
      } catch (error) {
        alert('Não foi possível gerar o PDF da tela atual.');
      } finally {
        document.body.classList.remove('exporting-pdf');
        button.disabled = false;
        button.textContent = 'Gerar PDF da tela atual';
      }
    });
    document.addEventListener('change', event => {
      if (['day', 'month', 'year', 'type', 'group'].includes(event.target.id)) load();
    });
    load();
  </script>
</body>
</html>
"""


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
