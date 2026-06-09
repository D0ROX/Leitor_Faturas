from __future__ import annotations

import json
import mimetypes
import re
import sys
import tempfile
import traceback
import unicodedata
import uuid
import webbrowser
from dataclasses import dataclass
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlparse

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pypdf import PdfReader


APP_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
STATIC_DIR = APP_DIR / "static"
TEMPLATE_PATH = APP_DIR / "templates" / "Modelo Consumo Mensal.xlsx"
GENERATED_DIR = Path(tempfile.gettempdir()) / "leitor_faturas_outputs"
HOST = "127.0.0.1"
PORT = 8765
DOWNLOADS: dict[str, Path] = {}


@dataclass
class PdfPart:
    filename: str
    content: bytes


def money_from_br(value: str | None) -> float | None:
    if not value:
        return None
    cleaned = value.replace("R$", "").replace(".", "").replace(",", ".").strip()
    if cleaned in {"", "-"}:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def int_from_br(value: str | None) -> int | None:
    if not value:
        return None
    digits = re.sub(r"\D", "", value)
    return int(digits) if digits else None


def normalize_spaces(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def normalize_key(value: str | None) -> str:
    if not value:
        return ""
    normalized = normalize_spaces(value).lower()
    normalized = "".join(
        char for char in unicodedata.normalize("NFKD", normalized)
        if not unicodedata.combining(char)
    )
    replacements = {
        "p/b": "pb",
        "mono": "pb",
        "colorida": "color",
        "coloridas": "color",
        "colorido": "color",
        "coloridos": "color",
    }
    for old, new in replacements.items():
        normalized = normalized.replace(old, new)
    normalized = re.sub(r"[^a-z0-9]+", " ", normalized)
    return normalize_spaces(normalized)


def text_items(page: Any) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []

    def visitor(text: str, _cm: Any, tm: Any, _font_dict: Any, _font_size: float) -> None:
        stripped = normalize_spaces(text)
        if stripped:
            items.append({"x": float(tm[4]), "y": float(tm[5]), "text": stripped})

    page.extract_text(visitor_text=visitor)
    return items


def visual_rows(items: list[dict[str, Any]], tolerance: float = 3.0) -> list[dict[str, Any]]:
    visible = [item for item in items if item["y"] > 20]
    visible.sort(key=lambda item: (-item["y"], item["x"]))

    groups: list[list[dict[str, Any]]] = []
    for item in visible:
        for group in groups:
            if abs(group[0]["y"] - item["y"]) <= tolerance:
                group.append(item)
                break
        else:
            groups.append([item])

    rows: list[dict[str, Any]] = []
    for group in groups:
        group.sort(key=lambda item: item["x"])
        rows.append(
            {
                "y": round(sum(item["y"] for item in group) / len(group), 1),
                "items": group,
                "text": normalize_spaces(" ".join(item["text"] for item in group)),
            }
        )
    return rows


def find_next_row(rows: list[dict[str, Any]], label: str) -> str | None:
    label_upper = label.upper()
    for index, row in enumerate(rows):
        if row["text"].upper() == label_upper and index + 1 < len(rows):
            return rows[index + 1]["text"]
    return None


def row_value_after_label(raw_text: str, label: str) -> str | None:
    lines = [normalize_spaces(line) for line in raw_text.splitlines() if normalize_spaces(line)]
    for index, line in enumerate(lines):
        if line.upper() == label.upper() and index + 1 < len(lines):
            return lines[index + 1]
    return None


def report_period_line(raw_text: str, rows: list[dict[str, Any]]) -> str | None:
    label_key = "periodo do relatorio"
    for row in rows:
        if label_key in normalize_key(row["text"]):
            return row["text"]

    for line in raw_text.splitlines():
        normalized = normalize_spaces(line)
        if label_key in normalize_key(normalized):
            return normalized

    return None


def report_month_line(raw_text: str, rows: list[dict[str, Any]]) -> str | None:
    month_pattern = (
        r"(?:janeiro|fevereiro|marco|março|abril|maio|junho|julho|"
        r"agosto|setembro|outubro|novembro|dezembro)\s+20\d{2}"
    )
    for row in rows:
        text = normalize_spaces(row["text"])
        if re.fullmatch(month_pattern, text, flags=re.IGNORECASE):
            return text

    for line in raw_text.splitlines():
        text = normalize_spaces(line)
        if re.fullmatch(month_pattern, text, flags=re.IGNORECASE):
            return text

    return None


def period_dates_from_text(value: str | None) -> tuple[str, str] | None:
    if not value:
        return None
    match = re.search(
        r"(\d{1,2})\s*/\s*(\d{1,2})(?:\s*/\s*(\d{4}))?"
        r"\s+(?:A|À|Á)\s+"
        r"(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(\d{4})",
        value,
        flags=re.IGNORECASE,
    )
    if not match:
        return None

    start_day, start_month, start_year, end_day, end_month, end_year = match.groups()
    start_year = start_year or end_year
    return (
        f"{int(start_day):02d}/{int(start_month):02d}/{start_year}",
        f"{int(end_day):02d}/{int(end_month):02d}/{end_year}",
    )


def extract_locacao(raw_text: str, rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    locacao: list[dict[str, Any]] = []
    monthly_rows = re.findall(
        r"(Tipo\s+[IVX]+)\s+([\d.,]+)\s*R\$\s+([\d.,]+)\s*R\$",
        raw_text,
        flags=re.IGNORECASE,
    )

    section_start = next((row["y"] for row in rows if row["text"].upper() == "INFORMAÇÕES: LOCAÇÃO"), 10_000)
    section_end = next((row["y"] for row in rows if row["text"].upper() == "VALORES DE IMPRESSÃO SERVIÇO"), -1)
    visual_equipment_rows = []
    for row in rows:
        is_inside_locacao = section_end < row["y"] < section_start
        has_tipo = any(item["text"].startswith("Tipo ") for item in row["items"])
        has_equipment_name = any(60 <= item["x"] <= 260 and "Impress" not in item["text"] for item in row["items"])
        if is_inside_locacao and has_tipo and has_equipment_name:
            visual_equipment_rows.append(row)

    for index, row in enumerate(visual_equipment_rows):
        items = row["items"]
        tipo = next((item["text"] for item in items if item["text"].startswith("Tipo ")), None)
        equipamento = next((item["text"] for item in items if 60 <= item["x"] <= 260), None)
        quantidade = next((item["text"] for item in items if 320 <= item["x"] <= 360), None)
        total = None
        money_numbers = [item["text"] for item in items if re.fullmatch(r"[\d.,]+", item["text"])]
        if money_numbers:
            total = money_numbers[-1]

        unitario = monthly_rows[index][1] if index < len(monthly_rows) else None
        if index < len(monthly_rows):
            total = monthly_rows[index][2] or total

        locacao.append(
            {
                "tipo": tipo,
                "equipamento": equipamento,
                "quantidade": int_from_br(quantidade),
                "mensal_unitario": money_from_br(unitario),
                "mensal_total": money_from_br(total),
                "mensal_unitario_texto": f"R$ {unitario}" if unitario else None,
                "mensal_total_texto": f"R$ {total}" if total else None,
            }
        )

    return locacao


def service_costs_from_raw(raw_text: str) -> list[dict[str, Any]]:
    costs: list[dict[str, Any]] = []
    for tipo, custo, total in re.findall(
        r"(Tipo\s+[IVX]+)\s+R\$\s*([\d.,]+)\s+(-|[\d.,]+)\s*R\$",
        raw_text,
        flags=re.IGNORECASE,
    ):
        costs.append(
            {
                "tipo": normalize_spaces(tipo),
                "custo_unitario": money_from_br(custo),
                "custo_unitario_texto": f"R$ {custo}",
                "total": 0.0 if total == "-" else money_from_br(total),
                "total_texto": "R$ -" if total == "-" else f"R$ {total}",
            }
        )
    return costs


def canonical_tipo(value: str | None) -> str | None:
    if not value:
        return None
    match = re.search(r"\bTipo\s+([IVX]+)\b", value, flags=re.IGNORECASE)
    if not match:
        return normalize_spaces(value)
    return f"Tipo {match.group(1).upper()}"


def services_from_raw_text(raw_text: str) -> list[dict[str, Any]]:
    text = normalize_spaces(raw_text)
    description_pattern = (
        r"Impress(?:ões|oes)\s+e\s+c[oó]pias\s+e\s+"
        r"(?:P/B|COLOR|MONO)\s+A[34]"
    )
    service_pattern = re.compile(
        rf"\b(Tipo\s+[IVX]+)\s+({description_pattern})\s+"
        r"R\$\s*([\d.,]+)\s+([\d.]+)\s+([\d.,]+)\s*R\$",
        flags=re.IGNORECASE,
    )

    services: list[dict[str, Any]] = []
    for match in service_pattern.finditer(text):
        tipo, descricao, custo, impresso, total = match.groups()
        service = {
            "tipo": canonical_tipo(tipo),
            "descricao": normalize_spaces(descricao),
            "impresso_no_mes": int_from_br(impresso),
            "custo_unitario": money_from_br(custo),
            "custo_unitario_texto": f"R$ {custo}",
            "total": money_from_br(total),
            "total_texto": f"R$ {total}",
        }
        service["descricao"] = service_description(service, service.get("descricao"))
        services.append(service)

    return services


def description_from_unit_cost(custo_unitario: float | None) -> str | None:
    if custo_unitario is None:
        return None
    known_descriptions = [
        (0.0804, "Impressões e cópias e P/B A4"),
        (0.1223, "Impressões e cópias e P/B A4"),
        (0.1222, "Impressões e cópias e MONO A4"),
        (0.3785, "Impressões e cópias e COLOR A4"),
        (0.3769, "Impressões e cópias e COLOR A4"),
        (0.2446, "Impressões e cópias e P/B A3"),
        (0.2444, "Impressões e cópias e MONO A3"),
        (0.7570, "Impressões e cópias e COLOR A3"),
        (0.7538, "Impressões e cópias e COLOR A3"),
    ]
    for known_cost, description in known_descriptions:
        if abs(custo_unitario - known_cost) <= 0.0001:
            return description
    return None


def description_conflicts_with_cost(description: str | None, cost_description: str | None) -> bool:
    if not description or not cost_description:
        return False
    description_key = normalize_key(description)
    cost_key = normalize_key(cost_description)
    for token in ("color", "pb", "a3", "a4"):
        if (token in description_key) != (token in cost_key):
            return True
    return False


def service_description(service: dict[str, Any], extracted_description: str | None) -> str | None:
    cost_description = description_from_unit_cost(service.get("custo_unitario"))
    if description_conflicts_with_cost(extracted_description, cost_description):
        return cost_description
    return extracted_description or cost_description


def service_total_tolerance(quantity: int | None = None) -> float:
    if not quantity:
        return 0.05
    return max(0.05, (quantity * 0.00005) + 0.01)


def quantity_from_cost(custo_unitario: float | None, total: float | None) -> int | None:
    if custo_unitario is None or total is None:
        return None
    if total == 0:
        return 0
    if custo_unitario <= 0:
        return None

    quantity = int(round(total / custo_unitario))
    if quantity < 0:
        return None

    # Totals in the invoice are rounded to cents, while unit costs have four
    # decimals. The real unit cost may have more precision than the displayed
    # value, so the accepted difference scales with the inferred quantity.
    if abs((quantity * custo_unitario) - total) <= service_total_tolerance(quantity):
        return quantity
    return None


def validation_check(status: str, mensagem: str, **extra: Any) -> dict[str, Any]:
    item: dict[str, Any] = {"status": status, "mensagem": mensagem}
    item.update(extra)
    return item


def validation_result(items: list[dict[str, Any]]) -> dict[str, Any]:
    counts = {"ok": 0, "info": 0, "atencao": 0}
    for item in items:
        status = item.get("status")
        if status in counts:
            counts[status] += 1
    return {
        "status": "atencao" if counts["atencao"] else "ok",
        "resumo": counts,
        "itens": items,
    }


def service_label(service: dict[str, Any]) -> str:
    return normalize_spaces(f"{service.get('tipo') or '-'} - {service.get('descricao') or '-'}")


def service_summary_totals_from_raw(raw_text: str) -> dict[str, Any]:
    lines = [normalize_spaces(line) for line in raw_text.splitlines() if normalize_spaces(line)]
    for line in lines:
        match = re.match(r"^Total\s+([\d.]+)\s+([\d.,]+)\s*R\$$", line, flags=re.IGNORECASE)
        if match:
            return {
                "impresso_no_mes": int_from_br(match.group(1)),
                "total": money_from_br(match.group(2)),
                "total_texto": f"R$ {match.group(2)}",
            }
    return {}


def validate_extraction(raw_text: str, services: list[dict[str, Any]]) -> dict[str, Any]:
    checks: list[dict[str, Any]] = []
    services_with_quantity = [
        service for service in services
        if service.get("impresso_no_mes") is not None
    ]

    if services_with_quantity:
        checks.append(
            validation_check(
                "ok",
                "Servicos de impressao foram extraidos com quantidade.",
                quantidade=len(services_with_quantity),
            )
        )
    else:
        checks.append(validation_check("atencao", "Nenhum servico de impressao foi extraido com quantidade."))

    inconsistent_lines = []
    checked_lines = 0
    for service in services_with_quantity:
        quantity = service.get("impresso_no_mes")
        unit_cost = service.get("custo_unitario")
        total = service.get("total")
        if quantity is None or unit_cost is None or total is None:
            continue
        checked_lines += 1
        calculated = round(quantity * unit_cost, 2)
        tolerance = service_total_tolerance(quantity)
        if abs(calculated - total) > tolerance:
            inconsistent_lines.append(
                {
                    "servico": service_label(service),
                    "quantidade": quantity,
                    "custo_unitario": unit_cost,
                    "total_extraido": total,
                    "total_calculado": calculated,
                    "tolerancia": round(tolerance, 2),
                }
            )

    if inconsistent_lines:
        for line in inconsistent_lines:
            checks.append(
                validation_check(
                    "atencao",
                    "Quantidade x custo unitario nao bate com o total da linha.",
                    **line,
                )
            )
    elif checked_lines:
        checks.append(
            validation_check(
                "ok",
                "Quantidade x custo unitario bate com o total das linhas conferidas.",
                quantidade=checked_lines,
            )
        )
    else:
        checks.append(validation_check("info", "Sem custo e total suficientes para conferir as linhas individualmente."))

    raw_totals = service_summary_totals_from_raw(raw_text)
    total_quantity = raw_totals.get("impresso_no_mes")
    if total_quantity is not None:
        extracted_quantity = sum(service.get("impresso_no_mes") or 0 for service in services_with_quantity)
        if extracted_quantity == total_quantity:
            checks.append(
                validation_check(
                    "ok",
                    "Soma das quantidades extraidas bate com o total da fatura.",
                    total_fatura=total_quantity,
                    total_extraido=extracted_quantity,
                )
            )
        else:
            checks.append(
                validation_check(
                    "atencao",
                    "Soma das quantidades extraidas diverge do total da fatura.",
                    total_fatura=total_quantity,
                    total_extraido=extracted_quantity,
                )
            )
    else:
        checks.append(validation_check("info", "Total geral de impressoes nao foi encontrado para conferencia."))

    total_value = raw_totals.get("total")
    if total_value is not None:
        extracted_value = round(sum(service.get("total") or 0 for service in services_with_quantity), 2)
        if abs(extracted_value - total_value) <= 0.05:
            checks.append(
                validation_check(
                    "ok",
                    "Soma dos totais de servico bate com o total de impressao da fatura.",
                    total_fatura=total_value,
                    total_extraido=extracted_value,
                )
            )
        else:
            checks.append(
                validation_check(
                    "atencao",
                    "Soma dos totais de servico diverge do total de impressao da fatura.",
                    total_fatura=total_value,
                    total_extraido=extracted_value,
                )
            )

    return validation_result(checks)


def extract_services(raw_text: str, rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    raw_services = services_from_raw_text(raw_text)
    if raw_services:
        fill_missing_service_counts(raw_text, raw_services)
        return raw_services

    service_rows = [
        row
        for row in rows
        if re.match(r"Tipo\s+[IVX]+\b", row["text"], flags=re.IGNORECASE)
        and any("Impress" in item["text"] for item in row["items"])
    ]
    costs = service_costs_from_raw(raw_text)

    services: list[dict[str, Any]] = []
    for index, row in enumerate(service_rows):
        items = row["items"]
        tipo = next((item["text"] for item in items if re.match(r"Tipo\s+[IVX]+\b", item["text"], flags=re.IGNORECASE)), None)
        descricao = next((item["text"] for item in items if "Impress" in item["text"]), None)
        impresso = next((item["text"] for item in items if 450 <= item["x"] <= 490 and re.fullmatch(r"[\d.]+", item["text"])), None)
        row_cost = costs[index] if index < len(costs) else {}

        service = {
            "tipo": canonical_tipo(tipo),
            "descricao": descricao,
            "impresso_no_mes": int_from_br(impresso),
            "custo_unitario": row_cost.get("custo_unitario"),
            "custo_unitario_texto": row_cost.get("custo_unitario_texto"),
            "total": row_cost.get("total"),
            "total_texto": row_cost.get("total_texto"),
        }
        service["descricao"] = service_description(service, service.get("descricao"))
        services.append(service)

    fill_missing_service_counts(raw_text, services)
    return services


def fill_missing_service_counts(raw_text: str, services: list[dict[str, Any]]) -> None:
    for service in services:
        if service.get("impresso_no_mes") is not None:
            continue
        service["impresso_no_mes"] = quantity_from_cost(
            service.get("custo_unitario"),
            service.get("total"),
        )

    description_counts: dict[str, int] = {}
    for service in services:
        description_key = normalize_key(service.get("descricao"))
        if description_key:
            description_counts[description_key] = description_counts.get(description_key, 0) + 1

    lines = [normalize_spaces(line) for line in raw_text.splitlines() if normalize_spaces(line)]
    for service in services:
        if service.get("impresso_no_mes") is not None or not service.get("descricao"):
            continue
        if service.get("total") == 0.0:
            service["impresso_no_mes"] = 0
            continue
        description_key = normalize_key(service.get("descricao"))
        if description_counts.get(description_key, 0) != 1:
            continue
        desc = service["descricao"].lower()
        for line in lines:
            if line.lower().startswith(desc):
                match = re.search(r"(\d+)$", line)
                if match:
                    service["impresso_no_mes"] = int(match.group(1))
                    break


def extract_totals(raw_text: str, rows: list[dict[str, Any]]) -> dict[str, Any]:
    totals: dict[str, Any] = {}
    for row in rows:
        text = row["text"]
        if text.startswith("Total A4"):
            values = [item["text"] for item in row["items"] if item["text"] != "Total A4" and re.fullmatch(r"[\d.]+", item["text"])]
            if values:
                totals["total_a4"] = int_from_br(values[-1])
        elif text.startswith("Total A3"):
            values = [item["text"] for item in row["items"] if item["text"] != "Total A3" and re.fullmatch(r"[\d.]+", item["text"])]
            if values:
                totals["total_a3"] = int_from_br(values[-1])
        elif text == "TOTAL" or text.startswith("TOTAL R$"):
            values = [item["text"] for item in row["items"] if re.fullmatch(r"[\d.,]+", item["text"])]
            if values:
                totals["total_impressao"] = money_from_br(values[-1])
                totals["total_impressao_texto"] = f"R$ {values[-1]}"

    for label, key in [("Total A4", "total_a4"), ("Total A3", "total_a3")]:
        match = re.search(rf"{label}\s+([\d.]+)", raw_text, flags=re.IGNORECASE)
        if match:
            totals[key] = int_from_br(match.group(1))

    valor_total = re.search(r"R\$\s*([\d.,]+)", row_value_after_label(raw_text, "VALOR TOTAL:") or "")
    if not valor_total:
        visual_value = find_next_row(rows, "VALOR TOTAL:")
        valor_total = re.search(r"R\$\s*([\d.,]+)", visual_value or "")
    if valor_total:
        totals["valor_total"] = money_from_br(valor_total.group(1))
        totals["valor_total_texto"] = f"R$ {valor_total.group(1)}"

    if "total_impressao" not in totals:
        match = re.search(r"(\d+,\d{2})R\$\s+VALOR TOTAL", raw_text.replace("\n", " "), flags=re.IGNORECASE)
        if match:
            totals["total_impressao"] = money_from_br(match.group(1))
            totals["total_impressao_texto"] = f"R$ {match.group(1)}"

    return totals


def parse_pdf(path: Path, filename: str) -> dict[str, Any]:
    reader = PdfReader(str(path))
    all_raw_text: list[str] = []
    all_items: list[dict[str, Any]] = []

    for page_number, page in enumerate(reader.pages, start=1):
        raw_text = page.extract_text() or ""
        all_raw_text.append(raw_text)
        for item in text_items(page):
            item["page"] = page_number
            all_items.append(item)

    raw_text = "\n".join(all_raw_text)
    rows = visual_rows(all_items)

    period_line = (
        find_next_row(rows, "PERÍODO DO RELATÓRIO")
        or row_value_after_label(raw_text, "PERÍODO DO RELATÓRIO")
        or report_period_line(raw_text, rows)
    )
    month_line = report_month_line(raw_text, rows)
    period_dates = period_dates_from_text(period_line)
    locacao = extract_locacao(raw_text, rows)
    services = extract_services(raw_text, rows)
    totals = extract_totals(raw_text, rows)

    return {
        "arquivo": filename,
        "paginas": len(reader.pages),
        "cliente": find_next_row(rows, "CLIENTE") or row_value_after_label(raw_text, "CLIENTE"),
        "periodo": {
            "texto": period_line,
            "competencia": month_line,
            "inicio": period_dates[0] if period_dates else None,
            "fim": period_dates[1] if period_dates else None,
        },
        "locacao": locacao,
        "servicos_impressao": services,
        "totais": totals,
        "conferencia": validate_extraction(raw_text, services),
        "texto_bruto": raw_text,
    }


def org_sigla(cliente: str | None) -> str:
    if not cliente:
        return "ORGAO"
    candidate = cliente.split("-")[-1].strip()
    candidate = re.sub(r"[^A-Za-z0-9]", "", candidate).upper()
    return candidate[:31] or "ORGAO"


def target_month(periodo: dict[str, Any]) -> tuple[int, int] | None:
    text = normalize_key(periodo.get("competencia") or periodo.get("texto"))
    month_names = {
        "janeiro": 1,
        "fevereiro": 2,
        "marco": 3,
        "marco": 3,
        "abril": 4,
        "maio": 5,
        "junho": 6,
        "julho": 7,
        "agosto": 8,
        "setembro": 9,
        "outubro": 10,
        "novembro": 11,
        "dezembro": 12,
    }
    for name, month in month_names.items():
        match = re.search(rf"\b{name}\b.*?\b(20\d{{2}})\b", text)
        if match:
            return month, int(match.group(1))

    # Use the closing date of the report period so a period ending in Jun/2025
    # fills the Jun/25 column even if it started in the prior month.
    date_text = periodo.get("fim") or periodo.get("inicio")
    if not date_text:
        return None
    match = re.match(r"\d{2}/(\d{2})/(\d{4})", date_text)
    if not match:
        return None
    return int(match.group(1)), int(match.group(2))


def row_matches_service(row_tipo: str, row_desc: str, service: dict[str, Any]) -> bool:
    if normalize_key(row_tipo) != normalize_key(service.get("tipo")):
        return False
    row_key = normalize_key(row_desc)
    service_key = normalize_key(service.get("descricao"))
    if row_key == service_key:
        return True

    tokens = set(service_key.split())
    if "a4" in tokens and "a4" not in row_key:
        return False
    if "a3" in tokens and "a3" not in row_key:
        return False
    if "color" in tokens:
        return "color" in row_key
    if "pb" in tokens:
        return "pb" in row_key
    return False


def find_month_column(ws: Any, month_year: tuple[int, int]) -> int | None:
    month, year = month_year
    for col in range(1, ws.max_column + 1):
        value = ws.cell(4, col).value
        if getattr(value, "month", None) == month and getattr(value, "year", None) == year:
            return col
    return None


def build_workbook(documents: list[dict[str, Any]]) -> dict[str, Any] | None:
    if not documents:
        return None
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"Modelo não encontrado: {TEMPLATE_PATH}")

    workbook = load_workbook(TEMPLATE_PATH)
    model_sheet_name = "modelo" if "modelo" in workbook.sheetnames else workbook.sheetnames[0]
    model_sheet = workbook[model_sheet_name]
    previews: list[dict[str, Any]] = []
    filled_summary: list[dict[str, Any]] = []
    workbook_checks: list[dict[str, Any]] = []

    sheets_by_sigla: dict[str, Any] = {}
    written_cells: dict[tuple[str, int, int], str] = {}
    model_sheet_available = True

    for document in documents:
        sigla = org_sigla(document.get("cliente"))
        sheet_name = sigla[:31]

        if sigla in sheets_by_sigla:
            ws = sheets_by_sigla[sigla]
        elif model_sheet_available:
            ws = model_sheet
            ws.title = sheet_name
            sheets_by_sigla[sigla] = ws
            model_sheet_available = False
        else:
            ws = workbook.copy_worksheet(model_sheet)
            ws.title = sheet_name
            sheets_by_sigla[sigla] = ws

        ws["B1"] = sigla
        month_year = target_month(document.get("periodo", {}))
        month_col = find_month_column(ws, month_year) if month_year else None
        sheet_checks: list[dict[str, Any]] = []

        if month_col:
            sheet_checks.append(
                validation_check(
                    "ok",
                    "Mes da fatura localizado na planilha.",
                    arquivo=document.get("arquivo"),
                    aba=ws.title,
                    mes=f"{month_year[0]:02d}/{month_year[1]}" if month_year else None,
                    coluna=get_column_letter(month_col),
                )
            )
        else:
            sheet_checks.append(
                validation_check(
                    "atencao",
                    "Mes da fatura nao foi localizado na planilha.",
                    arquivo=document.get("arquivo"),
                    aba=ws.title,
                    mes=f"{month_year[0]:02d}/{month_year[1]}" if month_year else None,
                )
            )

        filled_cells: list[dict[str, Any]] = []
        services_to_fill = [
            service for service in document.get("servicos_impressao", [])
            if service.get("impresso_no_mes") is not None
        ]
        if not services_to_fill:
            sheet_checks.append(
                validation_check(
                    "atencao",
                    "Nenhum servico extraido com quantidade para preencher.",
                    arquivo=document.get("arquivo"),
                    aba=ws.title,
                )
            )

        for service in services_to_fill:
            quantity = service.get("impresso_no_mes")
            matching_rows = []
            for row in range(5, 15):
                row_tipo = ws.cell(row, 2).value
                row_desc = ws.cell(row, 3).value
                if row_matches_service(str(row_tipo), str(row_desc), service):
                    matching_rows.append(row)

            if len(matching_rows) != 1:
                sheet_checks.append(
                    validation_check(
                        "atencao",
                        "Servico extraido nao encontrou exatamente uma linha no modelo.",
                        arquivo=document.get("arquivo"),
                        aba=ws.title,
                        servico=service_label(service),
                        linhas=matching_rows,
                    )
                )
                continue

            if not month_col:
                continue

            row = matching_rows[0]
            cell_key = (ws.title, row, month_col)
            previous_file = written_cells.get(cell_key)
            if previous_file:
                sheet_checks.append(
                    validation_check(
                        "atencao",
                        "Celula ja havia sido preenchida por outro arquivo.",
                        arquivo=document.get("arquivo"),
                        arquivo_anterior=previous_file,
                        aba=ws.title,
                        celula=f"{get_column_letter(month_col)}{row}",
                    )
                )
            written_cells[cell_key] = str(document.get("arquivo") or "")

            cell = ws.cell(row, month_col)
            cell.value = quantity
            cell.number_format = "#,##0"
            if cell.value != quantity:
                sheet_checks.append(
                    validation_check(
                        "atencao",
                        "Valor gravado na planilha diverge da quantidade extraida.",
                        arquivo=document.get("arquivo"),
                        aba=ws.title,
                        celula=f"{get_column_letter(month_col)}{row}",
                        quantidade_extraida=quantity,
                        quantidade_gravada=cell.value,
                    )
                )
                continue

            filled_cells.append(
                {
                    "celula": f"{get_column_letter(month_col)}{row}",
                    "tipo": service.get("tipo"),
                    "descricao": service.get("descricao"),
                    "quantidade": quantity,
                }
            )

        if len(filled_cells) == len(services_to_fill) and services_to_fill:
            sheet_checks.append(
                validation_check(
                    "ok",
                    "Todas as quantidades extraidas foram preenchidas na planilha.",
                    arquivo=document.get("arquivo"),
                    aba=ws.title,
                    quantidade=len(filled_cells),
                )
            )
        elif services_to_fill:
            sheet_checks.append(
                validation_check(
                    "atencao",
                    "Nem todas as quantidades extraidas foram preenchidas na planilha.",
                    arquivo=document.get("arquivo"),
                    aba=ws.title,
                    extraidas=len(services_to_fill),
                    preenchidas=len(filled_cells),
                )
            )

        sheet_validation = validation_result(sheet_checks)
        workbook_checks.extend(sheet_checks)

        filled_summary.append(
            {
                "arquivo": document.get("arquivo"),
                "aba": ws.title,
                "mes_coluna": get_column_letter(month_col) if month_col else None,
                "mes_ano": f"{month_year[0]:02d}/{month_year[1]}" if month_year else None,
                "celulas": filled_cells,
                "conferencia": sheet_validation,
            }
        )
    for sigla, ws in sheets_by_sigla.items():
        previews.append(sheet_preview(ws, max_row=14, max_col=16))

    GENERATED_DIR.mkdir(parents=True, exist_ok=True)
    token = uuid.uuid4().hex
    filename_sigla = org_sigla(documents[0].get("cliente"))
    output_name = f"Consumo Mensal - {filename_sigla}.xlsx"
    output_path = GENERATED_DIR / f"{token}-{output_name}"
    workbook.save(output_path)
    DOWNLOADS[token] = output_path

    return {
        "download_id": token,
        "nome_arquivo": output_name,
        "resumo": filled_summary,
        "previews": previews,
        "conferencia": validation_result(workbook_checks),
    }


def sheet_preview(ws: Any, max_row: int, max_col: int) -> dict[str, Any]:
    rows = []
    for row in range(1, max_row + 1):
        values = []
        for col in range(1, max_col + 1):
            value = ws.cell(row, col).value
            if getattr(value, "strftime", None):
                value = value.strftime("%b/%y")
            values.append(value)
        rows.append(values)
    return {"aba": ws.title, "rows": rows}


def parse_multipart_files(body: bytes, content_type: str) -> list[PdfPart]:
    boundary_match = re.search(r"boundary=(.+)", content_type)
    if not boundary_match:
        raise ValueError("Requisição sem boundary multipart.")

    boundary = boundary_match.group(1).strip().strip('"').encode()
    files: list[PdfPart] = []

    for part in body.split(b"--" + boundary):
        if b"\r\n\r\n" not in part:
            continue
        raw_headers, content = part.split(b"\r\n\r\n", 1)
        headers = raw_headers.decode("utf-8", errors="ignore")
        if "filename=" not in headers:
            continue
        filename_match = re.search(r'filename="([^"]*)"', headers)
        filename = filename_match.group(1) if filename_match else "documento.pdf"
        content = content.rstrip(b"\r\n")
        if filename and content:
            files.append(PdfPart(filename=Path(filename).name, content=content))

    return files


class AppHandler(BaseHTTPRequestHandler):
    def log_message(self, format: str, *args: Any) -> None:
        print(f"{self.address_string()} - {format % args}")

    def send_json(self, payload: Any, status: HTTPStatus = HTTPStatus.OK) -> None:
        encoded = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(encoded)))
        self.end_headers()
        self.wfile.write(encoded)

    def do_GET(self) -> None:
        if self.path.startswith("/downloads/"):
            self.serve_download()
            return
        self.serve_static()

    def do_HEAD(self) -> None:
        self.serve_static(send_body=False)

    def serve_static(self, send_body: bool = True) -> None:
        parsed = urlparse(self.path)
        requested = unquote(parsed.path.lstrip("/")) or "index.html"
        target = (STATIC_DIR / requested).resolve()

        if not str(target).startswith(str(STATIC_DIR.resolve())) or not target.exists() or target.is_dir():
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        content = target.read_bytes()
        mime_type = mimetypes.guess_type(str(target))[0] or "application/octet-stream"
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mime_type)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        if send_body:
            self.wfile.write(content)

    def serve_download(self) -> None:
        token = self.path.rsplit("/", 1)[-1]
        path = DOWNLOADS.get(token)
        if not path or not path.exists():
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        content = path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Content-Disposition", f'attachment; filename="{path.name.split("-", 1)[-1]}"')
        self.end_headers()
        self.wfile.write(content)

    def do_POST(self) -> None:
        if self.path != "/api/extract":
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        try:
            length = int(self.headers.get("Content-Length", "0"))
            body = self.rfile.read(length)
            parts = parse_multipart_files(body, self.headers.get("Content-Type", ""))
            if not parts:
                self.send_json({"erro": "Nenhum PDF foi enviado."}, HTTPStatus.BAD_REQUEST)
                return

            results = []
            with tempfile.TemporaryDirectory() as temp_dir:
                temp_path = Path(temp_dir)
                for part in parts:
                    pdf_path = temp_path / part.filename
                    pdf_path.write_bytes(part.content)
                    results.append(parse_pdf(pdf_path, part.filename))

            workbook_result = build_workbook(results)
            self.send_json({"documentos": results, "planilha": workbook_result})
        except Exception as exc:
            traceback.print_exc()
            self.send_json({"erro": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)


def main() -> None:
    server = ThreadingHTTPServer((HOST, PORT), AppHandler)
    url = f"http://{HOST}:{PORT}"
    print(f"Leitor de Faturas rodando em {url}")
    try:
        webbrowser.open(url)
    except Exception:
        pass
    server.serve_forever()


if __name__ == "__main__":
    main()
