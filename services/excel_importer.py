"""Importador de extractos SAP EWM y columnas ficticias de prueba para TRAZA+."""
from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime, time
from io import BytesIO
import re
import unicodedata
from typing import Any

from openpyxl import load_workbook

MAX_ROWS = 100_000

ALIASES = {
    "document": {"numero del documento", "numero documento", "documento", "delivery", "delivery number", "entrega"},
    "position": {"posicion de documento", "posicion documento", "posicion", "item", "delivery item"},
    "customer_order": {"pedido cliente", "pedido de cliente", "pedido", "orden cliente", "sales order", "customer order"},
    "material": {"prod", "producto", "material", "material number", "referencia"},
    "quantity": {"cantidad", "qty", "quantity"},
    "unit": {"unidad de medida", "unidad medida", "uom", "unit"},
    "requested_quantity": {"ctd total solicit", "cantidad total solicitada", "cantidad solicitada", "requested quantity"},
    "requested_unit": {"unidad de medida solicitada", "unidad medida solicitada", "requested unit"},
    "phase_id": {"fase"},
    "phase_position": {"posicion de fase"},
    "transport_unit": {"unidad de transporte", "transportistaut", "unidad transporte", "dt", "transport unit"},
    "carrier": {"transportista", "carrier"},
    "route": {"itinerario", "ruta", "route"},
    "recipient": {"destinatario mcia", "destinatario", "ship to", "recipient"},
    "goods_issue": {"fecha de salida de mercancias", "fecha salida mercancias", "goods issue date", "goods issue"},
    "batch": {"numero de lote", "lote", "batch"},
    "weight": {"peso", "weight"},
    "weight_unit": {"unidad de peso", "weight unit"},
    "volume": {"volumen", "volume"},
    "volume_unit": {"unidad de volumen", "volume unit"},
    "owner": {"propietario", "owner"},
    "authorized_disposer": {"persona autorizada a disponer"},
    "warehouse_partition": {"numero de particion wm"},
    "activity_area": {"area de actividad"},
    "document_type": {"tipo de documento"},
    "warehouse_process_class": {"cl proceso almacen"},
    "wt_creation_code": {"creacion wt"},
    "error_status_code": {"status de error"},
    "phase_icon_status": {"icono de estado para simulacion de fase"},
    "location": {
        "ubicacion de almacen ficticia", "ubicacion almacen ficticia",
        "ubicacion de almacen", "ubicacion interna", "warehouse location", "storage bin"
    },
    "ump": {
        "upm simulada traza ficticia", "upm simulada traza", "upm ficticia",
        "ump simulada traza ficticia", "ump simulada traza", "ump ficticia",
        "upm", "ump", "unidad de manipulacion", "unidad manipulacion", "handling unit", "hu"
    },
    "step1": {"paso 1 inicio ficticio", "paso 1 inicio", "inicio simulado"},
    "step2": {"paso 2 proceso ficticio", "paso 2 proceso", "proceso simulado"},
    "step3": {"paso 3 cierre ficticio", "paso 3 cierre", "cierre simulado"},
    "sim_stage": {"etapa simulada traza"},
    "sim_issue": {"incidencia simulada traza"},
    "sim_priority": {"prioridad simulada traza"},
    "sim_note": {"nota del escenario traza"},
}

def _norm(value: Any) -> str:
    text = "" if value is None else str(value).strip().lower()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[^a-z0-9]+", " ", text).strip()
    return re.sub(r"\s+", " ", text)

def _clean(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.isoformat(timespec="minutes")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.strftime("%H:%M")
    text = str(value).strip()
    if not text or text.lower() in {"none", "nan", "nat"}:
        return None
    if re.fullmatch(r"-?\d+\.0", text):
        text = text[:-2]
    return text


def _format_warehouse_location(value: Any) -> str | None:
    """Convierte códigos ficticios de ubicación en una lectura operativa clara.

    Ejemplo: DESPACHO-P05-R09-N01-U02 ->
    Zona: Despacho | Pasillo: 05 | Estantería: 09 | Nivel: 01 | Posición: 02
    No interpreta ni inventa ubicaciones reales de SAP.
    """
    text = _clean(value)
    if not text:
        return None
    match = re.fullmatch(r"(RESERVA|PICKING|DESPACHO|CONSOLIDACION)-P(\d+)-R(\d+)-N(\d+)-U(\d+)", text.strip().upper())
    if not match:
        return text
    zone, aisle, rack, level, position = match.groups()
    zone_names = {
        "RESERVA": "Reserva",
        "PICKING": "Picking",
        "DESPACHO": "Despacho",
        "CONSOLIDACION": "Consolidación",
    }
    return (
        f"Zona: {zone_names[zone]} | Pasillo: {aisle.zfill(2)} | "
        f"Estantería: {rack.zfill(2)} | Nivel: {level.zfill(2)} | "
        f"Posición: {position.zfill(2)}"
    )

def _parse_date(value: Any) -> str | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.isoformat(timespec="minutes")
    if isinstance(value, date):
        return datetime.combine(value, time.min).isoformat()
    text = str(value).strip()
    for fmt in ("%d.%m.%Y %H:%M", "%d/%m/%Y %H:%M", "%Y-%m-%d %H:%M",
                "%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y%m%d"):
        try:
            return datetime.strptime(text[:16] if "%H:%M" in fmt else text[:10], fmt).isoformat(timespec="minutes")
        except ValueError:
            pass
    return text or None

def _find_header(rows: list[tuple], max_scan: int = 30):
    for row_index, row in enumerate(rows[:max_scan]):
        normalized = [_norm(v) for v in row]
        mapping: dict[str, int] = {}
        for field, aliases in ALIASES.items():
            for col_index, header in enumerate(normalized):
                if header in aliases:
                    mapping.setdefault(field, col_index)
                    break
        # Distinguir encabezados duplicados de unidad de medida.
        unit_columns = [i for i, header in enumerate(normalized) if header == "unidad de medida"]
        if len(unit_columns) >= 2:
            mapping["unit"] = unit_columns[0]
            mapping["requested_unit"] = unit_columns[1]
        required = ("document", "position", "material", "quantity", "unit")
        if all(field in mapping for field in required):
            return row_index, mapping, [str(v or "").strip() for v in row]
    raise ValueError("No pude identificar los encabezados requeridos: Número del documento, Posición de documento, Prod., Cantidad y Unidad de medida.")

def _value(row, mapping, field):
    i = mapping.get(field)
    return row[i] if i is not None and i < len(row) else None

def _step_state(value: Any) -> str:
    text = (_clean(value) or "").upper()
    if "COMPLETADO" in text or "FINALIZADO" in text or "🟢" in text:
        return "COMPLETADO"
    if "PROCESO" in text or "EN CURSO" in text or "🟡" in text:
        return "EN PROCESO"
    if "INICIADO" in text or "🔵" in text:
        return "INICIADO"
    if "PENDIENTE" in text or "⚪" in text:
        return "PENDIENTE"
    return "NO INFORMADO"

def _status_classification(icon_status, steps):
    icon = (_clean(icon_status) or "").upper()
    if "COMPLETADO" in icon:
        return "COMPLETADO"
    if "EN PROCESO" in icon:
        return "EN PROCESO"
    if "INICIADO" in icon:
        return "INICIADO"
    states = [s["status"] for s in steps]
    if states and all(s == "COMPLETADO" for s in states):
        return "COMPLETADO"
    if any(s == "EN PROCESO" for s in states):
        return "EN PROCESO"
    if any(s == "INICIADO" for s in states):
        return "INICIADO"
    return "NO INFORMADO"

def import_ewm_workbook(file_bytes: bytes, filename: str):
    if not file_bytes:
        raise ValueError("El archivo está vacío.")
    try:
        workbook = load_workbook(BytesIO(file_bytes), read_only=True, data_only=True)
    except Exception as exc:
        raise ValueError("No se pudo abrir el libro Excel .xlsx. Verifica que no esté protegido.") from exc

    sheet_used = None
    rows = None
    mapping = None
    header_index = None
    try:
        for sheet in workbook.worksheets:
            candidate = list(sheet.iter_rows(values_only=True, max_row=MAX_ROWS + 30))
            try:
                idx, found, _ = _find_header(candidate)
                sheet_used, rows, mapping, header_index = sheet.title, candidate, found, idx
                break
            except ValueError:
                continue
    finally:
        workbook.close()
    if mapping is None:
        raise ValueError("No encontré una hoja con los encabezados requeridos de SAP EWM.")

    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    rows_imported = 0
    rows_skipped = 0
    unique_customer_orders = set()
    for row in rows[header_index + 1:]:
        if not row or not any(v not in (None, "") for v in row):
            continue
        document = _clean(_value(row, mapping, "document"))
        material = _clean(_value(row, mapping, "material"))
        quantity = _clean(_value(row, mapping, "quantity"))
        if not document or not material or quantity is None:
            rows_skipped += 1
            continue
        customer_order = _clean(_value(row, mapping, "customer_order"))
        order_id = customer_order or document
        if customer_order:
            unique_customer_orders.add(customer_order)

        goods_issue = _parse_date(_value(row, mapping, "goods_issue"))
        steps = [
            {"number": 1, "name": "Inicio", "status": _step_state(_value(row, mapping, "step1"))},
            {"number": 2, "name": "Proceso", "status": _step_state(_value(row, mapping, "step2"))},
            {"number": 3, "name": "Cierre", "status": _step_state(_value(row, mapping, "step3"))},
        ]
        # Solo conservar pasos cuando el archivo tiene al menos uno explícito.
        if all(s["status"] == "NO INFORMADO" for s in steps):
            steps = []
        icon_status = _clean(_value(row, mapping, "phase_icon_status"))
        sim_status = _status_classification(icon_status, steps)
        location = _format_warehouse_location(_value(row, mapping, "location"))
        ump = _clean(_value(row, mapping, "ump"))
        phase_position = _clean(_value(row, mapping, "phase_position"))
        phase_id = _clean(_value(row, mapping, "phase_id"))
        item = {
            "reference": material, "material": material, "quantity": quantity,
            "unit": _clean(_value(row, mapping, "unit")),
            "requested_quantity": _clean(_value(row, mapping, "requested_quantity")),
            "requested_unit": _clean(_value(row, mapping, "requested_unit")),
            "document_id": document,
            "position": _clean(_value(row, mapping, "position")),
            "document_position": _clean(_value(row, mapping, "position")),
            "phase_id": phase_id, "phase_position": phase_position,
            "batch": _clean(_value(row, mapping, "batch")),
            "weight": _clean(_value(row, mapping, "weight")),
            "weight_unit": _clean(_value(row, mapping, "weight_unit")),
            "volume": _clean(_value(row, mapping, "volume")),
            "volume_unit": _clean(_value(row, mapping, "volume_unit")),
            "owner": _clean(_value(row, mapping, "owner")),
            "authorized_disposer": _clean(_value(row, mapping, "authorized_disposer")),
            "warehouse_partition": _clean(_value(row, mapping, "warehouse_partition")),
            "document_type": _clean(_value(row, mapping, "document_type")),
            "warehouse_process_class": _clean(_value(row, mapping, "warehouse_process_class")),
            "wt_creation_code": _clean(_value(row, mapping, "wt_creation_code")),
            "error_status_code": _clean(_value(row, mapping, "error_status_code")),
            "location": location,
            "ump_id": ump,
        }
        grouped[order_id].append({
            "order_id": order_id, "customer_order": customer_order, "document_id": document,
            "client": _clean(_value(row, mapping, "recipient")) or "No informado",
            "phase_id": phase_id, "phase_position": phase_position, "goods_issue": goods_issue,
            "transport_unit": _clean(_value(row, mapping, "transport_unit")),
            "ump": ump, "location": location, "carrier": _clean(_value(row, mapping, "carrier")),
            "route": _clean(_value(row, mapping, "route")), "item": item, "steps": steps,
            "sim_status": sim_status, "icon_status": icon_status,
            "sim_stage": _clean(_value(row, mapping, "sim_stage")),
            "sim_issue": _clean(_value(row, mapping, "sim_issue")),
            "sim_priority": _clean(_value(row, mapping, "sim_priority")),
            "sim_note": _clean(_value(row, mapping, "sim_note")),
        })
        rows_imported += 1

    if not grouped:
        raise ValueError("La hoja fue reconocida, pero no encontré filas válidas con documento, material y cantidad.")

    orders = []
    months = defaultdict(int)
    all_docs, all_products, all_transport, all_umps = set(), set(), set(), set()
    status_counts = defaultdict(int)
    for order_id, group in grouped.items():
        docs = list(dict.fromkeys(r["document_id"] for r in group))
        units = list(dict.fromkeys(r["transport_unit"] for r in group if r["transport_unit"]))
        ump_values = list(dict.fromkeys(r["ump"] for r in group if r["ump"]))
        locations = list(dict.fromkeys(r["location"] for r in group if r["location"]))
        steps = []
        for idx, name in enumerate(("Inicio", "Proceso", "Cierre"), 1):
            candidates = [r["steps"][idx-1]["status"] for r in group if r["steps"]]
            # Conservador: el paso se marca completo solo si todas las líneas lo confirman.
            if candidates and all(s == "COMPLETADO" for s in candidates):
                step_status = "COMPLETADO"
            elif any(s == "EN PROCESO" for s in candidates):
                step_status = "EN PROCESO"
            elif any(s == "INICIADO" for s in candidates):
                step_status = "INICIADO"
            elif any(s == "COMPLETADO" for s in candidates):
                step_status = "PARCIAL"
            else:
                step_status = "PENDIENTE" if candidates else "NO INFORMADO"
            steps.append({"number": idx, "name": name, "status": step_status})
        icon_states = [r["sim_status"] for r in group if r["sim_status"] != "NO INFORMADO"]
        if icon_states:
            status = max(set(icon_states), key=icon_states.count)
        else:
            status = "NO INFORMADO"
        status_counts[status] += 1
        stage = next((r["sim_stage"] for r in group if r["sim_stage"]), None)
        if not stage:
            stage = {"INICIADO": "Inicio", "EN PROCESO": "Proceso", "COMPLETADO": "Cierre"}.get(status, "Etapa no determinada")
        dates = list(dict.fromkeys(r["goods_issue"] for r in group if r["goods_issue"]))
        date_values = []
        for value in dates:
            try:
                date_values.append(datetime.fromisoformat(value).date())
            except ValueError:
                pass
        if date_values and all(d <= date.today() for d in date_values):
            source_status = "Despachado"
        elif date_values and all(d > date.today() for d in date_values):
            source_status = "Programado para despacho"
        elif date_values:
            source_status = "Fechas mixtas / revisar despacho"
        else:
            source_status = "Estado no determinado"

        doc_details = []
        for doc in docs:
            doc_rows = [r for r in group if r["document_id"] == doc]
            doc_details.append({
                "document_id": doc,
                "goods_issue_dates": list(dict.fromkeys(r["goods_issue"] for r in doc_rows if r["goods_issue"])),
                "transport_units": list(dict.fromkeys(r["transport_unit"] for r in doc_rows if r["transport_unit"])),
            })
        dt_units = []
        for unit_id in units:
            unit_rows = [r for r in group if r["transport_unit"] == unit_id]
            dt_units.append({"dt_id": unit_id, "transport_unit_id": unit_id,
                "carrier": next((r["carrier"] for r in unit_rows if r["carrier"]), None),
                "itinerary": next((r["route"] for r in unit_rows if r["route"]), None),
                "recipient_code": next((r["client"] for r in unit_rows if r["client"] != "No informado"), None)})
        ump_units = []
        for ump_id in ump_values:
            ump_rows = [r for r in group if r["ump"] == ump_id]
            contents = list(dict.fromkeys(r["item"]["reference"] for r in ump_rows if r["item"]["reference"]))
            ump_units.append({"ump_id": ump_id, "contents": ", ".join(contents[:8]) or "Contenido no informado",
                "documents": list(dict.fromkeys(r["document_id"] for r in ump_rows)),
                "status": "Dato simulado" if "FICTICIA" in ump_id.upper() or "SIMULADA" in ump_id.upper() or ump_id.startswith("MD") else "Dato del archivo",
                "origin": "Columna UPM ficticia del Excel"})

        events = []
        for stamp in sorted(dates):
            try:
                dt = datetime.fromisoformat(stamp)
                departed = dt.date() <= date.today()
            except ValueError:
                departed = False
            events.append({"event_time": stamp,
                "event": "Salida de mercancías registrada (simulada)" if departed else "Salida de mercancías programada (simulada)",
                "stage": "Despachado" if departed else "Programado para despacho",
                "document_id": None, "location": None, "source": "Excel de pruebas"})

        first = group[0]
        phase_positions = list(dict.fromkeys(r["phase_position"] for r in group if r["phase_position"]))
        phases = list(dict.fromkeys(r["phase_id"] for r in group if r["phase_id"]))
        orders.append({
            "order_id": order_id, "order_id_type": "Pedido cliente" if first["customer_order"] else "Documento",
            "customer_order": first["customer_order"], "delivery_id": ", ".join(docs), "document_ids": docs,
            "documents": doc_details, "phases": phases, "phase_ids": phases, "phase_positions": phase_positions,
            "recipient_codes": list(dict.fromkeys(r["client"] for r in group if r["client"] != "No informado")),
            "carriers": list(dict.fromkeys(r["carrier"] for r in group if r["carrier"])),
            "itineraries": list(dict.fromkeys(r["route"] for r in group if r["route"])),
            "client": first["client"], "created_at": None, "source_mode": "excel",
            "data_origin": "Archivo Excel de pruebas", "source_status": source_status,
            "last_goods_issue_date": max(dates) if dates else None, "status": status, "stage": stage,
            "stage_started_at": None, "stage_elapsed_minutes": None, "elapsed_minutes": None,
            "location": locations[0] if len(locations) == 1 else ("Varias ubicaciones" if locations else None),
            "locations": locations, "priority": next((r["sim_priority"] for r in group if r["sim_priority"]), "No informada"),
            "items": [r["item"] for r in group], "handling_units": [{"id": u, "source": "Unidad de transporte (DT)"} for u in units],
            "transport_units": dt_units, "dt_units": dt_units, "ump_units": ump_units, "ump_ids": ump_values,
            "events": events, "goods_issue_months": sorted({d[:7] for d in dates if len(d) >= 7}),
            "carrier": first["carrier"], "route": first["route"], "source": "Excel SAP EWM",
            "simulation": {
                "status": status, "stage": stage, "incident": next((r["sim_issue"] for r in group if r["sim_issue"]), None),
                "priority": next((r["sim_priority"] for r in group if r["sim_priority"]), None),
                "note": next((r["sim_note"] for r in group if r["sim_note"]), "Estados y ubicaciones ficticios para pruebas."),
                "source_status": source_status, "steps": steps, "is_simulated": True,
            },
            "phase_steps": steps, "simulation_note": first["sim_note"],
            "incidence": first["sim_issue"], "is_simulated": True,
        })
        for d in dates:
            if len(d) >= 7:
                months[d[:7]] += 1
        all_docs.update(docs)
        all_products.update(r["item"]["reference"] for r in group if r["item"]["reference"])
        all_transport.update(units)
        all_umps.update(ump_values)

    metadata = {
        "file_name": filename, "sheet_name": sheet_used,
        "loaded_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "rows_imported": rows_imported, "rows_skipped": rows_skipped,
        "unique_documents": len(all_docs), "unique_customer_orders": len(grouped),
        "customer_orders_detected": len(unique_customer_orders),
        "unique_products": len(all_products), "unique_transport_units": len(all_transport),
        "unique_ump_ids": len(all_umps), "simulated_ump_ids": len(all_umps),
        "unique_locations": len({r["location"] for g in grouped.values() for r in g if r["location"]}),
        "status_counts": dict(status_counts), "month_counts": dict(sorted(months.items())),
        "notes": [
            "Se reconocieron columnas de ubicación ficticia, UPM ficticia y los tres pasos simulados.",
            "Los pasos representan estados de prueba; no son eventos históricos reales de SAP.",
            "La ubicación y UPM se muestran como datos ficticios del archivo.",
            "Las demoras reales no se calculan porque no se suministran tiempos de inicio por etapa ni SLA aprobados.",
            "La fecha futura se trata como programada; la fecha de hoy o anterior como salida realizada, según la regla indicada para esta simulación.",
        ],
    }
    return orders, metadata
