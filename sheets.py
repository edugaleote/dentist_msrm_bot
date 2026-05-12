import calendar
import json
import os
import uuid
from datetime import datetime, timedelta
from io import BytesIO
from typing import Any, Optional
from zoneinfo import ZoneInfo

import gspread
from google.oauth2.service_account import Credentials
from openpyxl import Workbook

TZ = ZoneInfo("Europe/Madrid")
CABECERAS = [
    "ID",
    "Fecha Mensaje",
    "Hora Mensaje",
    "Fecha Tratamiento",
    "Hora Tratamiento",
    "Clínica",
    "Paciente",
    "Tratamiento Original",
    "Tratamiento Normalizado",
    "Precio Total (€)",
    "Porcentaje (%)",
    "Ingreso Dentista (€)",
]
MESES = {
    "enero": 1,
    "febrero": 2,
    "marzo": 3,
    "abril": 4,
    "mayo": 5,
    "junio": 6,
    "julio": 7,
    "agosto": 8,
    "septiembre": 9,
    "setiembre": 9,
    "octubre": 10,
    "noviembre": 11,
    "diciembre": 12,
    "actual": 0,
}
MESES_NOMBRE = {
    1: "Enero",
    2: "Febrero",
    3: "Marzo",
    4: "Abril",
    5: "Mayo",
    6: "Junio",
    7: "Julio",
    8: "Agosto",
    9: "Septiembre",
    10: "Octubre",
    11: "Noviembre",
    12: "Diciembre",
}


def _formatear_fecha_legible(fecha: datetime) -> str:
    return f"{fecha.day} {MESES_NOMBRE[fecha.month]} {fecha.year}"


def _parsear_credenciales() -> Credentials:
    credentials_json = os.getenv("GOOGLE_CREDENTIALS_JSON", "").strip()
    if not credentials_json:
        raise RuntimeError("Falta GOOGLE_CREDENTIALS_JSON en variables de entorno.")
    try:
        info = json.loads(credentials_json)
    except json.JSONDecodeError as exc:
        raise RuntimeError("GOOGLE_CREDENTIALS_JSON no contiene un JSON valido.") from exc
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    return Credentials.from_service_account_info(info, scopes=scopes)


def _obtener_spreadsheet():
    sheet_id = os.getenv("GOOGLE_SHEET_ID", "").strip()
    if not sheet_id:
        raise RuntimeError("Falta GOOGLE_SHEET_ID en variables de entorno.")
    cliente = gspread.authorize(_parsear_credenciales())
    return cliente.open_by_key(sheet_id)


def _obtener_hoja(nombre_hoja: Optional[str] = None):
    spreadsheet = _obtener_spreadsheet()
    if nombre_hoja:
        try:
            hoja = spreadsheet.worksheet(nombre_hoja)
        except gspread.WorksheetNotFound:
            hoja = spreadsheet.add_worksheet(title=nombre_hoja, rows=1000, cols=20)
    else:
        hoja = spreadsheet.sheet1
    _asegurar_cabecera(hoja)
    return hoja


def _obtener_todas_hojas():
    spreadsheet = _obtener_spreadsheet()
    hojas = spreadsheet.worksheets()
    for hoja in hojas:
        _asegurar_cabecera(hoja)
    return hojas


def _asegurar_cabecera(hoja) -> None:
    fila_1 = hoja.row_values(1)
    if fila_1[: len(CABECERAS)] != CABECERAS:
        hoja.update("A1:L1", [CABECERAS])


def _normalizar_mes(mes: Optional[str]) -> Optional[int]:
    if mes is None:
        return None
    texto = mes.strip().lower()
    if not texto:
        return None
    if texto not in MESES:
        tokens = texto.replace(",", " ").split()
        texto = next((tok for tok in tokens if tok in MESES), texto)
    if texto not in MESES:
        return None
    valor = MESES[texto]
    return datetime.now(TZ).month if valor == 0 else valor


def _parsear_fecha(fecha_str: str) -> Optional[datetime]:
    valor = (fecha_str or "").strip()
    if not valor:
        return None
    for formato in ("%Y-%m-%d",):
        try:
            return datetime.strptime(valor, formato).replace(tzinfo=TZ)
        except ValueError:
            continue

    partes = valor.split()
    if len(partes) == 3:
        try:
            dia = int(partes[0])
            mes_texto = partes[1].strip().lower()
            anio = int(partes[2])
            mes_num = next((k for k, v in MESES_NOMBRE.items() if v.lower() == mes_texto), None)
            if mes_num:
                return datetime(anio, mes_num, dia, tzinfo=TZ)
        except ValueError:
            return None
    return None


def _es_fila_total(fila: list[Any]) -> bool:
    return any("TOTAL" in str(celda).strip().upper() for celda in fila if str(celda).strip())


def _fila_a_dict(fila: list[Any]) -> Optional[dict[str, Any]]:
    if len(fila) < 7 or _es_fila_total(fila):
        return None

    # Nuevo formato con ID (12 columnas).
    if len(fila) >= 12:
        try:
            precio = float(str(fila[9]).replace(",", "."))
            porcentaje = float(str(fila[10]).replace(",", "."))
            ingreso = float(str(fila[11]).replace(",", "."))
        except (ValueError, TypeError):
            return None
        return {
            "id": str(fila[0]) or "",
            "fecha_mensaje": str(fila[1]),
            "hora_mensaje": str(fila[2]),
            "fecha_tratamiento": str(fila[3]),
            "hora_tratamiento": str(fila[4]),
            "clinica": str(fila[5]),
            "paciente": str(fila[6]),
            "tratamiento_original": str(fila[7]),
            "tratamiento_normalizado": str(fila[8]),
            "precio_total": precio,
            "porcentaje": porcentaje,
            "ingreso_dentista": ingreso,
        }

    # Compatibilidad formato previo (9 columnas).
    if len(fila) >= 9:
        try:
            precio = float(str(fila[6]).replace(",", "."))
            porcentaje = float(str(fila[7]).replace(",", "."))
            ingreso = float(str(fila[8]).replace(",", "."))
        except (ValueError, TypeError):
            return None
        return {
            "id": "",
            "fecha_mensaje": str(fila[0]),
            "hora_mensaje": str(fila[1]),
            "fecha_tratamiento": str(fila[2]),
            "hora_tratamiento": str(fila[3]),
            "clinica": str(fila[4]),
            "paciente": "",
            "tratamiento_original": str(fila[5]),
            "tratamiento_normalizado": str(fila[5]),
            "precio_total": precio,
            "porcentaje": porcentaje,
            "ingreso_dentista": ingreso,
        }

    # Compatibilidad formato antiguo (7 columnas).
    try:
        precio = float(str(fila[4]).replace(",", "."))
        porcentaje = float(str(fila[5]).replace(",", "."))
        ingreso = float(str(fila[6]).replace(",", "."))
    except (ValueError, TypeError):
        return None
    fecha = str(fila[0])
    return {
        "id": "",
        "fecha_mensaje": fecha,
        "hora_mensaje": str(fila[1]),
        "fecha_tratamiento": fecha,
        "hora_tratamiento": "-",
        "clinica": str(fila[2]),
        "paciente": "",
        "tratamiento_original": str(fila[3]),
        "tratamiento_normalizado": str(fila[3]),
        "precio_total": precio,
        "porcentaje": porcentaje,
        "ingreso_dentista": ingreso,
    }


def _generar_id() -> str:
    return uuid.uuid4().hex[:8]


def _indice_fila_total(hoja) -> Optional[int]:
    filas = hoja.get_all_values()
    for idx, fila in enumerate(filas[1:], start=2):
        if _es_fila_total(fila):
            return idx
    return None


def _aplicar_formato_fila_total(hoja, idx_total: int) -> None:
    # Reaplica formato visual a la fila TOTAL para evitar que se desplace
    # cuando se insertan nuevas filas antes de ella.
    hoja.format(
        f"A{idx_total}:L{idx_total}",
        {
            "textFormat": {"bold": True},
            "backgroundColor": {"red": 0.85, "green": 0.95, "blue": 0.85},
            "borders": {
                "top": {
                    "style": "SOLID_THICK",
                    "color": {"red": 0.20, "green": 0.45, "blue": 0.20},
                }
            },
        },
    )
    hoja.format(
        f"L{idx_total}",
        {
            "numberFormat": {"type": "CURRENCY", "pattern": "#,##0.00€"},
            "horizontalAlignment": "RIGHT",
        },
    )


def _aplicar_formato_fila_datos(hoja, idx_fila: int) -> None:
    # Normaliza la fila de datos para que no herede el estilo visual del TOTAL.
    hoja.format(
        f"A{idx_fila}:L{idx_fila}",
        {
            "textFormat": {"bold": False},
            "backgroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0},
            "borders": {
                "top": {"style": "NONE"},
                "bottom": {"style": "NONE"},
                "left": {"style": "NONE"},
                "right": {"style": "NONE"},
            },
        },
    )
    hoja.format(f"J{idx_fila}", {"numberFormat": {"type": "CURRENCY", "pattern": "#,##0.00€"}})
    hoja.format(f"L{idx_fila}", {"numberFormat": {"type": "CURRENCY", "pattern": "#,##0.00€"}})
    hoja.format(f"K{idx_fila}", {"numberFormat": {"type": "NUMBER", "pattern": "0.00"}})


def _recalcular_fila_total_hoja(hoja) -> None:
    idx_total = _indice_fila_total(hoja)
    idx_datos_final = (idx_total - 1) if idx_total else len(hoja.get_all_values())
    if idx_datos_final < 2:
        formula_precio_total = "=0"
        formula_porcentaje = ""
        formula_ingreso_total = "=0"
    else:
        formula_precio_total = f"=SUM(J2:J{idx_datos_final})"
        # Todas las filas de la hoja son de la misma clinica, por tanto el % es el mismo.
        formula_porcentaje = f"=IFERROR(INDEX(K2:K{idx_datos_final},1),\"\")"
        formula_ingreso_total = f"=SUM(L2:L{idx_datos_final})"
    fila_total = [
        "",
        "",
        "",
        "",
        "",
        "",
        "",
        "",
        "TOTAL",
        formula_precio_total,
        formula_porcentaje,
        formula_ingreso_total,
    ]

    if idx_total:
        hoja.update(f"A{idx_total}:L{idx_total}", [fila_total], value_input_option="USER_ENTERED")
        _aplicar_formato_fila_total(hoja, idx_total)
    else:
        hoja.append_row(fila_total, value_input_option="USER_ENTERED")
        nuevo_idx = _indice_fila_total(hoja)
        if nuevo_idx:
            _aplicar_formato_fila_total(hoja, nuevo_idx)


def recalcular_fila_total() -> None:
    for hoja in _obtener_todas_hojas():
        _recalcular_fila_total_hoja(hoja)


def crear_fila_total() -> None:
    recalcular_fila_total()


def _nombre_hoja_clinica_mes(datos: dict[str, Any]) -> str:
    fecha = _parsear_fecha(str(datos.get("fecha_tratamiento", "")).strip())
    if not fecha:
        fecha = datetime.now(TZ)
    clinica = str(datos.get("clinica_nombre", "")).strip() or str(datos.get("clinica", "")).strip()
    if not clinica:
        clinica = "Clinica"
    clinica = clinica.replace("Clínica", "").replace("Clinica", "").strip()
    clinica = " ".join(p.capitalize() for p in clinica.split()) or "Clinica"
    return f"{clinica} {MESES_NOMBRE[fecha.month]} {fecha.year}"


def anadir_fila(datos: dict[str, Any]) -> dict[str, Any]:
    nombre_hoja = _nombre_hoja_clinica_mes(datos)
    hoja = _obtener_hoja(nombre_hoja)
    fila_id = datos.get("id") or _generar_id()
    fila = [
        fila_id,
        datos["fecha_mensaje"],
        datos["hora_mensaje"],
        datos["fecha_tratamiento"],
        datos["hora_tratamiento"],
        datos["clinica"],
        datos.get("paciente", ""),
        datos["tratamiento_original"],
        datos["tratamiento_normalizado"],
        f"{datos['precio_total']:.2f}",
        f"{datos['porcentaje']:.2f}",
        f"{datos['ingreso_dentista']:.2f}",
    ]

    idx_total = _indice_fila_total(hoja)
    if idx_total:
        hoja.insert_row(fila, index=idx_total, value_input_option="USER_ENTERED")
        _aplicar_formato_fila_datos(hoja, idx_total)
    else:
        hoja.append_row(fila, value_input_option="USER_ENTERED")
        idx_nueva = len(hoja.get_all_values())
        _aplicar_formato_fila_datos(hoja, idx_nueva)

    _recalcular_fila_total_hoja(hoja)
    datos["id"] = fila_id
    datos["hoja"] = nombre_hoja
    return datos


def obtener_filas(
    mes: Optional[str] = None, clinica: Optional[str] = None, anio: Optional[int] = None
) -> list[dict[str, Any]]:
    mes_objetivo = _normalizar_mes(mes)
    clinica_objetivo = clinica.strip().lower() if isinstance(clinica, str) and clinica.strip() else None
    ahora = datetime.now(TZ)
    resultado: list[dict[str, Any]] = []
    for hoja in _obtener_todas_hojas():
        filas = hoja.get_all_values()
        if len(filas) <= 1:
            continue
        for fila in filas[1:]:
            item = _fila_a_dict(fila)
            if not item:
                continue
            fecha_dt = _parsear_fecha(item["fecha_tratamiento"])
            if not fecha_dt:
                continue
            if mes_objetivo is not None and fecha_dt.month != mes_objetivo:
                continue
            if anio is not None and fecha_dt.year != anio:
                continue
            if clinica_objetivo and item["clinica"].strip().lower() != clinica_objetivo:
                continue
            if fecha_dt > ahora + timedelta(days=1):
                continue
            item["hoja"] = hoja.title
            resultado.append(item)
    return resultado


def obtener_filas_ultima_semana(clinica: Optional[str] = None) -> list[dict[str, Any]]:
    clinica_objetivo = clinica.strip().lower() if isinstance(clinica, str) and clinica.strip() else None
    ahora = datetime.now(TZ)
    inicio = ahora - timedelta(days=7)
    resultado: list[dict[str, Any]] = []
    for item in obtener_filas():
        fecha_dt = _parsear_fecha(item["fecha_tratamiento"])
        if not fecha_dt:
            continue
        if not (inicio.date() <= fecha_dt.date() <= ahora.date()):
            continue
        if clinica_objetivo and item["clinica"].strip().lower() != clinica_objetivo:
            continue
        resultado.append(item)
    return resultado


def borrar_ultima_fila() -> Optional[dict[str, Any]]:
    ultimo_item = None
    ultimo_dt = None
    ultimo_hoja = None
    ultimo_idx = None
    for hoja in _obtener_todas_hojas():
        filas = hoja.get_all_values()
        if len(filas) <= 1:
            continue
        idx_total = _indice_fila_total(hoja)
        limite = idx_total - 1 if idx_total else len(filas)
        for idx in range(2, limite + 1):
            item = _fila_a_dict(filas[idx - 1])
            if not item:
                continue
            fecha = _parsear_fecha(item.get("fecha_mensaje", "")) or datetime.now(TZ)
            try:
                hora = datetime.strptime(item.get("hora_mensaje", "00:00:00"), "%H:%M:%S").time()
            except ValueError:
                hora = datetime.strptime("00:00:00", "%H:%M:%S").time()
            dt = datetime.combine(fecha.date(), hora, tzinfo=TZ)
            if ultimo_dt is None or dt > ultimo_dt:
                ultimo_dt = dt
                ultimo_item = item
                ultimo_hoja = hoja
                ultimo_idx = idx
    if not ultimo_hoja or not ultimo_idx or not ultimo_item:
        return None
    ultimo_hoja.delete_rows(ultimo_idx)
    _recalcular_fila_total_hoja(ultimo_hoja)
    return ultimo_item


def eliminar_fila_por_id(fila_id: str) -> Optional[dict[str, Any]]:
    objetivo = (fila_id or "").strip()
    if not objetivo:
        return None
    for hoja in _obtener_todas_hojas():
        filas = hoja.get_all_values()
        for idx, fila in enumerate(filas[1:], start=2):
            item = _fila_a_dict(fila)
            if not item:
                continue
            if str(item.get("id", "")).strip() == objetivo:
                hoja.delete_rows(idx)
                _recalcular_fila_total_hoja(hoja)
                return item
    return None


def aplicar_formato_hoja() -> None:
    for hoja in _obtener_todas_hojas():
        hoja.format(
            "A1:L1",
            {
                "textFormat": {"bold": True},
                "horizontalAlignment": "CENTER",
                "backgroundColor": {"red": 0.9, "green": 0.95, "blue": 1.0},
            },
        )
        hoja.freeze(rows=1)
        hoja.columns_auto_resize(0, 12)
        hoja.format("J:J", {"numberFormat": {"type": "CURRENCY", "pattern": "#,##0.00€"}})
        hoja.format("L:L", {"numberFormat": {"type": "CURRENCY", "pattern": "#,##0.00€"}})
        hoja.format("K:K", {"numberFormat": {"type": "NUMBER", "pattern": "0.00"}})


def crear_hoja_mes(mes: Optional[str] = None, anio: Optional[int] = None) -> str:
    mes_num = _normalizar_mes(mes) or datetime.now(TZ).month
    anio_num = anio or datetime.now(TZ).year
    nombre = f"{MESES_NOMBRE[mes_num].lower()}-{anio_num}"
    hoja = _obtener_hoja(nombre)
    filas = obtener_filas(mes=MESES_NOMBRE[mes_num].lower(), anio=anio_num)
    if hoja.row_count > 1:
        hoja.batch_clear(["A2:L"])
    valores = []
    for fila in filas:
        valores.append(
            [
                fila.get("id", ""),
                fila["fecha_mensaje"],
                fila["hora_mensaje"],
                fila["fecha_tratamiento"],
                fila["hora_tratamiento"],
                fila["clinica"],
                fila.get("paciente", ""),
                fila["tratamiento_original"],
                fila["tratamiento_normalizado"],
                f"{fila['precio_total']:.2f}",
                f"{fila['porcentaje']:.2f}",
                f"{fila['ingreso_dentista']:.2f}",
            ]
        )
    if valores:
        hoja.update(f"A2:L{1+len(valores)}", valores)
    return nombre


def exportar_excel(mes: Optional[str] = None) -> BytesIO:
    filas = obtener_filas(mes=mes)
    workbook = Workbook()
    hoja = workbook.active
    hoja.title = "Honorarios"
    hoja.append(CABECERAS)
    for fila in filas:
        hoja.append(
            [
                fila.get("id", ""),
                fila["fecha_mensaje"],
                fila["hora_mensaje"],
                fila["fecha_tratamiento"],
                fila["hora_tratamiento"],
                fila["clinica"],
                fila.get("paciente", ""),
                fila["tratamiento_original"],
                fila["tratamiento_normalizado"],
                float(fila["precio_total"]),
                float(fila["porcentaje"]),
                float(fila["ingreso_dentista"]),
            ]
        )
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def nombre_archivo_mes(mes: Optional[str] = None) -> str:
    mes_num = _normalizar_mes(mes) or datetime.now(TZ).month
    nombre_mes = calendar.month_name[mes_num].lower()
    return f"honorarios_{nombre_mes}.xlsx"


def fecha_legible_hoy() -> str:
    return _formatear_fecha_legible(datetime.now(TZ))


def editar_ultimo_tratamiento(nuevo_original: str, nuevo_normalizado: str) -> Optional[dict[str, Any]]:
    ultimo_item = None
    ultimo_dt = None
    ultimo_hoja = None
    ultimo_idx = None
    for hoja in _obtener_todas_hojas():
        filas = hoja.get_all_values()
        if len(filas) <= 1:
            continue
        idx_total = _indice_fila_total(hoja)
        limite = idx_total - 1 if idx_total else len(filas)
        for idx in range(2, limite + 1):
            item = _fila_a_dict(filas[idx - 1])
            if not item:
                continue
            fecha = _parsear_fecha(item.get("fecha_mensaje", "")) or datetime.now(TZ)
            try:
                hora = datetime.strptime(item.get("hora_mensaje", "00:00:00"), "%H:%M:%S").time()
            except ValueError:
                hora = datetime.strptime("00:00:00", "%H:%M:%S").time()
            dt = datetime.combine(fecha.date(), hora, tzinfo=TZ)
            if ultimo_dt is None or dt > ultimo_dt:
                ultimo_dt = dt
                ultimo_item = item
                ultimo_hoja = hoja
                ultimo_idx = idx

    if not ultimo_hoja or not ultimo_idx or not ultimo_item:
        return None

    # Columnas H e I para original y normalizado en el nuevo esquema.
    ultimo_hoja.update(
        f"H{ultimo_idx}:I{ultimo_idx}",
        [[nuevo_original, nuevo_normalizado]],
        value_input_option="USER_ENTERED",
    )
    ultimo_item["tratamiento_original"] = nuevo_original
    ultimo_item["tratamiento_normalizado"] = nuevo_normalizado
    return ultimo_item
