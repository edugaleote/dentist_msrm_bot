import json
import os
import re
from typing import Any

from openai import OpenAI

MODELO_POR_DEFECTO = "gpt-5-nano-2025-08-07"


def _construir_prompt_sistema() -> str:
    return (
        "Eres un parser de mensajes para una dentista autonoma. "
        "Debes responder UNICAMENTE con JSON valido y sin texto extra. "
        "No uses markdown, no uses comentarios, no expliques nada. "
        "Posibles formatos de salida:\n"
        '1) Registro:\n{"tipo":"registro","tratamiento":"...","paciente":"J.G.V","clinica":"...","precio":0.0,"fecha_tratamiento":"YYYY-MM-DD|hoy|ayer","hora_tratamiento":"HH:MM|-"}\n'
        '2) Consulta:\n{"tipo":"consulta","intencion":"resumen_mes","parametros":{"mes":"marzo"}}\n'
        '3) Desconocido:\n{"tipo":"desconocido"}\n'
        "Intenciones permitidas para consulta: "
        "resumen_mes, resumen_semana, resumen_mes_clinica, borrar_ultimo, exportar_mes, "
        "eliminar_tratamiento, crear_hoja_mes, crear_fila_total, aplicar_formato, recalcular_total, editar_ultimo_tratamiento.\n"
        "Reglas:\n"
        "- clinica debe ser alias corto en minusculas (ej: sonrisas, norte, sur) si se puede inferir.\n"
        "- precio debe ser numero decimal sin simbolo.\n"
        "- si faltan datos para registrar, usa tipo desconocido.\n"
        "- si no entiendes el mensaje, usa tipo desconocido.\n"
        "- para 'este mes' usa parametros {'mes':'actual'}.\n"
        "- para exportacion mensual usa intencion exportar_mes.\n"
    )


def _parsear_json_seguro(texto: str) -> dict[str, Any]:
    contenido = texto.strip()
    if contenido.startswith("```"):
        # Fallback defensivo por si el modelo devolviera bloque markdown.
        contenido = contenido.strip("`")
        if contenido.startswith("json"):
            contenido = contenido[4:].strip()

    try:
        data = json.loads(contenido)
    except json.JSONDecodeError:
        return {"tipo": "desconocido"}

    if not isinstance(data, dict):
        return {"tipo": "desconocido"}

    tipo = data.get("tipo")
    if tipo not in {"registro", "consulta", "desconocido"}:
        return {"tipo": "desconocido"}

    if tipo == "registro":
        tratamiento = data.get("tratamiento")
        clinica = data.get("clinica")
        precio = data.get("precio")
        if not isinstance(tratamiento, str) or not tratamiento.strip():
            return {"tipo": "desconocido"}
        if not isinstance(clinica, str) or not clinica.strip():
            return {"tipo": "desconocido"}
        try:
            precio_float = float(precio)
        except (TypeError, ValueError):
            return {"tipo": "desconocido"}
        if precio_float <= 0:
            return {"tipo": "desconocido"}
        return {
            "tipo": "registro",
            "tratamiento": tratamiento.strip(),
            "paciente": data.get("paciente"),
            "clinica": clinica.strip().lower(),
            "precio": precio_float,
            "fecha_tratamiento": data.get("fecha_tratamiento"),
            "hora_tratamiento": data.get("hora_tratamiento"),
        }

    if tipo == "consulta":
        intencion = data.get("intencion")
        parametros = data.get("parametros", {})
        if not isinstance(parametros, dict):
            parametros = {}
        if not isinstance(intencion, str) or not intencion.strip():
            return {"tipo": "desconocido"}
        return {
            "tipo": "consulta",
            "intencion": intencion.strip(),
            "parametros": parametros,
        }

    return {"tipo": "desconocido"}


def _extraer_registro_por_patron(texto: str) -> dict[str, Any]:
    texto_limpio = " ".join(texto.strip().split())
    if not texto_limpio:
        return {"tipo": "desconocido"}

    # Busca importes del tipo 350, 350.5, 350,50 con o sin euros.
    match_precio = re.search(r"(\d+(?:[.,]\d+)?)\s*(?:€|euros?)?", texto_limpio, flags=re.IGNORECASE)
    if not match_precio:
        return {"tipo": "desconocido"}

    precio_str = match_precio.group(1).replace(",", ".")
    try:
        precio = float(precio_str)
    except ValueError:
        return {"tipo": "desconocido"}
    if precio <= 0:
        return {"tipo": "desconocido"}

    clinica = ""
    match_clinica = re.search(
        r"(?:cl[ií]nica|clinica)\s+([a-zA-Z0-9áéíóúüñ_-]+)",
        texto_limpio,
        flags=re.IGNORECASE,
    )
    if match_clinica:
        clinica = match_clinica.group(1).strip().lower()
    else:
        # Soporta formato corto: "obturacion 140 sonrisas".
        cola = texto_limpio[match_precio.end() :].strip(" ,.-")
        match_alias = re.match(r"([a-zA-Z0-9áéíóúüñ_-]+)", cola, flags=re.IGNORECASE)
        if match_alias:
            clinica = match_alias.group(1).strip().lower()

    # Extrae iniciales de paciente.
    paciente = ""
    match_paciente = re.search(r"\b([A-Za-z]{1,3}(?:\.[A-Za-z]{1,3}){1,6})\b", texto_limpio)
    if match_paciente:
        paciente = ".".join([g.upper() for g in match_paciente.group(1).split(".") if g])

    # Determina tratamiento por descarte de metadata.
    trabajo = f" {texto_limpio} "
    trabajo = re.sub(rf"\b{re.escape(match_precio.group(0))}\b", " ", trabajo, flags=re.IGNORECASE)
    trabajo = re.sub(r"\b\d{1,2}\s+de\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre)(?:\s+de\s+\d{4})?\b", " ", trabajo, flags=re.IGNORECASE)
    trabajo = re.sub(r"\b\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?\b", " ", trabajo)
    trabajo = re.sub(r"\b(?:a\s+las\s+)?\d{1,2}(?:[:.]\d{2})?\s*(am|pm)\b", " ", trabajo, flags=re.IGNORECASE)
    trabajo = re.sub(r"\b(hoy|ayer|mañana|manana)\b", " ", trabajo, flags=re.IGNORECASE)
    if match_clinica:
        trabajo = re.sub(rf"\bcl[ií]nica\s+{re.escape(match_clinica.group(1))}\b", " ", trabajo, flags=re.IGNORECASE)
    if clinica:
        trabajo = re.sub(rf"\b{re.escape(clinica)}\b", " ", trabajo, flags=re.IGNORECASE)
    if paciente:
        trabajo = re.sub(re.escape(paciente), " ", trabajo, flags=re.IGNORECASE)
    trabajo = re.sub(r"\s+", " ", trabajo).strip(" ,.-")
    tratamiento = trabajo or "Tratamiento"

    if not clinica:
        return {"tipo": "desconocido"}

    return {
        "tipo": "registro",
        "tratamiento": tratamiento,
        "paciente": paciente,
        "clinica": clinica,
        "precio": precio,
    }


def _extraer_consulta_por_patron(texto: str) -> dict[str, Any]:
    t = texto.strip().lower()
    if not t:
        return {"tipo": "desconocido"}

    if "crear hoja" in t or "nueva hoja" in t:
        parametros: dict[str, Any] = {}
        for mes in (
            "enero",
            "febrero",
            "marzo",
            "abril",
            "mayo",
            "junio",
            "julio",
            "agosto",
            "septiembre",
            "octubre",
            "noviembre",
            "diciembre",
            "actual",
        ):
            if mes in t:
                parametros["mes"] = mes
                break
        match_anio = re.search(r"\b(20\d{2})\b", t)
        if match_anio:
            parametros["anio"] = int(match_anio.group(1))
        return {"tipo": "consulta", "intencion": "crear_hoja_mes", "parametros": parametros}

    if "fila total" in t and ("crear" in t or "añadir" in t or "agregar" in t):
        return {"tipo": "consulta", "intencion": "crear_fila_total", "parametros": {}}

    if "recalcular total" in t or "actualizar total" in t:
        return {"tipo": "consulta", "intencion": "recalcular_total", "parametros": {}}

    if "formato" in t and ("aplica" in t or "dar" in t or "pon" in t):
        return {"tipo": "consulta", "intencion": "aplicar_formato", "parametros": {}}

    if "elimina" in t or "borra" in t:
        match_id = re.search(r"\b(?:id\s*)?([a-f0-9]{8})\b", t)
        if match_id:
            return {
                "tipo": "consulta",
                "intencion": "eliminar_tratamiento",
                "parametros": {"id": match_id.group(1)},
            }

    match_editar_ultimo = re.search(r"cambia(?:r)?\s+el\s+[uú]ltimo\s+tratamiento\s+a\s+(.+)$", t)
    if match_editar_ultimo:
        nuevo = match_editar_ultimo.group(1).strip(" .")
        if nuevo:
            return {
                "tipo": "consulta",
                "intencion": "editar_ultimo_tratamiento",
                "parametros": {"tratamiento": nuevo},
            }

    return {"tipo": "desconocido"}


def parsear_mensaje(texto: str) -> dict[str, Any]:
    api_key = os.getenv("OPENAI_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError("Falta OPENAI_API_KEY en variables de entorno.")

    modelo = os.getenv("OPENAI_MODEL", MODELO_POR_DEFECTO).strip() or MODELO_POR_DEFECTO

    cliente = OpenAI(api_key=api_key)
    respuesta = cliente.chat.completions.create(
        model=modelo,
        reasoning_effort="minimal",
        max_completion_tokens=600,
        messages=[
            {"role": "system", "content": _construir_prompt_sistema()},
            {"role": "user", "content": texto},
        ],
    )

    contenido = ""
    if respuesta.choices and respuesta.choices[0].message:
        contenido = (respuesta.choices[0].message.content or "").strip()
    if not contenido:
        return _extraer_registro_por_patron(texto)

    resultado = _parsear_json_seguro(contenido)
    if resultado.get("tipo") == "desconocido":
        consulta = _extraer_consulta_por_patron(texto)
        if consulta.get("tipo") != "desconocido":
            return consulta
        return _extraer_registro_por_patron(texto)
    return resultado
