import json
import logging
import os
import re
import unicodedata
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Optional
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from telegram import InputFile, Update
from telegram.ext import ApplicationBuilder, ContextTypes, MessageHandler, filters

from parser import parsear_mensaje
from sheets import (
    aplicar_formato_hoja,
    anadir_fila,
    borrar_ultima_fila,
    crear_fila_total,
    crear_hoja_mes,
    eliminar_fila_por_id,
    exportar_excel,
    nombre_archivo_mes,
    obtener_filas,
    obtener_filas_ultima_semana,
    recalcular_fila_total,
)

TZ = ZoneInfo("Europe/Madrid")
BASE_DIR = Path(__file__).resolve().parent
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

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)


def cargar_clinicas() -> dict[str, dict[str, Any]]:
    ruta = BASE_DIR / "clinicas.json"
    with ruta.open("r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise RuntimeError("clinicas.json no tiene el formato esperado.")
    return data


def _normalizar_texto(texto: str) -> str:
    t = (texto or "").strip().lower()
    t = unicodedata.normalize("NFD", t)
    t = "".join(ch for ch in t if unicodedata.category(ch) != "Mn")
    t = re.sub(r"\bclinica\b", "", t)
    t = re.sub(r"[^a-z0-9]+", " ", t).strip()
    return t


def _resolver_alias_clinica(clinica_entrada: str, clinicas: dict[str, dict[str, Any]]) -> Optional[str]:
    entrada_norm = _normalizar_texto(clinica_entrada)
    if not entrada_norm:
        return None

    # 1) match directo contra alias.
    for alias in clinicas.keys():
        if entrada_norm == _normalizar_texto(alias):
            return alias

    # 2) match contra nombre visible de clinica.
    for alias, cfg in clinicas.items():
        nombre = str(cfg.get("nombre", ""))
        if entrada_norm == _normalizar_texto(nombre):
            return alias

    # 3) contains parcial en ambos sentidos.
    for alias, cfg in clinicas.items():
        alias_norm = _normalizar_texto(alias)
        nombre_norm = _normalizar_texto(str(cfg.get("nombre", "")))
        if entrada_norm in {alias_norm, nombre_norm}:
            return alias
        if entrada_norm in nombre_norm or alias_norm in entrada_norm:
            return alias

    return None


def _formatear_euros(valor: float) -> str:
    return f"{valor:.2f}€"


def _formatear_fecha_legible(fecha: datetime) -> str:
    return f"{fecha.day} {MESES_NOMBRE[fecha.month]} {fecha.year}"


def _normalizar_mes_param(parametros: dict[str, Any]) -> Optional[str]:
    mes = parametros.get("mes")
    if isinstance(mes, str) and mes.strip():
        return mes.strip().lower()
    return "actual"


def _normalizar_clinica_param(parametros: dict[str, Any]) -> Optional[str]:
    clinica = parametros.get("clinica")
    if isinstance(clinica, str) and clinica.strip():
        return clinica.strip().lower()
    return None


def _resumen_por_clinica(filas: list[dict[str, Any]]) -> dict[str, float]:
    acumulado: dict[str, float] = {}
    for fila in filas:
        clave = fila["clinica"]
        acumulado[clave] = acumulado.get(clave, 0.0) + float(fila["ingreso_dentista"])
    return acumulado


def _texto_resumen(filas: list[dict[str, Any]], titulo: str) -> str:
    if not filas:
        return f"{titulo}\nNo hay registros para ese filtro."

    total = sum(float(f["ingreso_dentista"]) for f in filas)
    por_clinica = _resumen_por_clinica(filas)
    lineas = [titulo, f"Total: {_formatear_euros(total)}", ""]
    lineas.append("Desglose por clínica:")
    for clinica, ingreso in sorted(por_clinica.items()):
        lineas.append(f"- {clinica}: {_formatear_euros(ingreso)}")
    return "\n".join(lineas)


def _extraer_fecha_hora_tratamiento(texto: str, fecha_mensaje: datetime) -> tuple[str, str]:
    texto_limpio = texto.lower()

    # Fecha por defecto: misma fecha del mensaje.
    fecha_tratamiento = fecha_mensaje.date()
    if "ayer" in texto_limpio:
        fecha_tratamiento = fecha_tratamiento - timedelta(days=1)
    if "mañana" in texto_limpio or "manana" in texto_limpio:
        fecha_tratamiento = fecha_tratamiento + timedelta(days=1)

    match_fecha = re.search(r"\b(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?\b", texto_limpio)
    if match_fecha:
        dia = int(match_fecha.group(1))
        mes = int(match_fecha.group(2))
        anio_raw = match_fecha.group(3)
        anio = fecha_mensaje.year
        if anio_raw:
            anio = int(anio_raw)
            if anio < 100:
                anio += 2000
        try:
            fecha_tratamiento = datetime(anio, mes, dia, tzinfo=TZ).date()
        except ValueError:
            pass
    else:
        # Soporta formato en texto: "4 de mayo" o "4 de mayo de 2026"
        meses_txt = {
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
        }
        match_fecha_texto = re.search(
            r"\b(\d{1,2})\s+de\s+"
            r"(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre)"
            r"(?:\s+de\s+(\d{4}))?\b",
            texto_limpio,
        )
        if match_fecha_texto:
            dia = int(match_fecha_texto.group(1))
            mes_num = meses_txt[match_fecha_texto.group(2)]
            anio = int(match_fecha_texto.group(3)) if match_fecha_texto.group(3) else fecha_mensaje.year
            try:
                fecha_tratamiento = datetime(anio, mes_num, dia, tzinfo=TZ).date()
            except ValueError:
                pass

    hora_tratamiento = "-"
    match_hora_ampm = re.search(r"\b(?:a\s+las\s+)?(\d{1,2})(?:[:.](\d{2}))?\s*(am|pm)\b", texto_limpio)
    if match_hora_ampm:
        hora = int(match_hora_ampm.group(1))
        minutos = int(match_hora_ampm.group(2) or 0)
        sufijo = match_hora_ampm.group(3)
        if 1 <= hora <= 12 and 0 <= minutos <= 59:
            if sufijo == "pm" and hora != 12:
                hora += 12
            if sufijo == "am" and hora == 12:
                hora = 0
            hora_tratamiento = f"{hora:02d}:{minutos:02d}"
    else:
        match_hora_24 = re.search(r"\b(?:a\s+las\s+)?([01]?\d|2[0-3])[:h.]([0-5]\d)\b", texto_limpio)
        if match_hora_24:
            hora = int(match_hora_24.group(1))
            minutos = int(match_hora_24.group(2))
            hora_tratamiento = f"{hora:02d}:{minutos:02d}"
        else:
            match_hora_en_punto = re.search(r"\b(?:a\s+las\s+)?([01]?\d|2[0-3])\b", texto_limpio)
            if match_hora_en_punto and (" a las " in f" {texto_limpio} " or "hoy a " in texto_limpio):
                hora = int(match_hora_en_punto.group(1))
                hora_tratamiento = f"{hora:02d}:00"

    return fecha_tratamiento.strftime("%Y-%m-%d"), hora_tratamiento


def _texto_tiene_fecha_explicita(texto: str) -> bool:
    t = texto.lower()
    if "hoy" in t or "ayer" in t or "mañana" in t or "manana" in t:
        return True
    if re.search(r"\b\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?\b", t):
        return True
    if re.search(
        r"\b\d{1,2}\s+de\s+"
        r"(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre)"
        r"(?:\s+de\s+\d{4})?\b",
        t,
    ):
        return True
    return False


def _texto_tiene_hora_explicita(texto: str) -> bool:
    t = texto.lower()
    if re.search(r"\b(?:a\s+las\s+)?(\d{1,2})(?:[:.](\d{2}))?\s*(am|pm)\b", t):
        return True
    if re.search(r"\b(?:a\s+las\s+)?([01]?\d|2[0-3])[:h.]([0-5]\d)\b", t):
        return True
    if re.search(r"\b(?:a\s+las\s+)?([01]?\d|2[0-3])\b", t) and (" a las " in f" {t} " or "hoy a " in t):
        return True
    return False


def _resolver_fecha_hora_tratamiento(
    datos_parser: dict[str, Any], texto: str, fecha_mensaje: datetime
) -> tuple[str, str]:
    fecha_tratamiento, hora_tratamiento = _extraer_fecha_hora_tratamiento(texto, fecha_mensaje)
    hay_fecha_explicita = _texto_tiene_fecha_explicita(texto)
    hay_hora_explicita = _texto_tiene_hora_explicita(texto)

    fecha_parser = datos_parser.get("fecha_tratamiento")
    if isinstance(fecha_parser, str) and fecha_parser.strip() and not hay_fecha_explicita:
        fp = fecha_parser.strip().lower()
        if fp == "hoy":
            fecha_tratamiento = fecha_mensaje.strftime("%Y-%m-%d")
        elif fp == "ayer":
            fecha_tratamiento = (fecha_mensaje - timedelta(days=1)).strftime("%Y-%m-%d")
        else:
            try:
                fecha_tratamiento = datetime.strptime(fp, "%Y-%m-%d").strftime("%Y-%m-%d")
            except ValueError:
                pass

    hora_parser = datos_parser.get("hora_tratamiento")
    if isinstance(hora_parser, str) and hora_parser.strip() and not hay_hora_explicita:
        hp = hora_parser.strip()
        if hp == "-":
            hora_tratamiento = "-"
        elif re.match(r"^\d{1,2}:\d{2}$", hp):
            h, m = hp.split(":")
            if 0 <= int(h) <= 23 and 0 <= int(m) <= 59:
                hora_tratamiento = f"{int(h):02d}:{int(m):02d}"

    return fecha_tratamiento, hora_tratamiento


def _fecha_iso_a_legible(fecha_iso: str, fallback: datetime) -> str:
    try:
        dt = datetime.strptime(fecha_iso, "%Y-%m-%d").replace(tzinfo=TZ)
        return _formatear_fecha_legible(dt)
    except ValueError:
        return _formatear_fecha_legible(fallback)


async def _gestionar_registro(update: Update, datos: dict[str, Any], clinicas: dict[str, dict[str, Any]]) -> None:
    clinica_alias = _resolver_alias_clinica(str(datos.get("clinica", "")), clinicas)
    clinica_cfg = clinicas.get(clinica_alias)
    if not clinica_cfg:
        await update.message.reply_text(
            "No reconozco esa clínica. Revisa `clinicas.json` o prueba con un alias válido."
        )
        return

    precio = float(datos["precio"])
    porcentaje = float(clinica_cfg["porcentaje"])
    ingreso = round(precio * porcentaje / 100.0, 2)
    fecha_msg = update.message.date.astimezone(TZ) if update.message and update.message.date else datetime.now(TZ)
    texto_original = (update.message.text or "").strip() if update.message else ""
    fecha_tratamiento_iso, hora_tratamiento = _resolver_fecha_hora_tratamiento(datos, texto_original, fecha_msg)
    fecha_mensaje_legible = _formatear_fecha_legible(fecha_msg)
    fecha_tratamiento_legible = _fecha_iso_a_legible(fecha_tratamiento_iso, fecha_msg)

    fila = {
        "fecha_mensaje": fecha_mensaje_legible,
        "hora_mensaje": fecha_msg.strftime("%H:%M:%S"),
        "fecha_tratamiento": fecha_tratamiento_legible,
        "hora_tratamiento": hora_tratamiento,
        "clinica": clinica_alias,
        "clinica_nombre": clinica_cfg["nombre"],
        "tratamiento": str(datos["tratamiento"]).strip(),
        "precio_total": round(precio, 2),
        "porcentaje": round(porcentaje, 2),
        "ingreso_dentista": ingreso,
    }
    fila = anadir_fila(fila)

    await update.message.reply_text(
        "\n".join(
            [
                f"✅ {fila['tratamiento']} — {clinica_cfg['nombre']}",
                f"📩 Fecha/Hora mensaje: {fila['fecha_mensaje']} {fila['hora_mensaje']}",
                f"🦷 Fecha/Hora tratamiento: {fila['fecha_tratamiento']} {fila['hora_tratamiento']}",
                f"Precio total: {_formatear_euros(fila['precio_total'])}",
                f"Tu parte ({int(porcentaje)}%): {_formatear_euros(ingreso)}",
                f"🆔 ID registro: {fila['id']}",
                "✅ Registrado en tu hoja",
            ]
        )
    )


async def _gestionar_consulta(update: Update, datos: dict[str, Any]) -> None:
    intencion = str(datos.get("intencion", "")).strip().lower()
    parametros = datos.get("parametros", {}) if isinstance(datos.get("parametros"), dict) else {}

    if intencion == "resumen_mes":
        mes = _normalizar_mes_param(parametros)
        filas = obtener_filas(mes=mes)
        await update.message.reply_text(_texto_resumen(filas, "📅 Resumen del mes"))
        return

    if intencion == "resumen_semana":
        filas = obtener_filas_ultima_semana()
        await update.message.reply_text(_texto_resumen(filas, "🗓️ Últimos 7 días"))
        return

    if intencion == "resumen_mes_clinica":
        mes = _normalizar_mes_param(parametros)
        clinica = _normalizar_clinica_param(parametros)
        if not clinica:
            await update.message.reply_text("Indica la clínica para ese resumen.")
            return
        filas = obtener_filas(mes=mes, clinica=clinica)
        total = sum(float(f["ingreso_dentista"]) for f in filas)
        await update.message.reply_text(
            "\n".join(
                [
                    f"🏥 Clínica {clinica}",
                    f"Total mes: {_formatear_euros(total)}",
                    f"Registros: {len(filas)}",
                ]
            )
        )
        return

    if intencion == "borrar_ultimo":
        borrado = borrar_ultima_fila()
        if not borrado:
            await update.message.reply_text("No hay filas para borrar.")
            return
        await update.message.reply_text(
            f"🗑️ Eliminado: {borrado['tratamiento']} ({_formatear_euros(float(borrado['ingreso_dentista']))})"
        )
        return

    if intencion == "exportar_mes":
        mes = _normalizar_mes_param(parametros)
        archivo = exportar_excel(mes=mes)
        nombre = nombre_archivo_mes(mes=mes)
        await update.message.reply_document(document=InputFile(archivo, filename=nombre))
        return

    if intencion == "eliminar_tratamiento":
        fila_id = str(parametros.get("id", "")).strip()
        if not fila_id:
            await update.message.reply_text("Indica el ID del tratamiento que quieres eliminar.")
            return
        eliminado = eliminar_fila_por_id(fila_id)
        if not eliminado:
            await update.message.reply_text(f"No encontré ningún tratamiento con ID {fila_id}.")
            return
        await update.message.reply_text(
            f"🗑️ Eliminado {eliminado['tratamiento']} ({_formatear_euros(float(eliminado['ingreso_dentista']))})"
        )
        return

    if intencion == "crear_fila_total":
        crear_fila_total()
        await update.message.reply_text("➕ Fila TOTAL creada/actualizada.")
        return

    if intencion == "recalcular_total":
        recalcular_fila_total()
        await update.message.reply_text("🔄 Total recalculado correctamente.")
        return

    if intencion == "aplicar_formato":
        aplicar_formato_hoja()
        await update.message.reply_text("🎨 Formato aplicado en la hoja.")
        return

    if intencion == "crear_hoja_mes":
        mes = _normalizar_mes_param(parametros)
        anio = parametros.get("anio")
        anio_num = None
        if isinstance(anio, int):
            anio_num = anio
        elif isinstance(anio, str) and anio.isdigit():
            anio_num = int(anio)
        elif isinstance(mes, str):
            match = re.search(r"\b(20\d{2})\b", mes)
            if match:
                anio_num = int(match.group(1))
        nombre = crear_hoja_mes(mes=mes, anio=anio_num)
        await update.message.reply_text(f"📄 Hoja mensual creada/actualizada: {nombre}")
        return

    await update.message.reply_text("No he entendido esa consulta. Prueba con: 'resumen de este mes'.")


async def on_message(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message:
        return

    try:
        if update.message.voice:
            await update.message.reply_text(
                "De momento solo proceso texto. Prueba con algo como: "
                "'obturación, clínica sonrisas, 140€'."
            )
            return

        texto = (update.message.text or "").strip()
        if not texto:
            await update.message.reply_text("Envíame un texto con el tratamiento o la consulta.")
            return

        clinicas = cargar_clinicas()
        resultado = parsear_mensaje(texto)
        tipo = resultado.get("tipo")

        if tipo == "registro":
            await _gestionar_registro(update, resultado, clinicas)
            return

        if tipo == "consulta":
            await _gestionar_consulta(update, resultado)
            return

        await update.message.reply_text(
            "No he entendido bien el tratamiento. "
            "Prueba con algo como: 'obturación, clínica sonrisas, 140€'."
        )
    except Exception as exc:
        logger.exception("Error en on_message: %s", exc)
        await update.message.reply_text(
            "Ha ocurrido un error procesando tu mensaje. "
            "Inténtalo de nuevo en unos segundos."
        )


def main() -> None:
    load_dotenv()
    token = os.getenv("TELEGRAM_TOKEN", "").strip()
    if not token:
        raise RuntimeError("Falta TELEGRAM_TOKEN en variables de entorno.")

    app = ApplicationBuilder().token(token).build()
    app.add_handler(MessageHandler(filters.TEXT | filters.VOICE, on_message))
    logger.info("Bot iniciado. Esperando mensajes...")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
