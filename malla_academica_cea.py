"""
=============================================================================
MALLA ACADÉMICA TEÓRICA INTELIGENTE (CICLO 8 DÍAS + CSP + GOOGLE CALENDAR)
CEA Auto Oriente — Módulo Unificado para Despliegue Directo en GitHub/Render
=============================================================================
Contiene en un único archivo (sin subcarpetas requeridas en GitHub):
  1. Conexión Google Calendar API v3 (Service Account + lectura/escritura).
  2. Base de Datos SQLite local (materias, histórico, franjas y borradores).
  3. Parser inteligente de eventos CEA (SEÑALIZACION, NORMAS, MOVILIDAD,
     VEHICULO, SABERES A2/B1/C1, RECESO, AQUI NO e instructores paralelos).
  4. Motor CSP de 8 días hábiles + Constraint Validator (Semáforo).
"""

from __future__ import annotations

import sys

# Aliases de submódulos sobre este mismo módulo para compatibilidad total
_SELF_MOD = sys.modules[__name__]
calendar_config = _SELF_MOD
db_models = _SELF_MOD
calendar_parser = _SELF_MOD
scheduler_engine = _SELF_MOD


# =============================================================================
# SECCIÓN 1: CONFIGURACIÓN Y CONEXIÓN GOOGLE CALENDAR API
# =============================================================================

"""
=============================================================================
CONFIGURACIÓN Y CONEXIÓN GOOGLE CALENDAR API (SERVICE ACCOUNT)
Malla Académica Inteligente — CEA Auto Oriente
=============================================================================
Reutiliza la infraestructura de credenciales de CEA Auto Oriente:
1. Variable de entorno GOOGLE_CREDENTIALS_JSON (Render / producción).
2. Secret File de Render (/etc/secrets/credentials.json).
3. Archivo local credentials.json (Service Account con permisos de calendario).
4. Respaldo opcional OAuth (token_calendar.json) si el usuario lo selecciona.

Incluye descubrimiento de calendarios compartidos, registro automático en
calendarList, lectura paginada de eventos históricos y escritura segura con
trazabilidad mediante extendedProperties.
"""

import datetime
import json
import logging
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

logger = logging.getLogger(__name__)

BASE_DIR = Path(__file__).resolve().parent
CONFIG_CALENDAR_PATH = BASE_DIR / "malla_calendar_config.json"
TOKEN_OAUTH_PATH = BASE_DIR / "token_calendar.json"

CALENDAR_SCOPES = ["https://www.googleapis.com/auth/calendar"]
TIMEZONE_STR = "America/Bogota"
LOCAL_TZ = datetime.timezone(datetime.timedelta(hours=-5))

# Mapa oficial de colores de eventos de Google Calendar API (colorId "1".."11")
# Alineado con el calendario visual real de CEA Auto Oriente:
GCAL_COLOR_PALETTE: Dict[str, Dict[str, str]] = {
    "1": {"nombre": "Lavanda (Saberes A2)", "hex": "#7986cb", "bg": "#3949ab"},
    "2": {"nombre": "Salvia / Verde (Movilidad)", "hex": "#33b679", "bg": "#15803d"},
    "3": {"nombre": "Uva / Morado (Instructor)", "hex": "#8e24aa", "bg": "#7e22ce"},
    "4": {"nombre": "Flamingo / Salmón (Señalización)", "hex": "#e67c73", "bg": "#c25b56"},
    "5": {"nombre": "Banana / Amarillo", "hex": "#f6bf26", "bg": "#b45309"},
    "6": {"nombre": "Mandarina / Naranja (Vehículo)", "hex": "#f4511e", "bg": "#c2410c"},
    "7": {"nombre": "Pavo Real / Azul (Normas)", "hex": "#039be5", "bg": "#0369a1"},
    "8": {"nombre": "Grafito / Gris (Receso)", "hex": "#616161", "bg": "#475569"},
    "9": {"nombre": "Arándano / Índigo (Saberes B1)", "hex": "#3f51b5", "bg": "#3730a3"},
    "10": {"nombre": "Albahaca / Verde Oscuro", "hex": "#0b8043", "bg": "#166534"},
    "11": {"nombre": "Tomate / Rojo (Saberes C1)", "hex": "#d50000", "bg": "#b91c1c"},
}

MODULO_COLOR_DEFAULT: Dict[str, str] = {
    "SEÑALIZACION": "4",
    "VEHICULO": "6",
    "MOVILIDAD": "2",
    "NORMAS": "7",
    "SABERES_A2": "1",
    "SABERES_B1": "9",
    "SABERES_C1": "11",
    "SABERES": "1",
    "RECESO": "8",
    "BLOQUEO": "11",
    "INSTRUCTOR_AUX": "3",
}


def cargar_config_calendario() -> Dict[str, Any]:
    """Carga la configuración persistente de calendarios y preferencias de sincronización."""
    default_cal_id = (
        os.getenv("GOOGLE_CALENDAR_ACADEMICO_ID", "").strip()
        or os.getenv("GOOGLE_CALENDAR_ID", "").strip()
        or ""
    )
    cfg: Dict[str, Any] = {
        "primary_calendar_id": default_cal_id,
        "secondary_calendar_ids": [],
        "auth_mode": "service_account",  # service_account | oauth
        "timezone": TIMEZONE_STR,
        "dias_historico_sync": 90,
        "dias_futuro_sync": 21,
        "incluir_sabado": True,
        "incluir_receso": True,
        "festivos": [],
        "instructores": [
            "Wendy",
            "Jeyfreer",
            "Wilfer",
            "Miguel Reyes",
        ],
        "aulas": [
            "Salón Teoría 1",
        ],
        "max_dias_ciclo": 8,
    }
    if CONFIG_CALENDAR_PATH.exists():
        try:
            saved = json.loads(CONFIG_CALENDAR_PATH.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                cfg.update(saved)
        except Exception as exc:
            logger.warning("No se pudo leer %s: %s", CONFIG_CALENDAR_PATH, exc)
    return cfg


def guardar_config_calendario(updates: Dict[str, Any]) -> Dict[str, Any]:
    """Actualiza y persiste la configuración de Google Calendar de la malla académica."""
    cfg = cargar_config_calendario()
    for k, v in (updates or {}).items():
        if v is not None:
            cfg[k] = v
    # Limpiar duplicados en listas
    if isinstance(cfg.get("secondary_calendar_ids"), list):
        sec = []
        prim = str(cfg.get("primary_calendar_id", "")).strip()
        for cid in cfg["secondary_calendar_ids"]:
            c_clean = str(cid or "").strip()
            if c_clean and c_clean != prim and c_clean not in sec:
                sec.append(c_clean)
        cfg["secondary_calendar_ids"] = sec
    if isinstance(cfg.get("instructores"), list):
        cfg["instructores"] = [str(x).strip() for x in cfg["instructores"] if str(x).strip()]
    if isinstance(cfg.get("aulas"), list):
        cfg["aulas"] = [str(x).strip() for x in cfg["aulas"] if str(x).strip()]
    if isinstance(cfg.get("festivos"), list):
        cfg["festivos"] = sorted({str(x).strip()[:10] for x in cfg["festivos"] if re.match(r"^\d{4}-\d{2}-\d{2}", str(x).strip())})

    try:
        CONFIG_CALENDAR_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception as exc:
        logger.warning("No se pudo guardar %s: %s", CONFIG_CALENDAR_PATH, exc)
    return cfg


def _resolver_archivo_service_account() -> Tuple[Optional[str], Optional[Dict[str, Any]], str]:
    """
    Resuelve el origen del JSON de la Service Account sin exponer llaves privadas.
    Comparte la misma prioridad que clases_core.py en Render y local:
    1. GOOGLE_CREDENTIALS_JSON_RUNTIME (subido en vivo desde el Dashboard Web)
    2. GOOGLE_CREDENTIALS_JSON (variable de entorno en Render)
    3. /tmp/cea_google_credentials.json (respaldo en vivo en Render)
    4. /etc/secrets/credentials.json (Secret File de Render)
    5. GOOGLE_CREDENTIALS_FILE / credentials.json (local)
    """
    for env_key in ("GOOGLE_CREDENTIALS_JSON_RUNTIME", "GOOGLE_CREDENTIALS_JSON"):
        raw_env = os.getenv(env_key, "").strip()
        if raw_env and raw_env.startswith("{"):
            try:
                info = json.loads(raw_env)
                if info.get("type") == "service_account":
                    return None, info, f"ENV:{env_key}"
            except Exception:
                pass

    candidates: List[Tuple[Path, str]] = [
        (Path("/tmp/cea_google_credentials.json"), "/tmp/cea_google_credentials.json"),
        (Path("/etc/secrets/credentials.json"), "/etc/secrets/credentials.json"),
    ]
    cred_path_env = os.getenv("GOOGLE_CREDENTIALS_FILE", "").strip()
    if cred_path_env:
        candidates.append((Path(cred_path_env), cred_path_env))
    candidates.append((BASE_DIR / "credentials.json", "credentials.json"))

    for p, label in candidates:
        if p.exists():
            try:
                info = json.loads(p.read_text(encoding="utf-8"))
                if info.get("type") == "service_account":
                    return str(p), info, label
            except Exception:
                continue

    return None, None, "NO_CONFIGURADA"


def get_service_account_info() -> Dict[str, Any]:
    """Devuelve metadatos seguros de la Service Account activa."""
    _, info, source = _resolver_archivo_service_account()
    if not info:
        return {
            "configured": False,
            "client_email": "",
            "project_id": "",
            "source": source,
        }
    return {
        "configured": True,
        "client_email": str(info.get("client_email", "")),
        "project_id": str(info.get("project_id", "")),
        "source": source,
    }


def get_calendar_service(auth_mode: Optional[str] = None):
    """
    Construye el cliente de Google Calendar API v3 usando Service Account
    (scope completo https://www.googleapis.com/auth/calendar).
    """
    from google.oauth2.service_account import Credentials as SACredentials
    from googleapiclient.discovery import build

    cfg = cargar_config_calendario()
    mode = (auth_mode or cfg.get("auth_mode") or "service_account").strip().lower()

    if mode == "oauth" and TOKEN_OAUTH_PATH.exists():
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials as UserCredentials

        creds = UserCredentials.from_authorized_user_file(str(TOKEN_OAUTH_PATH), CALENDAR_SCOPES)
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
            TOKEN_OAUTH_PATH.write_text(creds.to_json(), encoding="utf-8")
        if creds and creds.valid:
            return build("calendar", "v3", credentials=creds, cache_discovery=False)

    # Prioridad principal: Service Account
    path_str, info, _ = _resolver_archivo_service_account()
    if info:
        creds = SACredentials.from_service_account_info(info, scopes=CALENDAR_SCOPES)
        return build("calendar", "v3", credentials=creds, cache_discovery=False)
    if path_str:
        creds = SACredentials.from_service_account_file(path_str, scopes=CALENDAR_SCOPES)
        return build("calendar", "v3", credentials=creds, cache_discovery=False)

    raise RuntimeError(
        "No se encontró el archivo credentials.json ni la variable GOOGLE_CREDENTIALS_JSON de la Service Account."
    )


def _analizar_error_gcal(exc: Exception) -> Dict[str, Any]:
    """Clasifica errores de Google Calendar API y genera instrucciones accionables."""
    msg = str(exc)
    enable_url_m = re.search(r"(https://console\.developers\.google\.com/apis/api/calendar-json\.googleapis\.com/[^\s\"']+)", msg)
    if "accessNotConfigured" in msg or "has not been used in project" in msg or "it is disabled" in msg:
        url = enable_url_m.group(1) if enable_url_m else "https://console.cloud.google.com/apis/library/calendar-json.googleapis.com"
        return {
            "codigo": "API_DESHABILITADA",
            "mensaje": (
                "La Google Calendar API aún no está habilitada en el proyecto de Google Cloud de tu Service Account. "
                "Haz clic en el enlace de activación (toma 10 segundos) y luego pulsa 'Reintentar Conexión'."
            ),
            "enable_url": url,
        }
    if "404" in msg or "notFound" in msg:
        return {
            "codigo": "CALENDARIO_NO_ENCONTRADO",
            "mensaje": (
                "No se encontró el Calendar ID especificado o aún no ha sido compartido con la Service Account. "
                "Verifica que el calendario esté compartido con permisos 'Hacer cambios en eventos'."
            ),
            "enable_url": "",
        }
    if "403" in msg or "forbidden" in msg.lower():
        return {
            "codigo": "SIN_PERMISOS",
            "mensaje": (
                "La Service Account no tiene permisos suficientes sobre este calendario. "
                "Compártelo con 'Hacer cambios en eventos' (writer/owner)."
            ),
            "enable_url": "",
        }
    return {
        "codigo": "ERROR_CONEXION",
        "mensaje": f"Error conectando con Google Calendar API: {msg[:280]}",
        "enable_url": "",
    }


def listar_calendarios_disponibles(auth_mode: Optional[str] = None) -> Dict[str, Any]:
    """Lista los calendarios accesibles por la Service Account y diagnostica el estado."""
    sa_info = get_service_account_info()
    cfg = cargar_config_calendario()
    try:
        service = get_calendar_service(auth_mode=auth_mode)
        res = service.calendarList().list(minAccessRole="reader").execute()
        items = []
        for c in res.get("items", []):
            items.append({
                "id": c.get("id", ""),
                "summary": c.get("summary") or c.get("id", ""),
                "description": c.get("description", ""),
                "accessRole": c.get("accessRole", ""),
                "primary": bool(c.get("primary", False)),
                "backgroundColor": c.get("backgroundColor", "#3b82f6"),
                "timeZone": c.get("timeZone", TIMEZONE_STR),
            })

        # Si hay un primary_calendar_id configurado que aún no aparece en calendarList, verificar acceso directo
        prim_id = str(cfg.get("primary_calendar_id", "")).strip()
        if prim_id and not any(x["id"] == prim_id for x in items):
            try:
                cal_meta = service.calendars().get(calendarId=prim_id).execute()
                items.insert(0, {
                    "id": cal_meta.get("id", prim_id),
                    "summary": cal_meta.get("summary") or prim_id,
                    "description": cal_meta.get("description", ""),
                    "accessRole": "writer",
                    "primary": True,
                    "backgroundColor": "#22c55e",
                    "timeZone": cal_meta.get("timeZone", TIMEZONE_STR),
                })
            except Exception:
                pass

        return {
            "ok": True,
            "connected": True,
            "service_account": sa_info,
            "calendars": items,
            "primary_calendar_id": prim_id or (items[0]["id"] if items else ""),
            "error_info": None,
        }
    except Exception as exc:
        err_info = _analizar_error_gcal(exc)
        return {
            "ok": False,
            "connected": False,
            "service_account": sa_info,
            "calendars": [],
            "primary_calendar_id": str(cfg.get("primary_calendar_id", "")).strip(),
            "error_info": err_info,
        }


def registrar_calendario_compartido(calendar_id: str, auth_mode: Optional[str] = None) -> Dict[str, Any]:
    """
    Agrega un calendario compartido (por Gmail o @group.calendar.google.com) a la
    lista de la Service Account para poder leerlo y escribirlo directamente.
    """
    cid = str(calendar_id or "").strip()
    if not cid:
        return {"ok": False, "message": "Ingresa un Calendar ID válido (ej. correo@gmail.com o xxx@group.calendar.google.com)."}
    try:
        service = get_calendar_service(auth_mode=auth_mode)
        try:
            inserted = service.calendarList().insert(body={"id": cid}).execute()
            summary = inserted.get("summary") or cid
            role = inserted.get("accessRole", "writer")
        except Exception:
            meta = service.calendars().get(calendarId=cid).execute()
            summary = meta.get("summary") or cid
            role = "writer"
        return {
            "ok": True,
            "calendar": {
                "id": cid,
                "summary": summary,
                "accessRole": role,
            },
            "message": f"Calendario '{summary}' verificado y conectado ({role}).",
        }
    except Exception as exc:
        err_info = _analizar_error_gcal(exc)
        return {
            "ok": False,
            "message": err_info["mensaje"],
            "error_info": err_info,
        }


def listar_eventos_gcal(
    calendar_id: str,
    time_min_iso: str,
    time_max_iso: str,
    auth_mode: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """Lee TODOS los eventos de un calendario en un rango de fechas (con paginación automática)."""
    service = get_calendar_service(auth_mode=auth_mode)
    eventos: List[Dict[str, Any]] = []
    page_token: Optional[str] = None
    while True:
        res = (
            service.events()
            .list(
                calendarId=calendar_id,
                timeMin=time_min_iso,
                timeMax=time_max_iso,
                singleEvents=True,
                orderBy="startTime",
                maxResults=2500,
                pageToken=page_token,
            )
            .execute()
        )
        eventos.extend(res.get("items", []))
        page_token = res.get("nextPageToken")
        if not page_token:
            break
    return eventos


def publicar_eventos_en_gcal(
    calendar_id: str,
    sesiones: List[Dict[str, Any]],
    borrador_id: int,
    limpiar_previos_malla: bool = False,
    time_min_iso: Optional[str] = None,
    time_max_iso: Optional[str] = None,
    auth_mode: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Inserta las sesiones validadas en Google Calendar.
    Etiqueta cada evento con extendedProperties.private.malla_cea = 'true'
    para identificar eventos generados automáticamente y permitir limpieza segura sin
    tocar eventos manuales del calendario.
    """
    service = get_calendar_service(auth_mode=auth_mode)
    eliminados = 0

    if limpiar_previos_malla and time_min_iso and time_max_iso:
        existentes = listar_eventos_gcal(calendar_id, time_min_iso, time_max_iso, auth_mode=auth_mode)
        for ev in existentes:
            ext_priv = (ev.get("extendedProperties") or {}).get("private") or {}
            if ext_priv.get("malla_cea") == "true":
                try:
                    service.events().delete(calendarId=calendar_id, eventId=ev["id"]).execute()
                    eliminados += 1
                except Exception as exc:
                    logger.warning("No se pudo eliminar evento previo %s: %s", ev.get("id"), exc)

    creados: List[Dict[str, Any]] = []
    errores: List[str] = []

    for s in sesiones:
        try:
            fecha = str(s["fecha"])[:10]
            h_ini = str(s["hora_inicio"])[:5]
            h_fin = str(s["hora_fin"])[:5]
            start_dt = datetime.datetime.strptime(f"{fecha} {h_ini}", "%Y-%m-%d %H:%M").replace(tzinfo=LOCAL_TZ)
            end_dt = datetime.datetime.strptime(f"{fecha} {h_fin}", "%Y-%m-%d %H:%M").replace(tzinfo=LOCAL_TZ)

            desc_lines = [
                f"Módulo: {s.get('modulo_base', '')} | Sesión: {s.get('sesion_num', '')}",
                f"Categorías: {', '.join(s.get('categorias') or [])}",
                f"Modalidades: {', '.join(s.get('modalidades') or [])}",
                f"Instructor: {s.get('instructor') or 'Por asignar'} | Aula: {s.get('aula') or 'Salón Teoría 1'}",
                f"Generado por Malla Académica CEA Auto Oriente (Borrador #{borrador_id})",
            ]
            body: Dict[str, Any] = {
                "summary": s["titulo_evento"],
                "location": s.get("aula") or "Salón Teoría 1",
                "description": "\n".join(desc_lines),
                "start": {"dateTime": start_dt.isoformat(), "timeZone": TIMEZONE_STR},
                "end": {"dateTime": end_dt.isoformat(), "timeZone": TIMEZONE_STR},
                "extendedProperties": {
                    "private": {
                        "malla_cea": "true",
                        "malla_borrador_id": str(borrador_id),
                        "materia_codigo": str(s.get("materia_codigo", "")),
                        "tipo_evento": str(s.get("tipo_evento", "CLASE_TEORICA")),
                    }
                },
            }
            color_id = str(s.get("color_id") or "").strip()
            if color_id in GCAL_COLOR_PALETTE:
                body["colorId"] = color_id

            created = service.events().insert(calendarId=calendar_id, body=body).execute()
            creados.append({
                "sesion_id": s.get("id"),
                "gcal_event_id": created.get("id", ""),
                "htmlLink": created.get("htmlLink", ""),
                "summary": s["titulo_evento"],
            })
        except Exception as exc:
            errores.append(f"{s.get('fecha')} {s.get('hora_inicio')} {s.get('titulo_evento')}: {exc}")

    return {
        "ok": len(creados) > 0 and len(errores) == 0,
        "parcial": len(creados) > 0 and len(errores) > 0,
        "creados_count": len(creados),
        "eliminados_previos": eliminados,
        "creados": creados,
        "errores": errores,
    }


# =============================================================================
# SECCIÓN 2: ESQUEMA Y OPERACIONES SQLITE (DB MODELS)
# =============================================================================

"""
=============================================================================
ESQUEMA DE BASE DE DATOS LOCAL (SQLite) — MALLA ACADÉMICA CEA AUTO ORIENTE
=============================================================================
Almacena:
1. `calendarios`: Calendarios de Google registrados y fecha de última lectura.
2. `materias_catalogo`: Inventario normalizado de materias teóricas, sesiones,
   categorías (A2, B1, C1), modalidades (MOTO, PARTICULAR, PUBLICO), colores y
   reglas de obligatoriedad/secuencia.
3. `eventos_historicos`: Eventos leídos y parseados desde Google Calendar
   (clases teóricas, recesos, bloqueos 'AQUI NO' y asignaciones de instructores).
4. `franjas_operativas`: Bloques horarios oficiales de Lunes–Viernes y Sábado.
5. `borradores_ciclo` y `borrador_sesiones`: Mallas de 8 días generadas por el
   motor CSP, editables en preview interactivo y trazables al publicar en GCal.
"""

import datetime
import json
import sqlite3
import threading
from pathlib import Path
from typing import Any, Dict, List, Optional

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "malla_academica_cea.db"

_DB_LOCK = threading.RLock()

# =============================================================================
# CATÁLOGO OFICIAL DE MATERIAS TEÓRICAS CEA AUTO ORIENTE
# Basado en la nomenclatura real del Google Calendar de la academia:
#   - SEÑALIZACION 1..4---MOTO-PARTICULAR-PUBLICO
#   - NORMAS 1..4---MOTO-PARTICULAR-PUBLICO
#   - MOVILIDAD 1..4---MOTO-PARTICULAR-PUBLICO (+ MOVILIDAD 5---MOTO-)
#   - VEHICULO 1..4---MOTO-PARTICULAR-PUBLICO
#   - SABERES E.O ESP A2 TEORIA-MOTO
#   - SABERES E.O ESP B1 CARRO PARTICULAR
#   - SABERES E.O ESP 1-C1---CARRO PUBLICO
# =============================================================================
CATALOGO_BASE_CEA: List[Dict[str, Any]] = [
    # --- SEÑALIZACIÓN (4 sesiones, Salmón colorId 4) ---
    {
        "codigo": "SENALIZACION_1",
        "modulo_base": "SEÑALIZACION",
        "sesion_num": 1,
        "titulo_canonico": "SEÑALIZACION 1---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "4",
        "obligatoria": 1,
        "orden_sugerido": 1,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "SENALIZACION_2",
        "modulo_base": "SEÑALIZACION",
        "sesion_num": 2,
        "titulo_canonico": "SEÑALIZACION 2---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "4",
        "obligatoria": 1,
        "orden_sugerido": 2,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "SENALIZACION_3",
        "modulo_base": "SEÑALIZACION",
        "sesion_num": 3,
        "titulo_canonico": "SEÑALIZACION 3---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "4",
        "obligatoria": 1,
        "orden_sugerido": 3,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "SENALIZACION_4",
        "modulo_base": "SEÑALIZACION",
        "sesion_num": 4,
        "titulo_canonico": "SEÑALIZACION 4---PARTICULAR-PUBLICO",
        "modalidades": ["PARTICULAR", "PUBLICO"],
        "categorias": ["B1", "C1"],
        "duracion_min": 90,
        "color_id": "4",
        "obligatoria": 1,
        "orden_sugerido": 4,
        "aula_default": "Salón Teoría 1",
    },
    # --- NORMAS DE TRÁNSITO (4 sesiones, Azul colorId 7) ---
    {
        "codigo": "NORMAS_1",
        "modulo_base": "NORMAS",
        "sesion_num": 1,
        "titulo_canonico": "NORMAS 1---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "7",
        "obligatoria": 1,
        "orden_sugerido": 1,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "NORMAS_2",
        "modulo_base": "NORMAS",
        "sesion_num": 2,
        "titulo_canonico": "NORMAS 2---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "7",
        "obligatoria": 1,
        "orden_sugerido": 2,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "NORMAS_3",
        "modulo_base": "NORMAS",
        "sesion_num": 3,
        "titulo_canonico": "NORMAS 3---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "7",
        "obligatoria": 1,
        "orden_sugerido": 3,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "NORMAS_4",
        "modulo_base": "NORMAS",
        "sesion_num": 4,
        "titulo_canonico": "NORMAS 4---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "7",
        "obligatoria": 1,
        "orden_sugerido": 4,
        "aula_default": "Salón Teoría 1",
    },
    # --- MOVILIDAD SEGURA (5 sesiones, Verde colorId 2) ---
    {
        "codigo": "MOVILIDAD_1",
        "modulo_base": "MOVILIDAD",
        "sesion_num": 1,
        "titulo_canonico": "MOVILIDAD 1---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "2",
        "obligatoria": 1,
        "orden_sugerido": 1,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "MOVILIDAD_2",
        "modulo_base": "MOVILIDAD",
        "sesion_num": 2,
        "titulo_canonico": "MOVILIDAD 2---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "2",
        "obligatoria": 1,
        "orden_sugerido": 2,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "MOVILIDAD_3",
        "modulo_base": "MOVILIDAD",
        "sesion_num": 3,
        "titulo_canonico": "MOVILIDAD 3---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "2",
        "obligatoria": 1,
        "orden_sugerido": 3,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "MOVILIDAD_4",
        "modulo_base": "MOVILIDAD",
        "sesion_num": 4,
        "titulo_canonico": "MOVILIDAD 4---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "2",
        "obligatoria": 1,
        "orden_sugerido": 4,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "MOVILIDAD_5",
        "modulo_base": "MOVILIDAD",
        "sesion_num": 5,
        "titulo_canonico": "MOVILIDAD 5---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "2",
        "obligatoria": 1,
        "orden_sugerido": 5,
        "aula_default": "Salón Teoría 1",
    },
    # --- VEHÍCULO / MECÁNICA BÁSICA (3 sesiones, Naranja colorId 6) ---
    {
        "codigo": "VEHICULO_1",
        "modulo_base": "VEHICULO",
        "sesion_num": 1,
        "titulo_canonico": "VEHICULO 1---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "6",
        "obligatoria": 1,
        "orden_sugerido": 1,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "VEHICULO_2",
        "modulo_base": "VEHICULO",
        "sesion_num": 2,
        "titulo_canonico": "VEHICULO 2---MOTO-PARTICULAR-PUBLICO",
        "modalidades": ["MOTO", "PARTICULAR", "PUBLICO"],
        "categorias": ["A2", "B1", "C1"],
        "duracion_min": 90,
        "color_id": "6",
        "obligatoria": 1,
        "orden_sugerido": 2,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "VEHICULO_3",
        "modulo_base": "VEHICULO",
        "sesion_num": 3,
        "titulo_canonico": "VEHICULO 3---PARTICULAR-PUBLICO",
        "modalidades": ["PARTICULAR", "PUBLICO"],
        "categorias": ["B1", "C1"],
        "duracion_min": 90,
        "color_id": "6",
        "obligatoria": 1,
        "orden_sugerido": 3,
        "aula_default": "Salón Teoría 1",
    },
    # --- SABERES ESPECÍFICOS POR CATEGORÍA ---
    {
        "codigo": "SABERES_A2_1",
        "modulo_base": "SABERES_A2",
        "sesion_num": 1,
        "titulo_canonico": "SABERES E.O ESP A2 TEORIA-MOTO",
        "modalidades": ["MOTO"],
        "categorias": ["A2"],
        "duracion_min": 90,
        "color_id": "1",
        "obligatoria": 1,
        "orden_sugerido": 1,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "SABERES_B1_1",
        "modulo_base": "SABERES_B1",
        "sesion_num": 1,
        "titulo_canonico": "SABERES E.O ESP B1 CARRO PARTICULAR",
        "modalidades": ["PARTICULAR"],
        "categorias": ["B1"],
        "duracion_min": 90,
        "color_id": "9",
        "obligatoria": 1,
        "orden_sugerido": 1,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "SABERES_C1_1",
        "modulo_base": "SABERES_C1",
        "sesion_num": 1,
        "titulo_canonico": "SABERES E.O ESP 1-C1---CARRO PUBLICO",
        "modalidades": ["PUBLICO"],
        "categorias": ["C1"],
        "duracion_min": 90,
        "color_id": "11",
        "obligatoria": 1,
        "orden_sugerido": 1,
        "aula_default": "Salón Teoría 1",
    },
    {
        "codigo": "SABERES_C1_2",
        "modulo_base": "SABERES_C1",
        "sesion_num": 2,
        "titulo_canonico": "SABERES E.O ESP 2-C1---CARRO PUBLICO",
        "modalidades": ["PUBLICO"],
        "categorias": ["C1"],
        "duracion_min": 90,
        "color_id": "11",
        "obligatoria": 1,
        "orden_sugerido": 2,
        "aula_default": "Salón Teoría 1",
    },
]

# Franjas horarias operativas exactas observadas en el calendario CEA Auto Oriente
FRANJAS_BASE_CEA: List[Dict[str, Any]] = [
    # Lunes a Viernes (tipo_dia = 'LUN_VIE')
    {"tipo_dia": "LUN_VIE", "orden": 1, "hora_inicio": "06:00", "hora_fin": "07:30", "jornada": "MAÑANA", "es_receso": 0, "etiqueta": "6:00 - 7:30 AM"},
    {"tipo_dia": "LUN_VIE", "orden": 2, "hora_inicio": "08:00", "hora_fin": "09:30", "jornada": "MAÑANA", "es_receso": 0, "etiqueta": "8:00 - 9:30 AM"},
    {"tipo_dia": "LUN_VIE", "orden": 3, "hora_inicio": "10:00", "hora_fin": "11:30", "jornada": "MAÑANA", "es_receso": 0, "etiqueta": "10:00 - 11:30 AM"},
    {"tipo_dia": "LUN_VIE", "orden": 4, "hora_inicio": "12:00", "hora_fin": "13:30", "jornada": "RECESO", "es_receso": 1, "etiqueta": "RECESO-12 a 2PM"},
    {"tipo_dia": "LUN_VIE", "orden": 5, "hora_inicio": "14:00", "hora_fin": "15:30", "jornada": "TARDE", "es_receso": 0, "etiqueta": "2:00 - 3:30 PM"},
    {"tipo_dia": "LUN_VIE", "orden": 6, "hora_inicio": "16:00", "hora_fin": "17:30", "jornada": "TARDE", "es_receso": 0, "etiqueta": "4:00 - 5:30 PM"},
    # Sábado (tipo_dia = 'SABADO')
    {"tipo_dia": "SABADO", "orden": 1, "hora_inicio": "06:00", "hora_fin": "07:30", "jornada": "MAÑANA", "es_receso": 0, "etiqueta": "6:00 - 7:30 AM"},
    {"tipo_dia": "SABADO", "orden": 2, "hora_inicio": "08:00", "hora_fin": "09:30", "jornada": "MAÑANA", "es_receso": 0, "etiqueta": "8:00 - 9:30 AM"},
    {"tipo_dia": "SABADO", "orden": 3, "hora_inicio": "10:00", "hora_fin": "11:30", "jornada": "MAÑANA", "es_receso": 0, "etiqueta": "10:00 - 11:30 AM"},
    {"tipo_dia": "SABADO", "orden": 4, "hora_inicio": "12:00", "hora_fin": "13:00", "jornada": "RECESO", "es_receso": 1, "etiqueta": "RECESO-12 a 2PM"},
    {"tipo_dia": "SABADO", "orden": 5, "hora_inicio": "13:00", "hora_fin": "14:30", "jornada": "TARDE", "es_receso": 0, "etiqueta": "1:00 - 2:30 PM"},
    {"tipo_dia": "SABADO", "orden": 6, "hora_inicio": "15:00", "hora_fin": "16:30", "jornada": "TARDE", "es_receso": 0, "etiqueta": "3:00 - 4:30 PM"},
]


def _get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(str(DB_PATH), check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def init_db() -> None:
    """Crea las tablas relacionales en SQLite e inicializa semillas base si están vacías."""
    with _DB_LOCK:
        conn = _get_conn()
        try:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS calendarios (
                    id TEXT PRIMARY KEY,
                    summary TEXT NOT NULL,
                    access_role TEXT DEFAULT 'writer',
                    color_hex TEXT DEFAULT '#3b82f6',
                    activo INTEGER DEFAULT 1,
                    ultimo_sync TEXT DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS materias_catalogo (
                    codigo TEXT PRIMARY KEY,
                    modulo_base TEXT NOT NULL,
                    sesion_num INTEGER DEFAULT 1,
                    titulo_canonico TEXT NOT NULL,
                    modalidades_json TEXT DEFAULT '["MOTO","PARTICULAR","PUBLICO"]',
                    categorias_json TEXT DEFAULT '["A2","B1","C1"]',
                    duracion_min INTEGER DEFAULT 90,
                    color_id TEXT DEFAULT '7',
                    obligatoria INTEGER DEFAULT 1,
                    orden_sugerido INTEGER DEFAULT 1,
                    frecuencia_historica INTEGER DEFAULT 0,
                    instructor_default TEXT DEFAULT '',
                    aula_default TEXT DEFAULT 'Salón Teoría 1',
                    origen TEXT DEFAULT 'CATALOGO_BASE',
                    updated_at TEXT DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS eventos_historicos (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    gcal_event_id TEXT NOT NULL,
                    calendar_id TEXT NOT NULL,
                    summary_raw TEXT NOT NULL,
                    description_raw TEXT DEFAULT '',
                    start_iso TEXT NOT NULL,
                    end_iso TEXT NOT NULL,
                    fecha TEXT NOT NULL,
                    hora_inicio TEXT NOT NULL,
                    hora_fin TEXT NOT NULL,
                    dia_semana INTEGER NOT NULL,
                    duracion_min INTEGER DEFAULT 90,
                    tipo_evento TEXT NOT NULL,
                    materia_codigo TEXT DEFAULT '',
                    modulo_base TEXT DEFAULT '',
                    sesion_num INTEGER DEFAULT 0,
                    modalidades_json TEXT DEFAULT '[]',
                    categorias_json TEXT DEFAULT '[]',
                    instructor TEXT DEFAULT '',
                    aula TEXT DEFAULT '',
                    color_id TEXT DEFAULT '',
                    es_demo INTEGER DEFAULT 0,
                    UNIQUE(gcal_event_id, calendar_id, start_iso)
                );

                CREATE INDEX IF NOT EXISTS idx_ev_hist_fecha ON eventos_historicos(fecha);
                CREATE INDEX IF NOT EXISTS idx_ev_hist_tipo ON eventos_historicos(tipo_evento);
                CREATE INDEX IF NOT EXISTS idx_ev_hist_materia ON eventos_historicos(materia_codigo);

                CREATE TABLE IF NOT EXISTS franjas_operativas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    tipo_dia TEXT NOT NULL,
                    orden INTEGER NOT NULL,
                    hora_inicio TEXT NOT NULL,
                    hora_fin TEXT NOT NULL,
                    jornada TEXT NOT NULL,
                    es_receso INTEGER DEFAULT 0,
                    etiqueta TEXT DEFAULT '',
                    activo INTEGER DEFAULT 1,
                    UNIQUE(tipo_dia, hora_inicio, hora_fin)
                );

                CREATE TABLE IF NOT EXISTS borradores_ciclo (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nombre TEXT NOT NULL,
                    fecha_inicio TEXT NOT NULL,
                    fecha_fin TEXT NOT NULL,
                    dias_habiles INTEGER DEFAULT 8,
                    calendar_id TEXT DEFAULT '',
                    estado TEXT DEFAULT 'BORRADOR',
                    semaforo TEXT DEFAULT 'AMARILLO',
                    score_optimizacion REAL DEFAULT 0.0,
                    validacion_json TEXT DEFAULT '{}',
                    parametros_json TEXT DEFAULT '{}',
                    created_at TEXT NOT NULL,
                    published_at TEXT DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS borrador_sesiones (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    borrador_id INTEGER NOT NULL REFERENCES borradores_ciclo(id) ON DELETE CASCADE,
                    fecha TEXT NOT NULL,
                    dia_indice INTEGER NOT NULL,
                    dia_semana INTEGER NOT NULL,
                    hora_inicio TEXT NOT NULL,
                    hora_fin TEXT NOT NULL,
                    jornada TEXT DEFAULT 'MAÑANA',
                    tipo_evento TEXT DEFAULT 'CLASE_TEORICA',
                    materia_codigo TEXT DEFAULT '',
                    modulo_base TEXT DEFAULT '',
                    sesion_num INTEGER DEFAULT 0,
                    titulo_evento TEXT NOT NULL,
                    modalidades_json TEXT DEFAULT '[]',
                    categorias_json TEXT DEFAULT '[]',
                    instructor TEXT DEFAULT '',
                    aula TEXT DEFAULT 'Salón Teoría 1',
                    color_id TEXT DEFAULT '7',
                    gcal_event_id TEXT DEFAULT '',
                    bloqueada INTEGER DEFAULT 0
                );

                CREATE INDEX IF NOT EXISTS idx_bs_borrador ON borrador_sesiones(borrador_id);
                CREATE INDEX IF NOT EXISTS idx_bs_fecha ON borrador_sesiones(fecha);
                """
            )

            # Sembrar catálogo oficial si está vacío
            cnt_mat = conn.execute("SELECT COUNT(*) FROM materias_catalogo").fetchone()[0]
            now_iso = datetime.datetime.now().isoformat(timespec="seconds")
            if cnt_mat == 0:
                for m in CATALOGO_BASE_CEA:
                    conn.execute(
                        """
                        INSERT OR IGNORE INTO materias_catalogo (
                            codigo, modulo_base, sesion_num, titulo_canonico,
                            modalidades_json, categorias_json, duracion_min,
                            color_id, obligatoria, orden_sugerido, aula_default,
                            origen, updated_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'CATALOGO_BASE', ?)
                        """,
                        (
                            m["codigo"],
                            m["modulo_base"],
                            m["sesion_num"],
                            m["titulo_canonico"],
                            json.dumps(m["modalidades"], ensure_ascii=False),
                            json.dumps(m["categorias"], ensure_ascii=False),
                            m["duracion_min"],
                            m["color_id"],
                            m["obligatoria"],
                            m["orden_sugerido"],
                            m["aula_default"],
                            now_iso,
                        ),
                    )

            # Sembrar franjas operativas si están vacías
            cnt_fr = conn.execute("SELECT COUNT(*) FROM franjas_operativas").fetchone()[0]
            if cnt_fr == 0:
                for f in FRANJAS_BASE_CEA:
                    conn.execute(
                        """
                        INSERT OR IGNORE INTO franjas_operativas (
                            tipo_dia, orden, hora_inicio, hora_fin, jornada, es_receso, etiqueta, activo
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, 1)
                        """,
                        (
                            f["tipo_dia"],
                            f["orden"],
                            f["hora_inicio"],
                            f["hora_fin"],
                            f["jornada"],
                            f["es_receso"],
                            f["etiqueta"],
                        ),
                    )

            conn.commit()
        finally:
            conn.close()


# =============================================================================
# OPERACIONES CRUD LIMPIAS
# =============================================================================
def _row_to_materia(r: sqlite3.Row) -> Dict[str, Any]:
    return {
        "codigo": r["codigo"],
        "modulo_base": r["modulo_base"],
        "sesion_num": int(r["sesion_num"] or 0),
        "titulo_canonico": r["titulo_canonico"],
        "modalidades": json.loads(r["modalidades_json"] or "[]"),
        "categorias": json.loads(r["categorias_json"] or "[]"),
        "duracion_min": int(r["duracion_min"] or 90),
        "color_id": str(r["color_id"] or "7"),
        "obligatoria": bool(r["obligatoria"]),
        "orden_sugerido": int(r["orden_sugerido"] or 1),
        "frecuencia_historica": int(r["frecuencia_historica"] or 0),
        "instructor_default": r["instructor_default"] or "",
        "aula_default": r["aula_default"] or "Salón Teoría 1",
        "origen": r["origen"] or "CATALOGO_BASE",
    }


def listar_materias(solo_obligatorias: bool = False) -> List[Dict[str, Any]]:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            q = "SELECT * FROM materias_catalogo"
            if solo_obligatorias:
                q += " WHERE obligatoria = 1"
            q += " ORDER BY modulo_base ASC, orden_sugerido ASC, sesion_num ASC"
            rows = conn.execute(q).fetchall()
            return [_row_to_materia(r) for r in rows]
        finally:
            conn.close()


def upsert_materia(m: Dict[str, Any]) -> Dict[str, Any]:
    init_db()
    now_iso = datetime.datetime.now().isoformat(timespec="seconds")
    codigo = str(m.get("codigo", "")).strip().upper().replace(" ", "_")
    modulo = str(m.get("modulo_base", "")).strip().upper()
    sesion = int(m.get("sesion_num") or 1)
    if not codigo:
        codigo = f"{modulo}_{sesion}"
    modalidades = m.get("modalidades") or ["MOTO", "PARTICULAR", "PUBLICO"]
    categorias = m.get("categorias") or ["A2", "B1", "C1"]
    titulo = str(m.get("titulo_canonico") or f"{modulo} {sesion}---{'-'.join(modalidades)}").strip()

    with _DB_LOCK:
        conn = _get_conn()
        try:
            conn.execute(
                """
                INSERT INTO materias_catalogo (
                    codigo, modulo_base, sesion_num, titulo_canonico,
                    modalidades_json, categorias_json, duracion_min, color_id,
                    obligatoria, orden_sugerido, frecuencia_historica,
                    instructor_default, aula_default, origen, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(codigo) DO UPDATE SET
                    modulo_base = excluded.modulo_base,
                    sesion_num = excluded.sesion_num,
                    titulo_canonico = excluded.titulo_canonico,
                    modalidades_json = excluded.modalidades_json,
                    categorias_json = excluded.categorias_json,
                    duracion_min = excluded.duracion_min,
                    color_id = excluded.color_id,
                    obligatoria = excluded.obligatoria,
                    orden_sugerido = excluded.orden_sugerido,
                    frecuencia_historica = MAX(materias_catalogo.frecuencia_historica, excluded.frecuencia_historica),
                    instructor_default = CASE WHEN excluded.instructor_default != '' THEN excluded.instructor_default ELSE materias_catalogo.instructor_default END,
                    aula_default = CASE WHEN excluded.aula_default != '' THEN excluded.aula_default ELSE materias_catalogo.aula_default END,
                    updated_at = excluded.updated_at
                """,
                (
                    codigo,
                    modulo,
                    sesion,
                    titulo,
                    json.dumps(modalidades, ensure_ascii=False),
                    json.dumps(categorias, ensure_ascii=False),
                    int(m.get("duracion_min") or 90),
                    str(m.get("color_id") or "7"),
                    1 if m.get("obligatoria", True) else 0,
                    int(m.get("orden_sugerido") or sesion),
                    int(m.get("frecuencia_historica") or 0),
                    str(m.get("instructor_default") or "").strip(),
                    str(m.get("aula_default") or "Salón Teoría 1").strip(),
                    str(m.get("origen") or "MANUAL"),
                    now_iso,
                ),
            )
            conn.commit()
            row = conn.execute("SELECT * FROM materias_catalogo WHERE codigo = ?", (codigo,)).fetchone()
            return _row_to_materia(row)
        finally:
            conn.close()


def eliminar_materia(codigo: str) -> bool:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            cur = conn.execute("DELETE FROM materias_catalogo WHERE codigo = ?", (codigo.strip().upper(),))
            conn.commit()
            return cur.rowcount > 0
        finally:
            conn.close()


def listar_franjas(solo_activas: bool = True) -> List[Dict[str, Any]]:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            q = "SELECT * FROM franjas_operativas"
            if solo_activas:
                q += " WHERE activo = 1"
            q += " ORDER BY tipo_dia ASC, orden ASC, hora_inicio ASC"
            rows = conn.execute(q).fetchall()
            return [
                {
                    "id": r["id"],
                    "tipo_dia": r["tipo_dia"],
                    "orden": r["orden"],
                    "hora_inicio": r["hora_inicio"],
                    "hora_fin": r["hora_fin"],
                    "jornada": r["jornada"],
                    "es_receso": bool(r["es_receso"]),
                    "etiqueta": r["etiqueta"],
                    "activo": bool(r["activo"]),
                }
                for r in rows
            ]
        finally:
            conn.close()


def guardar_eventos_historicos(eventos: List[Dict[str, Any]], reemplazar_demo: bool = False) -> int:
    init_db()
    inserted = 0
    with _DB_LOCK:
        conn = _get_conn()
        try:
            if reemplazar_demo:
                conn.execute("DELETE FROM eventos_historicos WHERE es_demo = 1")
            for ev in eventos:
                conn.execute(
                    """
                    INSERT INTO eventos_historicos (
                        gcal_event_id, calendar_id, summary_raw, description_raw,
                        start_iso, end_iso, fecha, hora_inicio, hora_fin, dia_semana,
                        duracion_min, tipo_evento, materia_codigo, modulo_base, sesion_num,
                        modalidades_json, categorias_json, instructor, aula, color_id, es_demo
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(gcal_event_id, calendar_id, start_iso) DO UPDATE SET
                        summary_raw = excluded.summary_raw,
                        description_raw = excluded.description_raw,
                        end_iso = excluded.end_iso,
                        hora_inicio = excluded.hora_inicio,
                        hora_fin = excluded.hora_fin,
                        tipo_evento = excluded.tipo_evento,
                        materia_codigo = excluded.materia_codigo,
                        modulo_base = excluded.modulo_base,
                        sesion_num = excluded.sesion_num,
                        modalidades_json = excluded.modalidades_json,
                        categorias_json = excluded.categorias_json,
                        instructor = excluded.instructor,
                        aula = excluded.aula,
                        color_id = excluded.color_id,
                        es_demo = excluded.es_demo
                    """,
                    (
                        str(ev["gcal_event_id"]),
                        str(ev.get("calendar_id", "primary")),
                        str(ev.get("summary_raw", "")),
                        str(ev.get("description_raw", "")),
                        str(ev["start_iso"]),
                        str(ev["end_iso"]),
                        str(ev["fecha"]),
                        str(ev["hora_inicio"]),
                        str(ev["hora_fin"]),
                        int(ev["dia_semana"]),
                        int(ev.get("duracion_min") or 90),
                        str(ev.get("tipo_evento", "OTRO")),
                        str(ev.get("materia_codigo", "")),
                        str(ev.get("modulo_base", "")),
                        int(ev.get("sesion_num") or 0),
                        json.dumps(ev.get("modalidades") or [], ensure_ascii=False),
                        json.dumps(ev.get("categorias") or [], ensure_ascii=False),
                        str(ev.get("instructor", "")),
                        str(ev.get("aula", "")),
                        str(ev.get("color_id", "")),
                        1 if ev.get("es_demo") else 0,
                    ),
                )
                inserted += 1
            conn.commit()
        finally:
            conn.close()
    return inserted


def listar_eventos_historicos(
    fecha_desde: str = "",
    fecha_hasta: str = "",
    tipo_evento: str = "",
    modulo_base: str = "",
    limit: int = 300,
) -> List[Dict[str, Any]]:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            clauses = []
            params: List[Any] = []
            if fecha_desde:
                clauses.append("fecha >= ?")
                params.append(fecha_desde[:10])
            if fecha_hasta:
                clauses.append("fecha <= ?")
                params.append(fecha_hasta[:10])
            if tipo_evento and tipo_evento != "TODOS":
                clauses.append("tipo_evento = ?")
                params.append(tipo_evento)
            if modulo_base and modulo_base != "TODOS":
                clauses.append("modulo_base = ?")
                params.append(modulo_base)

            q = "SELECT * FROM eventos_historicos"
            if clauses:
                q += " WHERE " + " AND ".join(clauses)
            q += " ORDER BY fecha DESC, hora_inicio ASC LIMIT ?"
            params.append(int(limit))
            rows = conn.execute(q, params).fetchall()
            return [
                {
                    "id": r["id"],
                    "gcal_event_id": r["gcal_event_id"],
                    "calendar_id": r["calendar_id"],
                    "summary_raw": r["summary_raw"],
                    "description_raw": r["description_raw"],
                    "fecha": r["fecha"],
                    "hora_inicio": r["hora_inicio"],
                    "hora_fin": r["hora_fin"],
                    "dia_semana": r["dia_semana"],
                    "duracion_min": r["duracion_min"],
                    "tipo_evento": r["tipo_evento"],
                    "materia_codigo": r["materia_codigo"],
                    "modulo_base": r["modulo_base"],
                    "sesion_num": r["sesion_num"],
                    "modalidades": json.loads(r["modalidades_json"] or "[]"),
                    "categorias": json.loads(r["categorias_json"] or "[]"),
                    "instructor": r["instructor"],
                    "aula": r["aula"],
                    "color_id": r["color_id"],
                    "es_demo": bool(r["es_demo"]),
                }
                for r in rows
            ]
        finally:
            conn.close()


def obtener_estadisticas_historicas() -> Dict[str, Any]:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            total = conn.execute("SELECT COUNT(*) FROM eventos_historicos").fetchone()[0]
            por_tipo = {
                r["tipo_evento"]: r["cnt"]
                for r in conn.execute("SELECT tipo_evento, COUNT(*) as cnt FROM eventos_historicos GROUP BY tipo_evento").fetchall()
            }
            por_modulo = {
                r["modulo_base"]: r["cnt"]
                for r in conn.execute(
                    "SELECT modulo_base, COUNT(*) as cnt FROM eventos_historicos WHERE tipo_evento='CLASE_TEORICA' AND modulo_base != '' GROUP BY modulo_base"
                ).fetchall()
            }
            rango = conn.execute("SELECT MIN(fecha) as fmin, MAX(fecha) as fmax FROM eventos_historicos").fetchone()
            instructores_hist = [
                {"nombre": r["instructor"], "clases": r["cnt"]}
                for r in conn.execute(
                    "SELECT instructor, COUNT(*) as cnt FROM eventos_historicos WHERE instructor != '' GROUP BY instructor ORDER BY cnt DESC LIMIT 15"
                ).fetchall()
            ]
            demo_cnt = conn.execute("SELECT COUNT(*) FROM eventos_historicos WHERE es_demo = 1").fetchone()[0]
            return {
                "total_eventos": total,
                "solo_demo": total > 0 and demo_cnt == total,
                "por_tipo": por_tipo,
                "por_modulo": por_modulo,
                "fecha_min": rango["fmin"] or "",
                "fecha_max": rango["fmax"] or "",
                "instructores_detectados": instructores_hist,
            }
        finally:
            conn.close()


def guardar_borrador(
    nombre: str,
    fecha_inicio: str,
    fecha_fin: str,
    dias_habiles: int,
    calendar_id: str,
    sesiones: List[Dict[str, Any]],
    validacion: Dict[str, Any],
    parametros: Dict[str, Any],
) -> int:
    init_db()
    now_iso = datetime.datetime.now().isoformat(timespec="seconds")
    semaforo = str(validacion.get("semaforo") or "AMARILLO")
    score = float(validacion.get("score_optimizacion") or 0.0)
    with _DB_LOCK:
        conn = _get_conn()
        try:
            cur = conn.execute(
                """
                INSERT INTO borradores_ciclo (
                    nombre, fecha_inicio, fecha_fin, dias_habiles, calendar_id,
                    estado, semaforo, score_optimizacion, validacion_json, parametros_json, created_at
                ) VALUES (?, ?, ?, ?, ?, 'BORRADOR', ?, ?, ?, ?, ?)
                """,
                (
                    nombre,
                    fecha_inicio,
                    fecha_fin,
                    int(dias_habiles),
                    calendar_id,
                    semaforo,
                    score,
                    json.dumps(validacion, ensure_ascii=False),
                    json.dumps(parametros, ensure_ascii=False),
                    now_iso,
                ),
            )
            borrador_id = int(cur.lastrowid)
            for s in sesiones:
                conn.execute(
                    """
                    INSERT INTO borrador_sesiones (
                        borrador_id, fecha, dia_indice, dia_semana, hora_inicio, hora_fin,
                        jornada, tipo_evento, materia_codigo, modulo_base, sesion_num,
                        titulo_evento, modalidades_json, categorias_json,
                        instructor, aula, color_id, gcal_event_id, bloqueada
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        borrador_id,
                        str(s["fecha"]),
                        int(s["dia_indice"]),
                        int(s["dia_semana"]),
                        str(s["hora_inicio"]),
                        str(s["hora_fin"]),
                        str(s.get("jornada", "MAÑANA")),
                        str(s.get("tipo_evento", "CLASE_TEORICA")),
                        str(s.get("materia_codigo", "")),
                        str(s.get("modulo_base", "")),
                        int(s.get("sesion_num") or 0),
                        str(s["titulo_evento"]),
                        json.dumps(s.get("modalidades") or [], ensure_ascii=False),
                        json.dumps(s.get("categorias") or [], ensure_ascii=False),
                        str(s.get("instructor", "")),
                        str(s.get("aula", "Salón Teoría 1")),
                        str(s.get("color_id", "7")),
                        str(s.get("gcal_event_id", "")),
                        1 if s.get("bloqueada") else 0,
                    ),
                )
            conn.commit()
            return borrador_id
        finally:
            conn.close()


def listar_borradores(limit: int = 15) -> List[Dict[str, Any]]:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            rows = conn.execute(
                """
                SELECT b.*, (SELECT COUNT(*) FROM borrador_sesiones s WHERE s.borrador_id = b.id AND s.tipo_evento='CLASE_TEORICA') as total_clases
                FROM borradores_ciclo b
                ORDER BY b.id DESC LIMIT ?
                """,
                (int(limit),),
            ).fetchall()
            return [
                {
                    "id": r["id"],
                    "nombre": r["nombre"],
                    "fecha_inicio": r["fecha_inicio"],
                    "fecha_fin": r["fecha_fin"],
                    "dias_habiles": r["dias_habiles"],
                    "calendar_id": r["calendar_id"],
                    "estado": r["estado"],
                    "semaforo": r["semaforo"],
                    "score_optimizacion": r["score_optimizacion"],
                    "total_clases": r["total_clases"],
                    "created_at": r["created_at"],
                    "published_at": r["published_at"],
                }
                for r in rows
            ]
        finally:
            conn.close()


def obtener_borrador_completo(borrador_id: int) -> Optional[Dict[str, Any]]:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            b = conn.execute("SELECT * FROM borradores_ciclo WHERE id = ?", (int(borrador_id),)).fetchone()
            if not b:
                return None
            ses_rows = conn.execute(
                "SELECT * FROM borrador_sesiones WHERE borrador_id = ? ORDER BY fecha ASC, hora_inicio ASC, aula ASC",
                (int(borrador_id),),
            ).fetchall()
            sesiones = [
                {
                    "id": r["id"],
                    "borrador_id": r["borrador_id"],
                    "fecha": r["fecha"],
                    "dia_indice": r["dia_indice"],
                    "dia_semana": r["dia_semana"],
                    "hora_inicio": r["hora_inicio"],
                    "hora_fin": r["hora_fin"],
                    "jornada": r["jornada"],
                    "tipo_evento": r["tipo_evento"],
                    "materia_codigo": r["materia_codigo"],
                    "modulo_base": r["modulo_base"],
                    "sesion_num": r["sesion_num"],
                    "titulo_evento": r["titulo_evento"],
                    "modalidades": json.loads(r["modalidades_json"] or "[]"),
                    "categorias": json.loads(r["categorias_json"] or "[]"),
                    "instructor": r["instructor"],
                    "aula": r["aula"],
                    "color_id": r["color_id"],
                    "gcal_event_id": r["gcal_event_id"],
                    "bloqueada": bool(r["bloqueada"]),
                }
                for r in ses_rows
            ]
            return {
                "id": b["id"],
                "nombre": b["nombre"],
                "fecha_inicio": b["fecha_inicio"],
                "fecha_fin": b["fecha_fin"],
                "dias_habiles": b["dias_habiles"],
                "calendar_id": b["calendar_id"],
                "estado": b["estado"],
                "semaforo": b["semaforo"],
                "score_optimizacion": b["score_optimizacion"],
                "validacion": json.loads(b["validacion_json"] or "{}"),
                "parametros": json.loads(b["parametros_json"] or "{}"),
                "created_at": b["created_at"],
                "published_at": b["published_at"],
                "sesiones": sesiones,
            }
        finally:
            conn.close()


def actualizar_sesion_borrador(
    sesion_id: int,
    updates: Dict[str, Any],
) -> Optional[int]:
    """Actualiza una sesión individual de un borrador y devuelve su borrador_id."""
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            row = conn.execute("SELECT borrador_id FROM borrador_sesiones WHERE id = ?", (int(sesion_id),)).fetchone()
            if not row:
                return None
            borrador_id = int(row["borrador_id"])
            if updates.get("eliminar"):
                conn.execute("DELETE FROM borrador_sesiones WHERE id = ?", (int(sesion_id),))
            else:
                fields = []
                vals: List[Any] = []
                for col, key in [
                    ("materia_codigo", "materia_codigo"),
                    ("modulo_base", "modulo_base"),
                    ("sesion_num", "sesion_num"),
                    ("titulo_evento", "titulo_evento"),
                    ("instructor", "instructor"),
                    ("aula", "aula"),
                    ("color_id", "color_id"),
                    ("tipo_evento", "tipo_evento"),
                ]:
                    if key in updates and updates[key] is not None:
                        fields.append(f"{col} = ?")
                        vals.append(updates[key])
                if "modalidades" in updates and updates["modalidades"] is not None:
                    fields.append("modalidades_json = ?")
                    vals.append(json.dumps(updates["modalidades"], ensure_ascii=False))
                if "categorias" in updates and updates["categorias"] is not None:
                    fields.append("categorias_json = ?")
                    vals.append(json.dumps(updates["categorias"], ensure_ascii=False))
                if fields:
                    vals.append(int(sesion_id))
                    conn.execute(f"UPDATE borrador_sesiones SET {', '.join(fields)} WHERE id = ?", vals)
            conn.commit()
            return borrador_id
        finally:
            conn.close()


def actualizar_validacion_borrador(borrador_id: int, validacion: Dict[str, Any]) -> None:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            conn.execute(
                """
                UPDATE borradores_ciclo
                SET semaforo = ?, score_optimizacion = ?, validacion_json = ?
                WHERE id = ?
                """,
                (
                    str(validacion.get("semaforo") or "AMARILLO"),
                    float(validacion.get("score_optimizacion") or 0.0),
                    json.dumps(validacion, ensure_ascii=False),
                    int(borrador_id),
                ),
            )
            conn.commit()
        finally:
            conn.close()


def marcar_borrador_publicado(
    borrador_id: int,
    calendar_id: str,
    gcal_ids_por_sesion: Dict[int, str],
) -> None:
    init_db()
    now_iso = datetime.datetime.now().isoformat(timespec="seconds")
    with _DB_LOCK:
        conn = _get_conn()
        try:
            conn.execute(
                """
                UPDATE borradores_ciclo
                SET estado = 'PUBLICADO', calendar_id = ?, published_at = ?
                WHERE id = ?
                """,
                (calendar_id, now_iso, int(borrador_id)),
            )
            for sid, gid in gcal_ids_por_sesion.items():
                if sid and gid:
                    conn.execute(
                        "UPDATE borrador_sesiones SET gcal_event_id = ? WHERE id = ?",
                        (gid, int(sid)),
                    )
            conn.commit()
        finally:
            conn.close()


def eliminar_borrador(borrador_id: int) -> bool:
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            cur = conn.execute("DELETE FROM borradores_ciclo WHERE id = ?", (int(borrador_id),))
            conn.commit()
            return cur.rowcount > 0
        finally:
            conn.close()


def actualizar_frecuencias_catalogo_desde_historial() -> None:
    """Actualiza la frecuencia histórica e instructor habitual de cada materia desde eventos_historicos."""
    init_db()
    with _DB_LOCK:
        conn = _get_conn()
        try:
            rows = conn.execute(
                """
                SELECT materia_codigo, COUNT(*) as freq,
                       (SELECT e2.instructor FROM eventos_historicos e2
                        WHERE e2.materia_codigo = e1.materia_codigo AND e2.instructor != ''
                        GROUP BY e2.instructor ORDER BY COUNT(*) DESC LIMIT 1) as top_inst
                FROM eventos_historicos e1
                WHERE tipo_evento = 'CLASE_TEORICA' AND materia_codigo != ''
                GROUP BY materia_codigo
                """
            ).fetchall()
            for r in rows:
                conn.execute(
                    """
                    UPDATE materias_catalogo
                    SET frecuencia_historica = ?,
                        instructor_default = CASE WHEN ? != '' THEN ? ELSE instructor_default END
                    WHERE codigo = ?
                    """,
                    (
                        int(r["freq"] or 0),
                        str(r["top_inst"] or ""),
                        str(r["top_inst"] or ""),
                        str(r["materia_codigo"]),
                    ),
                )
            conn.commit()
        finally:
            conn.close()


# =============================================================================
# SECCIÓN 3: PARSER HISTÓRICO DE EVENTOS GOOGLE CALENDAR
# =============================================================================

"""
=============================================================================
MOTOR DE ANÁLISIS Y PARSING DE EVENTOS — GOOGLE CALENDAR CEA AUTO ORIENTE
=============================================================================
Procesa los eventos históricos de Google Calendar (`events().list`) y los
normaliza en la base de datos SQLite local (`eventos_historicos` y
`materias_catalogo`).

Reconoce con alta precisión las convenciones reales del centro:
  - `SEÑALIZACION 1---MOTO-PARTICULAR-PUBLICO`
  - `VEHICULO 1---MOTO-PARTICULAR-PUBLICO`
  - `MOVILIDAD 3---MOTO-PARTICULAR-PUBLICO` / `MOVILIDAD 5---MOTO-`
  - `NORMAS 2---MOTO-PARTICULAR-PUBLICO`
  - `SABERES E.O ESP A2 TEORIA-MOTO`
  - `SABERES E.O ESP B1 CARRO PARTICULAR`
  - `SABERES E.O ESP 1-C1---CARRO PUBLICO`
  - `RECESO-12 a 2PM`
  - `AQUI NO` (bloqueos operativos)
  - Eventos paralelos de instructores (`Wendy Señalizacion 1`, `jeyfreer Movi 3`,
    `Wilfer-Wendy Normas 2`, `Miguel Reyes`, etc.), asociando automáticamente
    el instructor a la clase teórica coincidente en horario.
"""

import datetime
import re
import unicodedata
from typing import Any, Dict, List, Optional, Tuple



def _sin_tildes(txt: str) -> str:
    norm = unicodedata.normalize("NFD", txt or "")
    return "".join(ch for ch in norm if unicodedata.category(ch) != "Mn")


def _limpiar_mayus(txt: str) -> str:
    s = _sin_tildes(txt or "").upper()
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _extraer_modalidades_y_categorias(texto_up: str) -> Tuple[List[str], List[str]]:
    """Extrae modalidades (MOTO, PARTICULAR, PUBLICO) y categorías (A1, A2, B1, C1, C2)."""
    modalidades: List[str] = []
    categorias: List[str] = []

    if re.search(r"\bMOTO\b|\bA1\b|\bA2\b", texto_up):
        modalidades.append("MOTO")
    if re.search(r"\bPARTICULAR\b|\bB1\b", texto_up):
        modalidades.append("PARTICULAR")
    if re.search(r"\bPUBLICO\b|\bC1\b|\bC2\b", texto_up):
        modalidades.append("PUBLICO")

    for cat in ("A1", "A2", "B1", "C1", "C2"):
        if re.search(rf"\b{cat}\b", texto_up):
            categorias.append(cat)

    # Inferir categorías desde modalidades si no se nombraron explícitamente
    if not categorias:
        if "MOTO" in modalidades:
            categorias.append("A2")
        if "PARTICULAR" in modalidades:
            categorias.append("B1")
        if "PUBLICO" in modalidades:
            categorias.append("C1")

    # Si es una clase teórica estándar sin modalidad explícita (ej. "NORMAS 1---"), aplica a todas
    if not modalidades:
        modalidades = ["MOTO", "PARTICULAR", "PUBLICO"]
    if not categorias:
        categorias = ["A2", "B1", "C1"]

    return modalidades, categorias


def _parsear_tiempos_gcal(ev: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Extrae fecha, hora_inicio, hora_fin, dia_semana y duración de un evento de GCal."""
    start_obj = ev.get("start") or {}
    end_obj = ev.get("end") or {}
    start_raw = start_obj.get("dateTime") or start_obj.get("date") or ""
    end_raw = end_obj.get("dateTime") or end_obj.get("date") or ""
    if not start_raw:
        return None

    if "T" in start_raw:
        s_clean = start_raw.replace("Z", "+00:00")
        e_clean = (end_raw or start_raw).replace("Z", "+00:00")
        dt_s = datetime.datetime.fromisoformat(s_clean)
        dt_e = datetime.datetime.fromisoformat(e_clean)
        # Convertir a zona horaria de Colombia (GMT-5) si trae tzinfo
        if dt_s.tzinfo is not None:
            dt_s = dt_s.astimezone(calendar_config.LOCAL_TZ)
        if dt_e.tzinfo is not None:
            dt_e = dt_e.astimezone(calendar_config.LOCAL_TZ)
        dur = max(15, int((dt_e - dt_s).total_seconds() // 60))
        return {
            "start_iso": dt_s.isoformat(),
            "end_iso": dt_e.isoformat(),
            "fecha": dt_s.strftime("%Y-%m-%d"),
            "hora_inicio": dt_s.strftime("%H:%M"),
            "hora_fin": dt_e.strftime("%H:%M"),
            "dia_semana": dt_s.weekday(),  # 0=Lun .. 6=Dom
            "duracion_min": dur,
        }

    # Evento de todo el día
    fecha = start_raw[:10]
    dt_d = datetime.datetime.strptime(fecha, "%Y-%m-%d")
    return {
        "start_iso": f"{fecha}T06:00:00-05:00",
        "end_iso": f"{fecha}T18:00:00-05:00",
        "fecha": fecha,
        "hora_inicio": "06:00",
        "hora_fin": "18:00",
        "dia_semana": dt_d.weekday(),
        "duracion_min": 720,
    }


def _extraer_instructor_y_aula_desc(description: str, location: str) -> Tuple[str, str]:
    instructor = ""
    aula = (location or "").strip()
    desc = description or ""
    m_inst = re.search(r"(?:instructor|profesor|docente)\s*[:\-]\s*([^\n|;]+)", desc, flags=re.IGNORECASE)
    if m_inst:
        instructor = m_inst.group(1).strip()
    if not aula:
        m_aula = re.search(r"(?:aula|salon|salón|sala)\s*[:\-]\s*([^\n|;]+)", desc, flags=re.IGNORECASE)
        if m_aula:
            aula = m_aula.group(1).strip()
    return instructor, aula


def parsear_titulo_academico(
    summary: str,
    description: str = "",
    location: str = "",
    color_id: str = "",
    duracion_min: int = 90,
) -> Dict[str, Any]:
    """
    Normaliza el título de un evento del calendario CEA Auto Oriente y clasifica:
      - tipo_evento: CLASE_TEORICA | RECESO | BLOQUEO | INSTRUCTOR_AUX | OTRO
      - materia_codigo, modulo_base, sesion_num
      - modalidades, categorias, instructor, aula, color_id
    """
    raw = (summary or "").strip()
    up = _limpiar_mayus(raw)
    instructor_desc, aula_desc = _extraer_instructor_y_aula_desc(description, location)

    # 1. RECESO
    if re.search(r"\bRECESO\b|\bALMUERZO\b|\bDESCANSO\b", up):
        return {
            "tipo_evento": "RECESO",
            "materia_codigo": "RECESO",
            "modulo_base": "RECESO",
            "sesion_num": 0,
            "modalidades": [],
            "categorias": [],
            "instructor": "",
            "aula": aula_desc,
            "color_id": color_id or "8",
        }

    # 2. BLOQUEOS ("AQUI NO", festivos, no disponible)
    if re.search(r"\bAQUI\s*NO\b|\bNO\s+DISPONIBLE\b|\bBLOQUEO\b|\bFESTIVO\b|\bCERRADO\b", up):
        return {
            "tipo_evento": "BLOQUEO",
            "materia_codigo": "BLOQUEO",
            "modulo_base": "BLOQUEO",
            "sesion_num": 0,
            "modalidades": [],
            "categorias": [],
            "instructor": instructor_desc,
            "aula": aula_desc,
            "color_id": color_id or "11",
        }

    # 3. SABERES ESPECÍFICOS ("SABERES E.O ESP A2 TEORIA-MOTO", "SABERES E.O ESP B1...", "SABERES E.O ESP 1-C1---CARRO PUBLICO")
    if re.search(r"\bSABERES\b", up):
        modalidades, categorias = _extraer_modalidades_y_categorias(up)
        # Detectar número de sesión explícito antes de C1 o al final (ej: "ESP 1-C1", "SABERES 2")
        m_ses = re.search(r"(?:ESP|SABERES)\s*(\d+)(?:\s*[-–]|\b)", up)
        sesion_num = int(m_ses.group(1)) if m_ses else 1

        if "C1" in categorias or "PUBLICO" in modalidades:
            modulo_base = "SABERES_C1"
            codigo = f"SABERES_C1_{sesion_num}"
            col_def = "11"
            categorias = ["C1"]
            modalidades = ["PUBLICO"]
        elif "B1" in categorias or "PARTICULAR" in modalidades:
            modulo_base = "SABERES_B1"
            codigo = f"SABERES_B1_{sesion_num}"
            col_def = "9"
            categorias = ["B1"]
            modalidades = ["PARTICULAR"]
        elif "A2" in categorias or "A1" in categorias or "MOTO" in modalidades:
            modulo_base = "SABERES_A2"
            codigo = f"SABERES_A2_{sesion_num}"
            col_def = "1"
            categorias = ["A2"]
            modalidades = ["MOTO"]
        else:
            modulo_base = "SABERES"
            codigo = f"SABERES_{sesion_num}"
            col_def = "1"

        return {
            "tipo_evento": "CLASE_TEORICA",
            "materia_codigo": codigo,
            "modulo_base": modulo_base,
            "sesion_num": sesion_num,
            "modalidades": modalidades,
            "categorias": categorias,
            "instructor": instructor_desc,
            "aula": aula_desc or "Salón Teoría 1",
            "color_id": color_id or col_def,
        }

    # 4. DETECTAR SI EMPIEZA POR UN NOMBRE DE INSTRUCTOR (Overlay paralelo en calendario)
    # Ej: "Wendy Señalizacion 1", "Wilfer-Wendy Normas 2", "jeyfreer Movi 3", "Wendy Movilidad 4"
    m_inst_prefix = re.match(
        r"^([A-ZÑÁÉÍÓÚa-zñáéíóú]+(?:\s*-\s*[A-ZÑÁÉÍÓÚa-zñáéíóú]+)?)\s+(SENALIZACION|SEÑALIZACION|NORMAS|MOVILIDAD|MOVI|VEHICULO|SABERES)\b(.*)$",
        up,
    )
    if m_inst_prefix:
        inst_raw = raw[: len(m_inst_prefix.group(1))].strip()
        inst_clean = " - ".join(p.strip().title() for p in inst_raw.split("-") if p.strip())
        mod_tok = m_inst_prefix.group(2)
        resto = m_inst_prefix.group(3)
        m_num = re.search(r"(\d+)", resto)
        ses = int(m_num.group(1)) if m_num else 1
        mod_map = {
            "SENALIZACION": "SEÑALIZACION",
            "SEÑALIZACION": "SEÑALIZACION",
            "NORMAS": "NORMAS",
            "MOVILIDAD": "MOVILIDAD",
            "MOVI": "MOVILIDAD",
            "VEHICULO": "VEHICULO",
            "SABERES": "SABERES",
        }
        mod_norm = mod_map.get(mod_tok, mod_tok)
        cod_base = _sin_tildes(mod_norm)
        return {
            "tipo_evento": "INSTRUCTOR_AUX",
            "materia_codigo": f"{cod_base}_{ses}",
            "modulo_base": mod_norm,
            "sesion_num": ses,
            "modalidades": [],
            "categorias": [],
            "instructor": inst_clean,
            "aula": aula_desc,
            "color_id": color_id or "3",
        }

    # 5. CLASES TEÓRICAS ESTÁNDAR (Empiezan por el nombre de la materia base)
    patrones_teoria = [
        (r"^SENALIZACION\s*(\d+)?\b", "SEÑALIZACION", "SENALIZACION", "4"),
        (r"^VEHICULO\s*(\d+)?\b", "VEHICULO", "VEHICULO", "6"),
        (r"^MOVILIDAD\s*(\d+)?\b", "MOVILIDAD", "MOVILIDAD", "2"),
        (r"^NORMAS\s*(\d+)?\b", "NORMAS", "NORMAS", "7"),
        (r"^MECANICA\s*(\d+)?\b", "VEHICULO", "VEHICULO", "6"),
        (r"^PRIMEROS\s+AUXILIOS\s*(\d+)?\b", "PRIMEROS_AUXILIOS", "PRIMEROS_AUXILIOS", "5"),
        (r"^ETICA\s*(\d+)?\b", "ETICA", "ETICA", "5"),
        (r"^ADAPTACION\s*(\d+)?\b", "ADAPTACION", "ADAPTACION", "5"),
    ]
    for pat, mod_norm, cod_prefix, col_def in patrones_teoria:
        m = re.match(pat, up)
        if m:
            sesion_num = int(m.group(1)) if m.group(1) else 1
            modalidades, categorias = _extraer_modalidades_y_categorias(up)
            return {
                "tipo_evento": "CLASE_TEORICA",
                "materia_codigo": f"{cod_prefix}_{sesion_num}",
                "modulo_base": mod_norm,
                "sesion_num": sesion_num,
                "modalidades": modalidades,
                "categorias": categorias,
                "instructor": instructor_desc,
                "aula": aula_desc or "Salón Teoría 1",
                "color_id": color_id or col_def,
            }

    # 6. OVERLAYS DE INSTRUCTOR SIN MATERIA ("jeyfreer", "Miguel Reyes", "Wendy", "ROSADO")
    # Suelen ser eventos cortos (30-60 min) con 1-3 palabras alfabéticas sin "---"
    if "---" not in raw and len(up.split()) <= 3 and re.match(r"^[A-Z\s\-]+$", up) and duracion_min <= 120:
        inst_clean = " ".join(w.capitalize() for w in raw.split())
        return {
            "tipo_evento": "INSTRUCTOR_AUX",
            "materia_codigo": "",
            "modulo_base": "",
            "sesion_num": 0,
            "modalidades": [],
            "categorias": [],
            "instructor": inst_clean,
            "aula": aula_desc,
            "color_id": color_id or "3",
        }

    # 7. OTRO EVENTO
    return {
        "tipo_evento": "OTRO",
        "materia_codigo": "",
        "modulo_base": "",
        "sesion_num": 0,
        "modalidades": [],
        "categorias": [],
        "instructor": instructor_desc,
        "aula": aula_desc,
        "color_id": color_id or "8",
    }


def _intervalos_se_traslapan(ini_a: str, fin_a: str, ini_b: str, fin_b: str) -> bool:
    return ini_a < fin_b and ini_b < fin_a


def procesar_y_guardar_eventos_crudos(
    eventos_gcal: List[Dict[str, Any]],
    calendar_id: str,
    es_demo: bool = False,
    actualizar_catalogo: bool = True,
) -> Dict[str, Any]:
    """
    Parsea una lista de eventos crudos de Google Calendar:
    1. Normaliza títulos, sesiones, categorías y horarios.
    2. Cruza eventos `INSTRUCTOR_AUX` que coinciden en fecha y horario con
       eventos `CLASE_TEORICA` para heredar automáticamente el instructor real.
    3. Guarda todo en SQLite (`eventos_historicos`) y descubre nuevas materias
       para `materias_catalogo`.
    """
    parseados: List[Dict[str, Any]] = []
    for ev in eventos_gcal:
        if ev.get("status") == "cancelled":
            continue
        tiempos = _parsear_tiempos_gcal(ev)
        if not tiempos:
            continue
        summary = str(ev.get("summary") or "").strip()
        if not summary:
            continue
        desc = str(ev.get("description") or "").strip()
        loc = str(ev.get("location") or "").strip()
        color_id = str(ev.get("colorId") or "").strip()

        parsed = parsear_titulo_academico(
            summary=summary,
            description=desc,
            location=loc,
            color_id=color_id,
            duracion_min=tiempos["duracion_min"],
        )
        parseados.append({
            "gcal_event_id": str(ev.get("id") or f"ev-{tiempos['start_iso']}-{len(parseados)}"),
            "calendar_id": calendar_id,
            "summary_raw": summary,
            "description_raw": desc,
            **tiempos,
            **parsed,
            "es_demo": es_demo,
        })

    # Segunda pasada: asociar instructores de eventos INSTRUCTOR_AUX a las CLASE_TEORICA paralelas
    aux_por_fecha: Dict[str, List[Dict[str, Any]]] = {}
    for p in parseados:
        if p["tipo_evento"] == "INSTRUCTOR_AUX" and p["instructor"]:
            aux_por_fecha.setdefault(p["fecha"], []).append(p)

    instructores_encontrados = set()
    for p in parseados:
        if p["instructor"]:
            instructores_encontrados.add(p["instructor"])
        if p["tipo_evento"] == "CLASE_TEORICA" and not p["instructor"]:
            candidatos = aux_por_fecha.get(p["fecha"], [])
            for aux in candidatos:
                if _intervalos_se_traslapan(p["hora_inicio"], p["hora_fin"], aux["hora_inicio"], aux["hora_fin"]):
                    p["instructor"] = aux["instructor"]
                    instructores_encontrados.add(aux["instructor"])
                    break

    guardados = db_models.guardar_eventos_historicos(parseados, reemplazar_demo=not es_demo)

    # Descubrir / actualizar materias en catálogo
    materias_descubiertas = 0
    if actualizar_catalogo:
        existentes = {m["codigo"]: m for m in db_models.listar_materias()}
        for p in parseados:
            if p["tipo_evento"] == "CLASE_TEORICA" and p["materia_codigo"]:
                cod = p["materia_codigo"]
                if cod not in existentes:
                    db_models.upsert_materia({
                        "codigo": cod,
                        "modulo_base": p["modulo_base"],
                        "sesion_num": p["sesion_num"],
                        "titulo_canonico": p["summary_raw"],
                        "modalidades": p["modalidades"],
                        "categorias": p["categorias"],
                        "duracion_min": p["duracion_min"] if 45 <= p["duracion_min"] <= 180 else 90,
                        "color_id": p["color_id"] or calendar_config.MODULO_COLOR_DEFAULT.get(p["modulo_base"], "7"),
                        "obligatoria": True,
                        "orden_sugerido": p["sesion_num"] or 1,
                        "instructor_default": p["instructor"],
                        "aula_default": p["aula"] or "Salón Teoría 1",
                        "origen": "GCAL_SYNC" if not es_demo else "PLANTILLA_CEA",
                    })
                    existentes[cod] = True
                    materias_descubiertas += 1

        db_models.actualizar_frecuencias_catalogo_desde_historial()

    conteo_tipos: Dict[str, int] = {}
    for p in parseados:
        t = p["tipo_evento"]
        conteo_tipos[t] = conteo_tipos.get(t, 0) + 1

    return {
        "ok": True,
        "total_procesados": len(parseados),
        "guardados": guardados,
        "materias_nuevas_descubiertas": materias_descubiertas,
        "conteo_por_tipo": conteo_tipos,
        "instructores_detectados": sorted(instructores_encontrados),
    }


def sincronizar_historico_desde_google(
    calendar_ids: Optional[List[str]] = None,
    dias_atras: int = 90,
    dias_adelante: int = 21,
    auth_mode: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Descarga eventos históricos y en curso desde Google Calendar API (`events().list`),
    los parsea y alimenta la base de datos SQLite local.
    """
    cfg = calendar_config.cargar_config_calendario()
    cids = list(calendar_ids or [])
    if not cids:
        if cfg.get("primary_calendar_id"):
            cids.append(cfg["primary_calendar_id"])
        for s_cid in cfg.get("secondary_calendar_ids") or []:
            if s_cid and s_cid not in cids:
                cids.append(s_cid)

    if not cids:
        # Intentar descubrir automáticamente
        disc = calendar_config.listar_calendarios_disponibles(auth_mode=auth_mode)
        if not disc["ok"]:
            return {
                "ok": False,
                "message": (disc.get("error_info") or {}).get("mensaje", "No se pudo conectar con Google Calendar."),
                "error_info": disc.get("error_info"),
            }
        cids = [c["id"] for c in disc.get("calendars", [])]
        if not cids:
            return {
                "ok": False,
                "message": "No hay calendarios configurados. Ingresa el Calendar ID de tu academia en 'Conexión Google Calendar'.",
            }

    ahora = datetime.datetime.now(calendar_config.LOCAL_TZ)
    time_min = (ahora - datetime.timedelta(days=int(dias_atras))).replace(hour=0, minute=0, second=0).isoformat()
    time_max = (ahora + datetime.timedelta(days=int(dias_adelante))).replace(hour=23, minute=59, second=59).isoformat()

    total_ev = 0
    total_nuevas = 0
    todos_inst = set()
    resumen_cals = []
    errores = []

    for cid in cids:
        try:
            crudos = calendar_config.listar_eventos_gcal(cid, time_min, time_max, auth_mode=auth_mode)
            res = procesar_y_guardar_eventos_crudos(crudos, calendar_id=cid, es_demo=False, actualizar_catalogo=True)
            total_ev += res["total_procesados"]
            total_nuevas += res["materias_nuevas_descubiertas"]
            todos_inst.update(res["instructores_detectados"])
            resumen_cals.append({"calendar_id": cid, "eventos": res["total_procesados"], "tipos": res["conteo_por_tipo"]})
        except Exception as exc:
            err_info = calendar_config._analizar_error_gcal(exc)
            errores.append({"calendar_id": cid, "error": err_info["mensaje"], "error_info": err_info})

    if total_ev == 0 and errores:
        return {
            "ok": False,
            "message": errores[0]["error"],
            "error_info": errores[0].get("error_info"),
            "errores": errores,
        }

    # Incorporar instructores detectados a la configuración si hay nuevos
    if todos_inst:
        actuales = set(cfg.get("instructores") or [])
        for inst in sorted(todos_inst):
            if inst and len(inst) <= 35 and inst.upper() not in ("ROSADO", "AQUI NO"):
                actuales.add(inst)
        calendar_config.guardar_config_calendario({"instructores": sorted(actuales)})

    return {
        "ok": True,
        "total_eventos": total_ev,
        "materias_nuevas_descubiertas": total_nuevas,
        "calendarios_sincronizados": resumen_cals,
        "instructores_detectados": sorted(todos_inst),
        "errores": errores,
        "message": f"Sincronización completada: {total_ev} eventos analizados desde {len(resumen_cals)} calendario(s) ({total_nuevas} materias nuevas).",
    }


def cargar_plantilla_historica_cea() -> Dict[str, Any]:
    """
    Carga en SQLite la semana real de referencia de CEA Auto Oriente (Semana 49:
    30 Nov – 5 Dic 2026) con todos los eventos exactos del calendario de la academia:
    clases teóricas, recesos, overlays de instructores (Wendy, Jeyfreer, Wilfer,
    Miguel Reyes) y bloqueos 'AQUI NO'. Ideal para probar el parser y el motor CSP
    antes de conectar o en modo local.
    """
    semana_real = [
        # --- LUNES 2026-11-30 ---
        ("2026-11-30", "06:00", "07:30", "SEÑALIZACION 1---MOTO-PARTICULAR-PUBLICO", "4"),
        ("2026-11-30", "06:00", "07:00", "Wilfer-Wendy Normas 2", "3"),
        ("2026-11-30", "08:00", "09:30", "NORMAS 3---MOTO-PARTICULAR-PUBLICO", "7"),
        ("2026-11-30", "08:30", "09:30", "jeyfreer", "3"),
        ("2026-11-30", "10:00", "11:00", "Miguel Reyes", "3"),
        ("2026-11-30", "10:00", "11:00", "MOVILIDAD 5---MOTO-", "2"),
        ("2026-11-30", "11:00", "12:00", "VEHICULO 3---PARTICULAR-PUBLICO", "6"),
        ("2026-11-30", "11:00", "11:45", "jeyfreer", "3"),
        ("2026-11-30", "12:00", "13:30", "RECESO-12 a 2PM", "8"),
        ("2026-11-30", "14:00", "15:30", "NORMAS 4---MOTO-PARTICULAR-PUBLICO", "7"),
        ("2026-11-30", "14:00", "15:00", "jeyfreer", "3"),
        ("2026-11-30", "16:00", "17:30", "SEÑALIZACION 3---MOTO-PARTICULAR-PUBLICO", "4"),
        ("2026-11-30", "16:00", "17:00", "jeyfreer", "3"),
        # --- MARTES 2026-12-01 ---
        ("2026-12-01", "06:00", "07:30", "VEHICULO 1---MOTO-PARTICULAR-PUBLICO", "6"),
        ("2026-12-01", "06:00", "07:00", "Wendy Señalizacion 1", "3"),
        ("2026-12-01", "08:00", "09:30", "SEÑALIZACION 2---MOTO-PARTICULAR-PUBLICO", "4"),
        ("2026-12-01", "08:00", "09:00", "jeyfreer Movi 3", "3"),
        ("2026-12-01", "10:00", "11:30", "MOVILIDAD 4---MOTO-PARTICULAR-PUBLICO", "2"),
        ("2026-12-01", "10:00", "11:00", "jeyfreer", "3"),
        ("2026-12-01", "12:00", "13:30", "RECESO-12 a 2PM", "8"),
        ("2026-12-01", "14:00", "15:30", "SABERES E.O ESP A2 TEORIA-MOTO", "1"),
        ("2026-12-01", "14:00", "15:00", "jeyfreer", "3"),
        ("2026-12-01", "16:00", "17:30", "MOVILIDAD 1---MOTO-PARTICULAR-PUBLICO", "2"),
        ("2026-12-01", "16:00", "17:00", "jeyfreer", "3"),
        # --- MIÉRCOLES 2026-12-02 ---
        ("2026-12-02", "06:00", "07:30", "MOVILIDAD 3---MOTO-PARTICULAR-PUBLICO", "2"),
        ("2026-12-02", "06:00", "07:00", "Wendy Movilidad 2", "3"),
        ("2026-12-02", "08:00", "09:30", "NORMAS 1---MOTO-PARTICULAR-PUBLICO", "7"),
        ("2026-12-02", "08:00", "09:00", "jeyfreer", "3"),
        ("2026-12-02", "10:00", "11:30", "SABERES E.O ESP 1-C1---CARRO PUBLICO", "11"),
        ("2026-12-02", "10:00", "11:00", "ROSADO", "3"),
        ("2026-12-02", "12:00", "13:30", "RECESO-12 a 2PM", "8"),
        ("2026-12-02", "14:00", "15:30", "NORMAS 3---MOTO-PARTICULAR-PUBLICO", "7"),
        ("2026-12-02", "14:00", "14:45", "jeyfreer", "3"),
        ("2026-12-02", "16:00", "17:30", "SEÑALIZACION 4---PARTICULAR", "4"),
        ("2026-12-02", "16:00", "16:45", "jeyfreer", "3"),
        # --- JUEVES 2026-12-03 ---
        ("2026-12-03", "06:00", "07:30", "SABERES E.O ESP A2 TEORIA-MOTO", "1"),
        ("2026-12-03", "06:15", "07:15", "AQUI NO", "11"),
        ("2026-12-03", "08:00", "09:30", "SABERES E.O ESP B1 CARRO PARTICULAR", "9"),
        ("2026-12-03", "10:00", "11:30", "NORMAS 4---MOTO-PARTICULAR-PUBLICO", "7"),
        ("2026-12-03", "12:00", "13:30", "RECESO-12 a 2PM", "8"),
        ("2026-12-03", "14:00", "15:30", "SEÑALIZACION 2---MOTO-PARTICULAR-PUBLICO", "4"),
        ("2026-12-03", "16:00", "17:30", "MOVILIDAD 4---MOTO-PARTICULAR-PUBLICO", "2"),
        # --- VIERNES 2026-12-04 ---
        ("2026-12-04", "06:00", "07:30", "MOVILIDAD 1---MOTO-PARTICULAR-PUBLICO", "2"),
        ("2026-12-04", "06:30", "07:30", "AQUI NO", "11"),
        ("2026-12-04", "08:00", "09:30", "SEÑALIZACION 4---PARTICULAR", "4"),
        ("2026-12-04", "10:00", "11:30", "SABERES E.O ESP 1-C1---CARRO PUBLICO", "11"),
        ("2026-12-04", "12:00", "13:30", "RECESO-12 a 2PM", "8"),
        ("2026-12-04", "14:00", "15:30", "VEHICULO 1---MOTO-PARTICULAR-PUBLICO", "6"),
        ("2026-12-04", "16:00", "17:30", "SEÑALIZACION 1---MOTO-PARTICULAR-PUBLICO", "4"),
        # --- SÁBADO 2026-12-05 ---
        ("2026-12-05", "06:00", "07:30", "NORMAS 2---MOTO-PARTICULAR-PUBLICO", "7"),
        ("2026-12-05", "08:00", "09:30", "MOVILIDAD 2---MOTO-PARTICULAR-PUBLICO", "2"),
        ("2026-12-05", "10:00", "11:30", "SEÑALIZACION 3---MOTO-PARTICULAR-PUBLICO", "4"),
        ("2026-12-05", "12:00", "13:00", "RECESO-12 a 2PM", "8"),
        ("2026-12-05", "13:00", "14:30", "MOVILIDAD 3---MOTO-PARTICULAR-PUBLICO", "2"),
        ("2026-12-05", "15:00", "16:30", "SEÑALIZACION 2---MOTO-PARTICULAR-PUBLICO", "4"),
        ("2026-12-05", "16:30", "17:30", "Wendy Movilidad 4", "3"),
    ]

    crudos: List[Dict[str, Any]] = []
    for idx, (fecha, h_ini, h_fin, summary, col) in enumerate(semana_real, start=1):
        crudos.append({
            "id": f"demo-sem49-{idx:03d}",
            "summary": summary,
            "description": "Referencia histórica Semana 49 — CEA Auto Oriente",
            "location": "Salón Teoría 1",
            "colorId": col,
            "start": {"dateTime": f"{fecha}T{h_ini}:00-05:00"},
            "end": {"dateTime": f"{fecha}T{h_fin}:00-05:00"},
        })

    res = procesar_y_guardar_eventos_crudos(crudos, calendar_id="plantilla_cea_sem49", es_demo=True, actualizar_catalogo=True)
    res["message"] = (
        f"Plantilla histórica real CEA Auto Oriente (Semana 49) cargada: "
        f"{res['total_procesados']} eventos normalizados en SQLite."
    )
    return res


# =============================================================================
# SECCIÓN 4: MOTOR CSP 8 DÍAS Y CONSTRAINT VALIDATOR
# =============================================================================

"""
=============================================================================
MOTOR CSP DE OPTIMIZACIÓN DE HORARIOS (CICLO MÁXIMO 8 DÍAS HÁBILES)
Y VALIDADOR DE RESTRICCIONES (CONSTRAINT VALIDATOR / SEMÁFORO)
CEA Auto Oriente
=============================================================================
Algoritmo de Programación con Restricciones (CSP + Búsqueda Local Heurística):

RESTRICCIONES DURAS (0 violaciones permitidas):
  H1. Cobertura total del plan de estudios obligatorio por categoría (A2, B1, C1)
      en un máximo de 8 días hábiles consecutivos.
  H2. Cero materias duplicadas en la misma franja horaria (sin colisiones en paralelo).
  H3. Cero choques de instructor o aula en la misma franja horaria.
  H4. Respeto estricto de bloques RECESO y BLOQUEO ('AQUI NO' / festivos).
  H5. Cero repeticiones de la misma materia exacta dentro de un mismo día calendario.

RESTRICCIONES BLANDAS (Optimización de calidad — Score 0..100):
  S1. Doble cobertura en jornada opuesta (Mañana <-> Tarde): cuando hay franjas
      adicionales dentro de los 8 días, cada materia se ofrece tanto en MAÑANA
      como en TARDE con al menos 3 días de separación, beneficiando a alumnos de
      jornada fija.
  S2. Progresión pedagógica: prioriza sesión 1 antes de 2, 2 antes de 3, etc.
  S3. Diversidad temática diaria: evita programar 2 sesiones del mismo módulo base
      consecutivas el mismo día.
  S4. Continuidad histórica: evita repetir el Día 1 lo dictado el día previo en GCal.
  S5. Balance equitativo de carga y rotación de instructores y aulas.
"""

import datetime
import random
from collections import Counter, defaultdict
from typing import Any, Dict, List, Optional, Set, Tuple


DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
CATEGORIAS_OFICIALES = ["A2", "B1", "C1"]


def calcular_dias_habiles(
    fecha_inicio_str: str,
    dias_habiles: int = 8,
    incluir_sabado: bool = True,
    festivos: Optional[List[str]] = None,
) -> List[Dict[str, Any]]:
    """Genera la secuencia exacta de N días hábiles consecutivos (excluyendo domingos y festivos)."""
    fest_set = {str(f).strip()[:10] for f in (festivos or []) if str(f).strip()}
    dt = datetime.datetime.strptime(fecha_inicio_str[:10], "%Y-%m-%d").date()
    resultado: List[Dict[str, Any]] = []
    guard = 0
    while len(resultado) < int(dias_habiles) and guard < 90:
        guard += 1
        wd = dt.weekday()  # 0=Lun .. 5=Sab, 6=Dom
        f_str = dt.strftime("%Y-%m-%d")
        es_dom = wd == 6
        es_sab_excluido = (wd == 5) and (not incluir_sabado)
        if not es_dom and not es_sab_excluido and f_str not in fest_set:
            resultado.append({
                "fecha": f_str,
                "dia_indice": len(resultado) + 1,
                "dia_semana": wd,
                "dia_nombre": DIAS_ES[wd],
                "tipo_dia": "SABADO" if wd == 5 else "LUN_VIE",
            })
        dt += datetime.timedelta(days=1)
    return resultado


def _cargar_bloqueos_ventana(fecha_ini: str, fecha_fin: str) -> Dict[str, List[Tuple[str, str]]]:
    """Lee eventos tipo BLOQUEO ('AQUI NO') de la base histórica dentro de la ventana objetivo."""
    evs = db_models.listar_eventos_historicos(
        fecha_desde=fecha_ini,
        fecha_hasta=fecha_fin,
        tipo_evento="BLOQUEO",
        limit=200,
    )
    bloqueos: Dict[str, List[Tuple[str, str]]] = defaultdict(list)
    for ev in evs:
        bloqueos[ev["fecha"]].append((ev["hora_inicio"], ev["hora_fin"]))
    return bloqueos


def _cargar_materias_dia_previo(fecha_inicio_str: str) -> Set[str]:
    """Obtiene las materias dictadas en los últimos 2 días previos para evitar repetición inmediata."""
    dt_ini = datetime.datetime.strptime(fecha_inicio_str[:10], "%Y-%m-%d").date()
    f_prev_ini = (dt_ini - datetime.timedelta(days=2)).strftime("%Y-%m-%d")
    f_prev_fin = (dt_ini - datetime.timedelta(days=1)).strftime("%Y-%m-%d")
    evs = db_models.listar_eventos_historicos(
        fecha_desde=f_prev_ini,
        fecha_hasta=f_prev_fin,
        tipo_evento="CLASE_TEORICA",
        limit=50,
    )
    return {e["materia_codigo"] for e in evs if e.get("materia_codigo")}


def _se_traslapa(ini_a: str, fin_a: str, ini_b: str, fin_b: str) -> bool:
    return ini_a < fin_b and ini_b < fin_a


def generar_malla_csp(
    fecha_inicio: str,
    dias_habiles: int = 8,
    incluir_sabado: bool = True,
    incluir_receso: bool = True,
    festivos: Optional[List[str]] = None,
    instructores: Optional[List[str]] = None,
    aulas: Optional[List[str]] = None,
    categorias_objetivo: Optional[List[str]] = None,
    respetar_bloqueos_hist: bool = True,
    llenar_todas_las_franjas: bool = True,
    semilla: Optional[int] = None,
    nombre_borrador: str = "",
    calendar_id: str = "",
    guardar_en_bd: bool = True,
) -> Dict[str, Any]:
    """
    Ejecuta el motor CSP para generar una malla académica optimizada de máximo 8 días hábiles.
    """
    cfg = calendar_config.cargar_config_calendario()
    dias_hab = max(1, min(12, int(dias_habiles or 8)))
    cats_obj = [c.upper() for c in (categorias_objetivo or CATEGORIAS_OFICIALES)]
    inst_list = [i.strip() for i in (instructores if instructores is not None else cfg.get("instructores", [])) if str(i).strip()]
    if not inst_list:
        inst_list = ["Instructor Teoría 1", "Instructor Teoría 2"]
    aulas_list = [a.strip() for a in (aulas if aulas is not None else cfg.get("aulas", ["Salón Teoría 1"])) if str(a).strip()]
    if not aulas_list:
        aulas_list = ["Salón Teoría 1"]
    # Por defecto para teoría grupal usar solo las aulas solicitadas (normalmente 1 aula principal o hasta 2)
    aulas_activas = aulas_list[:3]

    rng = random.Random(semilla if semilla is not None else int(datetime.datetime.now().timestamp() * 1000) % 100000)

    # 1. Días hábiles y franjas operativas
    dias = calcular_dias_habiles(fecha_inicio, dias_habiles=dias_hab, incluir_sabado=incluir_sabado, festivos=festivos)
    if not dias:
        return {"ok": False, "message": "No se pudieron calcular días hábiles para la fecha de inicio indicada."}

    fecha_ini_real = dias[0]["fecha"]
    fecha_fin_real = dias[-1]["fecha"]
    franjas_db = db_models.listar_franjas(solo_activas=True)
    franjas_por_tipo: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for f in franjas_db:
        franjas_por_tipo[f["tipo_dia"]].append(f)

    bloqueos = _cargar_bloqueos_ventana(fecha_ini_real, fecha_fin_real) if respetar_bloqueos_hist else {}
    materias_dia_previo = _cargar_materias_dia_previo(fecha_ini_real)

    # 2. Construir grilla de slots disponibles y bloques de receso
    slots: List[Dict[str, Any]] = []
    recesos_sesiones: List[Dict[str, Any]] = []
    for d in dias:
        fr_dia = franjas_por_tipo.get(d["tipo_dia"]) or franjas_por_tipo.get("LUN_VIE", [])
        bloq_dia = bloqueos.get(d["fecha"], [])
        slot_orden_dia = 0
        for fr in fr_dia:
            if fr["es_receso"]:
                if incluir_receso:
                    recesos_sesiones.append({
                        "fecha": d["fecha"],
                        "dia_indice": d["dia_indice"],
                        "dia_semana": d["dia_semana"],
                        "hora_inicio": fr["hora_inicio"],
                        "hora_fin": fr["hora_fin"],
                        "jornada": "RECESO",
                        "tipo_evento": "RECESO",
                        "materia_codigo": "RECESO",
                        "modulo_base": "RECESO",
                        "sesion_num": 0,
                        "titulo_evento": fr["etiqueta"] or "RECESO-12 a 2PM",
                        "modalidades": [],
                        "categorias": [],
                        "instructor": "",
                        "aula": "",
                        "color_id": "8",
                    })
                continue

            # Verificar si hay bloqueo en esta franja
            esta_bloqueado = any(_se_traslapa(fr["hora_inicio"], fr["hora_fin"], bi, bf) for bi, bf in bloq_dia)
            if esta_bloqueado:
                continue

            slot_orden_dia += 1
            for aula in aulas_activas:
                slots.append({
                    "slot_idx": len(slots),
                    "fecha": d["fecha"],
                    "dia_indice": d["dia_indice"],
                    "dia_semana": d["dia_semana"],
                    "hora_inicio": fr["hora_inicio"],
                    "hora_fin": fr["hora_fin"],
                    "jornada": fr["jornada"],
                    "orden_dia": slot_orden_dia,
                    "aula": aula,
                    "asignacion": None,
                })

    # 3. Obtener catálogo obligatorio filtrado por categorías objetivo
    todas_oblig = db_models.listar_materias(solo_obligatorias=True)
    materias_req = [
        m for m in todas_oblig
        if any(c in (m.get("categorias") or []) for c in cats_obj)
    ]
    if not materias_req:
        return {"ok": False, "message": "No hay materias obligatorias activas en el catálogo para las categorías seleccionadas."}

    # Orden de prioridad para el CSP:
    # Primero materias ordenadas por sesión (1, 2, 3, 4, 5) intercalando módulos para progresión natural
    modulos_orden = ["SEÑALIZACION", "NORMAS", "MOVILIDAD", "VEHICULO", "SABERES_A2", "SABERES_B1", "SABERES_C1"]
    def _sort_key_materia(m: Dict[str, Any]) -> Tuple[int, int, str]:
        mod_idx = modulos_orden.index(m["modulo_base"]) if m["modulo_base"] in modulos_orden else 50
        return (int(m.get("sesion_num") or 1), mod_idx, m["codigo"])

    materias_ordenadas = sorted(materias_req, key=_sort_key_materia)

    # Estructuras de estado rápido para restricciones CSP
    materias_en_fecha: Dict[str, Set[str]] = defaultdict(set)
    materias_en_franja: Dict[Tuple[str, str], Set[str]] = defaultdict(set)
    modulos_en_fecha: Dict[str, List[Tuple[int, str]]] = defaultdict(list)  # (orden_dia, modulo_base)
    primer_dia_materia: Dict[str, int] = {}
    jornadas_por_materia: Dict[str, Set[str]] = defaultdict(set)
    conteo_materia: Counter = Counter()

    def _es_valido_duro(mat: Dict[str, Any], sl: Dict[str, Any], permitir_mismo_dia: bool = False) -> bool:
        cod = mat["codigo"]
        # H2: Cero duplicados en paralelo en la misma (fecha, hora_inicio)
        if cod in materias_en_franja[(sl["fecha"], sl["hora_inicio"])]:
            return False
        # H5: Cero repeticiones exactas en el mismo día calendario
        if not permitir_mismo_dia and cod in materias_en_fecha[sl["fecha"]]:
            return False
        return True

    def _costo_blando(mat: Dict[str, Any], sl: Dict[str, Any], es_segunda_vuelta: bool) -> float:
        score = 0.0
        cod = mat["codigo"]
        mod = mat["modulo_base"]
        ses = int(mat.get("sesion_num") or 1)
        dia_idx = sl["dia_indice"]

        # S2: Progresión pedagógica (sesión k después de sesión k-1 del mismo módulo)
        if ses > 1 and not es_segunda_vuelta:
            cod_prev = f"{cod.rsplit('_', 1)[0]}_{ses - 1}"
            dia_prev = primer_dia_materia.get(cod_prev)
            if dia_prev is not None:
                if dia_idx < dia_prev:
                    score += 35.0
                elif dia_idx == dia_prev:
                    score += 12.0
                else:
                    score -= 4.0  # Bonus por orden correcto en día posterior

        # Distribución equilibrada a lo largo de los primeros días para 1ra vuelta
        if not es_segunda_vuelta:
            # Ideal: distribuir sesiones 1..5 proporcionalmente en días 1..min(6, dias_hab)
            dia_objetivo = min(dias_hab, max(1, round((ses - 1) * (max(1, dias_hab - 2) / 4.0)) + 1))
            score += abs(dia_idx - dia_objetivo) * 3.5

        # S1: En segunda vuelta, premiar fuertemente la jornada OPUESTA (MAÑANA <-> TARDE)
        # y al menos 3 días de separación respecto a la primera ocurrencia
        if es_segunda_vuelta:
            if sl["jornada"] not in jornadas_por_materia[cod]:
                score -= 28.0
            else:
                score += 18.0
            dia_prim = primer_dia_materia.get(cod, 1)
            dist = abs(dia_idx - dia_prim)
            if dist >= 3:
                score -= 10.0
            elif dist == 1:
                score += 22.0
            else:
                score += 6.0

        # S3: Diversidad temática diaria (evitar repetir módulo base el mismo día o consecutivo)
        mods_hoy = modulos_en_fecha[sl["fecha"]]
        for ord_prev, mod_prev in mods_hoy:
            if mod_prev == mod:
                score += 14.0
                if abs(ord_prev - sl["orden_dia"]) <= 1:
                    score += 16.0

        # S4: Continuidad histórica (evitar en Día 1 las materias recién dictadas ayer/antier)
        if dia_idx == 1 and cod in materias_dia_previo:
            score += 15.0

        # Evitar que una materia específica (SABERES_C1 / B1 / A2) monopolice solo una franja horaria
        if mod.startswith("SABERES") and sl["hora_inicio"] == "06:00" and not es_segunda_vuelta:
            score += 3.0

        # Pequeño jitter aleatorio controlado para permitir generar alternativas variadas
        score += rng.uniform(0.0, 1.8)
        return score

    def _asignar(mat: Dict[str, Any], sl: Dict[str, Any]) -> None:
        sl["asignacion"] = mat
        cod = mat["codigo"]
        materias_en_fecha[sl["fecha"]].add(cod)
        materias_en_franja[(sl["fecha"], sl["hora_inicio"])].add(cod)
        modulos_en_fecha[sl["fecha"]].append((sl["orden_dia"], mat["modulo_base"]))
        if cod not in primer_dia_materia:
            primer_dia_materia[cod] = sl["dia_indice"]
        else:
            primer_dia_materia[cod] = min(primer_dia_materia[cod], sl["dia_indice"])
        jornadas_por_materia[cod].add(sl["jornada"])
        conteo_materia[cod] += 1

    # --- FASE 1: COBERTURA OBLIGATORIA 100% EN MÁXIMO 8 DÍAS HÁBILES ---
    # Garantiza que TODAS las materias obligatorias queden asignadas al menos una vez.
    for mat in materias_ordenadas:
        candidatos = [s for s in slots if s["asignacion"] is None and _es_valido_duro(mat, s, permitir_mismo_dia=False)]
        if not candidatos:
            # Fallback ultra-seguro solo si hay menos días que materias
            candidatos = [s for s in slots if s["asignacion"] is None and _es_valido_duro(mat, s, permitir_mismo_dia=True)]
        if not candidatos:
            continue
        mejor_slot = min(candidatos, key=lambda s: _costo_blando(mat, s, es_segunda_vuelta=False))
        _asignar(mat, mejor_slot)

    # --- FASE 2: REFUERZO EN JORNADA OPUESTA PARA OCUPAR FRANJAS DISPONIBLES ---
    # Llena los huecos restantes rotando el catálogo en jornada opuesta (Mañana <-> Tarde)
    # para que alumnos de jornada única también logren máxima cobertura en 8 días.
    if llenar_todas_las_franjas:
        huecos = [s for s in slots if s["asignacion"] is None]
        # Priorizar materias con menor conteo actual y mayor demanda histórica/categorías
        for sl in huecos:
            candidatos_mat = [m for m in materias_ordenadas if _es_valido_duro(m, sl, permitir_mismo_dia=False)]
            if not candidatos_mat:
                continue

            def _score_fill(m: Dict[str, Any]) -> float:
                c = conteo_materia[m["codigo"]]
                # Penalizar fuertemente si ya tiene más ocurrencias que otras materias
                base = c * 40.0
                # Dar ligera prioridad a materias troncales (3 categorías) cuando ya todas tienen >=2
                if c >= 2 and len(m.get("categorias") or []) < 3:
                    base += 10.0
                return base + _costo_blando(m, sl, es_segunda_vuelta=True)

            mejor_mat = min(candidatos_mat, key=_score_fill)
            _asignar(mejor_mat, sl)

    # --- FASE 3: ASIGNACIÓN EQUILIBRADA DE INSTRUCTORES (CERO CHOQUES) ---
    carga_inst: Counter = Counter({i: 0 for i in inst_list})
    inst_ocupado_en: Dict[Tuple[str, str], Set[str]] = defaultdict(set)
    ultimo_inst_dia_orden: Dict[Tuple[str, int], str] = {}

    sesiones_generadas: List[Dict[str, Any]] = []
    for sl in sorted(slots, key=lambda x: (x["fecha"], x["hora_inicio"], x["aula"])):
        mat = sl["asignacion"]
        if not mat:
            continue
        clave_franja = (sl["fecha"], sl["hora_inicio"])
        disponibles = [i for i in inst_list if i not in inst_ocupado_en[clave_franja]]
        if not disponibles:
            disponibles = list(inst_list)

        inst_pref = str(mat.get("instructor_default") or "").strip()

        def _costo_inst(inst: str) -> float:
            cost = carga_inst[inst] * 10.0
            # Pequeño bono si coincide con instructor habitual histórico
            if inst_pref and inst.lower() == inst_pref.lower():
                cost -= 4.5
            # Evitar 3 bloques seguidos si hay otros instructores disponibles
            prev1 = ultimo_inst_dia_orden.get((sl["fecha"], sl["orden_dia"] - 1))
            prev2 = ultimo_inst_dia_orden.get((sl["fecha"], sl["orden_dia"] - 2))
            if prev1 == inst and prev2 == inst and len(disponibles) > 1:
                cost += 18.0
            elif prev1 == inst and len(disponibles) > 1:
                cost += 3.0
            return cost + rng.uniform(0.0, 0.8)

        elegido = min(disponibles, key=_costo_inst)
        carga_inst[elegido] += 1
        inst_ocupado_en[clave_franja].add(elegido)
        ultimo_inst_dia_orden[(sl["fecha"], sl["orden_dia"])] = elegido

        sesiones_generadas.append({
            "fecha": sl["fecha"],
            "dia_indice": sl["dia_indice"],
            "dia_semana": sl["dia_semana"],
            "hora_inicio": sl["hora_inicio"],
            "hora_fin": sl["hora_fin"],
            "jornada": sl["jornada"],
            "tipo_evento": "CLASE_TEORICA",
            "materia_codigo": mat["codigo"],
            "modulo_base": mat["modulo_base"],
            "sesion_num": mat["sesion_num"],
            "titulo_evento": mat["titulo_canonico"],
            "modalidades": mat["modalidades"],
            "categorias": mat["categorias"],
            "instructor": elegido,
            "aula": sl["aula"],
            "color_id": mat["color_id"],
            "gcal_event_id": "",
            "bloqueada": False,
        })

    todas_sesiones = sorted(
        sesiones_generadas + recesos_sesiones,
        key=lambda x: (x["fecha"], x["hora_inicio"], x["tipo_evento"]),
    )

    # --- FASE 4: VALIDACIÓN INDEPENDIENTE (CONSTRAINT VALIDATOR / SEMÁFORO) ---
    validacion = validar_borrador_sesiones(
        sesiones=todas_sesiones,
        dias_habiles_max=min(8, dias_hab),
        categorias_objetivo=cats_obj,
        fecha_inicio=fecha_ini_real,
        fecha_fin=fecha_fin_real,
        respetar_bloqueos_hist=respetar_bloqueos_hist,
    )

    parametros = {
        "fecha_inicio": fecha_ini_real,
        "fecha_fin": fecha_fin_real,
        "dias_habiles": dias_hab,
        "incluir_sabado": incluir_sabado,
        "incluir_receso": incluir_receso,
        "festivos": festivos or [],
        "instructores": inst_list,
        "aulas": aulas_activas,
        "categorias_objetivo": cats_obj,
    }

    nombre_final = (nombre_borrador or "").strip() or f"Ciclo {dias_hab}d ({fecha_ini_real} al {fecha_fin_real})"
    cal_id_final = calendar_id or str(cfg.get("primary_calendar_id") or "")

    borrador_id = None
    if guardar_en_bd:
        borrador_id = db_models.guardar_borrador(
            nombre=nombre_final,
            fecha_inicio=fecha_ini_real,
            fecha_fin=fecha_fin_real,
            dias_habiles=dias_hab,
            calendar_id=cal_id_final,
            sesiones=todas_sesiones,
            validacion=validacion,
            parametros=parametros,
        )
        borrador_full = db_models.obtener_borrador_completo(borrador_id)
    else:
        borrador_full = {
            "id": None,
            "nombre": nombre_final,
            "fecha_inicio": fecha_ini_real,
            "fecha_fin": fecha_fin_real,
            "dias_habiles": dias_hab,
            "calendar_id": cal_id_final,
            "estado": "BORRADOR",
            "semaforo": validacion["semaforo"],
            "score_optimizacion": validacion["score_optimizacion"],
            "validacion": validacion,
            "parametros": parametros,
            "sesiones": todas_sesiones,
        }

    return {
        "ok": True,
        "borrador_id": borrador_id,
        "borrador": borrador_full,
        "validacion": validacion,
        "message": (
            f"Malla generada ({len(sesiones_generadas)} clases teóricas en {dias_hab} días hábiles) — "
            f"Semáforo: {validacion['semaforo']} | Score: {validacion['score_optimizacion']}/100."
        ),
    }


def validar_borrador_sesiones(
    sesiones: List[Dict[str, Any]],
    dias_habiles_max: int = 8,
    categorias_objetivo: Optional[List[str]] = None,
    fecha_inicio: str = "",
    fecha_fin: str = "",
    respetar_bloqueos_hist: bool = True,
) -> Dict[str, Any]:
    """
    Constraint Validator independiente (Semáforo VERDE / AMARILLO / ROJO).
    Evalúa cualquier grilla (generada o editada manualmente) contra todas las reglas
    de negocio del CEA.
    """
    cats_obj = [c.upper() for c in (categorias_objetivo or CATEGORIAS_OFICIALES)]
    clases = [s for s in sesiones if s.get("tipo_evento") == "CLASE_TEORICA" and s.get("materia_codigo")]
    recesos = [s for s in sesiones if s.get("tipo_evento") == "RECESO"]

    alertas_criticas: List[Dict[str, str]] = []
    advertencias: List[Dict[str, str]] = []

    fechas_unicas = sorted({s["fecha"] for s in sesiones if s.get("fecha")})
    fecha_a_dia_idx = {f: idx + 1 for idx, f in enumerate(fechas_unicas)}

    # --- R1 & R2: COBERTURA COMPLETA Y LÍMITE <= 8 DÍAS HÁBILES POR CATEGORÍA ---
    catalogo_oblig = db_models.listar_materias(solo_obligatorias=True)
    apariciones_materia: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for cl in clases:
        apariciones_materia[cl["materia_codigo"]].append(cl)

    cobertura_categorias: Dict[str, Dict[str, Any]] = {}
    for cat in cats_obj:
        req_cat = [m for m in catalogo_oblig if cat in (m.get("categorias") or [])]
        faltantes = []
        primeros_dias = []
        cubiertas_manana = 0
        cubiertas_tarde = 0

        for m in req_cat:
            cod = m["codigo"]
            aps = apariciones_materia.get(cod, [])
            if not aps:
                faltantes.append({"codigo": cod, "titulo": m["titulo_canonico"], "modulo": m["modulo_base"]})
            else:
                dias_ap = [fecha_a_dia_idx.get(a["fecha"], a.get("dia_indice", 99)) for a in aps]
                primeros_dias.append(min(dias_ap))
                jornadas_ap = {a.get("jornada", "") for a in aps}
                if "MAÑANA" in jornadas_ap:
                    cubiertas_manana += 1
                if "TARDE" in jornadas_ap:
                    cubiertas_tarde += 1

        total_req = len(req_cat)
        cubiertas = total_req - len(faltantes)
        pct = round((cubiertas / total_req) * 100.0, 1) if total_req else 100.0
        dias_para_completar = max(primeros_dias) if (primeros_dias and not faltantes) else (len(fechas_unicas) if not faltantes else None)

        cumple_8d = (len(faltantes) == 0) and (dias_para_completar is not None) and (dias_para_completar <= dias_habiles_max)
        cobertura_categorias[cat] = {
            "categoria": cat,
            "total_requeridas": total_req,
            "cubiertas": cubiertas,
            "porcentaje": pct,
            "faltantes": faltantes,
            "dias_para_completar": dias_para_completar,
            "cumple_max_dias": cumple_8d,
            "cobertura_manana": cubiertas_manana,
            "cobertura_tarde": cubiertas_tarde,
        }

        if faltantes:
            nombres_f = ", ".join(x["codigo"] for x in faltantes[:5])
            extra = f" (+{len(faltantes) - 5} más)" if len(faltantes) > 5 else ""
            alertas_criticas.append({
                "regla": "MATERIA_HUERFANA",
                "mensaje": f"Categoría {cat}: faltan {len(faltantes)} materia(s) obligatoria(s) en el ciclo ({nombres_f}{extra}).",
            })
        elif dias_para_completar and dias_para_completar > dias_habiles_max:
            alertas_criticas.append({
                "regla": "CICLO_EXCEDE_8_DIAS",
                "mensaje": f"Categoría {cat} requiere {dias_para_completar} días hábiles para completarse (límite máximo: {dias_habiles_max}).",
            })

    # --- R3 & R4: COLISIONES EN PARALELO (MISMA MATERIA, INSTRUCTOR O AULA) ---
    por_slot: Dict[Tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
    for cl in clases:
        por_slot[(cl["fecha"], cl["hora_inicio"])].append(cl)

    colisiones_paralelo = 0
    colisiones_instructor = 0
    colisiones_aula = 0
    for (fecha, h_ini), lista in por_slot.items():
        if len(lista) > 1:
            mats_s = Counter(x["materia_codigo"] for x in lista)
            for cod, cnt in mats_s.items():
                if cnt > 1:
                    colisiones_paralelo += 1
                    alertas_criticas.append({
                        "regla": "DUPLICADO_PARALELO",
                        "mensaje": f"Colisión en paralelo el {fecha} a las {h_ini}: materia {cod} programada {cnt} veces simultáneamente.",
                    })
            inst_s = Counter(x["instructor"] for x in lista if x.get("instructor"))
            for inst, cnt in inst_s.items():
                if cnt > 1:
                    colisiones_instructor += 1
                    alertas_criticas.append({
                        "regla": "CHOQUE_INSTRUCTOR",
                        "mensaje": f"Choque de instructor el {fecha} a las {h_ini}: {inst} asignado a {cnt} aulas a la vez.",
                    })
            aula_s = Counter(x["aula"] for x in lista if x.get("aula"))
            for aula, cnt in aula_s.items():
                if cnt > 1:
                    colisiones_aula += 1
                    alertas_criticas.append({
                        "regla": "CHOQUE_AULA",
                        "mensaje": f"Choque de aula el {fecha} a las {h_ini}: {aula} tiene {cnt} clases simultáneas.",
                    })

    # --- R5: TRASLAPE CON RECESOS O BLOQUEOS ('AQUI NO') ---
    recesos_por_fecha: Dict[str, List[Tuple[str, str]]] = defaultdict(list)
    for r in recesos:
        recesos_por_fecha[r["fecha"]].append((r["hora_inicio"], r["hora_fin"]))

    f_ini_v = fecha_inicio or (fechas_unicas[0] if fechas_unicas else "")
    f_fin_v = fecha_fin or (fechas_unicas[-1] if fechas_unicas else "")
    bloqueos = _cargar_bloqueos_ventana(f_ini_v, f_fin_v) if (respetar_bloqueos_hist and f_ini_v and f_fin_v) else {}

    for cl in clases:
        for ri, rf in recesos_por_fecha.get(cl["fecha"], []):
            if _se_traslapa(cl["hora_inicio"], cl["hora_fin"], ri, rf):
                alertas_criticas.append({
                    "regla": "TRASLAPE_RECESO",
                    "mensaje": f"La clase {cl['materia_codigo']} del {cl['fecha']} ({cl['hora_inicio']}-{cl['hora_fin']}) se cruza con RECESO ({ri}-{rf}).",
                })
        for bi, bf in bloqueos.get(cl["fecha"], []):
            if _se_traslapa(cl["hora_inicio"], cl["hora_fin"], bi, bf):
                alertas_criticas.append({
                    "regla": "TRASLAPE_BLOQUEO",
                    "mensaje": f"La clase {cl['materia_codigo']} del {cl['fecha']} ({cl['hora_inicio']}-{cl['hora_fin']}) se cruza con bloqueo 'AQUI NO' ({bi}-{bf}).",
                })

    # --- R6: REPETICIÓN DE LA MISMA MATERIA EN EL MISMO DÍA ---
    por_fecha_mat: Dict[Tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
    for cl in clases:
        por_fecha_mat[(cl["fecha"], cl["materia_codigo"])].append(cl)
    repeticiones_mismo_dia = 0
    for (fecha, cod), lista in por_fecha_mat.items():
        if len(lista) > 1:
            repeticiones_mismo_dia += 1
            advertencias.append({
                "regla": "REPETICION_MISMO_DIA",
                "mensaje": f"La materia {cod} se repite {len(lista)} veces el mismo día ({fecha}).",
            })

    # --- R7: BALANCE DE JORNADAS Y CARGA DE INSTRUCTORES ---
    carga_instructores: Counter = Counter()
    for cl in clases:
        carga_instructores[cl.get("instructor") or "Sin asignar"] += 1
    if len(carga_instructores) > 1:
        vals = list(carga_instructores.values())
        if max(vals) - min(vals) > max(4, len(clases) // 4):
            advertencias.append({
                "regla": "DESBALANCE_INSTRUCTORES",
                "mensaje": f"Desbalance de carga docente (máx {max(vals)} vs mín {min(vals)} clases en el ciclo).",
            })

    # Calcular proporción de materias cubiertas en AMBAS jornadas (MAÑANA y TARDE)
    materias_ambas_jornadas = 0
    total_unicas_prog = len(apariciones_materia)
    for cod, aps in apariciones_materia.items():
        js = {a.get("jornada") for a in aps}
        if "MAÑANA" in js and "TARDE" in js:
            materias_ambas_jornadas += 1
    pct_doble_jornada = round((materias_ambas_jornadas / total_unicas_prog) * 100.0, 1) if total_unicas_prog else 0.0

    # --- CÁLCULO DE SCORE (0..100) Y SEMÁFORO ---
    score = 100.0
    score -= len(alertas_criticas) * 25.0
    score -= len(advertencias) * 6.0
    # Pequeño ajuste por cobertura doble jornada
    if pct_doble_jornada < 50.0 and len(clases) >= 30:
        score -= 5.0
    score = round(max(0.0, min(100.0, score)), 1)

    if alertas_criticas:
        semaforo = "ROJO"
    elif advertencias:
        semaforo = "AMARILLO"
    else:
        semaforo = "VERDE"

    return {
        "semaforo": semaforo,
        "listo_para_publicar": semaforo != "ROJO",
        "score_optimizacion": score,
        "dias_en_grilla": len(fechas_unicas),
        "dias_habiles_max": dias_habiles_max,
        "total_clases_programadas": len(clases),
        "total_recesos": len(recesos),
        "materias_unicas_programadas": total_unicas_prog,
        "pct_doble_jornada": pct_doble_jornada,
        "colisiones_paralelo": colisiones_paralelo,
        "colisiones_instructor": colisiones_instructor,
        "colisiones_aula": colisiones_aula,
        "repeticiones_mismo_dia": repeticiones_mismo_dia,
        "cobertura_categorias": cobertura_categorias,
        "carga_instructores": dict(carga_instructores),
        "alertas_criticas": alertas_criticas,
        "advertencias": advertencias,
    }


def revalidar_borrador_en_bd(borrador_id: int) -> Optional[Dict[str, Any]]:
    """Recalcula el Constraint Validator sobre un borrador guardado tras ediciones manuales."""
    borrador = db_models.obtener_borrador_completo(borrador_id)
    if not borrador:
        return None
    params = borrador.get("parametros") or {}
    val = validar_borrador_sesiones(
        sesiones=borrador["sesiones"],
        dias_habiles_max=min(8, int(borrador.get("dias_habiles") or 8)),
        categorias_objetivo=params.get("categorias_objetivo") or CATEGORIAS_OFICIALES,
        fecha_inicio=borrador["fecha_inicio"],
        fecha_fin=borrador["fecha_fin"],
    )
    db_models.actualizar_validacion_borrador(borrador_id, val)
    return db_models.obtener_borrador_completo(borrador_id)


# =============================================================================
# SECCIÓN 5: FACHADA PRINCIPAL PARA EL DASHBOARD WEB
# =============================================================================

"""
Paquete `malla_academica` — Gestión y Generación Inteligente de Mallas Teóricas (8 Días)
Integrado al Dashboard Web CEA Auto Oriente (`app_web_auditor.py`).
"""

import datetime
from typing import Any, Dict, Optional



def obtener_panorama_malla(borrador_id: Optional[int] = None, verificar_gcal: bool = False) -> Dict[str, Any]:
    """Devuelve el estado consolidado para el Módulo 11 del Dashboard Web."""
    db_models.init_db()
    cfg = calendar_config.cargar_config_calendario()
    sa_info = calendar_config.get_service_account_info()
    materias = db_models.listar_materias(solo_obligatorias=False)
    franjas = db_models.listar_franjas(solo_activas=False)
    stats_hist = db_models.obtener_estadisticas_historicas()
    borradores = db_models.listar_borradores(limit=15)

    borrador_activo = None
    if borrador_id:
        borrador_activo = db_models.obtener_borrador_completo(int(borrador_id))
    elif borradores:
        borrador_activo = db_models.obtener_borrador_completo(int(borradores[0]["id"]))

    gcal_status: Dict[str, Any] = {
        "checked": False,
        "connected": False,
        "calendars": [],
        "error_info": None,
    }
    if verificar_gcal:
        diag = calendar_config.listar_calendarios_disponibles()
        gcal_status = {
            "checked": True,
            "connected": bool(diag.get("connected")),
            "calendars": diag.get("calendars", []),
            "error_info": diag.get("error_info"),
        }

    # Calcular próximo lunes por defecto para el selector de fecha
    hoy = datetime.datetime.now(calendar_config.LOCAL_TZ).date()
    dias_hasta_lunes = (7 - hoy.weekday()) % 7
    if dias_hasta_lunes == 0:
        prox_lunes = hoy
    else:
        prox_lunes = hoy + datetime.timedelta(days=dias_hasta_lunes)

    return {
        "ok": True,
        "config": cfg,
        "service_account": sa_info,
        "gcal_status": gcal_status,
        "paleta_colores": calendar_config.GCAL_COLOR_PALETTE,
        "estadisticas_historicas": stats_hist,
        "materias": materias,
        "franjas": franjas,
        "borradores": borradores,
        "borrador_activo": borrador_activo,
        "proximo_lunes": prox_lunes.strftime("%Y-%m-%d"),
    }


def publicar_borrador_en_google(
    borrador_id: int,
    calendar_id: str = "",
    limpiar_previos_malla: bool = True,
    forzar_con_alertas: bool = False,
) -> Dict[str, Any]:
    """Valida el borrador y lo publica en Google Calendar usando la Service Account."""
    borrador = scheduler_engine.revalidar_borrador_en_bd(int(borrador_id))
    if not borrador:
        return {"ok": False, "message": f"No se encontró el borrador #{borrador_id}."}

    val = borrador.get("validacion") or {}
    if val.get("semaforo") == "ROJO" and not forzar_con_alertas:
        return {
            "ok": False,
            "blocked_by_validator": True,
            "message": (
                "Publicación bloqueada por el Constraint Validator (Semáforo ROJO): "
                f"hay {len(val.get('alertas_criticas') or [])} alerta(s) crítica(s). "
                "Corrige los conflictos o activa 'Forzar publicación'."
            ),
            "validacion": val,
        }

    cfg = calendar_config.cargar_config_calendario()
    cid = (calendar_id or borrador.get("calendar_id") or cfg.get("primary_calendar_id") or "").strip()
    if not cid:
        return {
            "ok": False,
            "message": "Configura primero el Calendar ID destino en la pestaña 'Conexión Google Calendar'.",
        }

    time_min = f"{borrador['fecha_inicio']}T00:00:00-05:00"
    time_max = f"{borrador['fecha_fin']}T23:59:59-05:00"

    try:
        res_pub = calendar_config.publicar_eventos_en_gcal(
            calendar_id=cid,
            sesiones=borrador["sesiones"],
            borrador_id=int(borrador_id),
            limpiar_previos_malla=limpiar_previos_malla,
            time_min_iso=time_min,
            time_max_iso=time_max,
        )
    except Exception as exc:
        err_info = calendar_config._analizar_error_gcal(exc)
        return {
            "ok": False,
            "message": err_info["mensaje"],
            "error_info": err_info,
        }

    if res_pub.get("creados_count", 0) > 0:
        gcal_map = {
            int(c["sesion_id"]): c["gcal_event_id"]
            for c in res_pub.get("creados", [])
            if c.get("sesion_id") and c.get("gcal_event_id")
        }
        db_models.marcar_borrador_publicado(int(borrador_id), cid, gcal_map)

    return {
        "ok": res_pub["ok"] or res_pub.get("parcial", False),
        "creados_count": res_pub["creados_count"],
        "eliminados_previos": res_pub["eliminados_previos"],
        "errores": res_pub["errores"],
        "borrador": db_models.obtener_borrador_completo(int(borrador_id)),
        "message": (
            f"¡Publicado en Google Calendar! {res_pub['creados_count']} eventos insertados"
            + (f" ({res_pub['eliminados_previos']} previos reemplazados)" if res_pub["eliminados_previos"] else "")
            + (f" — {len(res_pub['errores'])} error(es)." if res_pub["errores"] else ".")
        ),
    }
