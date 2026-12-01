"""
=============================================================================
SERVIDOR WEB + BOT DE TELEGRAM INTEGRADO - AUDITORÍA CONTABLE CEA AUTO ORIENTE
=============================================================================
Incluye:
- Motor de Consolidación Multi-Curso por Cédula (231 clientes con 2+ cursos simultáneos).
- Separación inteligente entre Riesgo Cero Real ($0 en todos sus cursos) y Combos Multi-Curso
  (2da matrícula en $0 pero con abono en su 1ra matrícula).
- Carga dual: Archivo de Matrículas (`matriculas.xlsx` / `convenios.xlsx`) + Archivo opcional
  de Recibos de Caja (`ingresos.xlsx`) para cazar pagos huérfanos sin matrícula.
- Parametrización en vivo de Tarifas Base por Categoría (A1, A2, B1, C1, C2).
- Fila desplegable (Expander) al hacer clic en cualquier alumno para ver todas sus
  matrículas cruzadas, recibos de caja y saldo global consolidado por Cédula.
"""

import datetime
import hashlib
import hmac
import io
import json
import logging
import os
import re
import secrets
import threading
import time
import urllib.parse
import urllib.request
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

from dotenv import load_dotenv

import auditor_cea
import clases_core
import bot_agenda_cea
import crm_whatsapp_cea
import runt_control_cea
import evaluacion_pedagogica_cea
import observatorio_vial_cea
try:
    import malla_academica_cea as malla_academica
except ImportError:
    import malla_academica


def _parse_multipart_binary(content_type: str, raw_body: bytes) -> Dict[str, Tuple[Optional[str], bytes]]:
    """
    Parser binario exacto para multipart/form-data.
    Garantiza que ningún byte (\r\n) dentro de archivos .xlsx/.zip sea alterado por políticas MIME de texto.
    """
    m = re.search(r'boundary=(?:"([^"]+)"|([^;\s]+))', content_type, flags=re.IGNORECASE)
    if not m:
        return {}
    boundary_str = m.group(1) or m.group(2)
    delim = ("--" + boundary_str).encode("utf-8")

    parts_out: Dict[str, Tuple[Optional[str], bytes]] = {}
    chunks = raw_body.split(delim)
    for chunk in chunks[1:]:
        if chunk.startswith(b"--"):
            break
        if chunk.startswith(b"\r\n"):
            chunk = chunk[2:]
        elif chunk.startswith(b"\n"):
            chunk = chunk[1:]

        if chunk.endswith(b"\r\n"):
            chunk = chunk[:-2]
        elif chunk.endswith(b"\n"):
            chunk = chunk[:-1]

        sep_idx = chunk.find(b"\r\n\r\n")
        sep_len = 4
        if sep_idx == -1:
            sep_idx = chunk.find(b"\n\n")
            sep_len = 2
        if sep_idx == -1:
            continue

        header_text = chunk[:sep_idx].decode("utf-8", errors="ignore")
        payload_bytes = chunk[sep_idx + sep_len :]

        name_m = re.search(r'\bname="([^"]+)"', header_text, flags=re.IGNORECASE)
        if not name_m:
            continue
        field_name = name_m.group(1)
        fn_m = re.search(r'\bfilename="([^"]*)"', header_text, flags=re.IGNORECASE)
        filename = fn_m.group(1).strip() if fn_m and fn_m.group(1).strip() else None
        parts_out[field_name] = (filename, payload_bytes)
    return parts_out

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

PORT = int(os.getenv("PORT", "10000"))
RENDER_EXTERNAL_URL = os.getenv("RENDER_EXTERNAL_URL", "").strip()
DEFAULT_EXCEL_PATH = BASE_DIR / "matriculas11112026.xlsx"

# =============================================================================
# SEGURIDAD Y CONTROL DE ACCESO (LOGIN GERENCIAL)
# =============================================================================
AUDITOR_USER = os.getenv("AUDITOR_USER", "admin").strip()
AUDITOR_PASSWORD = os.getenv("AUDITOR_PASSWORD", "AutoOriente2026*").strip()
SESSION_SECRET = os.getenv("SESSION_SECRET", "cea_autooriente_secret_key_2026_persisted")
COOKIE_NAME = "cea_auditor_session"
EMPLEADOS_FILE = BASE_DIR / "usuarios_empleados_cea.json"
BITACORA_EMPLEADOS_FILE = BASE_DIR / "bitacora_empleados_cea.json"

MODULOS_CATALOGO = [
    {"id": "mod_cartera", "corto": "1. Cartera y Convenios", "icono": "💰"},
    {"id": "mod_clases", "corto": "2. Clases y Alumnos", "icono": "🎓"},
    {"id": "mod_nomina", "corto": "3. Nómina / Profesores", "icono": "👨‍🏫"},
    {"id": "mod_inasistencias", "corto": "4. Inasistencias", "icono": "🚫"},
    {"id": "mod_pesv", "corto": "5. Mantenimientos PESV", "icono": "🔧"},
    {"id": "mod_robot", "corto": "6. Robot Gestor", "icono": "🤖"},
    {"id": "mod_agenda", "corto": "7. Agenda + Baúl", "icono": "📅"},
    {"id": "mod_whatsapp", "corto": "8. WhatsApp IA", "icono": "💬"},
    {"id": "mod_empleados", "corto": "9. Empleados y Permisos", "icono": "👥"},
    {"id": "mod_evaluacion", "corto": "10. Evaluación y Progreso", "icono": "⭐"},
    {"id": "mod_malla_teorica", "corto": "11. Malla Teórica 8 Días", "icono": "🗓️"},
]


def _usuarios_por_defecto() -> Dict[str, Dict[str, Any]]:
    todos_mods = [m["id"] for m in MODULOS_CATALOGO]
    # Por seguridad: Recepcionistas y Empleados NO ven mod_cartera (Finanzas privadas $1.334M) ni mod_robot/mod_agenda/mod_whatsapp
    mods_recepcion = ["mod_clases", "mod_nomina", "mod_inasistencias", "mod_pesv", "mod_evaluacion", "mod_malla_teorica"]
    mods_profesores = ["mod_clases", "mod_nomina", "mod_inasistencias", "mod_evaluacion", "mod_malla_teorica"]
    mods_pesv = ["mod_pesv"]
    return {
        AUDITOR_USER.lower(): {
            "username": AUDITOR_USER,
            "password": AUDITOR_PASSWORD,
            "nombre": "Segundo Murillo (Gerencia General)",
            "rol": "ADMIN_TOTAL",
            "cargo": "Director General / Administrador",
            "modulos": todos_mods,
            "activo": True,
        },
        "recepcion": {
            "username": "recepcion",
            "password": os.getenv("RECEPCION_PASSWORD", "Recepcion2026*").strip(),
            "nombre": "Recepción Principal CEA",
            "rol": "RECEPCIONISTA",
            "cargo": "Recepcionista (Clases, Profesores, Inasistencias y PESV)",
            "modulos": mods_recepcion,
            "activo": True,
        },
        "profesores": {
            "username": "profesores",
            "password": os.getenv("PROFESORES_PASSWORD", "Profesores2026*").strip(),
            "nombre": "Coordinación de Profesores y Clases",
            "rol": "COORDINACION",
            "cargo": "Gestión de Profesores, Clases e Inasistencias",
            "modulos": mods_profesores,
            "activo": True,
        },
        "pesv": {
            "username": "pesv",
            "password": os.getenv("PESV_PASSWORD", "Pesv2026*").strip(),
            "nombre": "Marly Alfonso (Representante PESV)",
            "rol": "PESV",
            "cargo": "Representante PESV (Exclusivo Módulo 5: Mantenimientos y Flota)",
            "modulos": mods_pesv,
            "activo": True,
        },
    }


def _cargar_usuarios_empleados() -> Dict[str, Dict[str, Any]]:
    base = _usuarios_por_defecto()
    if EMPLEADOS_FILE.exists():
        try:
            guardados = json.loads(EMPLEADOS_FILE.read_text(encoding="utf-8"))
            if isinstance(guardados, dict):
                for k, v in guardados.items():
                    if isinstance(v, dict) and v.get("username"):
                        base[k.lower().strip()] = v
        except Exception:
            pass
    # Asegurar siempre que el admin principal tenga todos los módulos y pesv solo mod_pesv por defecto si tenía los 3 anteriores
    adm_key = AUDITOR_USER.lower()
    if adm_key in base:
        base[adm_key]["password"] = base[adm_key].get("password") or AUDITOR_PASSWORD
        base[adm_key]["rol"] = "ADMIN_TOTAL"
        base[adm_key]["modulos"] = [m["id"] for m in MODULOS_CATALOGO]
        base[adm_key]["activo"] = True
    if "pesv" in base and set(base["pesv"].get("modulos") or []) in (
        {"mod_cartera", "mod_clases", "mod_nomina", "mod_inasistencias", "mod_pesv"},
        {"mod_pesv", "mod_inasistencias", "mod_clases"},
    ):
        base["pesv"]["modulos"] = ["mod_pesv"]
    for uk in ("recepcion", "profesores"):
        if uk in base and "mod_clases" in (base[uk].get("modulos") or []) and "mod_evaluacion" not in (base[uk].get("modulos") or []):
            base[uk]["modulos"] = list(base[uk].get("modulos") or []) + ["mod_evaluacion"]
        if uk in base and "mod_clases" in (base[uk].get("modulos") or []) and "mod_malla_teorica" not in (base[uk].get("modulos") or []):
            base[uk]["modulos"] = list(base[uk].get("modulos") or []) + ["mod_malla_teorica"]
    return base


def _guardar_usuarios_empleados(usuarios: Dict[str, Dict[str, Any]]) -> None:
    try:
        EMPLEADOS_FILE.write_text(json.dumps(usuarios, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def _cargar_bitacora_empleados() -> list:
    if BITACORA_EMPLEADOS_FILE.exists():
        try:
            data = json.loads(BITACORA_EMPLEADOS_FILE.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return data
        except Exception:
            pass
    return []


def _registrar_bitacora_empleado(usuario: str, nombre: str, rol: str, accion: str, detalle: str) -> None:
    try:
        ahora_col = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-5))).strftime("%Y-%m-%d %H:%M:%S")
        logs = _cargar_bitacora_empleados()
        logs.insert(
            0,
            {
                "fecha": ahora_col,
                "username": usuario,
                "nombre": nombre,
                "rol": rol,
                "accion": accion,
                "detalle": detalle,
            },
        )
        BITACORA_EMPLEADOS_FILE.write_text(json.dumps(logs[:250], ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def _autenticar_usuario(username: str, password: str) -> Optional[Dict[str, Any]]:
    u_key = (username or "").strip().lower()
    if not u_key or not password:
        return None
    usuarios = _cargar_usuarios_empleados()
    perfil = usuarios.get(u_key)
    if not perfil or not perfil.get("activo", True):
        return None
    if hmac.compare_digest(str(perfil.get("password", "")), str(password)):
        return perfil
    return None


def _generar_token_sesion(usuario: str) -> str:
    exp = int(time.time()) + 86400 * 7  # 7 días de sesión activa
    u_clean = usuario.strip().lower()
    payload = f"{u_clean}:{exp}"
    firma = hmac.new(SESSION_SECRET.encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()
    return f"{payload}:{firma}"


def _obtener_perfil_desde_token(token: str) -> Optional[Dict[str, Any]]:
    if not token or token.count(":") != 2:
        return None
    usuario, exp_str, firma = token.split(":", 2)
    try:
        if int(exp_str) < int(time.time()):
            return None
    except ValueError:
        return None
    payload = f"{usuario}:{exp_str}"
    esperada = hmac.new(SESSION_SECRET.encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(firma, esperada):
        return None
    usuarios = _cargar_usuarios_empleados()
    perfil = usuarios.get(usuario.strip().lower())
    if not perfil or not perfil.get("activo", True):
        return None
    return perfil


def _verificar_token_sesion(token: str) -> bool:
    return _obtener_perfil_desde_token(token) is not None


HTML_LOGIN = r"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Acceso Restringido | Auditoría Contable CEA Auto Oriente</title>
  <style>
    :root {
      --bg: #0e1626;
      --card: #131d31;
      --border: #1e2d4a;
      --primary: #3b82f6;
      --text: #f8fafc;
      --muted: #94a3b8;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
      background: radial-gradient(circle at top, #172a4f 0%, #0e1626 65%);
      color: var(--text);
      min-height: 100vh;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 20px;
    }
    .login-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 16px;
      width: 100%;
      max-width: 420px;
      padding: 34px 30px;
      box-shadow: 0 20px 50px rgba(0,0,0,0.6);
    }
    .logo-row {
      display: flex;
      align-items: center;
      gap: 14px;
      margin-bottom: 22px;
    }
    .badge-cea {
      width: 48px; height: 48px; border-radius: 12px;
      background: linear-gradient(135deg, #3b82f6, #1d4ed8);
      display: flex; align-items: center; justify-content: center;
      font-weight: 800; font-size: 19px;
      box-shadow: 0 4px 14px rgba(59,130,246,0.45);
    }
    h1 { font-size: 18px; font-weight: 700; line-height: 1.3; }
    p.sub { font-size: 12.5px; color: var(--muted); margin-top: 3px; }
    .field { margin-bottom: 16px; }
    label { display: block; font-size: 12px; font-weight: 600; color: #cbd5e1; margin-bottom: 6px; }
    input {
      width: 100%;
      padding: 11px 13px;
      border-radius: 8px;
      border: 1px solid #283a5e;
      background: #09101d;
      color: #fff;
      font-size: 14px;
    }
    input:focus { outline: none; border-color: var(--primary); }
    button {
      width: 100%;
      padding: 12px;
      background: var(--primary);
      color: #fff;
      border: none;
      border-radius: 8px;
      font-size: 14px;
      font-weight: 700;
      cursor: pointer;
      margin-top: 6px;
      transition: background 0.15s;
    }
    button:hover { background: #2563eb; }
    .err-msg {
      background: rgba(239,68,68,0.15);
      border: 1px solid #dc2626;
      color: #fca5a5;
      padding: 10px 12px;
      border-radius: 8px;
      font-size: 12.5px;
      margin-bottom: 16px;
      display: none;
    }
    .footer-note {
      margin-top: 20px;
      text-align: center;
      font-size: 11.5px;
      color: var(--muted);
      border-top: 1px solid var(--border);
      padding-top: 14px;
    }
  </style>
</head>
<body>
  <div class="login-card">
    <div class="logo-row">
      <div class="badge-cea">CEA</div>
      <div>
        <h1>Auditoría Contable y Cartera</h1>
        <p class="sub">CEA Auto Oriente • Acceso Gerencial</p>
      </div>
    </div>
    <div id="errBox" class="err-msg">Usuario o contraseña incorrectos.</div>
    <form id="loginForm">
      <div class="field">
        <label>Usuario Autorizado</label>
        <input type="text" id="userInput" name="username" placeholder="Ej: admin" required autocomplete="username" />
      </div>
      <div class="field">
        <label>Contraseña de Seguridad</label>
        <input type="password" id="passInput" name="password" placeholder="••••••••••••" required autocomplete="current-password" />
      </div>
      <button type="submit">🔒 Ingresar al Sistema</button>
    </form>
    <div style="margin-top:12px;">
      <a href="/observatorio" style="display:block; text-align:center; padding:10px 12px; border-radius:8px; background:rgba(16,185,129,0.14); border:1px solid #059669; color:#6ee7b7; text-decoration:none; font-size:13px; font-weight:700;">🚦 Abrir Observatorio Nacional de Seguridad Vial (2021–2026)</a>
    </div>
    <div class="footer-note">
      🛡️ Información financiera confidencial protegida por sesión cifrada HMAC-SHA256.
    </div>
  </div>
  <script>
    document.getElementById('loginForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const errBox = document.getElementById('errBox');
      errBox.style.display = 'none';
      const username = document.getElementById('userInput').value.trim();
      const password = document.getElementById('passInput').value;
      try {
        const res = await fetch('/api/login', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username, password })
        });
        const data = await res.json();
        if (data.ok) {
          window.location.href = '/';
        } else {
          errBox.textContent = data.error || 'Credenciales inválidas.';
          errBox.style.display = 'block';
        }
      } catch (err) {
        errBox.textContent = 'Error de conexión con el servidor.';
        errBox.style.display = 'block';
      }
    });
  </script>
</body>
</html>
"""

HTML_EVALUACION_PUBLICA = r"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Evaluación de Clase — CEA Auto Oriente</title>
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
      background: linear-gradient(160deg, #0b1324 0%, #101d35 60%, #0d1b2a 100%);
      color: #f1f5f9;
      min-height: 100vh;
      padding: 18px 12px 48px;
    }
    .wrap { max-width: 680px; margin: 0 auto; }
    .hero {
      background: linear-gradient(135deg, #1d4ed8, #0f766e);
      border-radius: 16px;
      padding: 20px 20px 18px;
      margin-bottom: 14px;
      box-shadow: 0 12px 30px rgba(0,0,0,0.35);
      border: 1px solid rgba(255,255,255,0.16);
    }
    .hero h1 { font-size: 20px; font-weight: 800; color: #fff; margin-bottom: 4px; }
    .hero p { font-size: 13px; color: #e2e8f0; line-height: 1.45; }
    .card {
      background: #111c33;
      border: 1px solid #243658;
      border-radius: 14px;
      padding: 16px 18px;
      margin-bottom: 12px;
      box-shadow: 0 6px 20px rgba(0,0,0,0.22);
    }
    .q-title { font-size: 14px; font-weight: 700; color: #f8fafc; margin-bottom: 10px; line-height: 1.4; }
    .req { color: #f87171; }
    input[type="text"], select, textarea {
      width: 100%;
      padding: 11px 13px;
      border-radius: 10px;
      border: 1px solid #334a73;
      background: #0b1324;
      color: #f8fafc;
      font-size: 14px;
      font-family: inherit;
      outline: none;
    }
    input[type="text"]:focus, select:focus, textarea:focus { border-color: #38bdf8; box-shadow: 0 0 0 2px rgba(56,189,248,0.2); }
    .opt-list { display: flex; flex-direction: column; gap: 8px; }
    .opt-card {
      display: flex;
      align-items: flex-start;
      gap: 10px;
      padding: 11px 13px;
      border-radius: 10px;
      border: 1px solid #273a5e;
      background: #0b1324;
      cursor: pointer;
      transition: all 0.14s ease;
      font-size: 13.5px;
      line-height: 1.4;
      color: #cbd5e1;
      user-select: none;
    }
    .opt-card:hover { border-color: #60a5fa; background: #132240; color: #fff; }
    .opt-card.selected {
      border-color: #10b981;
      background: rgba(16, 185, 129, 0.18);
      color: #fff;
      font-weight: 600;
    }
    .opt-card input[type="radio"] {
      margin-top: 3px;
      width: 17px;
      height: 17px;
      accent-color: #10b981;
      flex-shrink: 0;
      cursor: pointer;
    }
    .prof-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
      gap: 8px;
    }
    .habeas-box {
      font-size: 12px;
      color: #cbd5e1;
      line-height: 1.5;
      background: #09101d;
      border: 1px solid #243658;
      border-radius: 10px;
      padding: 11px 13px;
      margin-bottom: 10px;
    }
    .btn-submit {
      width: 100%;
      padding: 14px 18px;
      border: none;
      border-radius: 12px;
      background: linear-gradient(135deg, #10b981, #059669);
      color: #fff;
      font-size: 16px;
      font-weight: 800;
      cursor: pointer;
      box-shadow: 0 8px 22px rgba(16, 185, 129, 0.35);
      transition: transform 0.1s ease, opacity 0.15s ease;
    }
    .btn-submit:hover { opacity: 0.96; transform: translateY(-1px); }
    .btn-submit:disabled { opacity: 0.55; cursor: not-allowed; transform: none; }
    .msg-err {
      display: none;
      padding: 11px 14px;
      border-radius: 10px;
      background: rgba(239, 68, 68, 0.18);
      border: 1px solid #ef4444;
      color: #fecaca;
      font-size: 13px;
      font-weight: 600;
      margin-bottom: 12px;
    }
    .done-card {
      display: none;
      text-align: center;
      padding: 36px 22px;
    }
    .progress-top {
      position: sticky;
      top: 0;
      z-index: 20;
      background: rgba(11, 19, 36, 0.92);
      backdrop-filter: blur(8px);
      padding: 8px 12px;
      border-radius: 10px;
      margin-bottom: 12px;
      border: 1px solid #1e2d4a;
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      font-size: 12px;
      color: #93c5fd;
    }
    .pbar { flex: 1; height: 7px; background: #1e293b; border-radius: 999px; overflow: hidden; }
    .pbar-fill { height: 100%; width: 0%; background: linear-gradient(90deg, #38bdf8, #10b981); transition: width 0.2s ease; }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hero">
      <h1>⭐ Evaluación de Clase — CEA Auto Oriente</h1>
      <p>Tu opinión es confidencial y nos ayuda a mejorar la calidad de cada clase. Te tomará menos de 30 segundos.</p>
    </div>

    <div id="formContainer">
      <div class="progress-top">
        <span id="progLabel">Progreso: 0 / 10</span>
        <div class="pbar"><div class="pbar-fill" id="progFill"></div></div>
      </div>

      <div id="errBox" class="msg-err"></div>

      <div class="card">
        <div class="q-title">👤 Nombre completo del alumno <span class="req">*</span></div>
        <input type="text" id="ev_alumno" name="alumno_eval_nombre" placeholder="Escribe tu nombre y apellido" autocomplete="off" />
      </div>

      <div class="card">
        <div class="q-title">📚 ¿Qué tipo de clase acabas de recibir? <span class="req">*</span></div>
        <div id="modListWrap" class="prof-grid" style="grid-template-columns:repeat(auto-fit, minmax(185px, 1fr));"></div>
        <div id="modHint" style="font-size:11.5px; color:#93c5fd; margin-top:8px;"></div>
      </div>

      <div class="card">
        <div class="q-title" id="profCardTitle">👨‍🏫 Selecciona al instructor o profesor que dictó tu clase <span class="req">*</span></div>
        <div id="profListWrap" class="prof-grid">
          <div style="color:#94a3b8; font-size:13px;">Cargando instructores activos...</div>
        </div>
      </div>

      <div id="preguntasWrap"></div>

      <div class="card" id="comentarioCard">
        <div class="q-title">💬 Si calificaste algún punto para mejorar (o deseas dejar un comentario), cuéntanos brevemente (opcional):</div>
        <textarea id="ev_comentario" rows="3" placeholder="Ej: Todo excelente / Sugerencia de mejora..."></textarea>
      </div>

      <div class="card">
        <div class="q-title">🔒 Autorización de Tratamiento de Datos (Ley 1581 de 2012) <span class="req">*</span></div>
        <div class="habeas-box" id="habeasText"></div>
        <label class="opt-card" id="habeasLabel">
          <input type="checkbox" id="ev_habeas" style="width:18px; height:18px; accent-color:#10b981; margin-top:2px;" onchange="document.getElementById('habeasLabel').classList.toggle('selected', this.checked)" />
          <span><b>Sí, autorizo</b> a CEA AUTO ORIENTE S.A.S el tratamiento de mis datos personales para fines de seguimiento de calidad docente.</span>
        </label>
      </div>

      <button type="button" class="btn-submit" id="btnEnviarEval" onclick="enviarEvaluacionPublica()">✅ Enviar mi Calificación</button>
    </div>

    <div class="card done-card" id="doneCard">
      <div style="font-size:48px; margin-bottom:10px;">🎉</div>
      <h2 style="font-size:21px; color:#34d399; margin-bottom:8px;">¡Evaluación Registrada con Éxito!</h2>
      <p id="doneMsg" style="font-size:14px; color:#e2e8f0; line-height:1.5; margin-bottom:18px;"></p>
      <button type="button" class="btn-submit" style="max-width:280px; background:#2563eb;" onclick="location.reload()">📝 Calificar otra clase</button>
    </div>
  </div>

  <script>
    let CONFIG_EVAL = null;
    let PROFESOR_SEL = '';
    let MODALIDAD_SEL = '';
    const RESPUESTAS_SEL = {};

    function escH(s) {
      return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
    }

    function obtenerPreguntasModalidadActual() {
      if (!CONFIG_EVAL || !MODALIDAD_SEL) return [];
      const mapa = CONFIG_EVAL.preguntas_por_modalidad || {};
      return mapa[MODALIDAD_SEL] || CONFIG_EVAL.preguntas || [];
    }

    function actualizarProgreso() {
      const pregs = obtenerPreguntasModalidadActual();
      const tot = pregs.length || 10;
      const done = Object.keys(RESPUESTAS_SEL).length;
      const lbl = document.getElementById('progLabel');
      const fill = document.getElementById('progFill');
      if (lbl) lbl.textContent = MODALIDAD_SEL ? `Progreso: ${done} / ${tot} preguntas` : 'Paso 1: Elige el tipo de clase arriba';
      if (fill) fill.style.width = MODALIDAD_SEL ? (Math.round((done / Math.max(1, tot)) * 100) + '%') : '0%';
    }

    function renderizarPreguntasModalidad() {
      const pWrap = document.getElementById('preguntasWrap');
      if (!pWrap || !CONFIG_EVAL) return;
      // Si el usuario cambió de modalidad o aún no eligió, reiniciar respuestas
      Object.keys(RESPUESTAS_SEL).forEach(k => delete RESPUESTAS_SEL[k]);
      if (!MODALIDAD_SEL) {
        pWrap.innerHTML = `<div class="card" style="text-align:center; border-style:dashed; border-color:#38bdf8; background:rgba(56,189,248,0.08); padding:22px 16px;">
          <div style="font-size:28px; margin-bottom:6px;">👆</div>
          <div style="font-size:14.5px; font-weight:700; color:#e0f2fe; margin-bottom:4px;">Primero selecciona arriba qué tipo de clase recibiste hoy</div>
          <div style="font-size:12.5px; color:#94a3b8;">Elige <b>🚗 Clase Práctica</b>, <b>📘 Clase Teórica</b> o <b>🔧 Taller</b> para desplegar las 10 preguntas exactas de tu clase.</div>
        </div>`;
        actualizarProgreso();
        return;
      }
      const pregs = obtenerPreguntasModalidadActual();
      const modBanner = MODALIDAD_SEL === 'PRACTICA'
        ? { ico: '🚗', txt: 'Evaluando: Clase Práctica (Pista / Vía / Vehículo)', col: '#38bdf8', bg: 'rgba(56,189,248,0.12)' }
        : (MODALIDAD_SEL === 'TEORIA'
          ? { ico: '📘', txt: 'Evaluando: Clase Teórica (Salón / Normas)', col: '#a78bfa', bg: 'rgba(167,139,250,0.12)' }
          : { ico: '🔧', txt: 'Evaluando: Taller (Mecánica / Práctico)', col: '#fbbf24', bg: 'rgba(251,191,36,0.12)' });

      const bannerHtml = `<div style="margin-bottom:12px; padding:10px 14px; border-radius:10px; border:1px solid ${modBanner.col}; background:${modBanner.bg}; color:#f8fafc; font-size:13px; font-weight:700; display:flex; align-items:center; gap:8px;">
        <span>${modBanner.ico}</span><span>${modBanner.txt}</span>
      </div>`;

      pWrap.innerHTML = bannerHtml + pregs.map(p => {
        const optsHtml = (p.opciones || []).map(o => {
          const safeVal = escH(o.texto);
          const badge = o.nivel >= 5 ? '🟢' : (o.nivel >= 4 ? '🔵' : (o.nivel >= 3 ? '🟡' : '🔴'));
          return `<label class="opt-card" data-key="${escH(p.key)}" data-val="${safeVal}" onclick="seleccionarOpcionPregunta(this.getAttribute('data-key'), this.getAttribute('data-val'), this)">
            <input type="radio" name="q_${escH(p.key)}" value="${safeVal}" />
            <span>${badge} ${safeVal}</span>
          </label>`;
        }).join('');
        return `<div class="card">
          <div class="q-title">${escH(p.titulo)} <span class="req">*</span></div>
          <div class="opt-list">${optsHtml}</div>
        </div>`;
      }).join('');
      actualizarProgreso();
    }

    function seleccionarModalidad(modId, cardEl) {
      MODALIDAD_SEL = ['PRACTICA', 'TEORIA', 'TALLER'].includes(modId) ? modId : '';
      document.querySelectorAll('#modListWrap .opt-card').forEach(c => {
        const isMe = Boolean(MODALIDAD_SEL) && c.getAttribute('data-mod') === MODALIDAD_SEL;
        c.classList.toggle('selected', isMe);
        const r = c.querySelector('input[type="radio"]');
        if (r) r.checked = isMe;
      });
      const hint = document.getElementById('modHint');
      if (hint) {
        if (MODALIDAD_SEL === 'PRACTICA') {
          hint.style.color = '#93c5fd';
          hint.textContent = '🚗 Preguntas adaptadas para clase práctica en pista/vía y vehículo.';
        } else if (MODALIDAD_SEL === 'TEORIA') {
          hint.style.color = '#ddd6fe';
          hint.textContent = '📘 Preguntas adaptadas para clase teórica en salón y material de apoyo.';
        } else if (MODALIDAD_SEL === 'TALLER') {
          hint.style.color = '#fde68a';
          hint.textContent = '🔧 Preguntas adaptadas para taller práctico, herramientas y equipos.';
        } else {
          hint.style.color = '#fde047';
          hint.textContent = '⚠️ Selecciona una opción arriba para ver las preguntas correspondientes a tu clase.';
        }
      }
      const profTitle = document.getElementById('profCardTitle');
      if (profTitle) {
        if (MODALIDAD_SEL === 'PRACTICA') profTitle.innerHTML = '👨‍🏫 Selecciona al instructor que dictó tu clase práctica <span class="req">*</span>';
        else if (MODALIDAD_SEL === 'TEORIA') profTitle.innerHTML = '👨‍🏫 Selecciona al profesor que dictó tu clase teórica <span class="req">*</span>';
        else if (MODALIDAD_SEL === 'TALLER') profTitle.innerHTML = '👨‍🏫 Selecciona al instructor que dictó tu taller <span class="req">*</span>';
        else profTitle.innerHTML = '👨‍🏫 Selecciona al instructor o profesor que dictó tu clase <span class="req">*</span>';
      }
      renderizarPreguntasModalidad();
    }

    function seleccionarProfesor(nom, cardEl) {
      PROFESOR_SEL = nom;
      document.querySelectorAll('#profListWrap .opt-card').forEach(c => {
        const isMe = c === cardEl;
        c.classList.toggle('selected', isMe);
        const r = c.querySelector('input[type="radio"]');
        if (r) r.checked = isMe;
      });
    }

    function seleccionarOpcionPregunta(key, val, cardEl) {
      RESPUESTAS_SEL[key] = val;
      const group = cardEl.closest('.opt-list');
      if (group) {
        group.querySelectorAll('.opt-card').forEach(c => {
          const isMe = c === cardEl;
          c.classList.toggle('selected', isMe);
          const r = c.querySelector('input[type="radio"]');
          if (r) r.checked = isMe;
        });
      }
      actualizarProgreso();
    }

    async function cargarConfigEvaluacion() {
      const qs = new URLSearchParams(window.location.search);
      const paramAlumno = (qs.get('a') || qs.get('alumno') || '').trim();
      const paramInst = (qs.get('i') || qs.get('instructor') || qs.get('p') || '').trim().toUpperCase();
      const paramMod = (qs.get('m') || qs.get('modalidad') || '').trim().toUpperCase();
      if (paramAlumno) {
        const aEl = document.getElementById('ev_alumno');
        if (aEl) aEl.value = paramAlumno;
      }

      try {
        const res = await fetch('/api/public/evaluacion_config');
        const data = await res.json();
        if (!data || !data.ok) throw new Error('No se pudo cargar la configuración.');
        CONFIG_EVAL = data;

        const habEl = document.getElementById('habeasText');
        if (habEl) habEl.textContent = data.texto_habeas_data || '';

        // Renderizar selector de Modalidad (Práctica / Teoría / Taller)
        const modWrap = document.getElementById('modListWrap');
        const mods = data.modalidades || [
          { id: 'PRACTICA', label: '🚗 Clase Práctica (Pista / Vía)' },
          { id: 'TEORIA', label: '📘 Clase Teórica (Salón)' },
          { id: 'TALLER', label: '🔧 Taller' },
        ];
        MODALIDAD_SEL = ['PRACTICA', 'TEORIA', 'TALLER'].includes(paramMod) ? paramMod : '';
        if (modWrap) {
          modWrap.innerHTML = mods.map(m => {
            const isSel = m.id === MODALIDAD_SEL;
            return `<label class="opt-card ${isSel ? 'selected' : ''}" data-mod="${escH(m.id)}" onclick="seleccionarModalidad('${escH(m.id)}', this)">
              <input type="radio" name="modalidad" value="${escH(m.id)}" ${isSel ? 'checked' : ''} />
              <span><b>${escH(m.label)}</b></span>
            </label>`;
          }).join('');
        }

        const profWrap = document.getElementById('profListWrap');
        const listaInst = data.instructores_activos || [];
        if (profWrap) {
          profWrap.innerHTML = listaInst.map((inst, idx) => {
            const safe = escH(inst);
            const preSel = paramInst && inst.toUpperCase().includes(paramInst);
            if (preSel && !PROFESOR_SEL) PROFESOR_SEL = inst;
            return `<label class="opt-card ${preSel ? 'selected' : ''}" onclick="seleccionarProfesor(this.getAttribute('data-prof'), this)" data-prof="${safe}">
              <input type="radio" name="profesor" value="${safe}" ${preSel ? 'checked' : ''} />
              <span>${safe}</span>
            </label>`;
          }).join('') || '<div style="color:#fca5a5;">No hay instructores activos configurados.</div>';
        }

        seleccionarModalidad(MODALIDAD_SEL);
      } catch (err) {
        const errBox = document.getElementById('errBox');
        if (errBox) { errBox.textContent = '⚠️ Error cargando el formulario: ' + err; errBox.style.display = 'block'; }
      }
    }

    async function enviarEvaluacionPublica() {
      const errBox = document.getElementById('errBox');
      if (errBox) errBox.style.display = 'none';
      const showErr = (msg) => {
        if (errBox) { errBox.textContent = '⚠️ ' + msg; errBox.style.display = 'block'; errBox.scrollIntoView({ behavior: 'smooth', block: 'center' }); }
      };

      const nombre_alumno = ((document.getElementById('ev_alumno') || {}).value || '').trim();
      const comentario = ((document.getElementById('ev_comentario') || {}).value || '').trim();
      const acepta_habeas_data = Boolean((document.getElementById('ev_habeas') || {}).checked);
      const totalPreg = obtenerPreguntasModalidadActual().length || 10;

      if (!nombre_alumno || nombre_alumno.length < 3) return showErr('Por favor escribe tu nombre y apellido.');
      if (!MODALIDAD_SEL) return showErr('Por favor selecciona si tu clase fue Práctica, Teoría o Taller.');
      if (!PROFESOR_SEL) return showErr('Por favor selecciona el instructor que dictó tu clase.');
      if (Object.keys(RESPUESTAS_SEL).length < totalPreg) return showErr(`Por favor responde todas las preguntas (${Object.keys(RESPUESTAS_SEL).length}/${totalPreg} respondidas).`);
      if (!acepta_habeas_data) return showErr('Debes marcar la casilla de autorización de tratamiento de datos (Ley 1581).');

      const btn = document.getElementById('btnEnviarEval');
      if (btn) { btn.disabled = true; btn.textContent = '⏳ Enviando evaluación...'; }

      try {
        const res = await fetch('/api/public/evaluacion_submit', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            nombre_alumno,
            nombre_profesor: PROFESOR_SEL,
            modalidad: MODALIDAD_SEL,
            respuestas: RESPUESTAS_SEL,
            comentario,
            acepta_habeas_data
          })
        });
        const data = await res.json();
        if (!data || !data.ok) {
          showErr((data && data.message) || 'No se pudo guardar la evaluación.');
          if (btn) { btn.disabled = false; btn.textContent = '✅ Enviar mi Calificación'; }
          return;
        }
        document.getElementById('formContainer').style.display = 'none';
        const doneCard = document.getElementById('doneCard');
        const doneMsg = document.getElementById('doneMsg');
        if (doneMsg) doneMsg.textContent = data.message || '¡Gracias por tu calificación!';
        if (doneCard) doneCard.style.display = 'block';
        window.scrollTo({ top: 0, behavior: 'smooth' });
      } catch (err) {
        showErr('Error de conexión al enviar. Intenta nuevamente.');
        if (btn) { btn.disabled = false; btn.textContent = '✅ Enviar mi Calificación'; }
      }
    }

    cargarConfigEvaluacion();
  </script>
</body>
</html>
"""

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger("auditor_web")

STATE: Dict[str, Any] = {
    "filename": "matriculas11112026.xlsx",
    "ingresos_filename": "",
    "periodicidad": "ANUAL",
    "updated_at": "",
    "raw_matriculas_bytes": b"",
    "raw_ingresos_bytes": None,
    "tarifas_base": dict(auditor_cea.TARIFAS_BASE_DEFAULT),
    "hallazgos": None,
    "excel_bytes": b"",
    "pdf_bytes": b"",
}

ROBOT_ARCHIVE_DIR = BASE_DIR / "Archivo_Procesado"
ROBOT_CONFIG_PATH = BASE_DIR / "robot_config.json"
ROBOT_LOG_PATH = BASE_DIR / "robot_bitacora.json"


def _cargar_robot_config() -> Dict[str, str]:
    default_cfg = {
        "tg_token": os.getenv("TELEGRAM_BOT_TOKEN", "").strip(),
        "tg_chat": (os.getenv("TELEGRAM_CHAT_IDS", "") or os.getenv("ADMIN_CHAT_ID", "")).split(",")[0].strip(),
        "wa_url": os.getenv("WHATSAPP_API_URL", "").strip(),
        "wa_token": os.getenv("WHATSAPP_API_TOKEN", "").strip(),
        "wa_phone": os.getenv("WHATSAPP_DEFAULT_PHONE", "573134908073").strip(),
    }
    if ROBOT_CONFIG_PATH.exists():
        try:
            saved = json.loads(ROBOT_CONFIG_PATH.read_text(encoding="utf-8"))
            for k in default_cfg:
                if saved.get(k):
                    default_cfg[k] = str(saved[k]).strip()
        except Exception:
            pass
    return default_cfg


def _guardar_robot_config(nuevos: Dict[str, Any]) -> Dict[str, str]:
    cfg = _cargar_robot_config()
    for k in ("tg_token", "tg_chat", "wa_url", "wa_token", "wa_phone"):
        if k in nuevos and str(nuevos[k]).strip():
            cfg[k] = str(nuevos[k]).strip()
    wa_tk_val = str(cfg.get("wa_token", "")).strip()
    if re.match(r"^\d{8,12}:[A-Za-z0-9_-]{25,}$", wa_tk_val) and not cfg.get("tg_token"):
        cfg["tg_token"] = wa_tk_val
    if cfg.get("tg_token"):
        try:
            bot_agenda_cea._guardar_config_agenda(
                tg_token=cfg["tg_token"],
                chat_id=cfg.get("tg_chat", "") or "1567561963",
            )
            bot_agenda_cea.iniciar_daemon_agenda_telegram()
        except Exception:
            pass
    try:
        ROBOT_CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception as exc:
        logger.warning("No se pudo guardar robot_config.json: %s", exc)
    return cfg


def _cargar_robot_bitacora() -> list:
    if ROBOT_LOG_PATH.exists():
        try:
            data = json.loads(ROBOT_LOG_PATH.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return data[:100]
        except Exception:
            pass
    return []


def _registrar_evento_robot(
    archivo_original: str,
    tipo_clasificado: str,
    ruta_respaldo: str,
    canal: str,
    estado: str,
) -> Dict[str, str]:
    ahora_col = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-5)))
    item = {
        "fecha": ahora_col.strftime("%Y-%m-%d %H:%M:%S"),
        "archivo_original": archivo_original,
        "tipo_clasificado": tipo_clasificado,
        "ruta_respaldo": ruta_respaldo,
        "canal": canal,
        "estado": estado,
    }
    bitacora = _cargar_robot_bitacora()
    bitacora.insert(0, item)
    bitacora = bitacora[:100]
    try:
        ROBOT_LOG_PATH.write_text(json.dumps(bitacora, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass
    return item


def _enviar_documento_telegram_bytes(
    file_bytes: bytes,
    filename: str,
    caption: str,
    chat_id: Optional[str] = None,
    token: Optional[str] = None,
) -> Tuple[bool, str]:
    cfg = _cargar_robot_config()
    wa_tk_candidate = str(cfg.get("wa_token", "")).strip()
    tk_from_wa = wa_tk_candidate if re.match(r"^\d{8,12}:[A-Za-z0-9_-]{25,}$", wa_tk_candidate) else ""
    tk_from_agenda = ""
    try:
        tk_from_agenda = bot_agenda_cea.obtener_token_telegram_agenda()
    except Exception:
        pass
    tk = (
        token
        or cfg.get("tg_token")
        or tk_from_wa
        or tk_from_agenda
        or os.getenv("TELEGRAM_BOT_TOKEN", "")
        or os.getenv("TELEGRAM_AGENDA_TOKEN", "")
    ).strip()
    if tk == "TU_TELEGRAM_BOT_TOKEN":
        tk = ""
    cid = (
        chat_id
        or cfg.get("tg_chat")
        or os.getenv("TELEGRAM_CHAT_IDS", "")
        or os.getenv("ADMIN_CHAT_ID", "")
        or "1567561963"
    ).split(",")[0].strip()
    if not tk or not cid:
        return False, (
            "Falta pegar el Token del Bot de Telegram en '⚙️ Configuración de Telegram y WhatsApp' "
            "aquí abajo (pega tu TELEGRAM_TOKEN y haz clic en Guardar)."
        )

    boundary = "----CEARobotBoundary" + secrets.token_hex(12)
    lines = []
    lines.append(f"--{boundary}\r\n".encode("utf-8"))
    lines.append(f'Content-Disposition: form-data; name="chat_id"\r\n\r\n{cid}\r\n'.encode("utf-8"))
    if caption:
        lines.append(f"--{boundary}\r\n".encode("utf-8"))
        lines.append(f'Content-Disposition: form-data; name="caption"\r\n\r\n{caption[:1000]}\r\n'.encode("utf-8"))
    lines.append(f"--{boundary}\r\n".encode("utf-8"))
    lines.append(
        f'Content-Disposition: form-data; name="document"; filename="{filename}"\r\n'
        f"Content-Type: application/octet-stream\r\n\r\n".encode("utf-8")
    )
    lines.append(file_bytes)
    lines.append(f"\r\n--{boundary}--\r\n".encode("utf-8"))
    body = b"".join(lines)

    url = f"https://api.telegram.org/bot{tk}/sendDocument"
    req = urllib.request.Request(
        url,
        data=body,
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            resp_data = json.loads(resp.read().decode("utf-8", errors="ignore"))
            if resp_data.get("ok"):
                return True, f"Enviado a Telegram (Chat {cid}): {filename}"
            return False, f"Telegram respondió error: {resp_data.get('description', 'Error desconocido')}"
    except Exception as exc:
        return False, f"Error conectando con Telegram API: {exc}"


def _despachar_whatsapp_api_o_link(
    file_bytes: bytes,
    filename: str,
    caption: str,
    phone: Optional[str] = None,
    download_path: str = "",
) -> Tuple[bool, str, str]:
    """
    Si hay un endpoint de WhatsApp Cloud API / Evolution API / WAHA configurado,
    despacha el documento en segundo plano vía HTTP POST.
    Además genera siempre el enlace directo `https://wa.me/...` con el resumen ejecutivo
    y link de descarga para apertura inmediata en WhatsApp Web / Móvil.
    """
    cfg = _cargar_robot_config()
    raw_phone = re.sub(r"\D+", "", str(phone or cfg.get("wa_phone") or "573134908073"))
    if len(raw_phone) == 10 and raw_phone.startswith("3"):
        raw_phone = "57" + raw_phone

    base_url = RENDER_EXTERNAL_URL.rstrip("/") if RENDER_EXTERNAL_URL else f"http://localhost:{PORT}"
    full_link = f"{base_url}{download_path}" if download_path else base_url
    texto_wa = f"{caption}\n\n📄 *Archivo Oficial:* {filename}\n🔗 *Descargar / Ver en línea:* {full_link}"
    wa_me_url = f"https://wa.me/{raw_phone}?text={urllib.parse.quote(texto_wa)}"

    wa_api_url = (cfg.get("wa_url") or "").strip()
    wa_api_token = (cfg.get("wa_token") or "").strip()
    if wa_api_url:
        try:
            import base64 as _b64
            payload_json = json.dumps({
                "number": raw_phone,
                "phone": raw_phone,
                "caption": caption,
                "fileName": filename,
                "mediatype": "document",
                "media": _b64.b64encode(file_bytes).decode("ascii"),
            }).encode("utf-8")
            headers = {"Content-Type": "application/json"}
            if wa_api_token:
                headers["Authorization"] = f"Bearer {wa_api_token}"
                headers["apikey"] = wa_api_token
            req = urllib.request.Request(wa_api_url, data=payload_json, headers=headers, method="POST")
            with urllib.request.urlopen(req, timeout=20) as resp:
                if 200 <= resp.status < 300:
                    return True, f"Enviado automáticamente por WhatsApp API al +{raw_phone}", wa_me_url
        except Exception as exc:
            logger.warning("Fallo envío WhatsApp API (%s), usando enlace directo wa.me", exc)

    return True, f"Listo para enviar a WhatsApp (+{raw_phone}) — Abriendo WhatsApp...", wa_me_url


def _clasificar_y_respaldar_archivo(
    filename: str,
    file_bytes: bytes,
    canal: str = "SOLO_CLASIFICAR",
    chat_id: str = "",
    wa_phone: str = "",
) -> Dict[str, Any]:
    ahora_col = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-5)))
    ext = Path(filename).suffix.lower()
    stem = re.sub(r"[^A-Za-z0-9_-]+", "_", Path(filename).stem).strip("_") or "Documento"

    if ext == ".pdf":
        subcarpeta = "Reportes_PDF_CEA"
    elif ext in (".xlsx", ".xls", ".csv"):
        subcarpeta = "Auditorias_Excel_Cartera"
    elif ext in (".jpg", ".jpeg", ".png", ".webp"):
        subcarpeta = "Evidencias_Clases_y_Recibos"
    else:
        subcarpeta = "Otros_Documentos"

    mes_actual = ahora_col.strftime("%Y-%m")
    fecha_hora = ahora_col.strftime("%Y%m%d_%H%M%S")
    nuevo_nombre = f"{fecha_hora}_{stem}{ext}"

    ruta_final_dir = ROBOT_ARCHIVE_DIR / subcarpeta / mes_actual
    ruta_final_dir.mkdir(parents=True, exist_ok=True)
    ruta_final = ruta_final_dir / nuevo_nombre
    ruta_final.write_bytes(file_bytes)

    rel_path = f"Archivo_Procesado/{subcarpeta}/{mes_actual}/{nuevo_nombre}"
    caption = (
        f"🤖 *Robot Gestor CEA Auto Oriente*\n"
        f"📂 *Clasificación:* {subcarpeta}/{mes_actual}\n"
        f"📄 *Archivo:* {nuevo_nombre}\n"
        f"🕒 *Fecha:* {ahora_col.strftime('%d/%m/%Y %I:%M %p')}"
    )

    mensajes = [f"Clasificado en {rel_path}"]
    wa_url_out = ""
    estado_final = "✅ Clasificado y Archivado"

    if canal in ("TELEGRAM", "AMBOS"):
        ok_tg, msg_tg = _enviar_documento_telegram_bytes(file_bytes, nuevo_nombre, caption, chat_id=chat_id)
        mensajes.append(msg_tg)
        estado_final = "✅ Clasificado + Telegram OK" if ok_tg else "⚠️ Clasificado (Error TG)"

    if canal in ("WHATSAPP", "AMBOS"):
        ok_wa, msg_wa, wa_url_out = _despachar_whatsapp_api_o_link(
            file_bytes, nuevo_nombre, caption, phone=wa_phone
        )
        mensajes.append(msg_wa)
        if "Telegram OK" in estado_final:
            estado_final = "✅ Clasificado + TG + WA"
        else:
            estado_final = "✅ Clasificado + WhatsApp"

    item_log = _registrar_evento_robot(
        archivo_original=filename,
        tipo_clasificado=f"{subcarpeta}/{mes_actual}",
        ruta_respaldo=rel_path,
        canal=canal,
        estado=estado_final,
    )
    return {
        "ok": True,
        "message": " • ".join(mensajes),
        "wa_url": wa_url_out,
        "item": item_log,
    }


def _recalcular_estado_desde_bd_historica(
    registros: list,
    metadata: Dict[str, Any],
    filename: str = "Base_Historica_CEA.xlsx",
    periodicidad: str = "ANUAL",
    ingresos_filename: str = "",
    tarifas_base: Optional[Dict[str, float]] = None,
    config_override: Optional[Dict[str, Any]] = None,
    merge_stats: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    tarifas_usar = tarifas_base or STATE.get("tarifas_base") or dict(auditor_cea.TARIFAS_BASE_DEFAULT)
    corte_dt = auditor_cea._parse_date((metadata or {}).get("fecha_final")) or datetime.datetime.now()
    regs_norm = [auditor_cea.normalizar_registro_bd(r, fecha_corte=corte_dt, tarifas_base=tarifas_usar) for r in registros]
    fechas = [r.get("FECHAINSCRIPCION", "") for r in regs_norm if r.get("FECHAINSCRIPCION")]
    meta_out = dict(metadata or {})
    if fechas:
        meta_out["fecha_inicial"] = min(fechas)
        meta_out["fecha_final"] = max(fechas)
    meta_out["total_procesados"] = len(regs_norm)
    if merge_stats:
        meta_out["merge_stats"] = merge_stats

    auditor_cea.guardar_bd_historica(regs_norm, meta_out)
    hallazgos = auditor_cea.auditar_riesgos(regs_norm, metadata=meta_out, config=config_override)
    excel_bytes = auditor_cea.generar_reporte_excel_bytes(hallazgos, tipo_informe=periodicidad)
    pdf_bytes = auditor_cea.generar_reporte_pdf_bytes(hallazgos, tipo_informe=periodicidad)

    STATE["filename"] = filename
    STATE["ingresos_filename"] = ingresos_filename
    STATE["periodicidad"] = periodicidad
    STATE["updated_at"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    STATE["tarifas_base"] = tarifas_usar
    STATE["registros_historicos"] = regs_norm
    STATE["metadata_historica"] = meta_out
    STATE["hallazgos"] = hallazgos
    STATE["excel_bytes"] = excel_bytes
    STATE["pdf_bytes"] = pdf_bytes
    logger.info(
        "✅ Base Histórica CEA actualizada: '%s' (%d matrículas, %d clientes únicos, %d multi-curso)",
        filename,
        len(regs_norm),
        hallazgos["kpis"]["total_clientes_unicos"],
        hallazgos["kpis"]["clientes_multicurso_count"],
    )
    return hallazgos


def procesar_y_actualizar_estado(
    origen: Any = None,
    filename: str = "matriculas23112026.xlsx",
    periodicidad: str = "ANUAL",
    origen_ingresos: Any = None,
    ingresos_filename: str = "",
    tarifas_base: Optional[Dict[str, float]] = None,
    config_override: Optional[Dict[str, Any]] = None,
    modo_incorporar: bool = True,
) -> Dict[str, Any]:
    mat_bytes = None
    if origen is not None:
        if isinstance(origen, (str, Path)):
            mat_bytes = Path(origen).read_bytes()
        elif isinstance(origen, bytes):
            mat_bytes = origen
        else:
            mat_bytes = origen.read()

    ing_bytes = None
    if origen_ingresos is not None:
        if isinstance(origen_ingresos, (str, Path)):
            ing_bytes = Path(origen_ingresos).read_bytes()
        elif isinstance(origen_ingresos, bytes):
            ing_bytes = origen_ingresos
        else:
            ing_bytes = origen_ingresos.read()

    # Autodetección inteligente: evita errores si el usuario sube Ingresos en el campo 1
    # o invierte los dos archivos de Matrículas e Ingresos.
    if mat_bytes:
        tipo_1 = auditor_cea.detectar_tipo_archivo_financiero(mat_bytes)
        tipo_2 = auditor_cea.detectar_tipo_archivo_financiero(ing_bytes) if ing_bytes else ""
        if tipo_1 == "INGRESOS" and not ing_bytes:
            ing_bytes = mat_bytes
            ingresos_filename = filename or ingresos_filename or "ingresos.xlsx"
            mat_bytes = None
            filename = STATE.get("filename") or "Base_Historica_CEA.json"
        elif tipo_1 == "INGRESOS" and tipo_2 == "MATRICULAS":
            mat_bytes, ing_bytes = ing_bytes, mat_bytes
            filename, ingresos_filename = (ingresos_filename or "matriculas.xlsx"), (filename or "ingresos.xlsx")

    tarifas_usar = tarifas_base or STATE.get("tarifas_base") or dict(auditor_cea.TARIFAS_BASE_DEFAULT)
    existentes = STATE.get("registros_historicos") or []
    meta_prev = dict(STATE.get("metadata_historica") or {})
    if not existentes:
        existentes, meta_bd_prev = auditor_cea.cargar_bd_historica()
        if meta_bd_prev and not meta_prev:
            meta_prev = dict(meta_bd_prev)

    # MODO SOLO INGRESOS: concilia abonos y recibos de caja directamente sobre la Base Histórica actual
    if mat_bytes is None and ing_bytes is not None:
        if not existentes:
            raise ValueError("Primero debe existir una base de Matrículas cargada para conciliar el archivo de Ingresos.")
        STATE["raw_ingresos_bytes"] = ing_bytes
        corte_dt = auditor_cea._parse_date(meta_prev.get("fecha_final")) or datetime.datetime.now()
        registros_finales, stats_ing = auditor_cea.conciliar_ingresos_en_bd(
            registros=existentes,
            origen_ingresos=ing_bytes,
            fecha_corte=corte_dt,
            tarifas_base=tarifas_usar,
        )
        metadata = dict(meta_prev)
        metadata["recibos_externos_cargados"] = stats_ing.get("recibos_leidos", 0)
        metadata["recibos_huerfanos_cruzados"] = stats_ing.get("recibos_huerfanos_cruzados", 0)
        metadata["ingresos_stats"] = stats_ing
        metadata["solo_ingresos"] = True
        merge_stats = {
            "total_antes": len(existentes),
            "nuevos_insertados": 0,
            "existentes_actualizados": stats_ing.get("matriculas_saldo_actualizado", 0),
            "sin_cambios": max(0, len(registros_finales) - stats_ing.get("matriculas_saldo_actualizado", 0)),
            "total_despues": len(registros_finales),
            "solo_ingresos": True,
            "ingresos_stats": stats_ing,
        }
        return _recalcular_estado_desde_bd_historica(
            registros=registros_finales,
            metadata=metadata,
            filename=STATE.get("filename") or filename,
            periodicidad=periodicidad,
            ingresos_filename=ingresos_filename or "ingresos.xlsx",
            tarifas_base=tarifas_usar,
            config_override=config_override,
            merge_stats=merge_stats,
        )

    if mat_bytes is None:
        raise ValueError("No se recibió ningún archivo de Matrículas ni de Ingresos.")

    # Cargar Matrículas (sin cruzar Ingresos aún para poder conciliar Ingresos contra TODA la BD histórica)
    nuevos_registros, metadata = auditor_cea.cargar_y_limpiar_datos(
        mat_bytes,
        origen_ingresos=None,
        tarifas_base=tarifas_usar,
    )
    STATE["raw_matriculas_bytes"] = mat_bytes
    if ing_bytes is not None:
        STATE["raw_ingresos_bytes"] = ing_bytes

    es_contabilidad = bool((metadata or {}).get("contabilidad_resumen", {}) and (metadata or {}).get("contabilidad_resumen", {}).get("es_contabilidad"))

    merge_stats = None
    if modo_incorporar and existentes and not es_contabilidad:
        corte_dt = auditor_cea._parse_date((metadata or {}).get("fecha_final")) or datetime.datetime.now()
        registros_finales, merge_stats = auditor_cea.fusionar_registros_bd_historica(
            existentes=existentes,
            nuevos=nuevos_registros,
            fecha_corte=corte_dt,
            tarifas_base=tarifas_usar,
        )
    else:
        registros_finales = nuevos_registros
        merge_stats = {
            "total_antes": len(existentes),
            "nuevos_insertados": len(nuevos_registros),
            "existentes_actualizados": 0,
            "sin_cambios": 0,
            "total_despues": len(nuevos_registros),
        }

    # Si también se subió Reporte de Ingresos, conciliar recibos reales sobre TODA la BD (2024-2026)
    if ing_bytes is not None and not es_contabilidad:
        corte_dt = auditor_cea._parse_date((metadata or {}).get("fecha_final")) or datetime.datetime.now()
        registros_finales, stats_ing = auditor_cea.conciliar_ingresos_en_bd(
            registros=registros_finales,
            origen_ingresos=ing_bytes,
            fecha_corte=corte_dt,
            tarifas_base=tarifas_usar,
        )
        metadata["recibos_externos_cargados"] = stats_ing.get("recibos_leidos", 0)
        metadata["recibos_huerfanos_cruzados"] = stats_ing.get("recibos_huerfanos_cruzados", 0)
        metadata["ingresos_stats"] = stats_ing
        if isinstance(merge_stats, dict):
            merge_stats["ingresos_stats"] = stats_ing

    return _recalcular_estado_desde_bd_historica(
        registros=registros_finales,
        metadata=metadata,
        filename=filename,
        periodicidad=periodicidad,
        ingresos_filename=ingresos_filename,
        tarifas_base=tarifas_usar,
        config_override=config_override,
        merge_stats=merge_stats,
    )


def _orden_archivo_reciente(p: Path):
    """Prioriza archivos con fecha más reciente en su nombre (DDMMYYYY) o mtime."""
    m = re.search(r"(\d{2})(\d{2})(\d{4})", p.name)
    if m:
        dd, mm, yyyy = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 2020 <= yyyy <= 2035 and 1 <= mm <= 12 and 1 <= dd <= 31:
            return (1, yyyy * 10000 + mm * 100 + dd, p.stat().st_mtime)
    return (0, 0, p.stat().st_mtime)


_CANDIDATOS_MATRICULAS = sorted(
    [p for p in BASE_DIR.glob("matriculas*.xlsx") if p.is_file()],
    key=_orden_archivo_reciente,
    reverse=True,
)
if DEFAULT_EXCEL_PATH.exists() and DEFAULT_EXCEL_PATH not in _CANDIDATOS_MATRICULAS:
    _CANDIDATOS_MATRICULAS.append(DEFAULT_EXCEL_PATH)

_CANDIDATOS_INGRESOS = sorted(
    [p for p in BASE_DIR.glob("ingresos*.xlsx") if p.is_file()],
    key=_orden_archivo_reciente,
    reverse=True,
)
_ing_seed = _CANDIDATOS_INGRESOS[0] if _CANDIDATOS_INGRESOS else None

_regs_bd_init, _meta_bd_init = auditor_cea.cargar_bd_historica()
if _regs_bd_init:
    # Nunca sobreescribir una BD histórica ya actualizada con un Excel semilla más antiguo;
    # solo cargar la BD persistente y, si hay un archivo ingresos*.xlsx en carpeta, conciliarlo sin retroceder abonos.
    STATE["registros_historicos"] = _regs_bd_init
    STATE["metadata_historica"] = _meta_bd_init
    if _ing_seed and _ing_seed.exists():
        try:
            procesar_y_actualizar_estado(
                origen=None,
                origen_ingresos=_ing_seed,
                ingresos_filename=_ing_seed.name,
                periodicidad="ANUAL",
                modo_incorporar=True,
            )
        except Exception as exc:
            logger.warning("No se pudo conciliar ingresos semilla %s: %s", _ing_seed.name, exc)
            _recalcular_estado_desde_bd_historica(_regs_bd_init, _meta_bd_init, filename="Base_Historica_CEA.json")
    else:
        _recalcular_estado_desde_bd_historica(_regs_bd_init, _meta_bd_init, filename="Base_Historica_CEA.json")
else:
    for _cand_excel in _CANDIDATOS_MATRICULAS:
        if _cand_excel.exists():
            try:
                procesar_y_actualizar_estado(
                    _cand_excel,
                    filename=_cand_excel.name,
                    periodicidad="ANUAL",
                    origen_ingresos=_ing_seed if (_ing_seed and _ing_seed.exists()) else None,
                    ingresos_filename=_ing_seed.name if (_ing_seed and _ing_seed.exists()) else "",
                    modo_incorporar=True,
                )
                break
            except Exception as exc:
                logger.warning("No se pudo precargar %s: %s", _cand_excel.name, exc)


HTML_DASHBOARD = r"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Sistema de Auditoría Contable y Control Multi-Curso | CEA Auto Oriente</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
  <style>
    :root {
      --bg: #0e1626;
      --card: #131d31;
      --card-border: #1e2d4a;
      --text: #f8fafc;
      --muted: #94a3b8;
      --primary: #1f77b4;
      --primary-neon: #3b82f6;
      --orange: #ff7f0e;
      --danger: #d62728;
      --success: #10b981;
      --warning: #f59e0b;
      --purple: #8b5cf6;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
      background-color: var(--bg);
      color: var(--text);
      line-height: 1.5;
      padding-bottom: 60px;
    }
    header {
      background: linear-gradient(135deg, #0b1324 0%, #172a4f 100%);
      border-bottom: 1px solid var(--card-border);
      padding: 18px 28px;
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 16px;
      position: sticky;
      top: 0;
      z-index: 50;
      box-shadow: 0 4px 20px rgba(0,0,0,0.45);
    }
    .brand { display: flex; align-items: center; gap: 14px; }
    .brand-badge {
      width: 46px; height: 46px; border-radius: 12px;
      background: linear-gradient(135deg, #3b82f6, #1d4ed8);
      display: flex; align-items: center; justify-content: center;
      font-weight: 800; font-size: 19px;
      box-shadow: 0 4px 12px rgba(59,130,246,0.45);
    }
    .brand h1 { font-size: 19px; font-weight: 700; letter-spacing: -0.02em; }
    .brand p { font-size: 12.5px; color: #cbd5e1; }
    .header-actions { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
    .btn {
      display: inline-flex; align-items: center; gap: 8px;
      padding: 9px 15px; border-radius: 8px;
      font-size: 13px; font-weight: 600; cursor: pointer;
      border: 1px solid transparent; transition: all 0.15s ease;
      text-decoration: none; color: #fff;
    }
    .btn-primary { background: var(--primary-neon); }
    .btn-primary:hover { background: #2563eb; }
    .btn-success { background: #059669; }
    .btn-success:hover { background: #047857; }
    .btn-danger { background: #dc2626; }
    .btn-danger:hover { background: #b91c1c; }
    .btn-outline { background: rgba(255,255,255,0.06); border-color: rgba(255,255,255,0.18); }
    .btn-outline:hover { background: rgba(255,255,255,0.14); }

    /* Menú Desplegable Compacto en el Header */
    .header-menu-wrap { position: relative; display: inline-block; }
    .header-dropdown {
      display: none;
      position: absolute;
      right: 0;
      top: calc(100% + 8px);
      min-width: 280px;
      background: #111a2e;
      border: 1px solid #2b3d63;
      border-radius: 12px;
      padding: 8px;
      box-shadow: 0 16px 40px rgba(0,0,0,0.65);
      z-index: 999;
      flex-direction: column;
      gap: 4px;
    }
    .header-dropdown.open { display: flex; }
    .header-dropdown-section {
      font-size: 10.5px;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      color: var(--muted);
      padding: 6px 10px 2px;
    }
    .header-dropdown-item {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      width: 100%;
      padding: 9px 12px;
      border-radius: 8px;
      font-size: 12.5px;
      font-weight: 600;
      color: #e2e8f0;
      background: transparent;
      border: none;
      text-decoration: none;
      cursor: pointer;
      text-align: left;
      transition: background 0.14s;
    }
    .header-dropdown-item:hover {
      background: rgba(59, 130, 246, 0.16);
      color: #fff;
    }
    .header-dropdown-divider {
      height: 1px;
      background: #1e2d4a;
      margin: 4px 0;
    }

    .container { max-width: 1480px; margin: 22px auto; padding: 0 22px; }

    .control-bar {
      display: grid;
      grid-template-columns: 1.4fr 1fr;
      gap: 16px;
      margin-bottom: 18px;
    }
    @media (max-width: 1024px) { .control-bar { grid-template-columns: 1fr; } }

    .panel {
      background: var(--card);
      border: 1px solid var(--card-border);
      border-radius: 12px;
      padding: 16px 20px;
    }
    .panel-title {
      font-size: 13px; font-weight: 700; text-transform: uppercase;
      letter-spacing: 0.04em; color: var(--muted);
      margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center;
    }
    .upload-grid {
      display: grid;
      grid-template-columns: 1fr 1fr auto;
      gap: 10px;
      align-items: end;
    }
    @media (max-width: 768px) { .upload-grid { grid-template-columns: 1fr; } }
    .field-label { font-size: 11.5px; color: var(--muted); margin-bottom: 4px; display: block; font-weight: 600; }
    .upload-row { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
    input[type="file"], select, input[type="text"], input[type="search"], input[type="email"], input[type="number"] {
      background: #09101d; border: 1px solid #283a5e; color: var(--text);
      padding: 8px 11px; border-radius: 8px; font-size: 12.5px; width: 100%;
    }

    /* Drawer de Tarifas Parametrizables */
    .tarifas-drawer {
      background: #10192b;
      border: 1px solid #263859;
      border-radius: 10px;
      padding: 14px 18px;
      margin-bottom: 18px;
      display: none;
    }
    .tarifas-drawer.open { display: block; }
    .tarifas-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
      gap: 12px;
      margin-top: 10px;
      align-items: end;
    }

    /* Grid de KPIs */
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(205px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }
    .kpi-card {
      background: var(--card);
      border: 1px solid var(--card-border);
      border-radius: 12px;
      padding: 16px 18px;
      position: relative;
      overflow: hidden;
    }
    .kpi-card::before {
      content: ""; position: absolute; top: 0; left: 0; width: 4px; height: 100%;
      background: var(--primary-neon);
    }
    .kpi-card.success::before { background: var(--success); }
    .kpi-card.danger::before { background: var(--danger); }
    .kpi-card.warning::before { background: var(--warning); }
    .kpi-card.purple::before { background: var(--purple); }
    .kpi-card.orange::before { background: var(--orange); }
    .kpi-label { font-size: 11.5px; font-weight: 700; color: var(--muted); text-transform: uppercase; letter-spacing: 0.03em; }
    .kpi-value { font-size: 23px; font-weight: 800; margin: 5px 0 3px; letter-spacing: -0.02em; }
    .kpi-sub { font-size: 12px; color: var(--muted); }

    /* Gráficas */
    .charts-grid {
      display: grid;
      grid-template-columns: 1.55fr 1fr;
      gap: 16px;
      margin-bottom: 20px;
    }
    @media (max-width: 1024px) { .charts-grid { grid-template-columns: 1fr; } }
    .chart-box { height: 300px; position: relative; }

    /* Pills / Pestañas */
    .tabs-header {
      display: flex; flex-wrap: wrap; gap: 8px;
      border-bottom: 1px solid var(--card-border);
      margin-bottom: 14px; padding-bottom: 12px;
    }
    .tab-btn {
      background: #1a263e; color: #cbd5e1;
      border: 1px solid #2b3d63;
      padding: 8px 14px; border-radius: 8px;
      font-size: 12.5px; font-weight: 600; cursor: pointer;
      display: inline-flex; align-items: center; gap: 7px;
      transition: all 0.15s;
    }
    .tab-btn:hover { background: #263859; color: #fff; }
    .tab-btn.active {
      background: var(--primary-neon);
      border-color: var(--primary-neon);
      color: #fff;
      box-shadow: 0 2px 10px rgba(59,130,246,0.35);
    }
    .badge {
      padding: 2px 7px; border-radius: 999px;
      font-size: 11px; font-weight: 700;
      background: rgba(255,255,255,0.16);
    }
    .badge-danger { background: rgba(239,68,68,0.22); color: #fca5a5; border: 1px solid rgba(239,68,68,0.45); }
    .badge-success { background: rgba(16,185,129,0.22); color: #6ee7b7; border: 1px solid rgba(16,185,129,0.45); }
    .badge-warning { background: rgba(245,158,11,0.22); color: #fde68a; border: 1px solid rgba(245,158,11,0.45); }
    .badge-purple { background: rgba(139,92,246,0.22); color: #ddd6fe; border: 1px solid rgba(139,92,246,0.45); }
    .badge-info { background: rgba(59,130,246,0.22); color: #93c5fd; border: 1px solid rgba(59,130,246,0.45); }

    .table-toolbar {
      display: flex; justify-content: space-between; align-items: center;
      margin-bottom: 12px; gap: 12px; flex-wrap: wrap;
    }
    .table-wrap {
      overflow-x: auto; max-height: 580px; overflow-y: auto;
      border: 1px solid var(--card-border); border-radius: 10px;
    }
    table { width: 100%; border-collapse: collapse; font-size: 12.5px; text-align: left; }
    thead th {
      position: sticky; top: 0; background: #18243c; color: #e2e8f0;
      font-weight: 700; padding: 11px 12px; border-bottom: 1px solid #2b3d63;
      white-space: nowrap; z-index: 10;
    }
    tbody td { padding: 10px 12px; border-bottom: 1px solid #1a263e; white-space: nowrap; }
    tbody tr.data-row { cursor: pointer; transition: background 0.12s; }
    tbody tr.data-row:hover { background: rgba(59, 130, 246, 0.11); }
    tbody tr.expander-row { background: #0b1220; display: none; }
    tbody tr.expander-row.open { display: table-row; }
    .expander-box {
      padding: 14px 18px;
      border-left: 3px solid var(--primary-neon);
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 16px;
      white-space: normal;
    }
    @media (max-width: 900px) { .expander-box { grid-template-columns: 1fr; } }
    .mini-table { width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 6px; }
    .mini-table th, .mini-table td { padding: 6px 8px; border: 1px solid #1e2d4a; }
    .mini-table th { background: #131d31; color: #93c5fd; }

    .money-pos { color: #34d399; font-weight: 600; }
    .money-neg { color: #f87171; font-weight: 700; }
    .money-warn { color: #facc15; font-weight: 700; }
    tr.row-has-abono {
      background: rgba(245, 158, 11, 0.12);
      border-left: 3px solid #f59e0b;
    }
    tr.row-has-abono:hover {
      background: rgba(245, 158, 11, 0.22) !important;
    }
    tr.row-zero-global {
      background: rgba(239, 68, 68, 0.06);
      border-left: 3px solid #ef4444;
    }
    tr.row-sem-rojo {
      background: rgba(239, 68, 68, 0.14);
      border-left: 4px solid #ef4444;
    }
    tr.row-sem-rojo:hover {
      background: rgba(239, 68, 68, 0.24) !important;
    }
    tr.row-sem-amarillo {
      background: rgba(245, 158, 11, 0.11);
      border-left: 4px solid #f59e0b;
    }
    tr.row-sem-amarillo:hover {
      background: rgba(245, 158, 11, 0.20) !important;
    }
    tr.row-sem-verde {
      border-left: 4px solid #10b981;
    }
    .semaforo-bar-wrap {
      width: 120px;
      background: #0f172a;
      border: 1px solid #2b3d63;
      border-radius: 999px;
      height: 8px;
      overflow: hidden;
      margin-top: 4px;
    }
    .semaforo-bar-fill {
      height: 100%;
      transition: width 0.2s;
    }
    .status-toast { margin-top: 10px; padding: 9px 13px; border-radius: 8px; font-size: 12.5px; display: none; }
    .status-toast.ok { display: block; background: rgba(16,185,129,0.15); border: 1px solid #059669; color: #6ee7b7; }
    .status-toast.err { display: block; background: rgba(239,68,68,0.15); border: 1px solid #dc2626; color: #fca5a5; }

    /* Barra de Navegación Maestra de Módulos */
    .mod-nav {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 18px;
      background: #0f172a;
      border: 1px solid #2b3d63;
      padding: 8px;
      border-radius: 14px;
    }
    .mod-btn {
      flex: 1 1 175px;
      background: #162238;
      color: #cbd5e1;
      border: 1px solid #2b3d63;
      padding: 10px 14px;
      border-radius: 10px;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      text-align: center;
      gap: 6px;
      line-height: 1.3;
      transition: all 0.15s;
    }
    .mod-btn .badge {
      display: none !important;
    }
    .mod-btn:hover { background: #223556; color: #fff; }
    .mod-btn.active {
      background: linear-gradient(135deg, #2563eb 0%, #7c3aed 100%);
      border-color: #60a5fa;
      color: #fff;
      box-shadow: 0 4px 16px rgba(37, 99, 235, 0.38);
    }
    .mod-section { display: none; }
    .mod-section.active { display: block; }
    .form-grid-4 {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
      gap: 10px;
      align-items: end;
    }
    .th-filter-btn {
      background: transparent;
      border: 1px solid rgba(148, 163, 184, 0.28);
      color: #94a3b8;
      border-radius: 5px;
      padding: 1px 5px;
      font-size: 10px;
      cursor: pointer;
      margin-left: 4px;
      line-height: 1.2;
      vertical-align: middle;
      transition: all 0.14s;
    }
    .th-filter-btn:hover {
      background: rgba(59, 130, 246, 0.22);
      color: #fff;
      border-color: #60a5fa;
    }
    .th-filter-btn.active {
      background: #059669;
      color: #fff;
      border-color: #34d399;
      box-shadow: 0 0 8px rgba(16, 185, 129, 0.45);
    }
    .sheets-col-popover {
      position: fixed;
      z-index: 9999;
      width: 285px;
      max-width: 92vw;
      background: #111a2e;
      border: 1px solid #3b82f6;
      border-radius: 12px;
      padding: 12px;
      box-shadow: 0 18px 46px rgba(0, 0, 0, 0.75);
      display: none;
      flex-direction: column;
      gap: 8px;
      color: #e2e8f0;
    }
    .sheets-col-popover.open { display: flex; }
    .sheets-col-list {
      max-height: 215px;
      overflow-y: auto;
      border: 1px solid #1e2d4a;
      border-radius: 8px;
      background: #0b1220;
      padding: 4px;
      display: flex;
      flex-direction: column;
      gap: 2px;
    }
    .sheets-col-item {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 5px 8px;
      border-radius: 6px;
      font-size: 12px;
      cursor: pointer;
      user-select: none;
    }
    .sheets-col-item:hover { background: rgba(59, 130, 246, 0.16); }
    .sheets-col-item input[type="checkbox"] {
      width: 15px;
      height: 15px;
      margin: 0;
      cursor: pointer;
      accent-color: #10b981;
    }
    .progress-bar-wrap {
      width: 110px;
      background: #0f172a;
      border: 1px solid #2b3d63;
      border-radius: 999px;
      height: 10px;
      overflow: hidden;
      display: inline-block;
      vertical-align: middle;
      margin-right: 6px;
    }
    .progress-bar-fill {
      height: 100%;
      background: linear-gradient(90deg, #3b82f6, #10b981);
    }
    .obs-chip-grid {
      display: flex;
      flex-wrap: wrap;
      gap: 7px;
      margin-top: 6px;
    }
    .obs-chip {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 7px 11px;
      border-radius: 999px;
      background: #0f172a;
      border: 1px solid #334155;
      color: #cbd5e1;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.14s ease;
      user-select: none;
    }
    .obs-chip:hover { border-color: #60a5fa; color: #fff; background: #172554; }
    .obs-chip.selected {
      background: linear-gradient(135deg, rgba(245, 158, 11, 0.28), rgba(234, 88, 12, 0.24));
      border-color: #f59e0b;
      color: #fef3c7;
      box-shadow: 0 0 0 1px rgba(245, 158, 11, 0.35);
    }
    .obs-chip.fort-selected {
      background: rgba(16, 185, 129, 0.22);
      border-color: #10b981;
      color: #d1fae5;
    }
    .nivel-btn {
      flex: 1;
      min-width: 150px;
      padding: 9px 11px;
      border-radius: 9px;
      border: 1px solid #334155;
      background: #0f172a;
      color: #cbd5e1;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      text-align: center;
      transition: all 0.14s ease;
    }
    .nivel-btn:hover { border-color: #60a5fa; color: #fff; }
    .nivel-btn.selected-success { background: rgba(16,185,129,0.24); border-color: #10b981; color: #6ee7b7; }
    .nivel-btn.selected-warning { background: rgba(245,158,11,0.24); border-color: #f59e0b; color: #fde68a; }
    .nivel-btn.selected-danger { background: rgba(239,68,68,0.24); border-color: #ef4444; color: #fecaca; }
    .progreso-al-item {
      padding: 10px 12px;
      border-radius: 9px;
      border: 1px solid #1e2d4a;
      background: #0b1324;
      cursor: pointer;
      transition: all 0.14s ease;
    }
    .progreso-al-item:hover { border-color: #3b82f6; background: #111f3b; }
    .progreso-al-item.active { border-color: #38bdf8; background: rgba(37, 99, 235, 0.2); }
    .eval-grid-split {
      display: grid;
      grid-template-columns: minmax(290px, 370px) 1fr;
      gap: 16px;
      align-items: start;
    }
    .obs-dd-wrap {
      position: relative;
      width: 100%;
    }
    .obs-dd-btn {
      width: 100%;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 10px 12px;
      border-radius: 9px;
      border: 1px solid #334155;
      background: #0f172a;
      color: #e2e8f0;
      font-size: 12.5px;
      font-weight: 600;
      cursor: pointer;
      text-align: left;
      transition: border-color 0.14s ease, background 0.14s ease;
    }
    .obs-dd-btn:hover { border-color: #60a5fa; background: #132240; color: #fff; }
    .obs-dd-menu {
      display: none;
      position: absolute;
      top: calc(100% + 5px);
      left: 0;
      right: 0;
      z-index: 60;
      background: #0b1324;
      border: 1px solid #3b82f6;
      border-radius: 10px;
      box-shadow: 0 14px 32px rgba(0, 0, 0, 0.55);
      padding: 8px;
      max-height: 270px;
      overflow-y: auto;
    }
    .obs-dd-menu.open { display: block; }
    .obs-dd-item {
      display: flex;
      align-items: center;
      gap: 9px;
      padding: 8px 10px;
      border-radius: 7px;
      cursor: pointer;
      font-size: 12.5px;
      color: #e2e8f0;
      transition: background 0.12s ease;
      user-select: none;
    }
    .obs-dd-item:hover { background: rgba(59, 130, 246, 0.18); color: #fff; }
    .obs-dd-item input[type="checkbox"] {
      width: 16px;
      height: 16px;
      margin: 0;
      cursor: pointer;
      accent-color: #10b981;
      flex-shrink: 0;
    }
    .obs-dd-sel-bar {
      display: flex;
      flex-wrap: wrap;
      gap: 5px;
      margin-top: 7px;
    }
    @media (max-width: 960px) {
      .eval-grid-split { grid-template-columns: 1fr; }
    }
  </style>
</head>
<body>
  <!-- Señuelo invisible para evitar que el gestor de contraseñas del navegador escriba 'admin' o 'pesv' en los buscadores -->
  <div style="position:absolute; left:-9999px; top:-9999px; width:1px; height:1px; overflow:hidden;" aria-hidden="true">
    <input type="text" name="fake_username_trap" tabindex="-1" autocomplete="username" />
    <input type="password" name="fake_password_trap" tabindex="-1" autocomplete="current-password" />
  </div>

  <header>
    <div class="brand">
      <div class="brand-badge">CEA</div>
      <div>
        <h1>CEA Auto Oriente</h1>
        <p id="headerMeta" style="font-size:12px; color:#94a3b8;">Gestión Integral • 2026</p>
      </div>
    </div>
    <div class="header-actions">
      <span id="userSessionBadge" class="badge badge-info" style="padding:7px 12px; font-size:12px;">👤 Cargando sesión...</span>

      <!-- Menú Desplegable Único para mantener la barra superior limpia -->
      <div class="header-menu-wrap" id="headerMenuWrap">
        <button type="button" class="btn btn-primary" onclick="toggleHeaderDropdown(event)" style="background:linear-gradient(135deg, #2563eb, #1d4ed8); border-color:#60a5fa;">
          <span>☰ Menú y Herramientas</span>
          <span style="font-size:11px; opacity:0.85;">▾</span>
        </button>
        <div class="header-dropdown" id="headerDropdownMenu">
          <div class="header-dropdown-section">🌐 Observatorio Seguridad Vial</div>
          <a href="/observatorio" target="_blank" class="header-dropdown-item" onclick="cerrarHeaderDropdown()">
            <span>🚦 Abrir Observatorio Vial ANSV</span>
            <span class="badge badge-success">En línea</span>
          </a>
          <button type="button" class="header-dropdown-item admin-only-btn" onclick="cerrarHeaderDropdown(); toggleAnsvAdminDrawer();">
            <span>⚙️ Actualizar Datos Observatorio ANSV</span>
            <span class="badge badge-warning">Admin</span>
          </button>

          <div class="header-dropdown-divider cartera-only-btn"></div>
          <div class="header-dropdown-section cartera-only-btn">📊 Reportes Ejecutivos Cartera</div>
          <a href="/api/download/excel" class="header-dropdown-item cartera-only-btn" id="btnExcelTop" onclick="cerrarHeaderDropdown()">
            <span>📗 Descargar Excel Cartera (.xlsx)</span>
            <span class="badge badge-success">11 Hojas</span>
          </a>
          <a href="/api/download/pdf" class="header-dropdown-item cartera-only-btn" id="btnPdfTop" onclick="cerrarHeaderDropdown()">
            <span>📄 Descargar PDF Ejecutivo Cartera</span>
            <span class="badge badge-danger">PDF</span>
          </a>

          <div class="header-dropdown-divider admin-only-btn"></div>
          <div class="header-dropdown-section admin-only-btn">🔧 Configuración del Sistema</div>
          <button type="button" class="header-dropdown-item admin-only-btn" id="btnTarifasTop" onclick="cerrarHeaderDropdown(); toggleTarifas();">
            <span>💲 Tarifas Base por Categoría</span>
            <span class="badge badge-info">A1-C2</span>
          </button>
          <button type="button" class="header-dropdown-item admin-only-btn" id="btnSheetsStatus" onclick="cerrarHeaderDropdown(); toggleSheetsDrawer();">
            <span>🔑 Conexión Google Sheets</span>
            <span class="badge badge-success" id="menuSheetsBadge">Conectado</span>
          </button>
        </div>
      </div>

      <a href="/logout" class="btn btn-outline" title="Cerrar sesión segura">🔒 Salir</a>
    </div>
  </header>

  <div class="container">
    <!-- Panel Interno Protegido (Solo Administrador) para Gestión y Actualización de Datos del Observatorio Vial ANSV -->
    <div id="ansvAdminDrawer" class="tarifas-drawer" style="border-color:#f59e0b; background:linear-gradient(135deg, rgba(245,158,11,0.12), rgba(15,23,42,0.96));">
      <div class="panel-title">
        <span>🛡️ Administración Interna Segura — Observatorio Nacional de Seguridad Vial (ANSV 2021–2026)</span>
        <div style="display:flex; gap:8px; align-items:center;">
          <span class="badge badge-warning">Uso Exclusivo Gerencia • La vista pública /observatorio es 100% de solo consulta</span>
          <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11.5px;" onclick="toggleAnsvAdminDrawer()">✖ Ocultar</button>
        </div>
      </div>
      <p style="font-size:12.5px; color:#cbd5e1; margin-bottom:10px;">
        Desde aquí puedes actualizar la matriz del Observatorio Nacional de Seguridad Vial sin exponer botones de carga en la página pública (evitando inyección de datos externos):
      </p>
      <div class="form-grid-4">
        <div>
          <label class="field-label">🔄 Conexión Portal Datos Abiertos ANSV</label>
          <button type="button" class="btn btn-primary" id="btnInternalSyncAnsv" style="width:100%; justify-content:center;" onclick="sincronizarAnsvInterno()">🔄 Sincronizar con ANSV ahora</button>
        </div>
        <div style="grid-column: span 2;">
          <label class="field-label">📂 O cargar nuevo CSV manualmente a la base del Observatorio (.csv)</label>
          <input type="file" id="csvInternalAnsvInput" accept=".csv" onchange="subirCsvAnsvInterno(this)" />
        </div>
        <div>
          <label class="field-label">🌐 Vista Pública de Consulta</label>
          <a href="/observatorio" target="_blank" class="btn btn-success" style="width:100%; justify-content:center;">🚦 Abrir Observatorio Vial</a>
        </div>
      </div>
      <div id="ansvInternalToast" class="status-toast"></div>
    </div>

    <!-- Panel desplegable para conectar Google Sheets en vivo (Oculto automáticamente cuando ya está conectado) -->
    <div id="sheetsDrawer" class="tarifas-drawer">
      <div class="panel-title">
        <span>🔑 Conexión en Tiempo Real con Google Sheets del Bot (`1xouy9DMkp4oZffZVx9E1y2IwY5qxRi5u2yr3p5wpj6U`)</span>
        <div style="display:flex; gap:8px; align-items:center;">
          <span id="sheetsStatusLabel" class="badge badge-info">Verificando conexión...</span>
          <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11.5px;" onclick="toggleSheetsDrawer()">✖ Ocultar</button>
        </div>
      </div>
      <p style="font-size:12.5px; color:#cbd5e1; margin-bottom:10px;">
        El Dashboard y el Bot de Telegram comparten las mismas hojas de Google Sheets (<b>Alumnos</b>, <b>Instructores</b>, <b>Registro_Clases</b>, <b>Inasistencias</b>, <b>Mantenimientos</b>, <b>Vehiculos_PESV</b> y <b>Cierres_Jornada</b>). Si estás en Render y aún no has cargado <code>credentials.json</code>, súbelo o pégalo aquí con 1 clic:
      </p>
      <div class="form-grid-4">
        <div style="grid-column: span 2;">
          <label class="field-label">📂 Seleccionar archivo credentials.json de Google Service Account</label>
          <input type="file" id="credFileInput" accept=".json" onchange="leerArchivoCredenciales(this)" />
        </div>
        <div style="grid-column: span 2;">
          <label class="field-label">📋 O pegar contenido JSON de credentials.json</label>
          <input type="text" id="credJsonInput" placeholder='{"type": "service_account", "project_id": "..."}' />
        </div>
        <div>
          <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="conectarGoogleSheets()">🔌 Conectar Sheets Ahora</button>
        </div>
      </div>
      <div id="sheetsToast" class="status-toast"></div>
    </div>

    <!-- Barra de Navegación Maestra de Módulos (Limpia, sin badges recargados) -->
    <div class="mod-nav">
      <button type="button" class="mod-btn active" data-mod="mod_cartera" onclick="cambiarModulo('mod_cartera', this)">
        <span>💰 1. Auditoría de Cartera y Convenios</span>
        <span class="badge" id="nav_badge_cartera" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_clases" onclick="cambiarModulo('mod_clases', this)">
        <span>🎓 2. Seguimiento Clases y Alumnos</span>
        <span class="badge badge-info" id="nav_badge_clases" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_nomina" onclick="cambiarModulo('mod_nomina', this)">
        <span>👨‍🏫 3. Nómina y Horarios Instructores</span>
        <span class="badge badge-purple" id="nav_badge_nomina" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_inasistencias" onclick="cambiarModulo('mod_inasistencias', this)">
        <span>🚫 4. Control de Inasistencias</span>
        <span class="badge badge-warning" id="nav_badge_inas" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_pesv" onclick="cambiarModulo('mod_pesv', this)">
        <span>🔧 5. Mantenimientos y Flota PESV</span>
        <span class="badge badge-success" id="nav_badge_pesv" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_robot" onclick="cambiarModulo('mod_robot', this)">
        <span>🤖 6. Robot Gestor y Despacho</span>
        <span class="badge badge-info" id="nav_badge_robot" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_agenda" onclick="cambiarModulo('mod_agenda', this)">
        <span>📅 7. Agenda + Bot + Baúl</span>
        <span class="badge badge-purple" id="nav_badge_agenda" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_whatsapp" onclick="cambiarModulo('mod_whatsapp', this)">
        <span>💬 8. WhatsApp IA & Remarketing</span>
        <span class="badge badge-warning" id="nav_badge_wa" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_empleados" id="btnNavEmpleados" onclick="cambiarModulo('mod_empleados', this)">
        <span>👥 9. Recepcionistas y Empleados</span>
        <span class="badge badge-info" id="nav_badge_emp" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_evaluacion" onclick="cambiarModulo('mod_evaluacion', this)">
        <span>⭐ 10. Evaluación Docente y Progreso</span>
        <span class="badge badge-warning" id="nav_badge_eval" style="display:none;"></span>
      </button>
      <button type="button" class="mod-btn" data-mod="mod_malla_teorica" onclick="cambiarModulo('mod_malla_teorica', this)">
        <span>🗓️ 11. Malla Teórica 8 Días (GCal)</span>
        <span class="badge badge-success" id="nav_badge_malla" style="display:none;"></span>
      </button>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 1: AUDITORÍA CONTABLE Y CONTROL DE CARTERA                       -->
    <!-- ======================================================================= -->
    <div id="mod_cartera" class="mod-section active">
    <!-- Panel desplegable de Parametrización de Tarifas -->
    <div id="tarifasDrawer" class="tarifas-drawer">
      <div class="panel-title">
        <span>⚙️ Parametrización de Tarifas Estándar por Categoría (COP)</span>
        <span style="font-size:11.5px; color:var(--muted);">Se aplica cuando una matrícula no tiene tarifa pactada explícita</span>
      </div>
      <div class="tarifas-grid">
        <div><label class="field-label">Moto A1</label><input type="number" id="tar_A1" value="800000" step="10000" /></div>
        <div><label class="field-label">Moto A2</label><input type="number" id="tar_A2" value="1000000" step="10000" /></div>
        <div><label class="field-label">Carro Particular B1</label><input type="number" id="tar_B1" value="1250000" step="10000" /></div>
        <div><label class="field-label">Servicio Público C1</label><input type="number" id="tar_C1" value="1450000" step="10000" /></div>
        <div><label class="field-label">Camión / C2</label><input type="number" id="tar_C2" value="1600000" step="10000" /></div>
        <div><button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="guardarTarifas()">💾 Aplicar Tarifas</button></div>
      </div>
    </div>

    <!-- Barra de Ingestión Dual, Base de Datos Histórica y Edición Manual -->
    <div class="control-bar">
      <div class="panel">
        <div class="panel-title">
          <span>🗄️ 1. Cargar / Actualizar Base de Datos</span>
          <span id="currentFileBadge" class="badge badge-info">matriculas23112026.xlsx</span>
        </div>
        <form id="uploadForm">
          <div class="upload-grid" style="grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); align-items:end;">
            <div>
              <label class="field-label">📋 1. Archivo Matrículas (.xlsx / .csv)</label>
              <input type="file" id="fileInput" name="file" accept=".xlsx,.xls,.csv" />
            </div>
            <div>
              <label class="field-label" style="color:#6ee7b7;">🧾 2. Archivo Ingresos / Recibos de Caja (.xlsx / .csv)</label>
              <input type="file" id="ingresosInput" name="ingresos_file" accept=".xlsx,.xls,.csv" title="Sube Reporte de Ingresos junto con Matrículas o SOLO Ingresos para actualizar abonos y saldos al instante" style="border-color:#10b981;" />
            </div>
            <div>
              <label class="field-label">🔄 Modo de Base de Datos Histórica</label>
              <select id="modoBdInput" name="modo_bd" style="border-color:#10b981; font-weight:700; color:#6ee7b7;">
                <option value="INCORPORAR" selected>🔄 Incorporar y Actualizar sin perder histórico (2024-2026)</option>
                <option value="REEMPLAZAR">⚠️ Reemplazar toda la base solo con este archivo</option>
              </select>
            </div>
            <div style="display:flex; gap:6px; align-items:center;">
              <select id="periodoInput" name="periodicidad" style="width:auto;">
                <option value="ANUAL">Anual</option>
                <option value="MENSUAL">Mensual</option>
                <option value="SEMANAL">Semanal</option>
              </select>
              <button type="submit" class="btn btn-primary" style="flex:1; justify-content:center;">⚡ Cargar y Conciliar</button>
            </div>
          </div>
          <div style="margin-top:6px; font-size:11.5px; color:#94a3b8;">
            💡 Puedes subir <b>ambos archivos juntos</b> (Matrículas + Ingresos) o subir <b>SOLO Ingresos</b> para conciliar abonos reales por matrícula sin duplicar recibos y separando RUNT / Refuerzos / Refrendaciones.
          </div>
        </form>
        <div id="uploadToast" class="status-toast"></div>
        <div id="contabilidadBanner" style="display:none; margin-top:10px; padding:10px 14px; border-radius:8px; background:rgba(16,185,129,0.12); border:1px solid #059669; font-size:12.5px; color:#a7f3d0;"></div>
      </div>

      <div class="panel">
        <div class="panel-title" style="flex-wrap:wrap; gap:6px;">
          <span>4. Administración de Base de Datos y Despacho (Email / Telegram)</span>
          <div style="display:flex; gap:6px; flex-wrap:wrap;">
            <button type="button" class="btn btn-success" style="padding:5px 10px; font-size:11.5px;" onclick="toggleManualMatriculaDrawer()">➕ Registrar / Editar Matrícula</button>
            <button type="button" class="btn btn-outline admin-only-btn" style="padding:5px 10px; font-size:11.5px; border-color:#f59e0b; color:#fde68a;" onclick="toggleAnsvAdminDrawer()">🚦 Actualizar Datos ANSV</button>
          </div>
        </div>
        <div class="upload-row" style="margin-bottom: 8px;">
          <input type="email" id="emailDestInput" placeholder="Correo destino (ej. gerencia@autooriente.com)" style="flex:1;" />
          <button type="button" onclick="despacharEmail()" class="btn btn-outline">📧 Enviar Correo</button>
        </div>
        <div class="upload-row">
          <input type="text" id="tgChatInput" placeholder="Chat ID de Telegram (opcional si está en .env)" style="flex:1;" />
          <button type="button" onclick="despacharTelegram()" class="btn btn-primary">✈️ Enviar a Telegram</button>
        </div>
        <div id="dispatchToast" class="status-toast"></div>
      </div>
    </div>

    <!-- Panel de Registro / Actualización Manual de Matrículas y Abonos en Base de Datos Histórica -->
    <div id="manualMatriculaDrawer" class="tarifas-drawer" style="border-color:#10b981; background:linear-gradient(135deg, rgba(16,185,129,0.10), rgba(15,23,42,0.96));">
      <div class="panel-title">
        <span>✏️ Registrar Nueva Venta o Actualizar Matrícula / Abono Directamente en la Base de Datos Histórica</span>
        <span class="badge badge-success">Persistencia Inmediata • También puedes hacer clic en "✏️ Editar / Abonar" en cualquier fila de la tabla</span>
      </div>
      <div class="form-grid-4" style="grid-template-columns: repeat(auto-fit, minmax(155px, 1fr));">
        <div>
          <label class="field-label">N° Matrícula (Vacío = Auto)</label>
          <input type="text" id="man_mat" placeholder="Ej: 2026011200" oninput="autocompletarMatriculaManualPorNumero()" />
        </div>
        <div>
          <label class="field-label">Cédula / Documento *</label>
          <input type="text" id="man_doc" placeholder="Ej: 1098617270" />
        </div>
        <div style="grid-column: span 2;">
          <label class="field-label">Nombre Completo del Cliente / Alumno *</label>
          <input type="text" id="man_alumno" placeholder="Ej: JUAN PEREZ GOMEZ" />
        </div>
        <div>
          <label class="field-label">Categoría *</label>
          <select id="man_cat">
            <option value="A2">A2 (Moto)</option>
            <option value="B1">B1 (Carro Particular)</option>
            <option value="C1">C1 (Servicio Público)</option>
            <option value="A1">A1</option>
            <option value="C2">C2</option>
          </select>
        </div>
        <div>
          <label class="field-label">Convenio / Canal</label>
          <input type="text" id="man_convenio" value="CEA AUTO ORIENTE" placeholder="Ej: JAVIER TORRES / CEA AUTO ORIENTE" />
        </div>
        <div>
          <label class="field-label">Fecha Inscripción</label>
          <input type="date" id="man_fecha" />
        </div>
        <div>
          <label class="field-label">Valor Curso ($ COP) *</label>
          <input type="number" id="man_valor_curso" value="1000000" step="10000" />
        </div>
        <div>
          <label class="field-label">Total Abonado ($ COP)</label>
          <input type="number" id="man_abonos" value="0" step="10000" />
        </div>
        <div>
          <label class="field-label">+ Sumar Nuevo Abono ($)</label>
          <input type="number" id="man_abono_extra" value="0" step="10000" placeholder="Ej: 200000" />
        </div>
        <div>
          <label class="field-label">Estado</label>
          <select id="man_estado">
            <option value="ACTIVA">ACTIVA</option>
            <option value="FINALIZADA">FINALIZADA</option>
            <option value="INACTIVA">INACTIVA</option>
          </select>
        </div>
        <div style="display:flex; gap:6px;">
          <button type="button" class="btn btn-success" style="flex:1; justify-content:center;" onclick="guardarMatriculaManualBD()">💾 Guardar en BD</button>
          <button type="button" class="btn btn-outline" onclick="limpiarFormularioMatriculaManual()" title="Limpiar campos">🧹</button>
        </div>
      </div>
      <div id="manualMatriculaToast" class="status-toast"></div>
    </div>

    <!-- Panel de Período Activo (Por defecto solo 2026; el histórico comparativo queda oculto en un desplegable) -->
    <div class="panel" style="margin-bottom:16px; padding:12px 18px; border-color:#2b3d63; background:linear-gradient(180deg, rgba(30,58,138,0.16), rgba(19,29,49,0.96));">
      <div class="panel-title" style="flex-wrap:wrap; gap:10px; margin-bottom:0;">
        <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
          <span>📅 Período Financiero</span>
          <span class="badge badge-success" id="badgeAnioActivo" style="font-size:12px; padding:4px 10px;">Año 2026</span>
        </div>
        <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
          <button type="button" class="btn btn-outline" id="btnToggleHistoricoAnios" style="padding:5px 12px; font-size:12px;" onclick="togglePanelHistoricoAnios()">
            📂 Ver Histórico (Otros Años) ▾
          </button>
        </div>
      </div>
      <div id="historicoAniosBody" style="display:none; margin-top:14px; padding-top:12px; border-top:1px solid #1e2d4a;">
        <div style="display:flex; gap:6px; flex-wrap:wrap; margin-bottom:12px;" id="botonesFiltroAnioTop"></div>
        <div class="kpi-grid" id="anualCardsGrid" style="margin-bottom:0; grid-template-columns: repeat(auto-fit, minmax(245px, 1fr));"></div>
      </div>
    </div>

    <!-- Tarjetas de KPIs Ejecutivos -->
    <div class="kpi-grid" id="kpiGrid"></div>

    <!-- Fila Superior de Gráficos Interactivos por Año y Comparativa Entre Años -->
    <div class="charts-grid" style="grid-template-columns: 1.35fr 1fr;">
      <div class="panel">
        <div class="panel-title" style="flex-wrap:wrap; gap:8px;">
          <span id="chart1Title">Gráfico 1: Evolución y Comparativa de Ventas, Matrículas y Cartera</span>
          <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
            <select id="chart1ModeSelect" onchange="renderizarGraficas(AUDIT_DATA ? AUDIT_DATA.hallazgos : null)" style="width:auto; font-weight:700; border-color:#3b82f6; background:#0b1324;">
              <option value="ANIO_ACTUAL" selected>📅 Año en Curso (2026 Mes a Mes)</option>
              <option value="ANIO_2025">📅 Año 2025 (Enero a Diciembre 2025)</option>
              <option value="ANIO_2024">📅 Año 2024 (Enero a Diciembre 2024)</option>
              <option value="COMPARAR_VENTAS_ANIOS">📊 Comparar Ventas entre Años ($ Millones: 2024 vs 2025 vs 2026)</option>
              <option value="COMPARAR_MATRICULAS_ANIOS">📈 Comparar N° Matrículas entre Años (2024 vs 2025 vs 2026)</option>
              <option value="COMPARAR_CARTERA_ANIOS">⚠️ Comparar Cartera Pendiente entre Años (2024 vs 2025 vs 2026)</option>
              <option value="HISTORICO_TODOS_MESES">🗄️ Línea de Tiempo Completa (Todos los Meses 2024–2026)</option>
            </select>
          </div>
        </div>
        <div class="chart-box">
          <canvas id="chartMensual"></canvas>
        </div>
      </div>
      <div class="panel">
        <div class="panel-title" style="flex-wrap:wrap; gap:8px;">
          <span id="chart2Title">Gráfico 2: Crecimiento Anual de Ventas, Ingresos y Cartera por Año</span>
          <select id="chart2ModeSelect" onchange="renderizarGraficas(AUDIT_DATA ? AUDIT_DATA.hallazgos : null)" style="width:auto; font-weight:700; border-color:#10b981; background:#0b1324;">
            <option value="CRECIMIENTO_ANUAL_DINERO" selected>📈 Crecimiento Ventas vs. Ingresos vs. Cartera por Año ($M)</option>
            <option value="CRECIMIENTO_ANUAL_MATRICULAS">🎓 Crecimiento N° Matrículas y Clientes Únicos por Año</option>
            <option value="MORA_DONUT">🍩 Distribución de Cartera por Antigüedad de Mora</option>
          </select>
        </div>
        <div class="chart-box">
          <canvas id="chartCartera"></canvas>
        </div>
      </div>
    </div>

    <!-- Fila de Filtros Rápidos (Pills Interactivos: Primero Todos los Registros) + Tabla Maestra -->
    <div class="panel">
      <div class="tabs-header" id="tabsHeader">
        <button class="tab-btn active" id="tabBtnTodas" onclick="cambiarTab('todas_matriculas', this)">
          📑 Todos los Registros (Base Histórica) <span class="badge badge-info" id="cnt_all">0</span>
        </button>
        <button class="tab-btn" id="tabBtnAnual" onclick="cambiarTab('anual', this)">
          📅 Resumen y Crecimiento por Años <span class="badge badge-success" id="cnt_anual">0</span>
        </button>
        <button class="tab-btn" id="tabBtnJT" onclick="cambiarTab('jt_cartera', this)">
          💛 Cartera Javier Torres <span class="badge badge-warning" id="cnt_jt">0</span>
        </button>
        <button class="tab-btn" onclick="cambiarTab('abono_cero_real', this)">
          🚨 Riesgo $0 REAL (Suspensión) <span class="badge badge-danger" id="cnt_cero_real">0</span>
        </button>
        <button class="tab-btn" onclick="cambiarTab('abono_cero_multicurso', this)">
          🔄 Falsos $0 (Combos Multi-Curso) <span class="badge badge-info" id="cnt_cero_mc">0</span>
        </button>
        <button class="tab-btn" onclick="cambiarTab('clientes_multicurso', this)">
          👥 Clientes Multi-Curso (Consolidado Cédula) <span class="badge badge-purple" id="cnt_mc_all">0</span>
        </button>
        <button class="tab-btn" onclick="cambiarTab('cartera_critica_90', this)">
          ⏳ Mora Crítica (&gt;90 Días) <span class="badge badge-danger" id="cnt_mora90">0</span>
        </button>
        <button class="tab-btn" onclick="cambiarTab('mora_30_90', this)">
          ⚠️ Mora 31 a 90 Días <span class="badge badge-warning" id="cnt_mora30">0</span>
        </button>
        <button class="tab-btn" onclick="cambiarTab('errores_digitacion', this)">
          🔍 Bandera 3: Errores / Saldos Negativos <span class="badge badge-danger" id="cnt_err">0</span>
        </button>
        <button class="tab-btn" onclick="cambiarTab('mensual', this)">
          📈 Cumplimiento Mensual de Metas
        </button>
        <button class="tab-btn" onclick="cambiarTab('convenios', this)">
          📊 Consolidado por Convenios
        </button>
      </div>

      <div class="table-toolbar">
        <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center; flex:1;">
          <input type="search" id="searchInput" autocomplete="off" placeholder="🔎 Buscar en vivo por cédula, nombre, matrícula, año, categoría o convenio..." oninput="renderizarTablaActiva()" style="max-width: 350px; flex:1;" />
          <select id="filterAnioCarteraSelect" onchange="cambiarFiltroAnioGlobal(this.value)" style="width:auto; min-width:175px; font-weight:700; border-color:#10b981; color:#6ee7b7;">
            <option value="2026" selected>📅 Año 2026 (Actual)</option>
            <option value="2025">📅 Solo Año 2025</option>
            <option value="2024">📅 Solo Año 2024</option>
            <option value="TODOS">🗄️ Todos los Años (Histórico)</option>
          </select>
          <select id="sortCarteraSelect" onchange="renderizarTablaActiva()" style="width:auto; min-width:225px; font-weight:600; border-color:#3b82f6;">
            <option value="RECIENTES" selected>📅 Orden: Más Recientes a Más Antiguos</option>
            <option value="ANTIGUOS">⏳ Orden: Más Antiguos a Más Recientes</option>
            <option value="CON_ABONO_PRIMERO">💛 Con Abono Registrado Primero (Amarillo)</option>
            <option value="SIN_ABONO_PRIMERO">🚨 Sin Abono ($0 Global) Primero (Rojo)</option>
            <option value="MAYOR_SALDO">💰 Mayor Saldo Pendiente Primero</option>
          </select>
          <select id="filterAbonoCarteraSelect" onchange="renderizarTablaActiva()" style="width:auto; min-width:185px; font-weight:600;">
            <option value="TODOS" selected>👁️ Ver Todos (Con y Sin Abono)</option>
            <option value="SOLO_CON_SALDO">⚠️ Solo con Saldo Pendiente (&gt; $0)</option>
            <option value="SOLO_CON_ABONO">💛 Solo con Abono (En este o en otro curso)</option>
            <option value="SOLO_CERO_GLOBAL">🚨 Solo $0 Global (Sin abono en ningún curso)</option>
          </select>
        </div>
        <span id="tableCountInfo" style="font-size: 12.5px; color: var(--muted);">💡 Haz clic sobre cualquier alumno para desplegar sus cursos hermanos o en ✏️ Editar para actualizar su matrícula</span>
      </div>

      <div class="table-wrap">
        <table id="auditTable">
          <thead id="auditThead"></thead>
          <tbody id="auditTbody"></tbody>
        </table>
      </div>
    </div>
    </div> <!-- Fin mod_cartera -->

    <!-- ======================================================================= -->
    <!-- MÓDULO 2: SEGUIMIENTO DE CLASES PRÁCTICAS Y ALUMNOS (F-59 a F-62)       -->
    <!-- ======================================================================= -->
    <div id="mod_clases" class="mod-section">
      <div class="kpi-grid" id="kpiClasesGrid"></div>

      <div class="control-bar">
        <datalist id="dlAlumnosGlobal"></datalist>
        <datalist id="dlCedulasGlobal"></datalist>
        <datalist id="dlInstructoresGlobal"></datalist>

        <div class="panel">
          <div class="panel-title">
            <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
              <span>✏️ Registrar o Editar Cualquier Dato del Alumno (Hoja Alumnos)</span>
              <span class="badge badge-info" id="alumnoEditBadge">Nuevo alumno</span>
            </div>
            <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11px;" onclick="limpiarFormularioAlumnoWeb()" title="Limpiar para crear un alumno nuevo">🧹 Nuevo</button>
          </div>
          <input type="hidden" id="al_orig_cedula" value="" />
          <input type="hidden" id="al_orig_nombre" value="" />
          <input type="hidden" id="al_orig_cat" value="" />
          <div class="form-grid-4">
            <div>
              <label class="field-label">Cédula / Documento *</label>
              <input type="text" id="al_cedula" list="dlCedulasGlobal" autocomplete="off" placeholder="Ej: 1094950123" oninput="autocompletarFormularioAlumno('cedula')" />
            </div>
            <div>
              <label class="field-label">Nombre Completo *</label>
              <input type="text" id="al_nombre" list="dlAlumnosGlobal" autocomplete="off" placeholder="Ej: JUAN PEREZ GOMEZ" oninput="autocompletarFormularioAlumno('nombre')" />
            </div>
            <div>
              <label class="field-label">Categoría *</label>
              <select id="al_cat">
                <option value="A2">🏍️ A2 Moto (15 cl. - F-60)</option>
                <option value="B1">🚗 B1 Carro (20 cl. - F-61)</option>
                <option value="C1">🚕 C1 Público (30 cl. - F-62)</option>
                <option value="RECAT_C1">🔄 Recat. C1 (10 cl. - F-62)</option>
                <option value="A1">🏍️ A1 Moto (8 cl. - F-59)</option>
              </select>
            </div>
            <div>
              <label class="field-label">Estado del Curso</label>
              <select id="al_estado">
                <option value="En curso">🟢 En curso</option>
                <option value="FINALIZADO">🎓 FINALIZADO</option>
                <option value="Suspendido">⏸️ Suspendido</option>
                <option value="Retirado">🚫 Retirado</option>
              </select>
            </div>
            <div>
              <label class="field-label">Estado RUNT</label>
              <select id="al_runt">
                <option value="No Registrado RUNT">⏳ No Registrado RUNT</option>
                <option value="Cargue RUNT">✅ Cargue RUNT</option>
              </select>
            </div>
            <div>
              <label class="field-label">📅 Fecha RUNT</label>
              <input type="text" id="al_fecha_runt" autocomplete="off" placeholder="YYYY-MM-DD HH:MM" />
            </div>
            <div>
              <label class="field-label">🚦 Fecha 1ra Clase (90d)</label>
              <input type="date" id="al_fecha_primera_clase" />
            </div>
            <div>
              <label class="field-label">📱 Teléfono / Celular</label>
              <input type="text" id="al_tel" autocomplete="off" placeholder="Ej: 3101234567" />
            </div>
            <div style="display:flex; gap:6px; grid-column: span 2;">
              <button type="button" class="btn btn-primary" style="flex:1; justify-content:center;" onclick="registrarAlumnoWeb()">💾 Guardar Cambios del Alumno</button>
              <button type="button" class="btn btn-success" style="flex:1; justify-content:center;" onclick="marcarCargueRuntDesdeFormulario()">✅ Marcar Cargue RUNT</button>
              <button type="button" class="btn btn-outline" title="Buscar en la tabla" onclick="buscarAlumnoDesdeFormulario()">🔎</button>
            </div>
          </div>
          <div id="alumnoToast" class="status-toast"></div>
        </div>

        <div class="panel">
          <div class="panel-title">
            <span>📝 Registrar Clase Práctica Manualmente</span>
            <span class="badge badge-success">Hoja: Registro_Clases</span>
          </div>
          <p style="font-size:11.5px; color:#6ee7b7; margin-bottom:8px;">
            💡 Selecciona o escribe la <b>Cédula</b> o <b>Nombre</b> del alumno y se cargará su categoría y su siguiente clase pendiente automáticamente.
          </p>
          <div class="form-grid-4">
            <div>
              <label class="field-label">Cédula Alumno *</label>
              <input type="text" id="cl_cedula" list="dlCedulasGlobal" autocomplete="off" placeholder="Cédula (Autocompleta)" oninput="autocompletarFormularioClase('cedula')" />
            </div>
            <div>
              <label class="field-label">Nombre Alumno *</label>
              <input type="text" id="cl_alumno" list="dlAlumnosGlobal" autocomplete="off" placeholder="Nombre Alumno (Autocompleta)" oninput="autocompletarFormularioClase('nombre')" />
            </div>
            <div>
              <label class="field-label">Categoría</label>
              <select id="cl_cat">
                <option value="A2">A2</option>
                <option value="B1">B1</option>
                <option value="C1">C1</option>
                <option value="RECAT_C1">RECAT_C1</option>
                <option value="A1">A1</option>
              </select>
            </div>
            <div>
              <label class="field-label">Instructor *</label>
              <input type="text" id="cl_instructor" list="dlInstructoresGlobal" autocomplete="off" placeholder="Nombre Instructor" />
            </div>
            <div>
              <label class="field-label">Clases Dictadas (Ej: 1, 2)</label>
              <input type="text" id="cl_nums" value="1, 2" />
            </div>
            <div>
              <button type="button" class="btn btn-success" style="width:100%; justify-content:center;" onclick="registrarClaseWeb()">✅ Registrar Clase</button>
            </div>
          </div>
          <div id="claseToast" class="status-toast"></div>
        </div>
      </div>

      <div class="panel">
        <div class="panel-title">
          <span>🎓 Listado de Alumnos en Clases Prácticas + Cruce en Vivo con Cartera + Descarga PDF Oficial (F-59 a F-62)</span>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <select id="filtroCatClases" onchange="renderizarModuloClases()" style="width:auto;">
              <option value="TODAS">Todas las Categorías</option>
              <option value="A1">A1 (F-59)</option>
              <option value="A2">A2 (F-60)</option>
              <option value="B1">B1 (F-61)</option>
              <option value="C1">C1 (F-62)</option>
              <option value="RECAT_C1">RECAT_C1 (F-62)</option>
            </select>
            <button type="button" class="btn btn-outline" id="btnLimpiarNoRuntTop" style="border-color:rgba(239,68,68,0.65); color:#fca5a5;" title="Elimina de la pestaña 'No runt' en Google Sheets las filas cuyos alumnos ya tienen todas sus categorías registradas en 'Practica' (conserva combos incompletos)" onclick="limpiarNoRuntYaEnPractica()">🧹 Limpiar "No runt" <span class="badge badge-danger" id="cnt_btn_limpiar_norunt">0</span></button>
            <button type="button" class="btn btn-outline" id="btnSyncBotYRunt" onclick="sincronizarBotYRuntEnVivo(this)">🔄 Sincronizar con Bot y RUNT</button>
          </div>
        </div>
        <div id="clasesStatusToast" class="status-toast" style="margin-bottom:10px;"></div>

        <!-- Sub-Pestañas para Control Manual de Cargue RUNT por Categoría y Semáforo de Vencimiento 90 Días -->
        <div class="tabs-header" id="clasesTabsHeader">
          <button type="button" class="tab-btn active" onclick="cambiarSubTabClases('PENDIENTE_RUNT', this)" title="Muestra únicamente alumnos del Bot que aún NO aparecen registrados en la pestaña Practica de la hoja RUNT">
            ⏳ Faltan en Hoja RUNT <span class="badge badge-warning" id="cnt_cl_runt_pend">0</span>
          </button>
          <button type="button" class="tab-btn" onclick="cambiarSubTabClases('SEMAFORO_ROJO', this)" style="border-color:rgba(239,68,68,0.65);">
            🔴 Semáforo Crítico / Próximos a Vencer 90d <span class="badge badge-danger" id="cnt_cl_sem_rojo">0</span>
          </button>
          <button type="button" class="tab-btn" onclick="cambiarSubTabClases('SEMAFORO_AMARILLO', this)" style="border-color:rgba(245,158,11,0.55);">
            🟡 Semáforo en Alerta (90d) <span class="badge badge-warning" id="cnt_cl_sem_amarillo">0</span>
          </button>
          <button type="button" class="tab-btn" onclick="cambiarSubTabClases('CARGADOS_RUNT', this)">
            ✅ Ya Cargados en RUNT <span class="badge badge-success" id="cnt_cl_runt_ok">0</span>
          </button>
          <button type="button" class="tab-btn" onclick="cambiarSubTabClases('EN_CURSO', this)">
            🟢 En Curso (&lt; 100% + No RUNT) <span class="badge badge-info" id="cnt_cl_activos">0</span>
          </button>
          <button type="button" class="tab-btn" onclick="cambiarSubTabClases('FINALIZADOS', this)">
            🎓 Finalizaron Clases (100%) <span class="badge badge-success" id="cnt_cl_fin">0</span>
          </button>
          <button type="button" class="tab-btn" onclick="cambiarSubTabClases('CON_SALDO', this)">
            ⚠️ Con Saldo Pendiente <span class="badge badge-warning" id="cnt_cl_saldo">0</span>
          </button>
          <button type="button" class="tab-btn" onclick="cambiarSubTabClases('CERO_REAL', this)">
            🚨 Con Abono $0 (Bloquear) <span class="badge badge-danger" id="cnt_cl_cero">0</span>
          </button>
          <button type="button" class="tab-btn" onclick="cambiarSubTabClases('TODOS', this)">
            📚 Todos (Histórico Completo) <span class="badge" id="cnt_cl_todos">0</span>
          </button>
        </div>
        <input type="hidden" id="filtroAlertaCartera" value="PENDIENTE_RUNT" />

        <div class="table-toolbar">
          <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center; flex:1;">
            <input type="search" id="searchClasesInput" autocomplete="off" placeholder="🔎 Buscar alumno por nombre, cédula, categoría o semáforo..." oninput="renderizarModuloClases()" style="max-width: 390px; flex:1;" />
            <select id="sortClasesSelect" onchange="renderizarModuloClases()" style="width:auto; min-width:255px; font-weight:600; border-color:#3b82f6;">
              <option value="RECIENTES" selected>📅 Orden: Más Recientes a Más Antiguos</option>
              <option value="SEMAFORO_URGENCIA">🚦 Semáforo 90 Días: Más Críticos / Próximos a Vencer Primero</option>
              <option value="MENOS_DIAS">⏰ Menos Días Restantes (De 90 Días) Primero</option>
              <option value="ANTIGUOS">⏳ Orden: Más Antiguos a Más Recientes</option>
              <option value="AVANCE_DESC">🎓 Mayor Avance de Clases Primero</option>
            </select>
          </div>
          <span id="clasesCountInfo" style="font-size:12.5px; color:var(--muted);">💡 Control Semáforo 90 Días desde 1ra Clase Práctica + Control Manual Cargue RUNT por categoría</span>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Cédula</th>
                <th>Alumno</th>
                <th>Categoría</th>
                <th>🚦 Semáforo 90 Días (Desde 1ra Clase)</th>
                <th>Estado RUNT (Control Manual)</th>
                <th>Formato Oficial</th>
                <th>Avance Clases Prácticas</th>
                <th>Estado Curso</th>
                <th>Cruce Contable Cartera</th>
                <th>Saldo Real Cédula</th>
                <th>Acciones / PDF Oficial / Despacho</th>
              </tr>
            </thead>
            <tbody id="clasesTbody"></tbody>
          </table>
        </div>
      </div>

      <!-- =================================================================== -->
      <!-- PANEL INTEGRADO: CONTROL DIGITAL RUNT (DISEÑO LIMPIO CON MENÚS)     -->
      <!-- ID: 1XHbqfDa7dK5CWcgWKNgJZiXN_OSrjJCEJJu8F4z-u2M                    -->
      <!-- =================================================================== -->
      <div class="panel" style="margin-top:18px; border-color:#2b3d63; background:linear-gradient(180deg, rgba(30,58,138,0.14), rgba(15,23,42,0.96));">
        <div class="panel-title" style="flex-wrap:wrap; gap:10px;">
          <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
            <span>🏛️ Control Digital RUNT</span>
            <span class="badge badge-info" id="runtSheetStatusBadge" title="Hoja Google Sheets: 1XHbqfDa7dK5CWcgWKNgJZiXN_OSrjJCEJJu8F4z-u2M">Conectando...</span>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
            <button type="button" class="btn btn-primary" style="padding:7px 12px; font-size:12.5px;" onclick="toggleRuntDrawer('individual')">➕ Registrar / Editar Alumno</button>
            <button type="button" class="btn btn-success" style="padding:7px 12px; font-size:12.5px;" onclick="toggleRuntDrawer('masivo')">🚀 Cargue Masivo</button>
            <div class="header-menu-wrap" id="runtMenuWrap">
              <button type="button" class="btn btn-outline" style="padding:7px 12px; font-size:12.5px;" onclick="toggleRuntDropdown(event)">
                <span>⚙️ Menú RUNT</span>
                <span style="font-size:11px; opacity:0.85;">▾</span>
              </button>
              <div class="header-dropdown" id="runtDropdownMenu" style="min-width:270px;">
                <div class="header-dropdown-section">🔄 Sincronización y Hoja</div>
                <button type="button" class="header-dropdown-item" onclick="cerrarRuntDropdown(); sincronizarHorasBotHaciaHojaRunt();">
                  <span>🔄 Pasar Horas del Bot a RUNT</span>
                </button>
                <button type="button" class="header-dropdown-item" onclick="cerrarRuntDropdown(); cargarPanoramaRuntDigital(true);">
                  <span>🔃 Recargar Datos RUNT</span>
                </button>
                <a id="runtSheetExternalLink" href="https://docs.google.com/spreadsheets/d/1XHbqfDa7dK5CWcgWKNgJZiXN_OSrjJCEJJu8F4z-u2M/edit" target="_blank" class="header-dropdown-item" onclick="cerrarRuntDropdown()">
                  <span>↗️ Abrir en Google Sheets</span>
                </a>
                <div class="header-dropdown-divider"></div>
                <div class="header-dropdown-section">🧭 Ayuda y Herramientas</div>
                <button type="button" class="header-dropdown-item" onclick="cerrarRuntDropdown(); toggleRuntGuia();">
                  <span>❓ Ver Guía Rápida de Uso</span>
                </button>
                <button type="button" class="header-dropdown-item" onclick="cerrarRuntDropdown(); abrirRuntCorreccion();">
                  <span>🛠️ Corrección / Opciones Avanzadas</span>
                </button>
              </div>
            </div>
          </div>
        </div>

        <div id="runtSheetToast" class="status-toast" style="margin-bottom:12px;"></div>

        <!-- Guía Rápida (Oculta por defecto; se abre desde Menú RUNT) -->
        <div id="runtGuiaBox" class="tarifas-drawer" style="margin-bottom:14px; border-color:#3b82f6; background:rgba(15,23,42,0.92);">
          <div class="panel-title" style="margin-bottom:8px;">
            <span>❓ Cómo usar el Control RUNT en 3 pasos simples</span>
            <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11.5px;" onclick="toggleRuntGuia(false)">✖ Ocultar</button>
          </div>
          <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(220px, 1fr)); gap:8px;">
            <div style="background:#131d31; border:1px solid #2b3d63; border-left:3px solid #3b82f6; border-radius:8px; padding:8px 10px; font-size:12px; color:#cbd5e1;">
              <b>1. Consulta pendientes</b><br/>
              Usa las pestañas de abajo (<b>Pendientes</b>, <b>Listos por Cargar</b>, <b>En Práctica</b>) o el selector <b>Más vistas</b>.
            </div>
            <div style="background:#131d31; border:1px solid #2b3d63; border-left:3px solid #10b981; border-radius:8px; padding:8px 10px; font-size:12px; color:#cbd5e1;">
              <b>2. Edita un alumno</b><br/>
              Haz clic en <b>✏️</b> en la fila del alumno (o en <b>➕ Registrar / Editar</b>) para actualizar sus horas y marcarlo como cargado.
            </div>
            <div style="background:#131d31; border:1px solid #2b3d63; border-left:3px solid #a855f7; border-radius:8px; padding:8px 10px; font-size:12px; color:#cbd5e1;">
              <b>3. Cargue masivo (Teoría/Taller)</b><br/>
              Marca con <b>☑️</b> los alumnos en la tabla, abre <b>🚀 Cargue Masivo</b>, copia sus cédulas para RUNT y suma las horas.
            </div>
          </div>
        </div>

        <!-- KPIs de la Hoja RUNT -->
        <div class="kpi-grid" id="kpiRuntSheetGrid" style="margin-bottom:14px;"></div>

        <!-- DRAWER 1: CARGUE MASIVO RUNT (OCULTO POR DEFECTO) -->
        <div id="runtMasivoDrawer" class="tarifas-drawer" style="margin-bottom:14px; background:linear-gradient(135deg, rgba(16,185,129,0.10), rgba(15,23,42,0.96)); border-color:#10b981;">
          <div class="panel-title">
            <span>🚀 Cargue Masivo de Teoría y Taller</span>
            <div style="display:flex; gap:8px; align-items:center;">
              <span class="badge badge-success">Selección por casillas ☑️</span>
              <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11.5px;" onclick="toggleRuntDrawer('masivo', false)">✖ Cerrar</button>
            </div>
          </div>
          <div class="form-grid-4" style="grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));">
            <div>
              <label class="field-label">📅 Fecha del Reporte</label>
              <div style="display:flex; gap:4px;">
                <input type="date" id="rn_batch_fecha" style="flex:1;" />
                <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:10.5px;" title="Fecha de Ayer" onclick="ajustarFechaBatchRunt(-1)">Ayer</button>
                <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:10.5px;" title="Fecha de Hoy" onclick="ajustarFechaBatchRunt(0)">Hoy</button>
                <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:10.5px;" title="Fecha de Mañana" onclick="ajustarFechaBatchRunt(1)">Mañana</button>
              </div>
            </div>
            <div>
              <label class="field-label">🏍️/🚗 Categoría</label>
              <select id="rn_batch_cat">
                <option value="A2" selected>🏍️ A2 Moto (25 Teo / 3 Tal)</option>
                <option value="B1">🚗 B1 Carro (25 Teo / 5 Tal)</option>
                <option value="C1">🚕 C1 Público (30 Teo / 5 Tal)</option>
                <option value="RECAT_C1">🔄 RAC. C1 (8 Teo / 0 Tal)</option>
                <option value="A1">🏍️ A1 Moto (25 Teo / 3 Tal)</option>
                <option value="TODAS">📚 Todas las Categorías</option>
              </select>
            </div>
            <div>
              <label class="field-label">⚖️ Cupo Diario RUNT</label>
              <select id="rn_batch_modo">
                <option value="MAX_8" selected>🛡️ Máx. +8 clases por fecha</option>
                <option value="COMPLETAR_META">⚡ Completar 100% (Ponerse al día)</option>
              </select>
            </div>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:12px; align-items:center;">
            <button type="button" class="btn btn-outline" style="border-color:#fde047; color:#fde047; font-weight:700;" onclick="copiarCedulasFiltroActualRunt()">📋 1. Copiar Cédulas</button>
            <button type="button" class="btn btn-primary" onclick="ejecutarCargueMasivoRunt('TEORIA')">📘 2. Sumar Teoría</button>
            <button type="button" class="btn btn-primary" style="background:#0284c7; border-color:#38bdf8;" onclick="ejecutarCargueMasivoRunt('TALLER')">🔧 2. Sumar Taller</button>
            <button type="button" class="btn btn-success" onclick="ejecutarCargueMasivoRunt('TEORIA_Y_TALLER')">✨ Teoría + Taller</button>
          </div>
          <details id="runtAvanzadoDetails" style="margin-top:12px; padding-top:10px; border-top:1px solid rgba(148,163,184,0.2);">
            <summary style="cursor:pointer; font-size:12px; color:#94a3b8; font-weight:600; user-select:none;">🛠️ Opciones avanzadas (Valor sanción 90d y deshacer errores)</summary>
            <div style="display:flex; gap:10px; flex-wrap:wrap; align-items:end; margin-top:10px;">
              <div style="min-width:190px;">
                <label class="field-label">💰 Valor Sanción Curso Vencido (90d)</label>
                <input type="number" id="rn_sancion_valor" value="50000" step="5000" min="0" />
              </div>
              <button type="button" class="btn btn-outline" style="border-color:#38bdf8; color:#bae6fd; font-size:12px;" onclick="deshacerCargueMasivoRunt('DESHACER_ULTIMO')">↩️ Deshacer Último Lote Sumado</button>
              <button type="button" class="btn btn-outline" style="border-color:#f97316; color:#fdba74; font-size:12px;" onclick="deshacerCargueMasivoRunt('RESTAR_8_TEORIA')">➖ Restar -8h Teoría (Seleccionados)</button>
              <button type="button" class="btn btn-danger" style="font-size:12px;" onclick="deshacerCargueMasivoRunt('RESTAURAR_14_A2_ORIGINAL')">↩️ Restaurar 14 Alumnos A2</button>
            </div>
          </details>
        </div>

        <!-- DRAWER 2: REGISTRO / EDICIÓN INDIVIDUAL (OCULTO POR DEFECTO; SE ABRE AL EDITAR FILA O CON EL BOTÓN) -->
        <div id="runtIndividualDrawer" class="tarifas-drawer" style="margin-bottom:14px; background:#0f172a; border-color:#3b82f6;">
          <div class="panel-title">
            <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
              <span>📝 Registrar / Actualizar Horas del Alumno</span>
              <span class="badge badge-warning" id="runtEditRowBadge">Nuevo registro</span>
            </div>
            <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11.5px;" onclick="toggleRuntDrawer('individual', false)">✖ Cerrar</button>
          </div>
          <input type="hidden" id="rn_fila" value="0" />
          <div class="form-grid-4">
            <div>
              <label class="field-label">Cédula Alumno *</label>
              <input type="text" id="rn_cedula" list="dlCedulasGlobal" autocomplete="off" placeholder="Ej: 1094278698" oninput="autocompletarFormularioRuntSheet('cedula')" />
            </div>
            <div>
              <label class="field-label">Nombre y Apellido *</label>
              <input type="text" id="rn_nombre" list="dlAlumnosGlobal" autocomplete="off" placeholder="Ej: ADRIAN MAURICIO RAMIREZ" oninput="autocompletarFormularioRuntSheet('nombre')" />
            </div>
            <div>
              <label class="field-label">Categoría *</label>
              <select id="rn_cat" onchange="ajustarMetasFormularioRunt()">
                <option value="A2">🏍️ A2 (25 Teo + 3 Tal + 15 Prác)</option>
                <option value="B1">🚗 B1 (25 Teo + 5 Tal + 20 Prác)</option>
                <option value="C1">🚕 C1 (30 Teo + 5 Tal + 30 Prác)</option>
                <option value="RECAT_C1">🔄 RAC. C1 (8 Teo + 0 Tal + 8 Prác)</option>
                <option value="A1">🏍️ A1 (25 Teo + 3 Tal + 8 Prác)</option>
              </select>
            </div>
            <div>
              <label class="field-label">Prioridad</label>
              <select id="rn_prioridad">
                <option value="">— Sin prioridad —</option>
                <option value="EN PRACTICA">🚨 EN PRACTICA</option>
                <option value="Termino">🔥 Termino (Listo Certificar)</option>
                <option value="revisado">🔍 revisado</option>
                <option value="Novedad">⚠️ Novedad</option>
              </select>
            </div>
            <div>
              <label class="field-label">📅 Fecha Matrícula (90d)</label>
              <input type="date" id="rn_fecha_mat" />
            </div>
            <div>
              <label class="field-label">⏳ Vence 90 Días</label>
              <input type="date" id="rn_vence_90" />
            </div>
            <div>
              <label class="field-label">🏛️ Fecha Registro RUNT (Col. G)</label>
              <div style="display:flex; gap:4px; align-items:center;">
                <input type="date" id="rn_fecha_reg_runt" style="flex:1;" />
                <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Ayer" onclick="document.getElementById('rn_fecha_reg_runt').value = obtenerIsoFechaOffsetRunt(-1)">Ayer</button>
                <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Hoy" onclick="document.getElementById('rn_fecha_reg_runt').value = obtenerIsoFechaOffsetRunt(0)">Hoy</button>
              </div>
            </div>
            <div>
              <label class="field-label">📘 Teoría</label>
              <div style="display:flex; gap:4px;">
                <input type="number" id="rn_teoria" value="25" min="0" max="40" style="flex:1;" />
                <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Sumar +4 clases teóricas" onclick="sumarHorasInputFormulario('rn_teoria', 4)">+4h</button>
                <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px; border-color:#38bdf8; color:#38bdf8;" title="Sumar +8 clases teóricas" onclick="sumarHorasInputFormulario('rn_teoria', 8)">+8h</button>
              </div>
            </div>
            <div>
              <label class="field-label">🔧 Taller</label>
              <div style="display:flex; gap:4px;">
                <input type="number" id="rn_taller" value="3" min="0" max="15" style="flex:1;" />
                <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Sumar +3 clases de taller" onclick="sumarHorasInputFormulario('rn_taller', 3)">+3h</button>
                <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px; border-color:#38bdf8; color:#38bdf8;" title="Sumar +5 clases de taller" onclick="sumarHorasInputFormulario('rn_taller', 5)">+5h</button>
              </div>
            </div>
            <div>
              <label class="field-label">🚗 Práctica</label>
              <div style="display:flex; gap:4px;">
                <input type="number" id="rn_practica" value="15" min="0" max="40" style="flex:1;" />
                <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:10.5px;" onclick="sumarHorasInputFormulario('rn_practica', 2)">+2h</button>
                <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:10.5px; border-color:#38bdf8; color:#38bdf8;" onclick="sumarHorasInputFormulario('rn_practica', 8)">+8h</button>
              </div>
            </div>
            <div>
              <label class="field-label">📅 Fecha de Cargue</label>
              <input type="date" id="rn_fecha_cargue" />
            </div>
            <div>
              <label class="field-label">📌 Etiqueta Diaria</label>
              <select id="rn_cargue_diario">
                <option value="">-- Sin etiqueta --</option>
                <option value="TEORIA">📘 TEORIA</option>
                <option value="TALLER">🔧 TALLER</option>
                <option value="PRACTICA">🚗 PRACTICA</option>
                <option value="COMPLETO">✅ COMPLETO</option>
              </select>
            </div>
            <div>
              <label class="field-label">👨‍🏫 Instructor</label>
              <input type="text" id="rn_instructor" list="dlInstructoresGlobal" autocomplete="off" placeholder="Nombre instructor" />
            </div>
            <div>
              <label class="field-label">🕒 Hora Registro</label>
              <input type="text" id="rn_hora_reg" autocomplete="off" placeholder="Ej: 14:30:00" />
            </div>
            <div>
              <label class="field-label">🏛️ Estado RUNT</label>
              <select id="rn_estado_runt">
                <option value="PENDIENTE RUNT">⚠️ PENDIENTE RUNT</option>
                <option value="CARGADO RUNT">✅ CARGADO RUNT</option>
              </select>
            </div>
            <div style="display:flex; gap:6px;">
              <button type="button" class="btn btn-primary" style="flex:1; justify-content:center;" onclick="guardarRegistroHojaRunt(false)">💾 Guardar</button>
              <button type="button" class="btn btn-success" style="flex:1; justify-content:center;" onclick="guardarRegistroHojaRunt(true)" title="Completa 100% y marca CARGADO RUNT">✅ 100% RUNT</button>
            </div>
          </div>
        </div>

        <!-- Menú Desplegable Único de Vistas RUNT + Buscador (Sin filas de botones recargados) -->
        <div class="table-toolbar" id="runtSheetTabsHeader" style="align-items:center; gap:10px; border-bottom:1px solid var(--card-border); padding-bottom:12px;">
          <div style="display:flex; gap:10px; align-items:center; flex-wrap:wrap; flex:1;">
            <div class="header-menu-wrap" id="runtVistasWrap">
              <button type="button" class="btn btn-primary" id="btnRuntVistaActual" onclick="toggleRuntVistasMenu(event)" style="min-width:250px; justify-content:space-between;">
                <span id="runtVistaActualLabel">📋 Todos Pendientes</span>
                <span style="display:inline-flex; align-items:center; gap:6px;">
                  <span class="badge" id="runtVistaActualCount">0</span>
                  <span style="font-size:11px; opacity:0.85;">▾</span>
                </span>
              </button>
              <div class="header-dropdown" id="runtVistasDropdown" style="left:0; right:auto; min-width:315px; max-height:430px; overflow-y:auto;">
                <div class="header-dropdown-section">🎯 Operación Diaria</div>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="PENDIENTES_PRACTICA" onclick="cambiarTabHojaRunt('PENDIENTES_PRACTICA', this)">
                  <span>📋 Todos Pendientes (Bot Primero)</span>
                  <span class="badge badge-warning" id="cnt_rn_pend">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="BOT_PRIORIDAD_PRACTICA" onclick="cambiarTabHojaRunt('BOT_PRIORIDAD_PRACTICA', this)">
                  <span>🤖 Prioridad Bot en Práctica (&lt;100%)</span>
                  <span class="badge badge-info" id="cnt_rn_bot_prio">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="TERMINARON_SIN_CARGUE" onclick="cambiarTabHojaRunt('TERMINARON_SIN_CARGUE', this)">
                  <span>🔥 Bot Terminaron (Listos RUNT)</span>
                  <span class="badge badge-danger" id="cnt_rn_term_sin">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="URGENTES_EN_PRACTICA" onclick="cambiarTabHojaRunt('URGENTES_EN_PRACTICA', this)">
                  <span>🚨 Bot en Práctica (En Curso)</span>
                  <span class="badge badge-info" id="cnt_rn_urg_prac">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="POR_VENCER_90" onclick="cambiarTabHojaRunt('POR_VENCER_90', this)">
                  <span>⏰ Vencidos / Por Vencer 90d</span>
                  <span class="badge badge-danger" id="cnt_rn_vence">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="CARGADOS_PRACTICA" onclick="cambiarTabHojaRunt('CARGADOS_PRACTICA', this)">
                  <span>✅ Ya Cargados RUNT</span>
                  <span class="badge badge-success" id="cnt_rn_cargados">0</span>
                </button>

                <div class="header-dropdown-divider"></div>
                <div class="header-dropdown-section">🚀 Cargue Masivo y Bot</div>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="MOTO_SIN_25_TEORIA" onclick="cambiarTabHojaRunt('MOTO_SIN_25_TEORIA', this)">
                  <span>🏍️ Moto A2 sin 25h Teoría</span>
                  <span class="badge badge-purple" id="cnt_rn_moto_teo">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="MOTO_SIN_3_TALLER" onclick="cambiarTabHojaRunt('MOTO_SIN_3_TALLER', this)">
                  <span>🔧 Moto A2 sin 3h Taller</span>
                  <span class="badge badge-purple" id="cnt_rn_moto_tal">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="CARRO_SIN_TEO_TAL" onclick="cambiarTabHojaRunt('CARRO_SIN_TEO_TAL', this)">
                  <span>🚗 Carro B1/C1 sin Teoría/Taller</span>
                  <span class="badge badge-info" id="cnt_rn_carro_tt">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="DESFASE_BOT" onclick="cambiarTabHojaRunt('DESFASE_BOT', this)">
                  <span>🔄 Con Horas Nuevas del Bot</span>
                  <span class="badge badge-info" id="cnt_rn_bot">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="TODOS_PRACTICA" onclick="cambiarTabHojaRunt('TODOS_PRACTICA', this)">
                  <span>📚 Histórico Completo</span>
                  <span class="badge" id="cnt_rn_todos">0</span>
                </button>

                <div class="header-dropdown-divider"></div>
                <div class="header-dropdown-section">📑 Otras Hojas de Google Sheets</div>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="TAB_NO_RUNT" onclick="cambiarTabHojaRunt('TAB_NO_RUNT', this)">
                  <span>🚫 Pestaña "No runt"</span>
                  <span class="badge badge-danger" id="cnt_rn_norunt">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="TAB_INICIO_PRACTICA" onclick="cambiarTabHojaRunt('TAB_INICIO_PRACTICA', this)">
                  <span>🕒 Pestaña "Inicio Practica"</span>
                  <span class="badge badge-purple" id="cnt_rn_horarios">0</span>
                </button>
                <button type="button" class="header-dropdown-item runt-vista-item" data-tab="TAB_CODIGOS_RUNT" onclick="cambiarTabHojaRunt('TAB_CODIGOS_RUNT', this)">
                  <span>🔢 Pestaña "Codigo de Runt"</span>
                  <span class="badge badge-info" id="cnt_rn_codigos">0</span>
                </button>
              </div>
            </div>
            <div class="header-menu-wrap" id="runtFiltrosWrap">
              <button type="button" class="btn btn-outline" id="btnRuntFiltrosMenu" onclick="toggleRuntFiltrosMenu(event)" style="border-color:#38bdf8; color:#bae6fd; white-space:nowrap;">
                <span>🎛️ Filtros</span>
                <span class="badge badge-info" id="runtFiltrosCountBadge" style="display:none;">0</span>
                <span style="font-size:11px; opacity:0.85;">▾</span>
              </button>
              <div class="header-dropdown" id="runtFiltrosDropdown" onclick="event.stopPropagation()" style="left:0; right:auto; width:min(580px, 92vw); max-height:76vh; overflow-y:auto; padding:14px; gap:10px;">
                <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; border-bottom:1px solid #1e2d4a; padding-bottom:8px;">
                  <span style="font-size:12.5px; font-weight:700; color:#e2e8f0;">🎛️ Filtros de Columnas RUNT</span>
                  <div style="display:flex; gap:6px; align-items:center;">
                    <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11px;" onclick="limpiarFiltrosColumnasRunt()">🧹 Limpiar</button>
                    <button type="button" class="btn btn-outline" style="padding:3px 8px; font-size:11px;" onclick="cerrarRuntFiltrosMenu()">✖</button>
                  </div>
                </div>

                <!-- Accesos Rápidos (Pendientes sin cargue / Ayer / Hoy + Tipo de Cargue) -->
                <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
                  <span style="font-size:11px; color:#94a3b8; font-weight:700;">Rápidos:</span>
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#ef4444; color:#fca5a5;" title="Pendientes RUNT sin fecha de cargue (equivale a PENDIENTE RUNT + Fecha Cargue Vacío)" onclick="aplicarFiltroRapidoRunt('PENDIENTES_SIN_CARGUE')">⚠️ Pend. sin cargue</button>
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#f59e0b; color:#fde68a;" onclick="aplicarFiltroRapidoRunt('CARGUE_AYER')">📅 Cargue Ayer</button>
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#10b981; color:#6ee7b7;" onclick="aplicarFiltroRapidoRunt('CARGUE_HOY')">📅 Cargue Hoy</button>
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#38bdf8; color:#bae6fd;" onclick="aplicarFiltroRapidoRunt('DIARIO_PRACTICA')">🚗 Práctica</button>
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#8b5cf6; color:#ddd6fe;" onclick="aplicarFiltroRapidoRunt('DIARIO_TEORIA')">📘 Teoría</button>
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#22d3ee; color:#a5f3fc;" onclick="aplicarFiltroRapidoRunt('DIARIO_TALLER')">🔧 Taller</button>
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#60a5fa; color:#bfdbfe;" title="Filtrar por Fecha Registro RUNT (Columna G) = Hoy" onclick="aplicarFiltroRapidoRunt('REG_RUNT_HOY')">🏛️ Reg. RUNT Hoy</button>
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#fbbf24; color:#fde68a;" title="Filtrar alumnos sin Fecha Registro RUNT (Columna G vacía)" onclick="aplicarFiltroRapidoRunt('SIN_REG_RUNT')">🏛️ Sin Reg. RUNT</button>
                </div>

                <!-- Grid Compacto de Filtros (Combinables + Actividad RUNT + Casillas estilo Sheets) -->
                <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(230px, 1fr)); gap:9px;">
                  <div>
                    <label class="field-label">🏛️ Actividad RUNT (Pendiente / Cargado)</label>
                    <select id="rf_actividad" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todos (Pendientes y Cargados)</option>
                      <option value="PENDIENTE RUNT">⚠️ Solo PENDIENTE RUNT</option>
                      <option value="CARGADO RUNT">✅ Solo CARGADO RUNT</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">🏍️ Categoría <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('categoria', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Múltiple)</a></label>
                    <select id="rf_categoria" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todas las categorías</option>
                      <option value="A1">A1 (Moto)</option>
                      <option value="A2">A2 (Moto)</option>
                      <option value="B1">B1 (Carro Particular)</option>
                      <option value="C1">C1 (Servicio Público)</option>
                      <option value="RECAT_C1">RECAT_C1</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">🔥 Prioridad <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('prioridad', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Múltiple)</a></label>
                    <select id="rf_prioridad" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todas las prioridades</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">📅 Fecha Cargue <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('fecha_cargue', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Valores / Vacío)</a></label>
                    <div style="display:flex; gap:4px; align-items:center;">
                      <input type="date" id="rf_fecha_cargue" onchange="aplicarFiltrosColumnasRunt()" style="flex:1; padding:6px 8px;" />
                      <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Ayer" onclick="setFechaCargueFiltroRunt(-1)">Ayer</button>
                      <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Hoy" onclick="setFechaCargueFiltroRunt(0)">Hoy</button>
                      <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Solo Vacío (sin fecha cargue)" onclick="setFechaCargueFiltroRunt('SIN')">Vacío</button>
                    </div>
                  </div>
                  <div>
                    <label class="field-label">📌 Cargue Diario <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('cargue_diario', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Múltiple)</a></label>
                    <select id="rf_cargue_diario" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todos</option>
                      <option value="PRACTICA">🚗 PRACTICA</option>
                      <option value="TEORIA">📘 TEORIA</option>
                      <option value="TALLER">🔧 TALLER</option>
                      <option value="COMPLETO">✅ COMPLETO</option>
                      <option value="__SIN__">— (Vacío) —</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">🚦 Vigente / Vencido</label>
                    <select id="rf_vigencia" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todos los estados</option>
                      <option value="VIGENTE">✅ Vigente</option>
                      <option value="POR_VENCER">⚠️ Por Vencer</option>
                      <option value="VENCIDO">❌ Vencido</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">⏳ Vence 90 Días <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('vence_90_dias', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Valores)</a></label>
                    <input type="text" id="rf_vence_90" placeholder="Ej: 2026-12 o 2026-12-15" oninput="aplicarFiltrosColumnasRunt()" />
                  </div>
                  <div>
                    <label class="field-label">🗓️ Fecha Matrícula <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('fecha_matricula', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Valores)</a></label>
                    <input type="text" id="rf_fecha_mat" placeholder="Ej: 2026-11 o 2026-11-24" oninput="aplicarFiltrosColumnasRunt()" />
                  </div>
                  <div>
                    <label class="field-label">🏛️ Fecha Registro RUNT (Col. G) <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('fecha_registro_runt', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Valores / Vacío)</a></label>
                    <div style="display:flex; gap:4px; align-items:center;">
                      <input type="text" id="rf_fecha_reg" placeholder="Ej: 2026-11 o 2026-11-26" oninput="aplicarFiltrosColumnasRunt()" style="flex:1;" />
                      <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Ayer" onclick="setFechaRegRuntFiltro(-1)">Ayer</button>
                      <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Hoy" onclick="setFechaRegRuntFiltro(0)">Hoy</button>
                      <button type="button" class="btn btn-outline" style="padding:4px 6px; font-size:10.5px;" title="Solo Vacío (sin Fecha Registro RUNT)" onclick="setFechaRegRuntFiltro('SIN')">Vacío</button>
                    </div>
                  </div>
                  <div>
                    <label class="field-label">📘 Teoría <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('teoria', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Horas)</a></label>
                    <select id="rf_teoria" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todas</option>
                      <option value="COMPLETA">✅ Completa (100%)</option>
                      <option value="INCOMPLETA">⚠️ Incompleta (Faltan horas)</option>
                      <option value="CERO">🔴 En 0h</option>
                      <option value="CON_HORAS">🔵 Con horas (&gt; 0h)</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">🔧 Taller <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('taller', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Horas)</a></label>
                    <select id="rf_taller" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todos</option>
                      <option value="COMPLETO">✅ Completo (100%)</option>
                      <option value="INCOMPLETO">⚠️ Incompleto (Faltan horas)</option>
                      <option value="CERO">🔴 En 0h</option>
                      <option value="CON_HORAS">🔵 Con horas (&gt; 0h)</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">🚗 Práctica <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('practica', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Horas)</a></label>
                    <select id="rf_practica" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todas</option>
                      <option value="COMPLETA">✅ Completa (100%)</option>
                      <option value="INCOMPLETA">⚠️ Incompleta (Faltan horas)</option>
                      <option value="CON_BOT">🤖 Con horas Bot por subir</option>
                      <option value="CERO">🔴 En 0h</option>
                      <option value="CON_HORAS">🔵 Con horas (&gt; 0h)</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">📊 Clases Cargadas <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('clases_cargadas', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Valores)</a></label>
                    <select id="rf_clases_cargadas" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todas</option>
                      <option value="COMPLETO_100">✅ 100% Completas</option>
                      <option value="PARCIAL">🟡 Parcial (1% a 99%)</option>
                      <option value="CERO">🔴 Sin cargue (0h)</option>
                      <option value="MIN_25">📈 25+ clases cargadas</option>
                      <option value="MIN_40">📈 40+ clases cargadas</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">👨‍🏫 Instructor <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('instructor', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Múltiple)</a></label>
                    <select id="rf_instructor" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todos los instructores</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">🕒 Hora Registro <a href="#" onclick="event.preventDefault(); abrirPopoverColumnaRunt('hora_registro', this)" style="color:#60a5fa; font-size:10.5px; margin-left:4px;">(☑️ Múltiple)</a></label>
                    <select id="rf_hora_reg" onchange="aplicarFiltrosColumnasRunt()">
                      <option value="">Todas las horas</option>
                    </select>
                  </div>
                </div>

                <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; border-top:1px solid #1e2d4a; padding-top:10px;">
                  <span id="runtFiltrosPreviewCount" style="font-size:12px; color:#93c5fd; font-weight:600;"></span>
                  <div style="display:flex; gap:6px;">
                    <button type="button" class="btn btn-outline" style="padding:6px 11px; font-size:12px;" onclick="limpiarFiltrosColumnasRunt()">🧹 Limpiar todo</button>
                    <button type="button" class="btn btn-primary" style="padding:6px 14px; font-size:12px;" onclick="cerrarRuntFiltrosMenu()">✅ Listo</button>
                  </div>
                </div>
              </div>
            </div>
            <input type="search" id="searchRuntSheetInput" autocomplete="off" placeholder="🔎 Buscar alumno por nombre, cédula, categoría o estado..." oninput="renderizarTablaHojaRunt()" style="max-width:340px; flex:1;" />
          </div>
          <span id="runtSheetCountInfo" style="font-size:12.5px; color:var(--muted);">Haz clic en <b>✏️</b> para editar o en <b>✅</b> para marcar cargado</span>
        </div>

        <!-- Barra de chips de filtros activos (oculto cuando no hay filtros aplicados) -->
        <div id="runtActiveFiltersBar" style="display:none; flex-wrap:wrap; gap:6px; align-items:center; margin-bottom:10px;"></div>

        <!-- Barra Contextual de Suma Rápida para Alumnos Marcados con ☑️ (Aparece solo cuando hay 1+ alumnos marcados) -->
        <div id="runtSeleccionBar" style="display:none; flex-wrap:wrap; gap:8px; align-items:center; justify-content:space-between; margin-bottom:10px; padding:10px 14px; border-radius:10px; background:linear-gradient(135deg, rgba(16,185,129,0.16), rgba(37,99,235,0.16)); border:1px solid #10b981;">
          <div style="display:flex; flex-wrap:wrap; gap:8px; align-items:center;">
            <span class="badge badge-success" id="runtSelCountBadge" style="font-size:12px; padding:5px 10px;">☑️ 0 seleccionados</span>
            <select id="rn_sel_tipo" onchange="actualizarBarraSeleccionRunt()" style="width:auto; padding:6px 10px; font-weight:700; border-color:#3b82f6;">
              <option value="TEORIA" selected>📘 Teoría</option>
              <option value="TALLER">🔧 Taller</option>
              <option value="PRACTICA">🚗 Práctica</option>
            </select>
            <div style="display:flex; align-items:center; gap:4px;">
              <span style="font-size:12px; color:#cbd5e1; font-weight:700;">Sumar +</span>
              <input type="number" id="rn_sel_horas" value="8" min="1" max="30" oninput="actualizarBarraSeleccionRunt()" style="width:62px; padding:6px 8px; text-align:center; font-weight:800; border-color:#10b981; color:#6ee7b7;" />
              <span style="font-size:11.5px; color:#94a3b8;">h</span>
              <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:11px;" onclick="setHorasSeleccionRunt(2)">+2</button>
              <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:11px;" onclick="setHorasSeleccionRunt(3)">+3</button>
              <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:11px;" onclick="setHorasSeleccionRunt(5)">+5</button>
              <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:11px; border-color:#38bdf8; color:#38bdf8;" onclick="setHorasSeleccionRunt(8)">+8</button>
            </div>
            <div style="display:flex; align-items:center; gap:4px;">
              <input type="date" id="rn_sel_fecha" style="width:auto; padding:5px 8px; font-size:12px;" />
              <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:10.5px;" onclick="setFechaSeleccionRunt(-1)">Ayer</button>
              <button type="button" class="btn btn-outline" style="padding:4px 7px; font-size:10.5px;" onclick="setFechaSeleccionRunt(0)">Hoy</button>
            </div>
          </div>
          <div style="display:flex; flex-wrap:wrap; gap:6px; align-items:center;">
            <button type="button" class="btn btn-success" id="btnSumarSeleccionRunt" style="padding:7px 14px; font-size:12.5px; font-weight:700;" onclick="ejecutarSumaSeleccionadosRunt()">➕ Sumar +8h Teoría</button>
            <button type="button" class="btn btn-outline" id="btnFijarRegRuntSeleccion" style="padding:6px 10px; font-size:12px; border-color:#38bdf8; color:#bae6fd;" title="Registrar o actualizar la Fecha Registro RUNT (Columna G) con la fecha seleccionada para los alumnos marcados" onclick="ejecutarFijarFechaRegRuntSeleccionados()">🏛️ Fijar Reg. RUNT</button>
            <button type="button" class="btn btn-outline" style="padding:6px 10px; font-size:12px; border-color:#fde047; color:#fde047;" onclick="copiarCedulasFiltroActualRunt()">📋 Copiar Cédulas</button>
            <button type="button" class="btn btn-outline" style="padding:6px 9px; font-size:11.5px;" onclick="limpiarSeleccionRunt()" title="Desmarcar alumnos">✖</button>
          </div>
        </div>

        <!-- Popover Flotante de Filtro por Columna Estilo Google Sheets (Casillas + Vacío + Ordenar) -->
        <div id="runtSheetsColPopover" class="sheets-col-popover" onclick="event.stopPropagation()">
          <div style="display:flex; justify-content:space-between; align-items:center; gap:6px; border-bottom:1px solid #1e2d4a; padding-bottom:6px;">
            <span id="runtColPopTitle" style="font-size:12.5px; font-weight:700; color:#fff;">Filtrar columna</span>
            <button type="button" class="btn btn-outline" style="padding:2px 7px; font-size:11px;" onclick="cerrarPopoverColumnaRunt()">✖</button>
          </div>
          <div style="display:flex; gap:6px;">
            <button type="button" class="btn btn-outline" style="flex:1; justify-content:center; padding:5px 8px; font-size:11.5px;" onclick="ordenarColumnaRunt('asc')">↑ A → Z</button>
            <button type="button" class="btn btn-outline" style="flex:1; justify-content:center; padding:5px 8px; font-size:11.5px;" onclick="ordenarColumnaRunt('desc')">↓ Z → A</button>
          </div>
          <div style="display:flex; justify-content:space-between; align-items:center; font-size:11.5px; color:#93c5fd;">
            <div>
              <a href="#" onclick="event.preventDefault(); marcarTodosPopoverColumnaRunt(true)" style="color:#60a5fa; text-decoration:none; font-weight:600;">Seleccionar todo</a>
              <span style="color:#475569; margin:0 4px;">•</span>
              <a href="#" onclick="event.preventDefault(); marcarTodosPopoverColumnaRunt(false)" style="color:#f87171; text-decoration:none; font-weight:600;">Borrar</a>
            </div>
            <span id="runtColPopCount" style="color:#94a3b8; font-size:11px;"></span>
          </div>
          <input type="search" id="runtColPopSearch" autocomplete="off" placeholder="🔎 Buscar valor..." oninput="filtrarListaPopoverColumnaRunt()" style="padding:6px 9px; font-size:12px;" />
          <div id="runtColPopList" class="sheets-col-list"></div>
          <div style="display:flex; justify-content:flex-end; gap:6px; border-top:1px solid #1e2d4a; padding-top:8px;">
            <button type="button" class="btn btn-outline" style="padding:5px 11px; font-size:12px;" onclick="cerrarPopoverColumnaRunt()">Cancelar</button>
            <button type="button" class="btn btn-success" style="padding:5px 14px; font-size:12px;" onclick="aceptarPopoverColumnaRunt()">✅ Aceptar</button>
          </div>
        </div>

        <div class="table-wrap">
          <table>
            <thead id="runtSheetThead"></thead>
            <tbody id="runtSheetTbody"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 3: LIQUIDACIÓN / NÓMINA Y HORARIOS DE INSTRUCTORES               -->
    <!-- ======================================================================= -->
    <div id="mod_nomina" class="mod-section">
      <div class="kpi-grid" id="kpiNominaGrid"></div>

      <div class="panel" style="margin-bottom:18px;">
        <div class="panel-title">
          <span>👨‍🏫 Filtros de Liquidación de Instructores y Validación de Horario de Envío (Min 18-28 / Min 40-50)</span>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <select id="nom_periodo" onchange="cargarBotOverview()" style="width:auto;">
              <option value="mes">📅 Este Mes</option>
              <option value="dia">📅 Hoy</option>
              <option value="ayer">📅 Ayer</option>
              <option value="semana">📅 Esta Semana</option>
              <option value="semana_ant">📅 Semana Anterior</option>
              <option value="mes_ant">📅 Mes Anterior</option>
              <option value="anio">📅 Este Año</option>
              <option value="todo">📚 Todo el Histórico</option>
            </select>
            <select id="nom_instructor" onchange="cargarBotOverview()" style="width:auto;">
              <option value="TODOS">👥 Todos los Instructores</option>
            </select>
            <button type="button" class="btn btn-danger" onclick="descargarPdfNomina()">📄 Descargar PDF Oficial de Nómina / Liquidación</button>
          </div>
        </div>

        <div class="table-wrap" style="max-height:290px; margin-bottom:16px;">
          <table>
            <thead>
              <tr>
                <th>Instructor</th>
                <th>Sesiones Registradas</th>
                <th>Total Clases (Horas)</th>
                <th>✅ A Tiempo (En Horario)</th>
                <th>⚠️ Fuera de Horario</th>
                <th>Desglose por Categoría</th>
                <th>Acción PDF Individual</th>
              </tr>
            </thead>
            <tbody id="nominaResumenTbody"></tbody>
          </table>
        </div>

        <div class="panel-title" style="margin-top:10px;">
          <span>📋 Detalle de Clases Dictadas y Validación de Minuto de Envío</span>
          <input type="search" id="searchNominaInput" autocomplete="off" placeholder="🔎 Filtrar por instructor, alumno, categoría o validación..." oninput="renderizarModuloNomina()" style="max-width: 360px;" />
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Fecha</th>
                <th>Hora Envío</th>
                <th>Instructor</th>
                <th>Cédula Alumno</th>
                <th>Alumno</th>
                <th>Cat.</th>
                <th>Clases Marcadas</th>
                <th>N° Horas</th>
                <th>Validación Horario</th>
                <th>Detalle Minuto</th>
              </tr>
            </thead>
            <tbody id="nominaDetalleTbody"></tbody>
          </table>
        </div>
      </div>

      <div class="panel">
        <div class="panel-title">
          <span>📸 Cierres de Jornada Diarios (Foto de Agenda / Programación Enviada al Bot)</span>
          <span class="badge badge-purple" id="cntCierresBadge">0 cierres</span>
        </div>
        <div class="table-wrap" style="max-height:260px;">
          <table>
            <thead>
              <tr>
                <th>Fecha</th>
                <th>Hora</th>
                <th>Instructor</th>
                <th>Estado Cierre</th>
                <th>Evidencia / Enlace Drive</th>
              </tr>
            </thead>
            <tbody id="cierresTbody"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 4: CONTROL DE INASISTENCIAS Y RECAUDO DE MULTAS                  -->
    <!-- ======================================================================= -->
    <div id="mod_inasistencias" class="mod-section">
      <div class="kpi-grid" id="kpiInasGrid"></div>

      <div class="panel" style="margin-bottom:18px;">
        <div class="panel-title">
          <span>➕ Registrar o Actualizar Inasistencia de Alumno (Sincronizado con Google Sheets y Bot)</span>
          <span class="badge badge-warning">Hoja: Inasistencias</span>
        </div>
        <p style="font-size:11.5px; color:#fde68a; margin-bottom:8px;">
          💡 Al escribir el <b>Nombre del Alumno</b>, el sistema busca automáticamente sus inasistencias en la tabla de abajo para que puedas actualizar su medio de pago (💵 Efectivo / 🏦 Transf. / ⏳ Pendiente) con 1 clic, o registrar una nueva inasistencia.
        </p>
        <div class="form-grid-4">
          <div>
            <label class="field-label">Fecha Programada *</label>
            <input type="text" id="in_fecha" autocomplete="off" placeholder="DD/MM/YYYY" />
          </div>
          <div>
            <label class="field-label">Nombre Completo del Alumno *</label>
            <input type="text" id="in_alumno" list="dlAlumnosGlobal" autocomplete="off" placeholder="Escribe para buscar o registrar (Ej: Nicolás Vera)" oninput="autocompletarYFiltrarInasistencia(this.value)" />
          </div>
          <div>
            <label class="field-label">Categoría *</label>
            <select id="in_cat">
              <option value="B1">🚗 B1 Carro</option>
              <option value="C1">🚕 C1 Público</option>
              <option value="A2">🏍️ A2 Moto</option>
              <option value="A1">🏍️ A1 Moto</option>
            </select>
          </div>
          <div>
            <label class="field-label">Hora de Clase *</label>
            <input type="text" id="in_hora" autocomplete="off" placeholder="Ej: 6:00 a 8:00 AM" value="6:00 a 8:00 AM" />
          </div>
          <div>
            <label class="field-label">Instructor Asignado *</label>
            <input type="text" id="in_instructor" list="dlInstructoresGlobal" autocomplete="off" placeholder="Ej: ALDEMAR / HECTOR" />
          </div>
          <div>
            <label class="field-label">Estado / Medio de Pago *</label>
            <select id="in_estado">
              <option value="Pendiente Pago">⏳ Pendiente Pago</option>
              <option value="Cancelo Efectivo">💵 Cancelo Efectivo</option>
              <option value="Cancelo Trasferencia">🏦 Cancelo Trasferencia</option>
            </select>
          </div>
          <div style="display:flex; gap:6px; grid-column: span 2;">
            <button type="button" class="btn btn-primary" style="flex:1; justify-content:center;" onclick="registrarInasistenciaWeb()">💾 Registrar Nueva Inasistencia</button>
            <button type="button" class="btn btn-success" style="flex:1; justify-content:center;" onclick="actualizarPagoAlumnoSeleccionadoInas()" title="Actualiza el estado de pago de la inasistencia encontrada del alumno">🔄 Actualizar Estado de Pago de Este Alumno</button>
          </div>
        </div>
        <div id="inasToast" class="status-toast"></div>
      </div>

      <div class="panel">
        <div class="panel-title">
          <span>🚫 Historial Oficial de Inasistencias y Control de Pagos</span>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <select id="inas_periodo" onchange="cargarBotOverview()" style="width:auto;">
              <option value="todo">📚 Todo el Histórico</option>
              <option value="mes">📅 Este Mes</option>
              <option value="semana">📅 Esta Semana</option>
              <option value="dia">📅 Hoy</option>
              <option value="ayer">📅 Ayer</option>
              <option value="mes_ant">📅 Mes Anterior</option>
              <option value="anio">📅 Este Año</option>
            </select>
            <select id="inas_estado_filtro" onchange="cargarBotOverview()" style="width:auto;">
              <option value="TODOS">Todos los Estados</option>
              <option value="PENDIENTE">⏳ Solo Pendiente Pago</option>
              <option value="PAGADO">✅ Solo Pagadas (Efectivo / Transf.)</option>
            </select>
            <button type="button" class="btn btn-danger" onclick="descargarPdfInasistenciasGeneral()">📄 Descargar PDF Consolidado Inasistencias</button>
          </div>
        </div>

        <div class="table-toolbar">
          <input type="search" id="searchInasInput" autocomplete="off" placeholder="🔎 Buscar inasistencia por alumno, instructor, fecha o estado..." oninput="renderizarModuloInasistencias()" style="max-width: 440px;" />
          <span id="inasCountInfo" style="font-size:12.5px; color:var(--muted);">Haz clic en 💵 Efectivo / 🏦 Transf. para actualizar el pago en vivo</span>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>#</th>
                <th>Fecha</th>
                <th>Alumno</th>
                <th>Cat.</th>
                <th>Horario</th>
                <th>Instructor</th>
                <th>Estado de Pago</th>
                <th>Actualizar Pago (1 Clic)</th>
                <th>PDF Individual</th>
              </tr>
            </thead>
            <tbody id="inasTbody"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 5: MANTENIMIENTOS Y FLOTA VEHICULAR PESV (FORMATO SISI-F2-08)    -->
    <!-- ======================================================================= -->
    <div id="mod_pesv" class="mod-section">
      <div class="kpi-grid" id="kpiPesvGrid"></div>

      <div class="control-bar">
        <div class="panel">
          <div class="panel-title">
            <span>🔧 Registrar Nuevo Mantenimiento Vehicular (Formato Oficial SISI-F2-08)</span>
            <span class="badge badge-success">Hoja: Mantenimientos</span>
          </div>
          <div class="form-grid-4">
            <div>
              <label class="field-label">Placa del Vehículo *</label>
              <select id="mt_placa"></select>
            </div>
            <div>
              <label class="field-label">Tipo Mantenimiento *</label>
              <select id="mt_tipo">
                <option value="PREVENTIVO">🟢 PREVENTIVO</option>
                <option value="CORRECTIVO">🟠 CORRECTIVO</option>
              </select>
            </div>
            <div>
              <label class="field-label">Kilometraje Actual *</label>
              <input type="text" id="mt_km" placeholder="Ej: 161500" />
            </div>
            <div>
              <label class="field-label">Taller / Proveedor *</label>
              <input type="text" id="mt_taller" placeholder="Ej: TALLER / MONTALLANTAS" />
            </div>
            <div>
              <label class="field-label">Mecánico / Técnico *</label>
              <input type="text" id="mt_mecanico" placeholder="Ej: HECTOR / JAIRO" />
            </div>
            <div style="grid-column: span 2;">
              <label class="field-label">Actividad Realizada / Repuestos *</label>
              <input type="text" id="mt_actividad" placeholder="Ej: CAMBIO DE ACEITE Y FILTROS / REVISION FRENOS" />
            </div>
            <div>
              <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="registrarMantenimientoWeb()">💾 Guardar Mantenimiento</button>
            </div>
          </div>
          <div id="mtToast" class="status-toast"></div>
        </div>

        <div class="panel">
          <div class="panel-title">
            <span>🚘 Gestión de Flota Activa PESV</span>
            <span class="badge badge-info">Hoja: Vehiculos_PESV</span>
          </div>
          <div class="form-grid-4" style="margin-bottom:10px;">
            <div>
              <label class="field-label">Placa *</label>
              <input type="text" id="vh_placa" placeholder="Ej: ABC123" />
            </div>
            <div>
              <label class="field-label">Tipo (CARRO / MOTO)</label>
              <select id="vh_tipo">
                <option value="CARRO">🚗 CARRO</option>
                <option value="MOTO">🏍️ MOTO</option>
              </select>
            </div>
            <div>
              <label class="field-label">Cat. (B1/C1/A2)</label>
              <input type="text" id="vh_cat" value="B1" />
            </div>
            <div>
              <label class="field-label">Marca / Línea</label>
              <input type="text" id="vh_marca" placeholder="RENAULT / AKT" />
            </div>
          </div>
          <button type="button" class="btn btn-success" style="width:100%; justify-content:center;" onclick="agregarVehiculoWeb()">➕ Agregar / Reactivar Vehículo en Flota</button>
          <div id="vhToast" class="status-toast"></div>
          <div id="flotaChipsWrap" style="margin-top:10px; display:flex; flex-wrap:wrap; gap:6px;"></div>
        </div>
      </div>

      <div class="panel">
        <div class="panel-title">
          <span>📋 Bitácora Oficial de Mantenimientos Preventivos y Correctivos (SISI-F2-08 Firmado)</span>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <select id="pesv_periodo" onchange="cargarBotOverview()" style="width:auto;">
              <option value="todo">📚 Todo el Histórico (2026)</option>
              <option value="mes">📅 Este Mes</option>
              <option value="mes_ant">📅 Mes Anterior</option>
              <option value="semana">📅 Esta Semana</option>
              <option value="anio">📅 Este Año</option>
              <option value="mes_01">Enero 2026</option>
              <option value="mes_02">Febrero 2026</option>
              <option value="mes_03">Marzo 2026</option>
              <option value="mes_04">Abril 2026</option>
              <option value="mes_05">Mayo 2026</option>
              <option value="mes_06">Junio 2026</option>
              <option value="mes_07">Julio 2026</option>
              <option value="mes_08">Agosto 2026</option>
              <option value="mes_09">Septiembre 2026</option>
              <option value="mes_10">Octubre 2026</option>
              <option value="mes_11">Noviembre 2026</option>
              <option value="mes_12">Diciembre 2026</option>
            </select>
            <select id="pesv_placa_filtro" onchange="cargarBotOverview()" style="width:auto;">
              <option value="TODAS">🚘 Todas las Placas</option>
            </select>
            <button type="button" class="btn btn-danger" onclick="descargarPdfPesv()">📄 Descargar Formato Oficial SISI-F2-08 (Con Firmas)</button>
          </div>
        </div>

        <div class="table-toolbar">
          <input type="search" id="searchPesvInput" autocomplete="off" placeholder="🔎 Filtrar por placa, taller, mecánico, actividad o tipo..." oninput="renderizarModuloPesv()" style="max-width: 440px;" />
          <span id="pesvCountInfo" style="font-size:12.5px; color:var(--muted);">Firmado digitalmente por SEGUNDO MURILLO (Rep. Legal) y MARLY ALFONSO (Líder PESV)</span>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>ID</th>
                <th>Fecha</th>
                <th>Placa</th>
                <th>Tipo Vehículo</th>
                <th>Tipo Mantenimiento</th>
                <th>Kilometraje</th>
                <th>Actividad Realizada / Intervención</th>
                <th>Taller / Proveedor</th>
                <th>Mecánico</th>
                <th>PDF Placa</th>
              </tr>
            </thead>
            <tbody id="pesvTbody"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 6: ROBOT GESTOR DE ARCHIVOS Y DESPACHO (TELEGRAM + WHATSAPP)     -->
    <!-- ======================================================================= -->
    <div id="mod_robot" class="mod-section">
      <div class="kpi-grid" id="kpiRobotGrid">
        <div class="kpi-card">
          <div class="kpi-label">Estado del Robot Clasificador</div>
          <div class="kpi-value" style="color:#34d399;">🟢 Activo 24/7</div>
          <div class="kpi-sub">Clasificación por extensión y fecha (`YYYY-MM`)</div>
        </div>
        <div class="kpi-card purple">
          <div class="kpi-label">Conector Telegram Bot API</div>
          <div class="kpi-value" style="color:#c4b5fd;">✈️ Listo</div>
          <div class="kpi-sub">Envío directo de PDFs, Excels y Alertas</div>
        </div>
        <div class="kpi-card success">
          <div class="kpi-label">Conector WhatsApp (API + Web)</div>
          <div class="kpi-value" style="color:#6ee7b7;">📲 Multicanal</div>
          <div class="kpi-sub">Cloud API / Evolution API + Enlace Directo</div>
        </div>
        <div class="kpi-card orange">
          <div class="kpi-label">Archivos Procesados y Despachados</div>
          <div class="kpi-value" id="robotTotalFiles" style="color:#fdba74;">0 Archivos</div>
          <div class="kpi-sub">Documentos PDF, Reportes Excel y Evidencias</div>
        </div>
      </div>

      <div class="control-bar">
        <div class="panel">
          <div class="panel-title">
            <span>🚀 1. Despachador Automático de Formatos Oficiales CEA (Telegram + WhatsApp)</span>
            <span class="badge badge-info">Envío Instantáneo</span>
          </div>
          <div class="form-grid-4">
            <div style="grid-column: span 2;">
              <label class="field-label">Seleccionar Reporte Oficial a Generar y Enviar *</label>
              <select id="rb_tipo_reporte">
                <option value="cartera_pdf">📄 Informe Ejecutivo de Auditoría de Cartera (.pdf)</option>
                <option value="cartera_excel">📊 Base Auditada Multi-Pestaña de Cartera (.xlsx)</option>
                <option value="alumno_f59">🎓 Ficha Oficial de Clases de Alumno (F-59 a F-62 .pdf)</option>
                <option value="nomina_pdf">👨‍🏫 Liquidación de Nómina de Instructores (.pdf)</option>
                <option value="inasistencias_pdf">🚫 Reporte Consolidado de Inasistencias (.pdf)</option>
                <option value="pesv_pdf">🔧 Formato Oficial Mantenimientos PESV SISI-F2-08 (.pdf)</option>
              </select>
            </div>
            <div style="grid-column: span 2;">
              <label class="field-label">Cédula / Nombre Alumno o Placa (Si aplica)</label>
              <input type="text" id="rb_criterio" list="listaAlumnosRobot" placeholder="Ej: 1098800332 o nombre del alumno / instructor" />
              <datalist id="listaAlumnosRobot"></datalist>
            </div>
            <div>
              <label class="field-label">✈️ Chat ID Telegram Destino</label>
              <input type="text" id="rb_tg_chat" value="1567561963" placeholder="Ej: 1567561963" />
            </div>
            <div>
              <label class="field-label">📲 Teléfono WhatsApp (Ej: 3155680575)</label>
              <input type="text" id="rb_wa_phone" value="3155680575" placeholder="Ej: 3155680575" />
            </div>
            <div>
              <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="despacharReporteRobot('TELEGRAM')">✈️ Enviar PDF/Excel a Telegram</button>
            </div>
            <div>
              <button type="button" class="btn btn-success" style="width:100%; justify-content:center;" onclick="despacharReporteRobot('WHATSAPP')">📲 Enviar a WhatsApp</button>
            </div>
          </div>
          <div id="robotDispatchToast" class="status-toast"></div>
        </div>

        <div class="panel">
          <div class="panel-title">
            <span>📂 2. Bandeja Web del Vigilante / Clasificador de Archivos</span>
            <a href="/api/bot/download_robot_script" class="btn btn-outline" style="padding:4px 10px; font-size:11.5px;">📥 Descargar robot_gestor_cea.py (PC)</a>
          </div>
          <p style="font-size:12px; color:#cbd5e1; margin-bottom:10px;">
            Sube cualquier archivo (`.pdf`, `.xlsx`, `.jpg`, `.png`) para clasificarlo automáticamente en <code>Archivo_Procesado/&lt;Tipo&gt;/&lt;YYYY-MM&gt;/</code> y despacharlo en vivo a Telegram / WhatsApp:
          </p>
          <form id="robotUploadForm">
            <div class="form-grid-4">
              <div style="grid-column: span 2;">
                <label class="field-label">Archivo a clasificar y archivar *</label>
                <input type="file" id="rb_file_input" accept=".pdf,.xlsx,.xls,.csv,.jpg,.jpeg,.png" required />
              </div>
              <div>
                <label class="field-label">Acción de Despacho</label>
                <select id="rb_auto_tg">
                  <option value="TELEGRAM">✈️ Clasificar + Enviar a Telegram</option>
                  <option value="WHATSAPP">📲 Clasificar + Enviar a WhatsApp</option>
                  <option value="AMBOS">🚀 Clasificar + Enviar a Telegram y WhatsApp</option>
                  <option value="SOLO_CLASIFICAR">📂 Solo clasificar y archivar</option>
                </select>
              </div>
              <div>
                <button type="submit" class="btn btn-primary" style="width:100%; justify-content:center;">🤖 Clasificar y Despachar</button>
              </div>
            </div>
          </form>
          <div id="robotUploadToast" class="status-toast"></div>
        </div>
      </div>

      <div class="panel" style="margin-bottom:18px; border-color:#3b82f6;">
        <div class="panel-title">
          <span>⚙️ Configuración de Telegram Bot + Pasarela WhatsApp API (Cloud API / Evolution API / WAHA)</span>
          <span class="badge badge-purple">Conecta aquí tu Token de Telegram para envío directo de PDFs</span>
        </div>
        <div class="form-grid-4">
          <div>
            <label class="field-label">🤖 Token del Bot de Telegram (`TELEGRAM_TOKEN`) *</label>
            <input type="password" id="cfg_tg_token" placeholder="Pega aquí tu token de BotFather..." />
          </div>
          <div>
            <label class="field-label">✈️ Chat ID Telegram Predeterminado</label>
            <input type="text" id="cfg_tg_chat" value="1567561963" placeholder="Ej: 1567561963" />
          </div>
          <div>
            <label class="field-label">📲 URL WhatsApp API (Opcional)</label>
            <input type="text" id="cfg_wa_url" placeholder="https://api.tudominio.com/message/sendMedia/..." />
          </div>
          <div>
            <label class="field-label">🔑 Token / API Key (WhatsApp o Telegram)</label>
            <div style="display:flex; gap:6px;">
              <input type="password" id="cfg_wa_token" placeholder="Token API" />
              <button type="button" class="btn btn-primary" style="white-space:nowrap;" onclick="guardarConfigRobot()">💾 Guardar</button>
            </div>
          </div>
        </div>
        <div id="robotCfgToast" class="status-toast"></div>
      </div>

      <div class="panel">
        <div class="panel-title">
          <span>📋 Bitácora en Tiempo Real de Archivos Clasificados y Despachados por el Robot</span>
          <button type="button" class="btn btn-outline" onclick="cargarBitacoraRobot()">🔄 Actualizar Bitácora</button>
        </div>
        <div class="table-wrap" style="max-height:360px;">
          <table>
            <thead>
              <tr>
                <th>Fecha / Hora</th>
                <th>Archivo</th>
                <th>Carpeta Clasificada (`REGLAS_CARPETAS`)</th>
                <th>Canal de Despacho</th>
                <th>Destinatario</th>
                <th>Resultado</th>
              </tr>
            </thead>
            <tbody id="robotLogTbody">
              <tr><td colspan="6" style="text-align:center; color:var(--muted);">Listo para clasificar y despachar documentos.</td></tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 7: BOT DE AGENDA, GOOGLE CALENDAR Y BAÚL DIGITAL INTEGRADO        -->
    <!-- ======================================================================= -->
    <div id="mod_agenda" class="mod-section">
      <!-- Franja de Conexión en 1 Clic: Bot de Telegram + Google Calendar (token.json) -->
      <div class="panel" style="margin-bottom:16px; border-color:#3b82f6; background:linear-gradient(180deg, rgba(30,58,138,0.22), rgba(15,23,42,0.92));">
        <div class="panel-title">
          <span>🔌 Conexión en Tiempo Real: Bot de Agenda Telegram + Google Calendar (`token.json`) + Baúl Digital</span>
          <span class="badge badge-purple" id="gcalStatusBadge">Conectar Bot y Calendar</span>
        </div>
        <div class="form-grid-4">
          <div>
            <label class="field-label">🤖 Token Bot de Agenda Telegram (`TELEGRAM_TOKEN`)</label>
            <input type="password" id="ag_cfg_token" placeholder="Pega aquí tu TELEGRAM_TOKEN de BotFather..." />
          </div>
          <div>
            <label class="field-label">✈️ Tu Chat ID de Telegram (Notificaciones y Baúl)</label>
            <input type="text" id="ag_cfg_chat" value="1567561963" placeholder="Ej: 1567561963" />
          </div>
          <div>
            <label class="field-label">📅 Subir o Pegar `token.json` de Google Calendar</label>
            <div style="display:flex; gap:6px;">
              <input type="file" accept=".json" onchange="leerTokenCalendarArchivo(this)" style="max-width:135px; font-size:11px;" />
              <input type="text" id="ag_cfg_gcal" placeholder='Pega aquí {"token":..., "refresh_token":...}' />
            </div>
          </div>
          <div>
            <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="conectarAgendaTelegramYCalendar()">🔌 Conectar Calendar y Bot Telegram</button>
          </div>
        </div>
        <div id="agConfigToast" class="status-toast"></div>
      </div>

      <div class="kpi-grid" id="kpiAgendaGrid"></div>

      <div class="two-col-forms" style="margin-bottom:18px;">
        <div class="panel">
          <div class="panel-title">
            <span>➕ Agendar Nuevo Evento Puntual o Diario (Sincronizado con Google Calendar + Bot Telegram)</span>
            <span class="badge badge-info">Auto-detecta hora en título (ej: "4 pm")</span>
          </div>
          <div class="form-row-grid">
            <div style="grid-column: span 2;">
              <label class="field-label">📌 Título o Actividad de la Agenda *</label>
              <input type="text" id="ag_titulo" placeholder="Ej: Reunión a las 4 pm / Auditoría Cartera / Cierre Exámenes CRC La 27" />
            </div>
            <div>
              <label class="field-label">📅 Fecha (`YYYY-MM-DD`)</label>
              <input type="date" id="ag_fecha" />
            </div>
            <div>
              <label class="field-label">🕒 Hora Inicio (24h)</label>
              <input type="time" id="ag_hora" value="09:00" />
            </div>
            <div>
              <label class="field-label">⏳ Duración</label>
              <select id="ag_duracion">
                <option value="30">30 minutos</option>
                <option value="45">45 minutos</option>
                <option value="60" selected>1 hora (60 min)</option>
                <option value="120">2 horas (120 min)</option>
              </select>
            </div>
            <div>
              <label class="field-label">🔁 Frecuencia</label>
              <select id="ag_tipo">
                <option value="PUNTUAL">📅 Evento Puntual (Una vez)</option>
                <option value="DIARIO">🔁 Evento Diario Recurrente (Todos los días)</option>
              </select>
            </div>
            <div>
              <label class="field-label">👤 Responsable / Área</label>
              <input type="text" id="ag_responsable" value="Gerencia CEA Auto Oriente" />
            </div>
            <div>
              <label class="field-label">✈️ Chat ID Telegram (Recordatorio)</label>
              <input type="text" id="ag_chat_id" value="1567561963" placeholder="1567561963" />
            </div>
            <div style="grid-column: span 2;">
              <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="crearEventoAgendaWeb()">📅 Guardar en Google Calendar y Notificar por Telegram</button>
            </div>
          </div>
          <div id="agendaToast" class="status-toast"></div>
        </div>

        <div class="panel">
          <div class="panel-title">
            <span>☀️ Tu Agenda para Hoy (<span id="lblFechaHoyAgenda">Hoy</span>)</span>
            <button type="button" class="btn btn-outline" onclick="cargarAgendaWeb()">🔄 Sincronizar Calendar</button>
          </div>
          <div class="table-wrap" style="max-height:290px;">
            <table>
              <thead>
                <tr>
                  <th>Hora</th>
                  <th>Actividad</th>
                  <th>Frecuencia</th>
                  <th>Responsable</th>
                  <th>Recordatorio</th>
                </tr>
              </thead>
              <tbody id="agendaHoyTbody">
                <tr><td colspan="5" style="text-align:center; color:var(--muted);">Cargando agenda de hoy...</td></tr>
              </tbody>
            </table>
          </div>
        </div>
      </div>

      <div class="panel" style="margin-bottom:18px;">
        <div class="panel-title">
          <span>📅 Agenda de los Próximos 7 Días (Eventos Puntuales y Rutinas Diarias del CEA)</span>
          <a href="/api/bot/download_agenda_script" class="btn btn-outline">⬇️ Descargar `bot_agenda_cea.py`</a>
        </div>
        <div class="table-wrap" style="max-height:360px;">
          <table>
            <thead>
              <tr>
                <th>Fecha</th>
                <th>Hora</th>
                <th>Título / Actividad</th>
                <th>Duración</th>
                <th>Tipo</th>
                <th>Responsable</th>
                <th>Estado</th>
                <th>Acciones</th>
              </tr>
            </thead>
            <tbody id="agendaSemanaTbody"></tbody>
          </table>
        </div>
      </div>

      <!-- BAÚL DIGITAL SINCRONIZADO ENTRE BOT DE TELEGRAM Y DASHBOARD WEB -->
      <div class="panel" style="border-color:#8b5cf6;">
        <div class="panel-title">
          <span>🗄️ Baúl Digital del Bot y Dashboard (Notas, Accesos, Contabilidad, Enlaces y Apuntes Rápidos)</span>
          <span class="badge badge-purple">Sincronizado con `/baul` en Telegram</span>
        </div>
        <div class="form-grid-4" style="margin-bottom:14px;">
          <div>
            <label class="field-label">🏷️ Categoría del Baúl</label>
            <select id="baul_cat">
              <option value="NOTA / PENDIENTE">📌 Nota / Pendiente</option>
              <option value="ACCESO / LINK">🔗 Acceso / Enlace / Clave</option>
              <option value="CONTABILIDAD">💰 Contabilidad / Facturación</option>
              <option value="DOCUMENTO / RUNT">📄 Documento / RUNT / CRC</option>
            </select>
          </div>
          <div>
            <label class="field-label">📌 Título del Apunte o Recurso *</label>
            <input type="text" id="baul_titulo" placeholder="Ej: Clave Portal SISEC / Nota Reunión 4 PM" />
          </div>
          <div>
            <label class="field-label">📝 Contenido / Detalle / Enlace *</label>
            <input type="text" id="baul_contenido" placeholder="Escribe el detalle, link, cuenta o recordatorio..." />
          </div>
          <div>
            <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="guardarItemBaulWeb()">🗄️ Guardar en Baúl + Enviar a TG</button>
          </div>
        </div>
        <div id="baulToast" class="status-toast" style="margin-bottom:10px;"></div>
        <div class="table-wrap" style="max-height:320px;">
          <table>
            <thead>
              <tr>
                <th>Categoría</th>
                <th>Título</th>
                <th>Contenido / Detalle Guardado en el Baúl</th>
                <th>Fecha</th>
                <th>Origen</th>
                <th>Acciones</th>
              </tr>
            </thead>
            <tbody id="baulTbody">
              <tr><td colspan="6" style="text-align:center; color:var(--muted);">Cargando Baúl Digital...</td></tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 8: CRM WHATSAPP IA, ESTADÍSTICAS DE ABANDONO Y REMARKETING       -->
    <!-- ======================================================================= -->
    <div id="mod_whatsapp" class="mod-section">
      <!-- KPIs Estadísticos del Embudo de WhatsApp IA -->
      <div class="kpi-grid" id="kpiWhatsappGrid"></div>

      <!-- Dos paneles: 1. Plantilla y Campaña de Remarketing | 2. Registro e Importación Masiva de Chats -->
      <div class="two-col-forms" style="margin-bottom:18px;">
        <div class="panel" style="border-color:#059669;">
          <div class="panel-title">
            <span>📲 1. Plantilla Inteligente de Remarketing WhatsApp (Para Clientes en Estado `Responde la IA`)</span>
            <span class="badge badge-success">Cierre Comercial</span>
          </div>
          <div class="form-row-grid">
            <div style="grid-column: span 2;">
              <label class="field-label">🎯 Seleccionar Plantilla de Recuperación</label>
              <select id="wa_plantilla_sel" onchange="cambiarPlantillaRemarketing()">
                <option value="IA_RECUPERACION_50">🔥 Recuperación IA — Inicia hoy con el 50% (General)</option>
                <option value="MOTO_A2_RAPIDO">🏍️ Cierre Curso Moto A2 (Duración 11 días - Todo Incluido)</option>
                <option value="CARRO_B1_C1">🚗 Cierre Carro Particular B1 / Público C1 (20 días)</option>
                <option value="COMBO_MOTO_CARRO">⚡ Promoción Combo Moto A2 + Carro B1/C1</option>
              </select>
            </div>
            <div style="grid-column: span 2;">
              <label class="field-label">✍️ Mensaje de la Plantilla (Usa `{nombre}` y `{categoria}` para personalizar automáticamente)</label>
              <textarea id="wa_plantilla_txt" rows="5" style="width:100%; background:#09101d; color:#fff; border:1px solid #283a5e; border-radius:8px; padding:10px; font-size:12.5px; font-family:inherit;"></textarea>
            </div>
            <div>
              <button type="button" class="btn btn-outline" style="width:100%; justify-content:center;" onclick="guardarPlantillaRemarketingWeb()">💾 Guardar Cambios en Plantilla</button>
            </div>
            <div>
              <button type="button" class="btn btn-success" style="width:100%; justify-content:center;" onclick="lanzarSiguienteRemarketingPendiente()">🚀 Enviar a Siguiente Pendiente IA</button>
            </div>
          </div>
          <div id="waPlantillaToast" class="status-toast"></div>
        </div>

        <div class="panel">
          <div class="panel-title">
            <span>➕ 2. Capturar Prospecto de WhatsApp o Pegar Lista de Chats (`Responde la IA`)</span>
            <span class="badge badge-warning">Sincronizado con Cartera</span>
          </div>
          <div class="form-row-grid" style="margin-bottom:12px;">
            <div>
              <label class="field-label">📱 WhatsApp (+57...)</label>
              <input type="text" id="wa_tel" placeholder="Ej: 573112472122" />
            </div>
            <div>
              <label class="field-label">👤 Nombre Cliente / Perfil</label>
              <input type="text" id="wa_nombre" placeholder="Ej: Mary / YRTD / Rocío" />
            </div>
            <div>
              <label class="field-label">🏍️ Curso Consultado</label>
              <select id="wa_cat">
                <option value="A2">🏍️ Moto A2 (11 días)</option>
                <option value="B1">🚗 Carro Particular B1 (20 días)</option>
                <option value="C1">🚕 Servicio Público C1 (20 días)</option>
                <option value="COMBO A2+B1">⚡ Combo Moto A2 + Carro B1</option>
                <option value="COMBO A2+C1">🔥 Combo Moto A2 + Público C1</option>
                <option value="POR DEFINIR">❓ Preguntó Info General (Sin elegir)</option>
              </select>
            </div>
            <div>
              <label class="field-label">🤖 Estado en WhatsApp</label>
              <select id="wa_estado">
                <option value="RESPONDE_IA_PENDIENTE">🟢 Responde la IA (Quedó sin concluir)</option>
                <option value="TRANSFERENCIA_ASESOR">🔴 Transferencia de IA (Pide Asesor)</option>
                <option value="REMARKETING_ENVIADO">📲 Remarketing Enviado</option>
                <option value="MATRICULADO">✅ Matriculado (Cerrado)</option>
              </select>
            </div>
            <div>
              <label class="field-label">💬 Último Mensaje / Consulta</label>
              <input type="text" id="wa_msg" placeholder="Ej: ¡Hola! Quiero más información" />
            </div>
            <div style="display:flex; align-items:end;">
              <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="registrarLeadWhatsappWeb()">➕ Guardar Prospecto</button>
            </div>
          </div>

          <div style="border-top:1px solid var(--card-border); padding-top:10px;">
            <label class="field-label">📋 Importación Rápida en Lote: Pega aquí líneas o chats copiados de WhatsApp Web (`+57 311 2472122 ...`)</label>
            <div style="display:flex; gap:8px; margin-top:4px;">
              <textarea id="wa_lote_txt" rows="2" placeholder="Pega aquí varios teléfonos o texto copiado de WhatsApp Web (ej: +57 311 2472122 YRTD curso moto A2)..." style="flex:1; background:#09101d; color:#fff; border:1px solid #283a5e; border-radius:8px; padding:8px; font-size:12px;"></textarea>
              <button type="button" class="btn btn-outline" onclick="importarLoteWhatsappWeb()">📥 Importar Lote</button>
            </div>
          </div>
          <div id="waLeadToast" class="status-toast"></div>
        </div>
      </div>

      <!-- Tabla de Embudo de Prospectos WhatsApp IA con Filtros Rápidos -->
      <div class="panel">
        <div class="panel-title" style="flex-wrap:wrap; gap:10px;">
          <span>📊 Listado Estadístico de Consultas WhatsApp IA y Cola de Remarketing</span>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <select id="wa_filtro_estado" onchange="renderizarModuloWhatsapp()" style="width:auto;">
              <option value="SIN_CONCLUIR">🎯 Todos los Sin Concluir (Pendientes IA + Asesor + Remarketing)</option>
              <option value="RESPONDE_IA_PENDIENTE">🟢 Solo Responde la IA (Quedaron en visto sin concluir)</option>
              <option value="TRANSFERENCIA_ASESOR">🔴 Solo Transferencia de IA (Esperando Asesor)</option>
              <option value="REMARKETING_ENVIADO">📲 Remarketing Ya Enviado</option>
              <option value="MATRICULADO">✅ Matriculados (Cerrados)</option>
              <option value="TODOS">📚 Todos los Registros</option>
            </select>
            <button type="button" class="btn btn-outline" onclick="cargarWhatsappCrm()">🔄 Actualizar Cruce</button>
          </div>
        </div>

        <div class="search-bar">
          <input type="search" id="searchWhatsappInput" autocomplete="off" placeholder="🔎 Buscar por teléfono (+57...), nombre, categoría o mensaje..." oninput="renderizarModuloWhatsapp()" />
          <div id="waCountInfo" style="font-size:12.5px; color:var(--muted); align-self:center;"></div>
        </div>

        <div class="table-wrap" style="max-height:520px;">
          <table>
            <thead>
              <tr>
                <th>WhatsApp</th>
                <th>Prospecto / Cliente</th>
                <th>Interés</th>
                <th>Valor Est.</th>
                <th>Estado IA / Embudo</th>
                <th>Última Consulta / Respuesta IA</th>
                <th>Fecha / Hora</th>
                <th>Intentos RMK</th>
                <th>Acción / Remarketing con Plantilla</th>
              </tr>
            </thead>
            <tbody id="waLeadsTbody"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 9: GESTIÓN DE RECEPCIONISTAS, EMPLEADOS Y PERMISOS (MÓDS 1 AL 5) -->
    <!-- ======================================================================= -->
    <div id="mod_empleados" class="mod-section">
      <div class="kpi-grid">
        <div class="kpi-card">
          <div class="kpi-label">👥 Usuarios / Empleados Activos</div>
          <div class="kpi-value" id="emp_kpi_total">4</div>
          <div class="kpi-sub">Con acceso personalizado por módulo</div>
        </div>
        <div class="kpi-card success">
          <div class="kpi-label">👩‍💼 Perfil Recepcionistas (Módulos 1 al 5)</div>
          <div class="kpi-value" id="emp_kpi_recepcion">2</div>
          <div class="kpi-sub">Cartera, Alumnos, Profesores, Fallas y PESV</div>
        </div>
        <div class="kpi-card purple">
          <div class="kpi-label">👨‍🏫 Gestión Profesores / Clases (2 al 5)</div>
          <div class="kpi-value" id="emp_kpi_profesores">1</div>
          <div class="kpi-sub">Seguimiento Clases, Nómina, Inasistencias y Flota</div>
        </div>
        <div class="kpi-card warning">
          <div class="kpi-label">📋 Acciones Registradas en Bitácora</div>
          <div class="kpi-value" id="emp_kpi_logs">0</div>
          <div class="kpi-sub">Auditoría por empleado en tiempo real</div>
        </div>
      </div>

      <div class="control-bar" style="grid-template-columns: 1.25fr 1fr;">
        <!-- Formulario Crear / Editar Recepcionista o Empleado -->
        <div class="panel">
          <div class="panel-title">
            <span>➕ Crear o Actualizar Cuenta de Recepcionista / Empleado</span>
            <span class="badge badge-success">Control de Acceso por Módulos</span>
          </div>
          <div class="form-grid-4" style="margin-bottom:12px;">
            <div>
              <label class="field-label">👤 Usuario de Ingreso</label>
              <input type="text" id="emp_user" placeholder="Ej: recepcion / laura / camila" />
            </div>
            <div>
              <label class="field-label">🔑 Contraseña de Acceso</label>
              <input type="text" id="emp_pass" placeholder="Ej: Recepcion2026*" />
            </div>
            <div>
              <label class="field-label">📛 Nombre Completo Empleado(a)</label>
              <input type="text" id="emp_nombre" placeholder="Ej: Laura Gómez (Recepción)" />
            </div>
            <div>
              <label class="field-label">🏷️ Rol / Cargo Operativo</label>
              <select id="emp_rol" onchange="aplicarPlantillaRolEmpleado(this.value)">
                <option value="RECEPCIONISTA">👩‍💼 Recepcionista (Módulos 1, 2, 3, 4 y 5)</option>
                <option value="COORDINACION">👨‍🏫 Gestión Profesores y Alumnos (Módulos 2, 3, 4 y 5)</option>
                <option value="PESV">🔧 Auxiliar PESV e Inasistencias (Módulos 2, 3, 4 y 5)</option>
                <option value="SOLO_CLASES">🎓 Auxiliar Clases e Instructores (Módulos 2 y 3)</option>
                <option value="ADMIN_TOTAL">👑 Administrador General (Todos los Módulos 1 al 9)</option>
              </select>
            </div>
          </div>

          <div style="background:#09101d; border:1px solid #283a5e; border-radius:10px; padding:12px 14px; margin-bottom:12px;">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:8px;">
              <label class="field-label" style="margin:0; color:#93c5fd;">✅ Selecciona qué módulos puede ver y gestionar este empleado:</label>
              <div style="display:flex; gap:6px; flex-wrap:wrap;">
                <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px;" onclick="marcarModulosEmpleado(['mod_cartera','mod_clases','mod_nomina','mod_inasistencias','mod_pesv'])">⚡ Marcar Módulos 1, 2, 3, 4 y 5</button>
                <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px;" onclick="marcarModulosEmpleado(['mod_clases','mod_nomina','mod_inasistencias','mod_pesv'])">👨‍🏫 Marcar Módulos 2, 3, 4 y 5 (Sin Cartera)</button>
                <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px;" onclick="marcarModulosEmpleado(['mod_cartera','mod_clases','mod_nomina','mod_inasistencias','mod_pesv','mod_robot','mod_agenda','mod_whatsapp','mod_empleados'])">👑 Todos</button>
              </div>
            </div>
            <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap:8px; font-size:12.5px;">
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_cartera" style="width:auto;" /> 💰 1. Cartera Financiera (Privado Gerencia)</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_clases" checked style="width:auto;" /> 🎓 2. Seguimiento Clases y Alumnos</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_nomina" checked style="width:auto;" /> 👨‍🏫 3. Nómina y Horarios Profesores</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_inasistencias" checked style="width:auto;" /> 🚫 4. Control de Inasistencias</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_pesv" checked style="width:auto;" /> 🔧 5. Mantenimientos y Flota PESV</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_robot" style="width:auto;" /> 🤖 6. Robot Gestor y Despacho</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_agenda" style="width:auto;" /> 📅 7. Agenda Google Calendar + Baúl</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_whatsapp" style="width:auto;" /> 💬 8. WhatsApp IA & Remarketing</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_empleados" style="width:auto;" /> 👥 9. Gestión de Empleados</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_evaluacion" checked style="width:auto;" /> ⭐ 10. Evaluación Docente y Progreso Alumnos</label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;"><input type="checkbox" class="emp-mod-chk" value="mod_malla_teorica" checked style="width:auto;" /> 🗓️ 11. Malla Teórica 8 Días (Google Calendar)</label>
            </div>
          </div>

          <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="guardarEmpleadoWeb()">💾 Guardar Usuario y Permisos de Módulos</button>
          <div id="empToast" class="status-toast"></div>
        </div>

        <!-- Guía rápida de Cuentas Preconfiguradas -->
        <div class="panel">
          <div class="panel-title">
            <span>🔑 Accesos Directos Listos para tus Recepcionistas y Empleados</span>
            <span class="badge badge-info">Listos para compartir</span>
          </div>
          <p style="font-size:12.5px; color:#cbd5e1; margin-bottom:10px;">
            Comparte el mismo link del sistema (<code>https://bot-clases-autooriente.onrender.com</code>) con tus recepcionistas o coordinadores. Según el usuario con el que entren, el sistema les mostrará <b>únicamente los módulos autorizados</b>:
          </p>
          <div style="display:flex; flex-direction:column; gap:8px; font-size:12.5px;">
            <div style="background:#09101d; border:1px solid #283a5e; border-radius:8px; padding:10px 12px;">
              <b>👩‍💼 1. Recepción Principal (Revisa Módulos 1, 2, 3, 4 y 5):</b><br/>
              Usuario: <code>recepcion</code> &nbsp;|&nbsp; Contraseña: <code>Recepcion2026*</code>
            </div>
            <div style="background:#09101d; border:1px solid #283a5e; border-radius:8px; padding:10px 12px;">
              <b>👨‍🏫 2. Gestión de Profesores y Alumnos (Revisa Módulos 2, 3, 4 y 5):</b><br/>
              Usuario: <code>profesores</code> &nbsp;|&nbsp; Contraseña: <code>Profesores2026*</code>
            </div>
            <div style="background:#09101d; border:1px solid #283a5e; border-radius:8px; padding:10px 12px;">
              <b>🔧 3. Coordinación PESV e Inasistencias — Marly Alfonso (Módulos 1 al 5):</b><br/>
              Usuario: <code>pesv</code> &nbsp;|&nbsp; Contraseña: <code>Pesv2026*</code>
            </div>
          </div>
        </div>
      </div>

      <!-- Tabla de Usuarios y Permisos -->
      <div class="panel" style="margin-bottom:18px;">
        <div class="panel-title">
          <span>📋 Cuentas de Recepcionistas, Coordinadores y Empleados Configuradas</span>
          <button type="button" class="btn btn-outline" onclick="cargarEmpleadosWeb()">🔄 Actualizar Lista</button>
        </div>
        <div class="table-wrap" style="max-height:360px;">
          <table>
            <thead>
              <tr>
                <th>Usuario</th>
                <th>Contraseña</th>
                <th>Nombre Empleado / Recepcionista</th>
                <th>Rol / Cargo</th>
                <th>Módulos Habilitados</th>
                <th>Acciones</th>
              </tr>
            </thead>
            <tbody id="empleadosTbody"></tbody>
          </table>
        </div>
      </div>

      <!-- Bitácora de Auditoría de Acciones por Empleado -->
      <div class="panel">
        <div class="panel-title">
          <span>🕵️‍♂️ Bitácora de Gestión de Recepcionistas y Empleados (Quién hizo qué)</span>
          <span class="badge badge-purple" id="empLogsBadge">En vivo</span>
        </div>
        <div class="table-wrap" style="max-height:360px;">
          <table>
            <thead>
              <tr>
                <th>Fecha y Hora</th>
                <th>Usuario</th>
                <th>Nombre Empleado</th>
                <th>Rol</th>
                <th>Acción Realizada</th>
                <th>Detalle</th>
              </tr>
            </thead>
            <tbody id="bitacoraEmpleadosTbody"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 10: EVALUACIÓN DOCENTE (GOOGLE FORM) Y PROGRESO DE ALUMNOS       -->
    <!-- ======================================================================= -->
    <div id="mod_evaluacion" class="mod-section">
      <!-- Barra superior de sub-pestañas + sincronización -->
      <div class="panel" style="margin-bottom:14px; padding:12px 16px;">
        <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:10px;">
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <button type="button" class="tab-btn active" id="btnSubTabPedProgreso" onclick="cambiarSubTabEvaluacion('progreso', this)">
              🎯 Progreso Alumnos y Observaciones (Sin Escribir)
            </button>
            <button type="button" class="tab-btn" id="btnSubTabPedDocentes" onclick="cambiarSubTabEvaluacion('docentes', this)">
              ⭐ Calificación a Instructores (Google Form en Vivo)
            </button>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
            <span class="badge badge-info" id="evalStatusBadge">⏳ Sin sincronizar</span>
            <button type="button" class="btn btn-outline" style="padding:6px 12px; font-size:12px; border-color:#a78bfa; color:#ddd6fe;" onclick="toggleDrawerInstructoresEval()">👨‍🏫 Instructores (Activos/Retirados)</button>
            <button type="button" class="btn btn-success" style="padding:6px 12px; font-size:12px;" title="Copia el mensaje listo con el link para pegar directo en tu WhatsApp ya abierto" onclick="copiarMensajeLinkEvaluacion('')">📋 Copiar Mensaje + Link</button>
            <button type="button" class="btn btn-outline" style="padding:6px 12px; font-size:12px; border-color:#38bdf8; color:#bae6fd;" onclick="copiarLinkEvaluacionDocente('')">🔗 Solo Link</button>
            <button type="button" class="btn btn-primary" style="padding:6px 12px; font-size:12px;" onclick="cargarEvaluacionPedagogica(true)">🔄 Sincronizar</button>
          </div>
        </div>
        <div id="evalGlobalToast" class="status-toast" style="margin-top:8px;"></div>
      </div>

      <!-- DRAWER: GESTIÓN DE INSTRUCTORES (ACTIVOS / RETIRADOS / NUEVOS) -->
      <div id="evalInstructoresDrawer" class="tarifas-drawer" style="margin-bottom:14px; background:#0f172a; border-color:#8b5cf6;">
        <div class="panel-title">
          <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
            <span>👨‍🏫 Gestión de Instructores — Activos, Retirados y Nuevos</span>
            <span class="badge badge-success" id="evalInstActivosBadge">0 Activos</span>
            <span class="badge badge-danger" id="evalInstRetiradosBadge">0 Retirados</span>
          </div>
          <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11.5px;" onclick="toggleDrawerInstructoresEval(false)">✖ Cerrar</button>
        </div>
        <div style="display:flex; flex-wrap:wrap; gap:8px; align-items:flex-end; margin-bottom:12px; padding:10px 12px; border-radius:9px; background:#09101d; border:1px solid #283a5e;">
          <div style="flex:2; min-width:220px;">
            <label class="field-label">➕ Agregar Instructor Nuevo (Nombre Completo)</label>
            <input type="text" id="evalNuevoInstNombre" autocomplete="off" placeholder="Ej: PEDRO ANTONIO PEREZ LOPEZ" />
          </div>
          <div style="flex:1; min-width:160px;">
            <label class="field-label">Especialidad / Tipo</label>
            <select id="evalNuevoInstTipo">
              <option value="PRÁCTICO / TEÓRICO">🚗📘 Práctico y Teórico</option>
              <option value="PRÁCTICO">🚗 Solo Práctico</option>
              <option value="TEÓRICO">📘 Solo Teórico</option>
            </select>
          </div>
          <button type="button" class="btn btn-success" style="padding:8px 14px; font-weight:700;" onclick="agregarInstructorNuevoEval()">➕ Agregar Activo</button>
        </div>
        <div style="font-size:11.5px; color:#94a3b8; margin-bottom:8px;">
          💡 Los instructores marcados como <b>🚫 Retirado</b> se ocultan automáticamente del selector de observaciones y del ranking activo, pero <b>conservan intacto su histórico de evaluaciones</b>.
        </div>
        <div class="table-wrap" style="max-height:280px;">
          <table>
            <thead>
              <tr>
                <th>Instructor</th>
                <th>Tipo</th>
                <th>Estado Actual</th>
                <th>Evaluaciones</th>
                <th>Promedio ⭐</th>
                <th>Última Eval.</th>
                <th>Cambiar Estado (1 Clic)</th>
              </tr>
            </thead>
            <tbody id="evalDirectorioInstTbody"></tbody>
          </table>
        </div>
      </div>

      <!-- SUB-PESTAÑA 1: PROGRESO ALUMNOS Y OBSERVACIONES DEL INSTRUCTOR (100% BOTONES) -->
      <div id="subTabPedProgreso">
        <div class="kpi-grid" style="margin-bottom:14px;">
          <div class="kpi-card info">
            <div class="kpi-label">🎓 Alumnos en Seguimiento</div>
            <div class="kpi-value" id="ped_kpi_alumnos">0</div>
            <div class="kpi-sub">Con avance y temario oficial</div>
          </div>
          <div class="kpi-card warning">
            <div class="kpi-label">⚠️ Con Refuerzo Pendiente</div>
            <div class="kpi-value" id="ped_kpi_refuerzos" style="color:#fde047;">0</div>
            <div class="kpi-sub">Recomendaciones para próxima clase</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">📝 Observaciones Registradas</div>
            <div class="kpi-value" id="ped_kpi_obs">0</div>
            <div class="kpi-sub">Historial pedagógico en Google Sheets</div>
          </div>
          <div class="kpi-card success">
            <div class="kpi-label">✅ Refuerzos Superados</div>
            <div class="kpi-value" id="ped_kpi_superados" style="color:#34d399;">0</div>
            <div class="kpi-sub">Temas dominados por los alumnos</div>
          </div>
        </div>

        <div class="eval-grid-split">
          <!-- Columna izquierda: Buscador + Lista de alumnos -->
          <div class="panel" style="padding:14px;">
            <div class="panel-title" style="margin-bottom:10px;">
              <span>🔎 Consultar Progreso de Alumno</span>
              <span class="badge badge-info" id="pedListaCountBadge">0</span>
            </div>
            <input type="search" id="pedSearchAlumno" autocomplete="off" placeholder="Buscar alumno por nombre, cédula o categoría..." oninput="renderizarListaAlumnosPedagogia()" style="margin-bottom:8px;" />
            <div style="display:flex; gap:5px; flex-wrap:wrap; margin-bottom:10px;">
              <button type="button" class="btn btn-outline ped-filtro-btn" data-f="EN_CURSO" style="padding:4px 8px; font-size:11px; background:rgba(59,130,246,0.22); border-color:#3b82f6; color:#fff;" onclick="cambiarFiltroAlumnosPed('EN_CURSO', this)">🚗 En Curso</button>
              <button type="button" class="btn btn-outline ped-filtro-btn" data-f="CON_REFUERZO" style="padding:4px 8px; font-size:11px; border-color:#f59e0b; color:#fde68a;" onclick="cambiarFiltroAlumnosPed('CON_REFUERZO', this)">⚠️ Con Refuerzo</button>
              <button type="button" class="btn btn-outline ped-filtro-btn" data-f="TODOS" style="padding:4px 8px; font-size:11px;" onclick="cambiarFiltroAlumnosPed('TODOS', this)">Todos</button>
              <button type="button" class="btn btn-outline ped-filtro-btn" data-f="FINALIZADOS" style="padding:4px 8px; font-size:11px;" onclick="cambiarFiltroAlumnosPed('FINALIZADOS', this)">✅ Finalizados</button>
            </div>
            <div id="pedListaAlumnos" style="display:flex; flex-direction:column; gap:7px; max-height:680px; overflow-y:auto; padding-right:2px;">
              <div style="text-align:center; padding:24px; color:var(--muted); font-size:12.5px;">Cargando alumnos...</div>
            </div>
          </div>

          <!-- Columna derecha: Ficha Pedagógica + Registro sin escribir -->
          <div style="display:flex; flex-direction:column; gap:14px;">
            <div class="panel" id="pedFichaAlumnoPanel" style="padding:16px;">
              <div style="text-align:center; padding:32px 16px; color:var(--muted);">
                <div style="font-size:32px; margin-bottom:8px;">🎯</div>
                <div style="font-size:14px; font-weight:700; color:#e2e8f0; margin-bottom:4px;">Selecciona un alumno a la izquierda</div>
                <div style="font-size:12.5px;">Verás su progreso exacto, el <b>objetivo oficial de la próxima clase</b>, las recomendaciones dejadas por instructores anteriores y podrás registrar nuevas observaciones <b>solo con botones (sin escribir)</b>.</div>
              </div>
            </div>

            <!-- Últimas observaciones registradas en todo el CEA -->
            <div class="panel" style="padding:14px;">
              <div class="panel-title">
                <span>📋 Últimas Observaciones Pedagógicas del CEA</span>
                <span class="badge badge-purple" id="pedObsRecientesBadge">0</span>
              </div>
              <div class="table-wrap" style="max-height:290px;">
                <table>
                  <thead>
                    <tr>
                      <th>Fecha</th>
                      <th>Alumno</th>
                      <th>Cat. / Clase</th>
                      <th>Instructor</th>
                      <th>Nivel</th>
                      <th>Recomendaciones Próxima Clase</th>
                      <th>Estado</th>
                    </tr>
                  </thead>
                  <tbody id="pedObsRecientesTbody"></tbody>
                </table>
              </div>
            </div>
          </div>
        </div>
      </div>

      <!-- SUB-PESTAÑA 2: EVALUACIÓN A INSTRUCTORES (GOOGLE FORM EN VIVO) -->
      <div id="subTabPedDocentes" style="display:none;">
        <!-- Banner del Link Automático de Calificación para Alumnos -->
        <div class="panel" style="margin-bottom:14px; padding:13px 16px; background:linear-gradient(135deg, rgba(16,185,129,0.16), rgba(37,99,235,0.16)); border-color:#10b981;">
          <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:10px;">
            <div>
              <div style="font-size:13.5px; font-weight:800; color:#fff;">🔗 Link Automático de Calificación para Alumnos (Sincronizado en Vivo con Instructores Activos)</div>
              <div style="font-size:12px; color:#cbd5e1; margin-top:3px;">
                Cada vez que <b>agregues, actives o retires</b> un instructor en tu panel, este link se actualiza al instante y guarda en tu misma hoja de Google Sheets:
                <code id="evalFormUrlText" style="color:#6ee7b7;">/evaluar</code>
              </div>
            </div>
            <div style="display:flex; gap:6px; flex-wrap:wrap;">
              <button type="button" class="btn btn-success" style="padding:6px 11px; font-size:12px; font-weight:700;" onclick="copiarLinkEvaluacionDocente('')">📋 Copiar Link</button>
              <button type="button" class="btn btn-outline" style="padding:6px 10px; font-size:11.5px; border-color:#38bdf8; color:#bae6fd;" onclick="copiarLinkEvaluacionDocente('PRACTICA')">🚗 Link Práctica</button>
              <button type="button" class="btn btn-outline" style="padding:6px 10px; font-size:11.5px; border-color:#a78bfa; color:#ddd6fe;" onclick="copiarLinkEvaluacionDocente('TEORIA')">📘 Link Teoría</button>
              <button type="button" class="btn btn-outline" style="padding:6px 10px; font-size:11.5px; border-color:#fbbf24; color:#fde68a;" onclick="copiarLinkEvaluacionDocente('TALLER')">🔧 Link Taller</button>
              <a id="evalFormOpenLink" href="/evaluar" target="_blank" class="btn btn-primary" style="padding:6px 12px; font-size:12px; text-decoration:none;">📝 Probar Formulario</a>
              <a id="evalSheetOpenLink" href="https://docs.google.com/spreadsheets/d/1F6Sxe_csVal4EIOOBGXZlryxSPXutbRDJpcIJczPdtU/edit" target="_blank" class="btn btn-outline" style="padding:6px 12px; font-size:12px; text-decoration:none;">📊 Hoja Respuestas</a>
            </div>
          </div>
        </div>

        <!-- KPIs de Evaluación Docente -->
        <div class="kpi-grid" style="margin-bottom:14px;">
          <div class="kpi-card info">
            <div class="kpi-label">🗳️ Total Evaluaciones</div>
            <div class="kpi-value" id="ev_kpi_total">0</div>
            <div class="kpi-sub">Respuestas registradas en Google Form</div>
          </div>
          <div class="kpi-card success">
            <div class="kpi-label">⭐ Promedio General</div>
            <div class="kpi-value" id="ev_kpi_promedio" style="color:#fde047;">0.0 / 5</div>
            <div class="kpi-sub">Escala 1.0 a 5.0 (10 criterios)</div>
          </div>
          <div class="kpi-card success">
            <div class="kpi-label">🏆 Nivel de Excelencia</div>
            <div class="kpi-value" id="ev_kpi_excelencia" style="color:#34d399;">0%</div>
            <div class="kpi-sub">Clases calificadas ≥ 4.5 / 5.0</div>
          </div>
          <div class="kpi-card danger">
            <div class="kpi-label">🚨 Alertas / Oportunidades Mejora</div>
            <div class="kpi-value" id="ev_kpi_alertas" style="color:#fca5a5;">0</div>
            <div class="kpi-sub">Celular, trato, tiempo o comentario</div>
          </div>
        </div>

        <!-- Ranking de Instructores -->
        <div class="panel" style="margin-bottom:14px;">
          <div class="panel-title" style="flex-wrap:wrap; gap:8px;">
            <span>🏆 Ranking y Desempeño por Instructor — Diferenciado por Práctica vs Teoría</span>
            <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
              <select id="evFiltroPeriodo" onchange="actualizarVistaEvaluacionPorPeriodo()" style="width:auto; padding:5px 9px; font-size:12px; border-color:#10b981; color:#d1fae5; font-weight:700;">
                <option value="30D" selected>📆 Últimos 30 días (Actualizado)</option>
                <option value="HOY">📅 Solo Hoy</option>
                <option value="7D">📆 Últimos 7 días</option>
                <option value="MES">📅 Este Mes</option>
                <option value="TODO">📚 Todo el Histórico</option>
              </select>
              <select id="evFiltroModalidadRank" onchange="renderizarRankingEvaluacionDocente()" style="width:auto; padding:5px 9px; font-size:12px; border-color:#38bdf8;">
                <option value="TODAS" selected>📚 Todas (Ver Práctica vs Teoría)</option>
                <option value="PRACTICA">🚗 Solo Práctica</option>
                <option value="TEORIA">📘 Solo Teoría</option>
                <option value="TALLER">🔧 Solo Taller</option>
              </select>
              <select id="evFiltroEstadoInst" onchange="renderizarRankingEvaluacionDocente()" style="width:auto; padding:5px 9px; font-size:12px;">
                <option value="ACTIVO" selected>🟢 Solo Instructores Activos</option>
                <option value="TODOS">📚 Todos (Activos + Retirados)</option>
                <option value="RETIRADO">🚫 Solo Retirados (Histórico)</option>
              </select>
              <button type="button" class="btn btn-outline" style="padding:5px 10px; font-size:11.5px; border-color:#a78bfa; color:#ddd6fe;" onclick="toggleDrawerInstructoresEval(true)">⚙️ Activar / Retirar / Nuevo</button>
              <span class="badge badge-info" id="evRankingBadge">0 instructores</span>
            </div>
          </div>
          <div class="table-wrap" style="max-height:360px;">
            <table>
              <thead>
                <tr>
                  <th>#</th>
                  <th>Instructor (Normalizado)</th>
                  <th>Estado</th>
                  <th>Eval.</th>
                  <th>Promedio ⭐</th>
                  <th>🚗 Práctica</th>
                  <th>📘 Teoría</th>
                  <th>Trato</th>
                  <th>Tiempo</th>
                  <th>Objetivos</th>
                  <th>Atención / Cel.</th>
                  <th>Claridad</th>
                  <th>🚨 Alertas</th>
                  <th>Gestión</th>
                </tr>
              </thead>
              <tbody id="evRankingTbody"></tbody>
            </table>
          </div>
        </div>

        <!-- Detalle de Respuestas y Alertas -->
        <div class="panel">
          <div class="panel-title" style="flex-wrap:wrap; gap:8px;">
            <span>📋 Respuestas de Alumnos y Alertas de Calidad Docente</span>
            <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
              <select id="evFiltroModalidadResp" onchange="renderizarRespuestasEvaluacion()" style="width:auto;">
                <option value="TODAS">📚 Todas las modalidades</option>
                <option value="PRACTICA">🚗 Solo Práctica</option>
                <option value="TEORIA">📘 Solo Teoría</option>
                <option value="TALLER">🔧 Solo Taller</option>
              </select>
              <select id="evFiltroInstructor" onchange="renderizarRespuestasEvaluacion()" style="width:auto; min-width:210px;">
                <option value="">Todos los instructores</option>
              </select>
              <select id="evFiltroTipo" onchange="renderizarRespuestasEvaluacion()" style="width:auto;">
                <option value="TODAS">Todas las respuestas</option>
                <option value="ALERTAS">🚨 Solo con Alerta / Mejora</option>
                <option value="EXCELENTES">⭐ Solo Excelentes (≥4.5)</option>
              </select>
              <input type="search" id="evSearchInput" placeholder="🔎 Buscar alumno o comentario..." oninput="renderizarRespuestasEvaluacion()" style="width:210px;" />
            </div>
          </div>
          <div class="table-wrap" style="max-height:420px;">
            <table>
              <thead>
                <tr>
                  <th>Fecha</th>
                  <th>Modalidad</th>
                  <th>Alumno</th>
                  <th>Instructor</th>
                  <th>Calificación ⭐</th>
                  <th>Estado / Alertas Detectadas</th>
                  <th>Comentario de Mejora del Alumno</th>
                </tr>
              </thead>
              <tbody id="evRespuestasTbody"></tbody>
            </table>
          </div>
        </div>
      </div>
    </div>

    <!-- ======================================================================= -->
    <!-- MÓDULO 11: MALLA TEÓRICA INTELIGENTE (CICLO 8 DÍAS + GOOGLE CALENDAR)   -->
    <!-- ======================================================================= -->
    <div id="mod_malla_teorica" class="mod-section">
      <style>
        .malla-grid-wrap { overflow-x:auto; border:1px solid #243554; border-radius:12px; background:#09101d; }
        .malla-grid-table { width:100%; border-collapse:separate; border-spacing:4px; min-width:980px; }
        .malla-grid-table th { background:#0f172a; color:#e2e8f0; padding:9px 8px; border-radius:8px; font-size:12px; text-align:center; border:1px solid #1e293b; }
        .malla-grid-table th.malla-hora-col { width:106px; min-width:106px; text-align:left; color:#94a3b8; }
        .malla-grid-table td { vertical-align:top; padding:3px; background:#0b1324; border-radius:8px; min-width:128px; border:1px solid #162238; }
        .malla-grid-table td.malla-hora-cell { background:#0f172a; color:#94a3b8; font-size:11.5px; font-weight:700; padding:8px; vertical-align:middle; text-align:center; border:1px solid #1e293b; }
        .malla-card { border-radius:8px; padding:7px 8px; margin-bottom:4px; color:#fff; cursor:pointer; transition:transform .12s, box-shadow .12s; border-left:4px solid rgba(255,255,255,.45); box-shadow:0 2px 6px rgba(0,0,0,.25); }
        .malla-card:hover { transform:translateY(-1px); box-shadow:0 4px 12px rgba(0,0,0,.45); }
        .malla-card.dimmed { opacity:0.22; filter:grayscale(0.7); }
        .malla-card.receso-card { background:#475569 !important; border-left-color:#cbd5e1; cursor:default; text-align:center; padding:6px; opacity:.9; }
        .malla-card-title { font-weight:800; font-size:11.5px; line-height:1.25; margin-bottom:3px; word-break:break-word; }
        .malla-card-meta { font-size:10.5px; opacity:0.92; display:flex; justify-content:space-between; gap:4px; flex-wrap:wrap; }
        .malla-semaforo-banner { display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:12px; padding:14px 16px; border-radius:12px; margin-bottom:14px; border:1px solid #283a5e; }
        .malla-sem-VERDE { background:linear-gradient(135deg, rgba(22,163,74,.22), rgba(15,23,42,.95)); border-color:#22c55e; }
        .malla-sem-AMARILLO { background:linear-gradient(135deg, rgba(234,179,8,.22), rgba(15,23,42,.95)); border-color:#eab308; }
        .malla-sem-ROJO { background:linear-gradient(135deg, rgba(220,38,38,.25), rgba(15,23,42,.95)); border-color:#ef4444; }
        .malla-cat-pill { flex:1; min-width:210px; background:#09101d; border:1px solid #243554; border-radius:10px; padding:10px 12px; }
        .malla-progress-bar { height:7px; border-radius:999px; background:#1e293b; overflow:hidden; margin:6px 0; }
        .malla-progress-fill { height:100%; border-radius:999px; transition:width .25s; }
      </style>

      <!-- Barra superior de Sub-pestañas + Acciones Bidireccionales -->
      <div class="panel" style="margin-bottom:14px; padding:12px 16px;">
        <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:10px;">
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <button type="button" class="tab-btn active" id="btnMallaTabGrilla" onclick="cambiarSubTabMalla('grilla', this)">
              📅 Generador & Grilla 8 Días
            </button>
            <button type="button" class="tab-btn" id="btnMallaTabCatalogo" onclick="cambiarSubTabMalla('catalogo', this)">
              📚 Catálogo de Materias
            </button>
            <button type="button" class="tab-btn" id="btnMallaTabHistorico" onclick="cambiarSubTabMalla('historico', this)">
              📜 Histórico Parseado (SQLite)
            </button>
            <button type="button" class="tab-btn" id="btnMallaTabConfig" onclick="cambiarSubTabMalla('config', this)">
              ⚙️ Conexión Google Calendar
            </button>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
            <span class="badge badge-info" id="mallaSaStatusBadge">⏳ Verificando Service Account...</span>
            <button type="button" class="btn btn-outline" style="padding:6px 11px; font-size:12px; border-color:#38bdf8; color:#bae6fd;" onclick="sincronizarHistoricoMalla()">
              📥 Leer Histórico GCal
            </button>
            <button type="button" class="btn btn-primary" style="padding:6px 12px; font-size:12px;" onclick="generarBorradorMalla(false)">
              🧠 Generar Borrador 8 Días
            </button>
            <button type="button" class="btn btn-success" id="btnMallaPublicarTop" style="padding:6px 12px; font-size:12px;" onclick="publicarBorradorMallaGCal(false)">
              🚀 Publicar a Google Calendar
            </button>
          </div>
        </div>
        <div id="mallaGlobalToast" class="status-toast" style="margin-top:8px;"></div>
        <div id="mallaApiAlertBox" style="display:none; margin-top:10px; padding:10px 14px; border-radius:10px; background:rgba(245,158,11,.13); border:1px solid #f59e0b; color:#fde68a; font-size:12.5px;"></div>
      </div>

      <!-- SUB-TAB 1: GENERADOR CSP + PREVIEW INTERACTIVO DE 8 DÍAS -->
      <div id="mallaSubGrilla">
        <!-- Controles del Motor CSP -->
        <div class="panel" style="margin-bottom:14px;">
          <div class="panel-title">
            <span>🧠 Motor de Optimización CSP — Malla Académica Teórica (Máximo 8 Días Hábiles)</span>
            <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
              <button type="button" class="btn btn-outline" style="padding:4px 10px; font-size:11.5px; border-color:#a78bfa; color:#ddd6fe;" onclick="cargarPlantillaRealCeaMalla()">
                🧪 Cargar Semana Real CEA (Referencia)
              </button>
              <button type="button" class="btn btn-outline" style="padding:4px 10px; font-size:11.5px;" onclick="generarBorradorMalla(true)">
                🎲 Generar Alternativa
              </button>
            </div>
          </div>

          <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap:10px; align-items:end;">
            <div>
              <label class="field-label">📅 Fecha Inicio Ciclo</label>
              <input type="date" id="mallaFechaInicio" />
            </div>
            <div>
              <label class="field-label">📆 Días Hábiles (Máx. 8)</label>
              <select id="mallaDiasHabiles">
                <option value="8" selected>8 días hábiles (Ciclo Estándar)</option>
                <option value="6">6 días hábiles (Lun–Sáb)</option>
                <option value="7">7 días hábiles</option>
              </select>
            </div>
            <div>
              <label class="field-label">🏫 Salones en Paralelo</label>
              <select id="mallaNumAulas">
                <option value="1" selected>1 Salón Teoría (Flujo Real CEA)</option>
                <option value="2">2 Salones en Paralelo (Sin Duplicados)</option>
              </select>
            </div>
            <div>
              <label class="field-label">📂 Borrador Activo</label>
              <select id="mallaSelectBorrador" onchange="seleccionarBorradorMalla(this.value)">
                <option value="">-- Genera tu primer borrador --</option>
              </select>
            </div>
            <div style="display:flex; flex-direction:column; gap:5px; font-size:12px; padding-bottom:4px;">
              <label style="display:flex; align-items:center; gap:6px; cursor:pointer;">
                <input type="checkbox" id="mallaIncluirSabado" checked style="width:auto;" /> Incluir Sábados
              </label>
              <label style="display:flex; align-items:center; gap:6px; cursor:pointer;">
                <input type="checkbox" id="mallaIncluirReceso" checked style="width:auto;" /> Incluir RECESO-12 a 2PM
              </label>
            </div>
            <div style="display:flex; gap:6px;">
              <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="generarBorradorMalla(false)">
                ⚡ Generar Malla
              </button>
            </div>
          </div>
        </div>

        <!-- SEMÁFORO DE VALIDACIÓN (CONSTRAINT VALIDATOR) -->
        <div id="mallaSemaforoContainer" style="display:none;">
          <div id="mallaSemaforoBanner" class="malla-semaforo-banner malla-sem-VERDE">
            <div>
              <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
                <span id="mallaSemaforoPill" style="font-size:16px; font-weight:800;">🟢 SEMÁFORO VERDE — VALIDADO</span>
                <span class="badge badge-info" id="mallaScoreBadge">Score CSP: 100/100</span>
                <span class="badge badge-purple" id="mallaDobleJornadaBadge">Doble Jornada: 80%</span>
                <span class="badge badge-success" id="mallaEstadoBorradorBadge">BORRADOR</span>
              </div>
              <div id="mallaSemaforoSub" style="font-size:12px; color:#cbd5e1; margin-top:4px;">
                Todas las materias obligatorias de Moto A2, Particular B1 y Público C1 se completan dentro de los 8 días hábiles sin colisiones.
              </div>
            </div>
            <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
              <label style="display:flex; align-items:center; gap:5px; font-size:11.5px; color:#cbd5e1; cursor:pointer;">
                <input type="checkbox" id="mallaLimpiarPrevios" checked style="width:auto;" /> Reemplazar malla previa en GCal
              </label>
              <button type="button" class="btn btn-outline" style="padding:6px 10px; font-size:12px;" onclick="revalidarBorradorActual()">
                🛡️ Revalidar
              </button>
              <button type="button" class="btn btn-success" id="btnMallaPublicarMain" style="padding:7px 14px; font-size:12.5px; font-weight:700;" onclick="publicarBorradorMallaGCal(false)">
                🚀 Confirmar y Publicar en Google Calendar
              </button>
            </div>
          </div>

          <!-- Tarjetas de Cobertura por Categoría -->
          <div id="mallaCoberturaCategoriasRow" style="display:flex; flex-wrap:wrap; gap:10px; margin-bottom:12px;"></div>

          <!-- Alertas Críticas y Advertencias del Validador -->
          <div id="mallaAlertasValidatorBox" style="display:none; margin-bottom:12px;"></div>
        </div>

        <!-- EDITOR RÁPIDO DE SESIÓN (Al hacer clic en cualquier tarjeta de la grilla) -->
        <div id="mallaEditorSesionPanel" class="panel" style="display:none; margin-bottom:14px; border-color:#38bdf8; background:#0d1a30;">
          <div class="panel-title">
            <span id="mallaEditTituloHeader">✏️ Editar Sesión en Grilla</span>
            <button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11.5px;" onclick="cerrarEditorSesionMalla()">✖ Cerrar</button>
          </div>
          <input type="hidden" id="mallaEditSesionId" />
          <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap:10px; align-items:end;">
            <div>
              <label class="field-label">📚 Materia del Catálogo</label>
              <select id="mallaEditMateriaSelect"></select>
            </div>
            <div>
              <label class="field-label">👨‍🏫 Instructor Asignado</label>
              <input type="text" id="mallaEditInstructor" placeholder="Ej: Wendy / Jeyfreer" />
            </div>
            <div>
              <label class="field-label">🏫 Aula / Salón</label>
              <input type="text" id="mallaEditAula" placeholder="Ej: Salón Teoría 1" />
            </div>
            <div style="display:flex; gap:6px;">
              <button type="button" class="btn btn-success" style="flex:1; justify-content:center;" onclick="guardarEdicionSesionMalla()">💾 Guardar</button>
              <button type="button" class="btn btn-danger" style="padding:8px 12px;" title="Quitar clase de esta franja" onclick="eliminarSesionMalla()">🗑️</button>
            </div>
          </div>
        </div>

        <!-- PANEL DE LA CUADRÍCULA SEMANAL / 8 DÍAS -->
        <div class="panel">
          <div class="panel-title">
            <div>
              <span id="mallaGrillaTitulo">🗓️ Vista Previa Interactiva — Grilla Académica de 8 Días</span>
              <span style="font-size:11.5px; color:#94a3b8; margin-left:8px;">(Haz clic en cualquier clase para cambiar materia, instructor o salón)</span>
            </div>
            <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
              <span style="font-size:11.5px; color:#94a3b8;">Simular ruta alumno:</span>
              <button type="button" class="btn btn-outline malla-cat-filter active" data-cat="TODAS" style="padding:4px 9px; font-size:11.5px;" onclick="filtrarVistaCategoriaMalla('TODAS', this)">👁️ Todas</button>
              <button type="button" class="btn btn-outline malla-cat-filter" data-cat="A2" style="padding:4px 9px; font-size:11.5px;" onclick="filtrarVistaCategoriaMalla('A2', this)">🏍️ Moto A2</button>
              <button type="button" class="btn btn-outline malla-cat-filter" data-cat="B1" style="padding:4px 9px; font-size:11.5px;" onclick="filtrarVistaCategoriaMalla('B1', this)">🚗 Particular B1</button>
              <button type="button" class="btn btn-outline malla-cat-filter" data-cat="C1" style="padding:4px 9px; font-size:11.5px;" onclick="filtrarVistaCategoriaMalla('C1', this)">🚕 Público C1</button>
            </div>
          </div>

          <div id="mallaGrillaVacia" style="text-align:center; padding:34px 16px; color:#94a3b8;">
            <div style="font-size:32px; margin-bottom:8px;">🗓️</div>
            <div style="font-size:14px; font-weight:700; color:#e2e8f0; margin-bottom:6px;">Aún no has generado una malla horaria de 8 días</div>
            <div style="font-size:12.5px; margin-bottom:14px;">Pulsa <b>"🧠 Generar Borrador 8 Días"</b> para crear una programación optimizada sin colisiones ni duplicados, o carga primero el histórico de tu Google Calendar.</div>
            <button type="button" class="btn btn-primary" onclick="generarBorradorMalla(false)">⚡ Generar Primera Malla Inteligente Ahora</button>
          </div>

          <div id="mallaGrillaWrap" class="malla-grid-wrap" style="display:none;"></div>

          <!-- Carga de Instructores del Borrador -->
          <div id="mallaInstructoresBar" style="display:none; margin-top:12px; padding:10px 12px; border-radius:9px; background:#09101d; border:1px solid #243554; font-size:12px;"></div>
        </div>
      </div>

      <!-- SUB-TAB 2: CATÁLOGO DE MATERIAS (SQLITE) -->
      <div id="mallaSubCatalogo" style="display:none;">
        <div class="panel" style="margin-bottom:14px;">
          <div class="panel-title">
            <span>➕ Agregar o Editar Materia en el Plan de Estudios Teórico</span>
            <span class="badge badge-info">Persistencia SQLite</span>
          </div>
          <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(155px, 1fr)); gap:10px; align-items:end;">
            <div>
              <label class="field-label">Módulo Base</label>
              <select id="matCatModulo">
                <option value="SEÑALIZACION">SEÑALIZACION</option>
                <option value="NORMAS">NORMAS</option>
                <option value="MOVILIDAD">MOVILIDAD</option>
                <option value="VEHICULO">VEHICULO</option>
                <option value="SABERES_A2">SABERES_A2</option>
                <option value="SABERES_B1">SABERES_B1</option>
                <option value="SABERES_C1">SABERES_C1</option>
                <option value="PRIMEROS_AUXILIOS">PRIMEROS_AUXILIOS</option>
              </select>
            </div>
            <div>
              <label class="field-label">N° Sesión</label>
              <input type="number" id="matCatSesion" value="1" min="1" max="10" />
            </div>
            <div style="grid-column: span 2;">
              <label class="field-label">Título Oficial Google Calendar</label>
              <input type="text" id="matCatTitulo" placeholder="Ej: VEHICULO 4---MOTO-PARTICULAR-PUBLICO" />
            </div>
            <div>
              <label class="field-label">Color Google Calendar</label>
              <select id="matCatColor">
                <option value="4">Salmón (Señalización)</option>
                <option value="7">Azul (Normas)</option>
                <option value="2">Verde (Movilidad)</option>
                <option value="6">Naranja (Vehículo)</option>
                <option value="1">Lavanda (Saberes A2)</option>
                <option value="9">Índigo (Saberes B1)</option>
                <option value="11">Rojo (Saberes C1)</option>
                <option value="5">Amarillo (Especial)</option>
              </select>
            </div>
            <div>
              <label class="field-label">Categorías</label>
              <div style="display:flex; gap:8px; font-size:12px; padding:7px 0;">
                <label style="display:flex; gap:3px; align-items:center;"><input type="checkbox" class="mat-cat-chk" value="A2" checked style="width:auto;"/> A2</label>
                <label style="display:flex; gap:3px; align-items:center;"><input type="checkbox" class="mat-cat-chk" value="B1" checked style="width:auto;"/> B1</label>
                <label style="display:flex; gap:3px; align-items:center;"><input type="checkbox" class="mat-cat-chk" value="C1" checked style="width:auto;"/> C1</label>
              </div>
            </div>
            <div>
              <label class="field-label">Instructor Habitual</label>
              <input type="text" id="matCatInstructor" placeholder="Opcional" />
            </div>
            <div>
              <button type="button" class="btn btn-success" style="width:100%; justify-content:center;" onclick="guardarMateriaCatalogoMalla()">💾 Guardar Materia</button>
            </div>
          </div>
        </div>

        <div class="panel">
          <div class="panel-title">
            <span>📚 Inventario Normalizado de Materias Teóricas</span>
            <span class="badge badge-success" id="mallaCatalogoCountBadge">0 materias</span>
          </div>
          <div class="table-wrap" style="max-height:460px;">
            <table>
              <thead>
                <tr>
                  <th>Código</th>
                  <th>Módulo / Sesión</th>
                  <th>Título Oficial (Google Calendar)</th>
                  <th>Categorías</th>
                  <th>Obligatoria</th>
                  <th>Frec. Hist.</th>
                  <th>Instructor Default</th>
                  <th>Acciones</th>
                </tr>
              </thead>
              <tbody id="mallaCatalogoTbody"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- SUB-TAB 3: HISTÓRICO PARSEADO DE GOOGLE CALENDAR -->
      <div id="mallaSubHistorico" style="display:none;">
        <div class="kpi-grid" style="margin-bottom:14px;">
          <div class="kpi-card"><div class="kpi-label">Eventos Analizados</div><div class="kpi-val" id="mallaHistTotal">0</div><div class="kpi-sub" id="mallaHistRango">Sin sincronizar</div></div>
          <div class="kpi-card"><div class="kpi-label">Clases Teóricas</div><div class="kpi-val" style="color:#4ade80;" id="mallaHistTeoria">0</div><div class="kpi-sub">Normalizadas al catálogo</div></div>
          <div class="kpi-card"><div class="kpi-label">Overlays Instructor</div><div class="kpi-val" style="color:#c084fc;" id="mallaHistInst">0</div><div class="kpi-sub">Cruzados por franja</div></div>
          <div class="kpi-card"><div class="kpi-label">Bloqueos / Recesos</div><div class="kpi-val" style="color:#f87171;" id="mallaHistBloq">0</div><div class="kpi-sub">Respetados por el CSP</div></div>
        </div>

        <div class="panel">
          <div class="panel-title">
            <span>📜 Eventos Históricos Procesados por el Parser Académico</span>
            <div style="display:flex; gap:8px; flex-wrap:wrap;">
              <select id="mallaHistFiltroTipo" onchange="cargarHistorialMalla()" style="width:auto;">
                <option value="TODOS">Todos los tipos</option>
                <option value="CLASE_TEORICA">📘 Solo Clases Teóricas</option>
                <option value="INSTRUCTOR_AUX">👨‍🏫 Solo Overlays Instructor</option>
                <option value="BLOQUEO">🚫 Solo Bloqueos (AQUI NO)</option>
                <option value="RECESO">☕ Solo Recesos</option>
              </select>
              <button type="button" class="btn btn-outline" style="padding:5px 10px; font-size:12px;" onclick="cargarPlantillaRealCeaMalla()">🧪 Cargar Semana 49 Real</button>
              <button type="button" class="btn btn-primary" style="padding:5px 10px; font-size:12px;" onclick="sincronizarHistoricoMalla()">🔄 Sincronizar desde GCal</button>
            </div>
          </div>
          <div class="table-wrap" style="max-height:460px;">
            <table>
              <thead>
                <tr>
                  <th>Fecha</th>
                  <th>Horario</th>
                  <th>Tipo</th>
                  <th>Título Original (Google Calendar)</th>
                  <th>Código Normalizado</th>
                  <th>Categorías</th>
                  <th>Instructor Detectado</th>
                </tr>
              </thead>
              <tbody id="mallaHistoricoTbody"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- SUB-TAB 4: CONEXIÓN GOOGLE CALENDAR (SERVICE ACCOUNT) Y FRANJAS -->
      <div id="mallaSubConfig" style="display:none;">
        <div class="grid-2" style="gap:14px; margin-bottom:14px;">
          <div class="panel">
            <div class="panel-title">
              <span>🔐 Credenciales Service Account (Google Calendar API)</span>
              <button type="button" class="btn btn-outline" style="padding:4px 10px; font-size:11.5px;" onclick="probarConexionGCalMalla()">🔍 Probar Conexión</button>
            </div>
            <div style="background:#09101d; border:1px solid #243554; border-radius:10px; padding:12px; margin-bottom:12px; font-size:12.5px;">
              <div><b>Correo Service Account:</b> <code id="mallaCfgSaEmail" style="color:#38bdf8;">Cargando...</code></div>
              <div style="margin-top:4px;"><b>Proyecto GCP:</b> <code id="mallaCfgSaProject">-</code> &nbsp;|&nbsp; <b>Origen:</b> <code id="mallaCfgSaSource">-</code></div>
              <div style="margin-top:6px; color:#94a3b8; font-size:11.5px;">
                Comparte tu calendario de alumnos en Google Calendar con este correo dándole permiso <b>"Hacer cambios en eventos"</b>, e ingresa el <b>Calendar ID</b> abajo (normalmente el correo Gmail propietario o el ID <code>...@group.calendar.google.com</code>).
              </div>
            </div>

            <div style="display:flex; flex-direction:column; gap:10px;">
              <div>
                <label class="field-label">📌 Calendar ID Principal (Lectura y Publicación)</label>
                <input type="text" id="mallaCfgPrimaryCalId" placeholder="Ej: autorientecea@gmail.com o xxxxx@group.calendar.google.com" />
              </div>
              <div id="mallaDiscoveredCalsWrap" style="display:none; background:#09101d; border:1px solid #1e3a5f; border-radius:8px; padding:9px; font-size:12px;"></div>
              <div>
                <label class="field-label">👨‍🏫 Instructores Activos para Rotación (separados por coma)</label>
                <input type="text" id="mallaCfgInstructores" placeholder="Wendy, Jeyfreer, Wilfer, Miguel Reyes" />
              </div>
              <div>
                <label class="field-label">🏫 Salones Disponibles (separados por coma)</label>
                <input type="text" id="mallaCfgAulas" placeholder="Salón Teoría 1" />
              </div>
              <div>
                <label class="field-label">🎉 Festivos a Excluir (YYYY-MM-DD, separados por coma)</label>
                <input type="text" id="mallaCfgFestivos" placeholder="Ej: 2026-12-08, 2026-12-25" />
              </div>
              <button type="button" class="btn btn-primary" style="width:100%; justify-content:center;" onclick="guardarConfigCalendarioMalla()">
                💾 Guardar Configuración y Verificar Calendario
              </button>
            </div>
          </div>

          <div class="panel">
            <div class="panel-title">
              <span>🕒 Franjas Horarias Operativas (Lunes–Viernes y Sábado)</span>
              <span class="badge badge-info">Bloques de 90 min</span>
            </div>
            <div style="font-size:12px; color:#94a3b8; margin-bottom:10px;">
              Basadas en la operación real de CEA Auto Oriente (incluye <b>RECESO-12 a 2PM</b> y ajuste de tarde los sábados 1:00–2:30 PM y 3:00–4:30 PM).
            </div>
            <div class="table-wrap" style="max-height:360px;">
              <table>
                <thead>
                  <tr>
                    <th>Tipo Día</th>
                    <th>Horario</th>
                    <th>Jornada</th>
                    <th>Etiqueta</th>
                  </tr>
                </thead>
                <tbody id="mallaFranjasTbody"></tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>

  </div>

  <script>
    let AUDIT_DATA = null;
    let BOT_DATA = null;
    let ACTIVE_TAB = 'todas_matriculas';
    let ACTIVE_MODULE = 'mod_cartera';
    let FILTRO_ANIO_GLOBAL = '2026';
    let chartMensualInstance = null;
    let chartCarteraInstance = null;

    const fmtCOP = (val) => '$' + Math.round(Number(val || 0)).toLocaleString('es-CO');

    function obtenerAnioDeRegistro(r) {
      if (!r) return 'SIN_ANIO';
      if (r.ANIO && r.ANIO !== 'SIN_ANIO') return String(r.ANIO);
      const f = String(r.FECHAINSCRIPCION || r.FECHA_PRIMERA_INSC || r.mes || '');
      if (f.length >= 4 && /^\d{4}/.test(f)) return f.slice(0, 4);
      return 'SIN_ANIO';
    }

    function toggleManualMatriculaDrawer(forceOpen) {
      const dr = document.getElementById('manualMatriculaDrawer');
      if (!dr) return;
      if (typeof forceOpen === 'boolean') {
        dr.classList.toggle('open', forceOpen);
      } else {
        dr.classList.toggle('open');
      }
      const fIn = document.getElementById('man_fecha');
      if (fIn && !fIn.value) {
        fIn.value = new Date().toISOString().slice(0, 10);
      }
    }

    function limpiarFormularioMatriculaManual() {
      ['man_mat', 'man_doc', 'man_alumno'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
      });
      const catEl = document.getElementById('man_cat');
      if (catEl) catEl.value = 'A2';
      const convEl = document.getElementById('man_convenio');
      if (convEl) convEl.value = 'CEA AUTO ORIENTE';
      const fecEl = document.getElementById('man_fecha');
      if (fecEl) fecEl.value = new Date().toISOString().slice(0, 10);
      const vcEl = document.getElementById('man_valor_curso');
      if (vcEl) vcEl.value = '1000000';
      const abEl = document.getElementById('man_abonos');
      if (abEl) abEl.value = '0';
      const exEl = document.getElementById('man_abono_extra');
      if (exEl) exEl.value = '0';
      const estEl = document.getElementById('man_estado');
      if (estEl) estEl.value = 'ACTIVA';
    }

    function cargarMatriculaEnEditorManual(numMatricula) {
      if (!AUDIT_DATA || !AUDIT_DATA.hallazgos) return;
      const lista = AUDIT_DATA.hallazgos.todas_matriculas || [];
      const reg = lista.find(x => String(x.NUMEROMATRICULA || '') === String(numMatricula || ''));
      if (!reg) return;
      toggleManualMatriculaDrawer(true);
      document.getElementById('man_mat').value = reg.NUMEROMATRICULA || '';
      document.getElementById('man_doc').value = reg.NUMERODOCUMENTO || '';
      document.getElementById('man_alumno').value = reg.ALUMNO || '';
      document.getElementById('man_cat').value = reg.CATEGORIA || 'A2';
      document.getElementById('man_convenio').value = reg.CONVENIO_NORM || reg.CONVENIO || 'CEA AUTO ORIENTE';
      document.getElementById('man_fecha').value = reg.FECHAINSCRIPCION || new Date().toISOString().slice(0, 10);
      document.getElementById('man_valor_curso').value = Math.round(Number(reg.VALORCURSO || 0));
      document.getElementById('man_abonos').value = Math.round(Number(reg.ABONOS || 0));
      document.getElementById('man_abono_extra').value = '0';
      document.getElementById('man_estado').value = reg.ESTADO || 'ACTIVA';
      const dr = document.getElementById('manualMatriculaDrawer');
      if (dr) dr.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }

    function autocompletarMatriculaManualPorNumero() {
      if (!AUDIT_DATA || !AUDIT_DATA.hallazgos) return;
      const matVal = (document.getElementById('man_mat').value || '').trim();
      if (!matVal) return;
      const lista = AUDIT_DATA.hallazgos.todas_matriculas || [];
      const reg = lista.find(x => String(x.NUMEROMATRICULA || '').toLowerCase() === matVal.toLowerCase());
      if (reg) {
        document.getElementById('man_doc').value = reg.NUMERODOCUMENTO || '';
        document.getElementById('man_alumno').value = reg.ALUMNO || '';
        document.getElementById('man_cat').value = reg.CATEGORIA || 'A2';
        document.getElementById('man_convenio').value = reg.CONVENIO_NORM || reg.CONVENIO || 'CEA AUTO ORIENTE';
        document.getElementById('man_fecha').value = reg.FECHAINSCRIPCION || '';
        document.getElementById('man_valor_curso').value = Math.round(Number(reg.VALORCURSO || 0));
        document.getElementById('man_abonos').value = Math.round(Number(reg.ABONOS || 0));
        document.getElementById('man_estado').value = reg.ESTADO || 'ACTIVA';
      }
    }

    async function guardarMatriculaManualBD() {
      const payload = {
        action: 'cartera_guardar_matricula_manual',
        numero_matricula: (document.getElementById('man_mat').value || '').trim(),
        cedula: (document.getElementById('man_doc').value || '').trim(),
        alumno: (document.getElementById('man_alumno').value || '').trim(),
        categoria: document.getElementById('man_cat').value,
        convenio: (document.getElementById('man_convenio').value || 'CEA AUTO ORIENTE').trim(),
        fecha_inscripcion: document.getElementById('man_fecha').value,
        valor_curso: Number(document.getElementById('man_valor_curso').value || 0),
        abonos: Number(document.getElementById('man_abonos').value || 0),
        abono_adicional: Number(document.getElementById('man_abono_extra').value || 0),
        estado: document.getElementById('man_estado').value,
      };
      const toast = document.getElementById('manualMatriculaToast');
      if (!payload.cedula && !payload.alumno && !payload.numero_matricula) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Ingresa al menos la Cédula y el Nombre del Alumno (o el N° de Matrícula).';
        return;
      }
      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Guardando y recalculando Base de Datos Histórica...';
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload),
        });
        const data = await res.json();
        if (data.ok && data.hallazgos) {
          AUDIT_DATA = data;
          actualizarVista();
          document.getElementById('man_abono_extra').value = '0';
          if (data.registro) {
            document.getElementById('man_mat').value = data.registro.NUMEROMATRICULA || '';
            document.getElementById('man_abonos').value = Math.round(Number(data.registro.ABONOS || 0));
          }
          toast.className = 'status-toast ok';
          toast.textContent = data.message || '✅ Base de Datos Histórica actualizada.';
        } else {
          toast.className = 'status-toast err';
          toast.textContent = '❌ ' + (data.message || data.error || 'No se pudo guardar.');
        }
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error de red: ' + err;
      }
    }

    function togglePanelHistoricoAnios(forceOpen) {
      const body = document.getElementById('historicoAniosBody');
      const btn = document.getElementById('btnToggleHistoricoAnios');
      if (!body) return;
      const isCurrentlyOpen = body.style.display !== 'none';
      const nextOpen = (typeof forceOpen === 'boolean') ? forceOpen : !isCurrentlyOpen;
      body.style.display = nextOpen ? 'block' : 'none';
      if (btn) {
        btn.textContent = nextOpen ? '📂 Ocultar Histórico ▴' : '📂 Ver Histórico (Otros Años) ▾';
      }
    }

    function cambiarFiltroAnioGlobal(anioSel) {
      FILTRO_ANIO_GLOBAL = anioSel || '2026';
      const selEl = document.getElementById('filterAnioCarteraSelect');
      if (selEl && selEl.value !== FILTRO_ANIO_GLOBAL) {
        selEl.value = FILTRO_ANIO_GLOBAL;
      }
      const c1Sel = document.getElementById('chart1ModeSelect');
      if (c1Sel) {
        if (FILTRO_ANIO_GLOBAL === '2026') c1Sel.value = 'ANIO_ACTUAL';
        else if (FILTRO_ANIO_GLOBAL === '2025') c1Sel.value = 'ANIO_2025';
        else if (FILTRO_ANIO_GLOBAL === '2024') c1Sel.value = 'ANIO_2024';
        else if (FILTRO_ANIO_GLOBAL === 'TODOS' && c1Sel.value.startsWith('ANIO_202')) c1Sel.value = 'COMPARAR_VENTAS_ANIOS';
      }
      actualizarVista();
    }

    function obtenerBusquedaLimpia(inputId) {
      const el = document.getElementById(inputId);
      if (!el) return '';
      let val = (el.value || '').trim().toLowerCase();
      const currUser = (window.__INITIAL_USER__ && window.__INITIAL_USER__.username) ? String(window.__INITIAL_USER__.username).toLowerCase() : '';
      if (['admin', 'recepcion', 'profesores', 'pesv', currUser].includes(val) && val !== '') {
        el.value = '';
        return '';
      }
      return val;
    }

    function toggleTarifas() {
      document.getElementById('tarifasDrawer').classList.toggle('open');
    }

    function toggleHeaderDropdown(ev) {
      if (ev) ev.stopPropagation();
      const dd = document.getElementById('headerDropdownMenu');
      if (dd) dd.classList.toggle('open');
    }

    function cerrarHeaderDropdown() {
      const dd = document.getElementById('headerDropdownMenu');
      if (dd) dd.classList.remove('open');
    }

    document.addEventListener('click', (ev) => {
      const wrap = document.getElementById('headerMenuWrap');
      const dd = document.getElementById('headerDropdownMenu');
      if (dd && dd.classList.contains('open') && wrap && !wrap.contains(ev.target)) {
        dd.classList.remove('open');
      }
      const rWrap = document.getElementById('runtMenuWrap');
      const rDd = document.getElementById('runtDropdownMenu');
      if (rDd && rDd.classList.contains('open') && rWrap && !rWrap.contains(ev.target)) {
        rDd.classList.remove('open');
      }
      const rvWrap = document.getElementById('runtVistasWrap');
      const rvDd = document.getElementById('runtVistasDropdown');
      if (rvDd && rvDd.classList.contains('open') && rvWrap && !rvWrap.contains(ev.target)) {
        rvDd.classList.remove('open');
      }
      const rfWrap = document.getElementById('runtFiltrosWrap');
      const rfDd = document.getElementById('runtFiltrosDropdown');
      if (rfDd && rfDd.classList.contains('open') && rfWrap && !rfWrap.contains(ev.target)) {
        rfDd.classList.remove('open');
      }
      const rColPop = document.getElementById('runtSheetsColPopover');
      if (rColPop && rColPop.classList.contains('open') && !rColPop.contains(ev.target) && !(ev.target.closest && ev.target.closest('.th-filter-btn'))) {
        rColPop.classList.remove('open');
      }
    });

    let RUNT_FILTRO_SIN_FECHA_CARGUE = false;
    let RUNT_FILTRO_SIN_FECHA_REG = false;
    let RUNT_COL_FILTERS = {}; // { colKey: Set(['A2', '__VACIO__', ...]) }
    let RUNT_COL_SORT = { col: null, dir: null }; // { col: 'categoria', dir: 'asc'|'desc' }
    let RUNT_POPOVER_COL_ACTUAL = null;

    const RUNT_COL_META = {
      nombre: { label: 'Alumno', numeric: false, get: r => String(r.nombre || '').trim() },
      cedula: { label: 'Cédula', numeric: false, get: r => String(r.cedula || '').trim() },
      categoria: { label: 'Categoría', numeric: false, get: r => String(r.categoria || '').trim() },
      prioridad: { label: 'Prioridad', numeric: false, get: r => String(r.prioridad || '').trim() },
      fecha_matricula: { label: 'Fecha Matrícula', numeric: false, isDate: true, get: r => String(r.fecha_matricula || '').trim() },
      fecha_registro_runt: { label: 'Fecha Registro RUNT', numeric: false, isDate: true, get: r => String(r.fecha_registro_runt || '').trim() },
      vence_90_dias: { label: 'Vence 90 Días', numeric: false, isDate: true, get: r => String(r.vence_90_dias || '').trim() },
      vigencia: {
        label: 'Vigencia', numeric: false,
        get: r => r.semaforo_90 === 'VENCIDO' ? '❌ VENCIDO' : (r.semaforo_90 === 'POR_VENCER' ? '⚠️ POR VENCER' : '✅ VIGENTE')
      },
      teoria: { label: 'Teoría (h)', numeric: true, get: r => String(r.teoria ?? 0) },
      taller: { label: 'Taller (h)', numeric: true, get: r => String(r.taller ?? 0) },
      practica: { label: 'Práctica (h)', numeric: true, get: r => String(r.practica ?? 0) },
      clases_cargadas: { label: 'Clases Cargadas', numeric: true, get: r => String(r.clases_cargadas ?? 0) },
      estado_runt: {
        label: 'Actividad RUNT', numeric: false,
        get: r => r.estado_runt === 'CARGADO RUNT' ? '✅ CARGADO RUNT' : '⚠️ PENDIENTE RUNT'
      },
      fecha_cargue: { label: 'Fecha Cargue', numeric: false, isDate: true, get: r => String(r.fecha_cargue || '').trim() },
      cargue_diario: { label: 'Cargue Diario', numeric: false, get: r => String(r.cargue_diario || '').trim() },
      instructor: { label: 'Instructor', numeric: false, get: r => String(r.instructor || '').trim() },
      hora_registro: { label: 'Hora Registro', numeric: false, get: r => String(r.hora_registro || '').trim() },
    };

    function valorColumnaRunt(r, colKey) {
      const meta = RUNT_COL_META[colKey];
      if (!meta) return '';
      const raw = String(meta.get(r) ?? '').trim();
      return raw === '' ? '__VACIO__' : raw;
    }

    function abrirPopoverColumnaRunt(colKey, triggerEl, ev) {
      if (ev) ev.stopPropagation();
      const meta = RUNT_COL_META[colKey];
      const pop = document.getElementById('runtSheetsColPopover');
      const listEl = document.getElementById('runtColPopList');
      const titleEl = document.getElementById('runtColPopTitle');
      const searchEl = document.getElementById('runtColPopSearch');
      const countEl = document.getElementById('runtColPopCount');
      if (!meta || !pop || !listEl) return;

      RUNT_POPOVER_COL_ACTUAL = colKey;
      if (titleEl) titleEl.textContent = `Filtrar: ${meta.label}`;
      if (searchEl) searchEl.value = '';

      // Filas base respetando los demás filtros (para estado_runt usamos toda la hoja para poder alternar Pendiente/Cargado)
      const filasBase = obtenerFilasFiltradasPracticaRunt(colKey, colKey === 'estado_runt');
      const counts = new Map();
      filasBase.forEach(r => {
        const v = valorColumnaRunt(r, colKey);
        counts.set(v, (counts.get(v) || 0) + 1);
      });
      // Incluir valores ya seleccionados aunque actualmente tengan 0
      const activeSet = RUNT_COL_FILTERS[colKey];
      if (activeSet) {
        activeSet.forEach(v => { if (!counts.has(v)) counts.set(v, 0); });
      }

      const vals = Array.from(counts.keys()).sort((a, b) => {
        if (a === '__VACIO__') return -1;
        if (b === '__VACIO__') return 1;
        if (meta.numeric) return Number(a) - Number(b);
        if (meta.isDate) return b.localeCompare(a, 'es');
        return a.localeCompare(b, 'es');
      });

      listEl.innerHTML = vals.map(v => {
        const isChecked = !activeSet || activeSet.has(v);
        const display = v === '__VACIO__' ? '(Vacío)' : v;
        const safeVal = v.replace(/"/g, '&quot;');
        const safeDisp = display.replace(/</g, '&lt;');
        return `<label class="sheets-col-item" data-search="${display.toLowerCase().replace(/"/g, '&quot;')}">
          <span style="display:flex; align-items:center; gap:7px; overflow:hidden;">
            <input type="checkbox" class="runt-col-chk" value="${safeVal}" ${isChecked ? 'checked' : ''} />
            <span style="white-space:nowrap; overflow:hidden; text-overflow:ellipsis; ${v === '__VACIO__' ? 'color:#fde68a; font-style:italic;' : ''}">${safeDisp}</span>
          </span>
          <span style="font-size:11px; color:#94a3b8;">${counts.get(v)}</span>
        </label>`;
      }).join('') || '<div style="padding:10px; font-size:12px; color:#94a3b8; text-align:center;">Sin valores</div>';

      if (countEl) countEl.textContent = `Mostrando ${vals.length}`;

      // Posicionar popover flotante dentro del viewport
      pop.classList.add('open');
      const rect = triggerEl ? triggerEl.getBoundingClientRect() : { left: 100, bottom: 150 };
      const popW = pop.offsetWidth || 285;
      const popH = pop.offsetHeight || 360;
      let left = Math.min(Math.max(10, rect.left), window.innerWidth - popW - 12);
      let top = rect.bottom + 6;
      if (top + popH > window.innerHeight - 10) {
        top = Math.max(10, window.innerHeight - popH - 12);
      }
      pop.style.left = `${left}px`;
      pop.style.top = `${top}px`;
    }

    function cerrarPopoverColumnaRunt() {
      const pop = document.getElementById('runtSheetsColPopover');
      if (pop) pop.classList.remove('open');
      RUNT_POPOVER_COL_ACTUAL = null;
    }

    function filtrarListaPopoverColumnaRunt() {
      const q = ((document.getElementById('runtColPopSearch') || {}).value || '').trim().toLowerCase();
      let vis = 0;
      document.querySelectorAll('#runtColPopList .sheets-col-item').forEach(it => {
        const txt = it.getAttribute('data-search') || '';
        const show = !q || txt.includes(q);
        it.style.display = show ? 'flex' : 'none';
        if (show) vis++;
      });
      const countEl = document.getElementById('runtColPopCount');
      if (countEl) countEl.textContent = `Mostrando ${vis}`;
    }

    function marcarTodosPopoverColumnaRunt(marcar) {
      document.querySelectorAll('#runtColPopList .sheets-col-item').forEach(it => {
        if (it.style.display === 'none') return;
        const chk = it.querySelector('.runt-col-chk');
        if (chk) chk.checked = Boolean(marcar);
      });
    }

    function aceptarPopoverColumnaRunt() {
      const colKey = RUNT_POPOVER_COL_ACTUAL;
      if (!colKey) { cerrarPopoverColumnaRunt(); return; }
      const chks = Array.from(document.querySelectorAll('#runtColPopList .runt-col-chk'));
      const checkedVals = chks.filter(c => c.checked).map(c => c.value);
      if (checkedVals.length === chks.length) {
        delete RUNT_COL_FILTERS[colKey];
      } else {
        RUNT_COL_FILTERS[colKey] = new Set(checkedVals);
      }
      // Si el usuario eligió ver CARGADO RUNT desde el embudo de Actividad RUNT, asegurar vista completa
      if (colKey === 'estado_runt' && checkedVals.includes('✅ CARGADO RUNT') && ACTIVE_RUNT_TAB !== 'TODOS_PRACTICA') {
        ACTIVE_RUNT_TAB = 'TODOS_PRACTICA';
        actualizarBotonVistaRunt();
      }
      cerrarPopoverColumnaRunt();
      renderizarTablaHojaRunt();
    }

    function ordenarColumnaRunt(dir) {
      if (!RUNT_POPOVER_COL_ACTUAL) return;
      RUNT_COL_SORT = { col: RUNT_POPOVER_COL_ACTUAL, dir };
      cerrarPopoverColumnaRunt();
      renderizarTablaHojaRunt();
    }

    function toggleRuntFiltrosMenu(ev) {
      if (ev) ev.stopPropagation();
      cerrarRuntVistasMenu();
      cerrarRuntDropdown();
      cerrarPopoverColumnaRunt();
      const dd = document.getElementById('runtFiltrosDropdown');
      if (dd) dd.classList.toggle('open');
    }

    function cerrarRuntFiltrosMenu() {
      const dd = document.getElementById('runtFiltrosDropdown');
      if (dd) dd.classList.remove('open');
    }

    function obtenerIsoFechaOffsetRunt(offsetDias = 0) {
      const d = new Date();
      d.setDate(d.getDate() + Number(offsetDias || 0));
      const y = d.getFullYear();
      const m = String(d.getMonth() + 1).padStart(2, '0');
      const day = String(d.getDate()).padStart(2, '0');
      return `${y}-${m}-${day}`;
    }

    function setFechaCargueFiltroRunt(modo) {
      const el = document.getElementById('rf_fecha_cargue');
      delete RUNT_COL_FILTERS['fecha_cargue'];
      if (modo === 'SIN') {
        RUNT_FILTRO_SIN_FECHA_CARGUE = true;
        if (el) el.value = '';
      } else {
        RUNT_FILTRO_SIN_FECHA_CARGUE = false;
        if (el) el.value = obtenerIsoFechaOffsetRunt(modo);
      }
      aplicarFiltrosColumnasRunt();
    }

    function setFechaRegRuntFiltro(modo) {
      const el = document.getElementById('rf_fecha_reg');
      delete RUNT_COL_FILTERS['fecha_registro_runt'];
      if (modo === 'SIN') {
        RUNT_FILTRO_SIN_FECHA_REG = true;
        if (el) el.value = '';
      } else {
        RUNT_FILTRO_SIN_FECHA_REG = false;
        if (el) el.value = obtenerIsoFechaOffsetRunt(modo);
      }
      aplicarFiltrosColumnasRunt();
    }

    function aplicarFiltroRapidoRunt(modo) {
      const elFecha = document.getElementById('rf_fecha_cargue');
      const elFechaReg = document.getElementById('rf_fecha_reg');
      const elDiario = document.getElementById('rf_cargue_diario');
      const elAct = document.getElementById('rf_actividad');
      if (modo === 'PENDIENTES_SIN_CARGUE') {
        delete RUNT_COL_FILTERS['estado_runt'];
        delete RUNT_COL_FILTERS['fecha_cargue'];
        if (elAct) elAct.value = 'PENDIENTE RUNT';
        RUNT_FILTRO_SIN_FECHA_CARGUE = true;
        if (elFecha) elFecha.value = '';
        ACTIVE_RUNT_TAB = 'TODOS_PRACTICA';
        actualizarBotonVistaRunt();
      } else if (modo === 'CARGUE_AYER') {
        delete RUNT_COL_FILTERS['fecha_cargue'];
        RUNT_FILTRO_SIN_FECHA_CARGUE = false;
        if (elFecha) elFecha.value = obtenerIsoFechaOffsetRunt(-1);
        ACTIVE_RUNT_TAB = 'TODOS_PRACTICA';
        actualizarBotonVistaRunt();
      } else if (modo === 'CARGUE_HOY') {
        delete RUNT_COL_FILTERS['fecha_cargue'];
        RUNT_FILTRO_SIN_FECHA_CARGUE = false;
        if (elFecha) elFecha.value = obtenerIsoFechaOffsetRunt(0);
        ACTIVE_RUNT_TAB = 'TODOS_PRACTICA';
        actualizarBotonVistaRunt();
      } else if (modo === 'REG_RUNT_HOY') {
        delete RUNT_COL_FILTERS['fecha_registro_runt'];
        RUNT_FILTRO_SIN_FECHA_REG = false;
        if (elFechaReg) elFechaReg.value = obtenerIsoFechaOffsetRunt(0);
        ACTIVE_RUNT_TAB = 'TODOS_PRACTICA';
        actualizarBotonVistaRunt();
      } else if (modo === 'SIN_REG_RUNT') {
        delete RUNT_COL_FILTERS['fecha_registro_runt'];
        RUNT_FILTRO_SIN_FECHA_REG = true;
        if (elFechaReg) elFechaReg.value = '';
        ACTIVE_RUNT_TAB = 'TODOS_PRACTICA';
        actualizarBotonVistaRunt();
      } else if (modo === 'DIARIO_PRACTICA') {
        delete RUNT_COL_FILTERS['cargue_diario'];
        if (elDiario) elDiario.value = 'PRACTICA';
      } else if (modo === 'DIARIO_TEORIA') {
        delete RUNT_COL_FILTERS['cargue_diario'];
        if (elDiario) elDiario.value = 'TEORIA';
      } else if (modo === 'DIARIO_TALLER') {
        delete RUNT_COL_FILTERS['cargue_diario'];
        if (elDiario) elDiario.value = 'TALLER';
      }
      aplicarFiltrosColumnasRunt();
    }

    function poblarOpcionesFiltrosRunt() {
      const rows = (RUNT_SHEET_DATA && RUNT_SHEET_DATA.practica) ? RUNT_SHEET_DATA.practica : [];
      const fillSel = (id, defaultLabel, values, addSinLabel) => {
        const el = document.getElementById(id);
        if (!el) return;
        const prev = el.value;
        const uniq = [...new Set(values.map(v => String(v || '').trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b));
        let html = `<option value="">${defaultLabel}</option>`;
        uniq.forEach(v => {
          const safe = v.replace(/"/g, '&quot;');
          html += `<option value="${safe}">${v}</option>`;
        });
        if (addSinLabel) html += `<option value="__SIN__">${addSinLabel}</option>`;
        el.innerHTML = html;
        if (prev && Array.from(el.options).some(o => o.value === prev)) el.value = prev;
      };
      fillSel('rf_prioridad', 'Todas las prioridades', rows.map(r => r.prioridad), '— (Vacío) —');
      fillSel('rf_instructor', 'Todos los instructores', rows.map(r => r.instructor), '— (Vacío) —');
      fillSel('rf_hora_reg', 'Todas las horas', rows.map(r => r.hora_registro), '— (Vacío) —');

      const diarioEl = document.getElementById('rf_cargue_diario');
      if (diarioEl) {
        const prevD = diarioEl.value;
        const extras = [...new Set(rows.map(r => String(r.cargue_diario || '').trim().toUpperCase()).filter(v => v && !['PRACTICA', 'TEORIA', 'TALLER', 'COMPLETO'].includes(v)))].sort();
        let html = `
          <option value="">Todos</option>
          <option value="PRACTICA">🚗 PRACTICA</option>
          <option value="TEORIA">📘 TEORIA</option>
          <option value="TALLER">🔧 TALLER</option>
          <option value="COMPLETO">✅ COMPLETO</option>
        `;
        extras.forEach(v => {
          const safe = v.replace(/"/g, '&quot;');
          html += `<option value="${safe}">${v}</option>`;
        });
        html += `<option value="__SIN__">— (Vacío) —</option>`;
        diarioEl.innerHTML = html;
        if (prevD && Array.from(diarioEl.options).some(o => o.value === prevD)) diarioEl.value = prevD;
      }
    }

    function obtenerFiltrosColumnasRunt() {
      const val = (id) => ((document.getElementById(id) || {}).value || '').trim();
      const fc = val('rf_fecha_cargue');
      if (fc) RUNT_FILTRO_SIN_FECHA_CARGUE = false;
      const fr = val('rf_fecha_reg');
      if (fr) RUNT_FILTRO_SIN_FECHA_REG = false;
      return {
        actividad: val('rf_actividad'),
        categoria: val('rf_categoria'),
        prioridad: val('rf_prioridad'),
        fecha_mat: val('rf_fecha_mat'),
        vence_90: val('rf_vence_90'),
        fecha_reg: RUNT_FILTRO_SIN_FECHA_REG ? '__SIN__' : fr,
        vigencia: val('rf_vigencia'),
        teoria: val('rf_teoria'),
        taller: val('rf_taller'),
        practica: val('rf_practica'),
        clases_cargadas: val('rf_clases_cargadas'),
        instructor: val('rf_instructor'),
        hora_reg: val('rf_hora_reg'),
        fecha_cargue: RUNT_FILTRO_SIN_FECHA_CARGUE ? '__SIN__' : fc,
        cargue_diario: val('rf_cargue_diario'),
      };
    }

    function limpiarFiltrosColumnasRunt(soloCampo = null) {
      const mapIds = {
        actividad: 'rf_actividad',
        categoria: 'rf_categoria',
        prioridad: 'rf_prioridad',
        fecha_mat: 'rf_fecha_mat',
        vence_90: 'rf_vence_90',
        fecha_reg: 'rf_fecha_reg',
        vigencia: 'rf_vigencia',
        teoria: 'rf_teoria',
        taller: 'rf_taller',
        practica: 'rf_practica',
        clases_cargadas: 'rf_clases_cargadas',
        instructor: 'rf_instructor',
        hora_reg: 'rf_hora_reg',
        fecha_cargue: 'rf_fecha_cargue',
        cargue_diario: 'rf_cargue_diario',
      };
      if (soloCampo && soloCampo.startsWith('col:')) {
        delete RUNT_COL_FILTERS[soloCampo.slice(4)];
      } else if (soloCampo === 'sort') {
        RUNT_COL_SORT = { col: null, dir: null };
      } else if (soloCampo && mapIds[soloCampo]) {
        const el = document.getElementById(mapIds[soloCampo]);
        if (el) el.value = '';
        if (soloCampo === 'fecha_cargue') RUNT_FILTRO_SIN_FECHA_CARGUE = false;
        if (soloCampo === 'fecha_reg') RUNT_FILTRO_SIN_FECHA_REG = false;
      } else {
        Object.values(mapIds).forEach(id => {
          const el = document.getElementById(id);
          if (el) el.value = '';
        });
        RUNT_FILTRO_SIN_FECHA_CARGUE = false;
        RUNT_FILTRO_SIN_FECHA_REG = false;
        RUNT_COL_FILTERS = {};
        RUNT_COL_SORT = { col: null, dir: null };
      }
      renderizarTablaHojaRunt();
    }

    function aplicarFiltrosColumnasRunt() {
      const fcEl = document.getElementById('rf_fecha_cargue');
      if (fcEl && fcEl.value) RUNT_FILTRO_SIN_FECHA_CARGUE = false;
      const frEl = document.getElementById('rf_fecha_reg');
      if (frEl && frEl.value) RUNT_FILTRO_SIN_FECHA_REG = false;
      const actVal = ((document.getElementById('rf_actividad') || {}).value || '').trim();
      if (actVal === 'CARGADO RUNT' && ACTIVE_RUNT_TAB !== 'TODOS_PRACTICA' && ACTIVE_RUNT_TAB !== 'CARGADOS_PRACTICA') {
        ACTIVE_RUNT_TAB = 'TODOS_PRACTICA';
        actualizarBotonVistaRunt();
      }
      renderizarTablaHojaRunt();
    }

    function renderizarChipsFiltrosRunt(totalMostrados) {
      const f = obtenerFiltrosColumnasRunt();
      const etiquetas = {
        actividad: 'Actividad RUNT',
        categoria: 'Cat.',
        prioridad: 'Prioridad',
        fecha_mat: 'Matrícula',
        vence_90: 'Vence 90d',
        fecha_reg: 'Reg. RUNT',
        vigencia: 'Vigencia',
        teoria: 'Teoría',
        taller: 'Taller',
        practica: 'Práctica',
        clases_cargadas: 'Cargadas',
        instructor: 'Instructor',
        hora_reg: 'Hora Reg.',
        fecha_cargue: 'Fecha Cargue',
        cargue_diario: 'Cargue Diario',
      };
      const activosMenu = Object.entries(f).filter(([, v]) => Boolean(v));
      const activosCols = Object.entries(RUNT_COL_FILTERS).filter(([, s]) => s && s instanceof Set);
      const totalActivos = activosMenu.length + activosCols.length + (RUNT_COL_SORT.col ? 1 : 0);

      const cntBadge = document.getElementById('runtFiltrosCountBadge');
      const btnMenu = document.getElementById('btnRuntFiltrosMenu');
      if (cntBadge) {
        cntBadge.textContent = totalActivos;
        cntBadge.style.display = totalActivos > 0 ? 'inline-block' : 'none';
      }
      if (btnMenu) {
        btnMenu.style.background = totalActivos > 0 ? 'rgba(56, 189, 248, 0.22)' : '';
      }
      const prevEl = document.getElementById('runtFiltrosPreviewCount');
      if (prevEl) {
        prevEl.textContent = `Mostrando ${totalMostrados} alumno(s)`;
      }
      const bar = document.getElementById('runtActiveFiltersBar');
      if (!bar) return;
      if (!totalActivos) {
        bar.style.display = 'none';
        bar.innerHTML = '';
        return;
      }
      bar.style.display = 'flex';
      const chips = [];
      activosMenu.forEach(([k, v]) => {
        const prettyV = v === '__SIN__' ? '(Vacío)' : v;
        chips.push(`<span class="badge badge-info" style="display:inline-flex; align-items:center; gap:5px; padding:4px 9px; font-size:11.5px;">
          <span><b>${etiquetas[k] || k}:</b> ${prettyV}</span>
          <button type="button" onclick="limpiarFiltrosColumnasRunt('${k}')" style="background:none; border:none; color:#fff; cursor:pointer; font-weight:800; padding:0 2px; line-height:1;">✖</button>
        </span>`);
      });
      activosCols.forEach(([colKey, setVals]) => {
        const lbl = (RUNT_COL_META[colKey] || {}).label || colKey;
        const arr = Array.from(setVals).map(v => v === '__VACIO__' ? '(Vacío)' : v);
        const resumen = arr.length === 0 ? 'Ninguno' : (arr.length <= 3 ? arr.join(', ') : `${arr.slice(0, 2).join(', ')} (+${arr.length - 2})`);
        chips.push(`<span class="badge badge-success" style="display:inline-flex; align-items:center; gap:5px; padding:4px 9px; font-size:11.5px;">
          <span><b>${lbl}:</b> ${resumen}</span>
          <button type="button" onclick="limpiarFiltrosColumnasRunt('col:${colKey}')" style="background:none; border:none; color:#fff; cursor:pointer; font-weight:800; padding:0 2px; line-height:1;">✖</button>
        </span>`);
      });
      if (RUNT_COL_SORT.col) {
        const lbl = (RUNT_COL_META[RUNT_COL_SORT.col] || {}).label || RUNT_COL_SORT.col;
        chips.push(`<span class="badge badge-purple" style="display:inline-flex; align-items:center; gap:5px; padding:4px 9px; font-size:11.5px;">
          <span><b>Orden:</b> ${lbl} ${RUNT_COL_SORT.dir === 'asc' ? '↑' : '↓'}</span>
          <button type="button" onclick="limpiarFiltrosColumnasRunt('sort')" style="background:none; border:none; color:#fff; cursor:pointer; font-weight:800; padding:0 2px; line-height:1;">✖</button>
        </span>`);
      }
      chips.push(`<button type="button" class="btn btn-outline" style="padding:3px 9px; font-size:11px;" onclick="limpiarFiltrosColumnasRunt()">🧹 Limpiar filtros</button>`);
      bar.innerHTML = chips.join('');
    }

    function toggleRuntVistasMenu(ev) {
      if (ev) ev.stopPropagation();
      const dd = document.getElementById('runtVistasDropdown');
      if (dd) dd.classList.toggle('open');
    }

    function cerrarRuntVistasMenu() {
      const dd = document.getElementById('runtVistasDropdown');
      if (dd) dd.classList.remove('open');
    }

    function actualizarBotonVistaRunt() {
      const items = document.querySelectorAll('#runtVistasDropdown .runt-vista-item');
      let labelTxt = '📋 Todos Pendientes';
      let countTxt = '0';
      items.forEach(it => {
        const isAct = it.getAttribute('data-tab') === ACTIVE_RUNT_TAB;
        it.style.background = isAct ? 'rgba(59, 130, 246, 0.24)' : '';
        it.style.color = isAct ? '#fff' : '';
        if (isAct) {
          const sp = it.querySelector('span:first-child');
          const bg = it.querySelector('.badge');
          if (sp) labelTxt = sp.textContent;
          if (bg) countTxt = bg.textContent;
        }
      });
      const lblEl = document.getElementById('runtVistaActualLabel');
      const cntEl = document.getElementById('runtVistaActualCount');
      if (lblEl) lblEl.textContent = labelTxt;
      if (cntEl) cntEl.textContent = countTxt;
    }

    function toggleRuntDropdown(ev) {
      if (ev) ev.stopPropagation();
      const dd = document.getElementById('runtDropdownMenu');
      if (dd) dd.classList.toggle('open');
    }

    function cerrarRuntDropdown() {
      const dd = document.getElementById('runtDropdownMenu');
      if (dd) dd.classList.remove('open');
    }

    function toggleRuntDrawer(tipo, forceOpen) {
      const idMap = {
        individual: 'runtIndividualDrawer',
        masivo: 'runtMasivoDrawer'
      };
      const targetId = idMap[tipo];
      const targetEl = document.getElementById(targetId);
      if (!targetEl) return;
      const otherId = tipo === 'individual' ? 'runtMasivoDrawer' : 'runtIndividualDrawer';
      const otherEl = document.getElementById(otherId);
      const willOpen = (typeof forceOpen === 'boolean') ? forceOpen : !targetEl.classList.contains('open');
      if (willOpen && otherEl) otherEl.classList.remove('open');
      targetEl.classList.toggle('open', willOpen);
      if (willOpen) {
        if (tipo === 'masivo') {
          const elBatchF = document.getElementById('rn_batch_fecha');
          if (elBatchF && !elBatchF.value) ajustarFechaBatchRunt(0);
        }
        targetEl.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      }
    }

    function toggleRuntGuia(forceOpen) {
      const box = document.getElementById('runtGuiaBox');
      if (!box) return;
      if (typeof forceOpen === 'boolean') box.classList.toggle('open', forceOpen);
      else box.classList.toggle('open');
    }

    function abrirRuntCorreccion() {
      toggleRuntDrawer('masivo', true);
      const det = document.getElementById('runtAvanzadoDetails');
      if (det) {
        det.open = true;
        det.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    }

    function seleccionarVistaExtraRunt(val) {
      if (!val) return;
      cambiarTabHojaRunt(val, null);
    }

    function toggleAnsvAdminDrawer() {
      const dr = document.getElementById('ansvAdminDrawer');
      if (!dr) return;
      dr.classList.toggle('open');
      if (dr.classList.contains('open')) {
        dr.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    }

    async function sincronizarAnsvInterno() {
      const btn = document.getElementById('btnInternalSyncAnsv');
      const toast = document.getElementById('ansvInternalToast');
      if (btn) {
        btn.disabled = true;
        btn.textContent = '⏳ Descargando datos oficiales ANSV...';
      }
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = '⏳ Conectando con portal oficial de Datos Abiertos ANSV...';
      }
      try {
        const res = await fetch('/api/observatorio/sync', { method: 'POST' });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || (data.ok ? '✅ Sincronización terminada.' : '❌ Error al sincronizar.');
        }
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error de red: ' + err;
        }
      } finally {
        if (btn) {
          btn.disabled = false;
          btn.textContent = '🔄 Sincronizar con ANSV ahora';
        }
      }
    }

    async function subirCsvAnsvInterno(inputEl) {
      if (!inputEl || !inputEl.files || !inputEl.files.length) return;
      const toast = document.getElementById('ansvInternalToast');
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = '⏳ Procesando y validando archivo CSV oficial...';
      }
      const fd = new FormData();
      fd.append('file', inputEl.files[0]);
      try {
        const res = await fetch('/api/observatorio/upload_csv', { method: 'POST', body: fd });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || (data.ok ? '✅ Archivo CSV cargado.' : '❌ No se pudo cargar.');
        }
        inputEl.value = '';
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error cargando CSV: ' + err;
        }
      }
    }

    async function guardarTarifas() {
      const tarifas = {
        A1: Number(document.getElementById('tar_A1').value || 800000),
        A2: Number(document.getElementById('tar_A2').value || 1000000),
        B1: Number(document.getElementById('tar_B1').value || 1250000),
        C1: Number(document.getElementById('tar_C1').value || 1450000),
        C2: Number(document.getElementById('tar_C2').value || 1600000),
      };
      const res = await fetch('/api/tarifas', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ tarifas })
      });
      const data = await res.json();
      if (data.ok) {
        AUDIT_DATA = data;
        actualizarVista();
        toggleTarifas();
      }
    }

    async function cargarDatos() {
      if (window.__INITIAL_USER__ && window.__INITIAL_USER__.rol !== 'ADMIN_TOTAL') {
        const mods = window.__INITIAL_USER__.modulos || [];
        if (!mods.includes('mod_cartera')) {
          const hm = document.getElementById('headerMeta');
          if (hm) {
            hm.textContent = `Panel Operativo • ${window.__INITIAL_USER__.nombre}`;
          }
          return;
        }
      }
      const res = await fetch('/api/data');
      if (!res.ok) return;
      AUDIT_DATA = await res.json();
      if (AUDIT_DATA && AUDIT_DATA.ok) {
        actualizarVista();
      }
    }

    function actualizarVista() {
      if (!AUDIT_DATA || !AUDIT_DATA.hallazgos) return;
      const h = AUDIT_DATA.hallazgos;
      const k = h.kpis;
      const m = h.metadata || {};
      const listaAnual = h.anual || [];

      const badgeTxt = AUDIT_DATA.ingresos_filename
        ? `${AUDIT_DATA.filename} + ${AUDIT_DATA.ingresos_filename}`
        : (AUDIT_DATA.filename || 'matriculas23112026.xlsx');
      document.getElementById('currentFileBadge').textContent = `${badgeTxt} (${k.total_matriculas} reg.)`;

      const aniosDisponibles = listaAnual.map(a => a.anio).join(', ') || '2026';
      if (FILTRO_ANIO_GLOBAL !== 'TODOS' && listaAnual.length > 0 && !listaAnual.some(a => String(a.anio) === String(FILTRO_ANIO_GLOBAL))) {
        FILTRO_ANIO_GLOBAL = String(listaAnual[listaAnual.length - 1].anio);
      }
      const hmEl = document.getElementById('headerMeta');
      if (hmEl) {
        hmEl.textContent = FILTRO_ANIO_GLOBAL === 'TODOS'
          ? `Gestión Integral • Histórico (${aniosDisponibles})`
          : `Gestión Integral • Año ${FILTRO_ANIO_GLOBAL}`;
        hmEl.title = `Sede: ${m.sede || 'CEA Auto Oriente'} • ${k.total_matriculas} matrículas (${k.total_clientes_unicos} clientes únicos)`;
      }

      const contBanner = document.getElementById('contabilidadBanner');
      if (contBanner) {
        if (m.contabilidad_resumen && m.contabilidad_resumen.es_contabilidad) {
          const cr = m.contabilidad_resumen;
          contBanner.style.display = 'block';
          contBanner.innerHTML = `<div style="display:flex; justify-content:space-between; align-items:center; gap:10px;"><span>📑 <b>Auxiliar Contable DIAN/SIIGO:</b> Facturación <code>41800101</code>: <b>${fmtCOP(cr.total_credito_servicios_4180)}</b> • Devoluciones <code>41750502</code>: <b style="color:#fca5a5;">-${fmtCOP(cr.total_debito_devoluciones_4175)}</b> • <b>Ingreso Neto: ${fmtCOP(cr.ingreso_neto_contable)}</b></span><button type="button" class="btn btn-outline" style="padding:2px 8px; font-size:11px;" onclick="document.getElementById('contabilidadBanner').style.display='none'">✖</button></div>`;
        } else {
          // Mantener la interfaz limpia ocultando banners informativos persistentes
          contBanner.style.display = 'none';
          contBanner.innerHTML = '';
        }
      }

      // Renderizar indicador de año activo y contenido colapsable del histórico
      const badgeAnioEl = document.getElementById('badgeAnioActivo');
      if (badgeAnioEl) {
        badgeAnioEl.textContent = FILTRO_ANIO_GLOBAL === 'TODOS'
          ? `Histórico (${aniosDisponibles})`
          : `Año ${FILTRO_ANIO_GLOBAL}`;
      }

      const selAnioTabla = document.getElementById('filterAnioCarteraSelect');
      if (selAnioTabla && selAnioTabla.value !== FILTRO_ANIO_GLOBAL) {
        selAnioTabla.value = FILTRO_ANIO_GLOBAL;
      }

      const btnsAnioTop = document.getElementById('botonesFiltroAnioTop');
      if (btnsAnioTop) {
        const btns = [
          `<button type="button" class="btn ${FILTRO_ANIO_GLOBAL === 'TODOS' ? 'btn-primary' : 'btn-outline'}" style="padding:5px 11px; font-size:12px;" onclick="cambiarFiltroAnioGlobal('TODOS')">🗄️ Todos los Años</button>`
        ];
        listaAnual.forEach(a => {
          const isAct = FILTRO_ANIO_GLOBAL === String(a.anio);
          btns.push(
            `<button type="button" class="btn ${isAct ? 'btn-primary' : 'btn-outline'}" style="padding:5px 11px; font-size:12px;" onclick="cambiarFiltroAnioGlobal('${a.anio}')">📅 ${a.anio}</button>`
          );
        });
        btnsAnioTop.innerHTML = btns.join('');
      }

      const anualGrid = document.getElementById('anualCardsGrid');
      if (anualGrid) {
        const cardsAnios = listaAnual.map(a => {
          const isSel = FILTRO_ANIO_GLOBAL === String(a.anio);
          const borderStyle = isSel ? 'border:2px solid #3b82f6; box-shadow:0 0 16px rgba(59,130,246,0.35);' : 'cursor:pointer;';
          const crecBadge = a.es_primer_anio
            ? `<span class="badge badge-info">Año Base Histórico</span>`
            : `<span class="badge ${a.crecimiento_ventas_pct >= 0 ? 'badge-success' : 'badge-danger'}">${a.crecimiento_ventas_pct >= 0 ? '▲ +' : '▼ '}${a.crecimiento_ventas_pct}% Ventas vs año ant.</span>`;
          return `
            <div class="kpi-card ${a.anio === '2026' ? 'success' : (a.anio === '2025' ? 'purple' : 'orange')}" style="${borderStyle} cursor:pointer;" onclick="cambiarFiltroAnioGlobal('${isSel ? 'TODOS' : a.anio}')" title="Haz clic para filtrar el dashboard y la tabla por el año ${a.anio}">
              <div style="display:flex; justify-content:space-between; align-items:center; gap:6px; margin-bottom:4px;">
                <span class="kpi-label" style="font-size:13px; color:#fff;">📅 AÑO ${a.anio} (${a.matriculas} Mat.)</span>
                ${crecBadge}
              </div>
              <div style="font-size:12.5px; color:#cbd5e1; line-height:1.65; margin-top:4px;">
                <div>💰 <b>Ventas Facturadas:</b> <span style="color:#93c5fd; font-weight:700;">${fmtCOP(a.facturado)}</span></div>
                <div>✅ <b>Ingresos Recaudados:</b> <span style="color:#34d399; font-weight:700;">${fmtCOP(a.recaudado)}</span> <span style="font-size:11px; color:var(--muted);">(${a.tasa_recaudo_pct}%)</span></div>
                <div>⚠️ <b>Cartera que Quedó Pendiente:</b> <span style="color:#f87171; font-weight:800;">${fmtCOP(a.pendiente)}</span> <span style="font-size:11px; color:#fca5a5;">(${a.con_saldo} mat.)</span></div>
              </div>
            </div>
          `;
        });
        const isAllSel = FILTRO_ANIO_GLOBAL === 'TODOS';
        cardsAnios.push(`
          <div class="kpi-card" style="${isAllSel ? 'border:2px solid #3b82f6; box-shadow:0 0 16px rgba(59,130,246,0.35);' : ''} cursor:pointer;" onclick="cambiarFiltroAnioGlobal('TODOS')" title="Ver consolidado histórico de todos los años">
            <div style="display:flex; justify-content:space-between; align-items:center; gap:6px; margin-bottom:4px;">
              <span class="kpi-label" style="font-size:13px; color:#fff;">🗄️ TOTAL HISTÓRICO (${aniosDisponibles})</span>
              <span class="badge badge-info">${k.total_matriculas} Matrículas</span>
            </div>
            <div style="font-size:12.5px; color:#cbd5e1; line-height:1.65; margin-top:4px;">
              <div>💰 <b>Ventas Totales:</b> <span style="color:#93c5fd; font-weight:700;">${fmtCOP(k.total_facturado)}</span></div>
              <div>✅ <b>Ingresos Totales:</b> <span style="color:#34d399; font-weight:700;">${fmtCOP(k.total_abonos)}</span> <span style="font-size:11px; color:var(--muted);">(${k.tasa_recaudo_pct}%)</span></div>
              <div>⚠️ <b>Cartera Total Acumulada:</b> <span style="color:#f87171; font-weight:800;">${fmtCOP(k.total_pendiente)}</span> <span style="font-size:11px; color:#fca5a5;">(${k.alumnos_con_saldo} mat.)</span></div>
            </div>
          </div>
        `);
        anualGrid.innerHTML = cardsAnios.join('');
      }

      const matchAnio = (r) => FILTRO_ANIO_GLOBAL === 'TODOS' || obtenerAnioDeRegistro(r) === FILTRO_ANIO_GLOBAL;
      const todasFiltradasAnio = (h.todas_matriculas || []).filter(matchAnio);
      const jtFiltradasAnio = (h.jt_cartera || []).filter(matchAnio);
      const ceroRealFiltradasAnio = (h.abono_cero_real || []).filter(matchAnio);
      const ceroMcFiltradasAnio = (h.abono_cero_multicurso || []).filter(matchAnio);
      const mcFiltradasAnio = (h.clientes_multicurso || []).filter(c => FILTRO_ANIO_GLOBAL === 'TODOS' || (c.CURSOS_DETALLE || []).some(cd => String(cd.FECHAINSCRIPCION || '').startsWith(FILTRO_ANIO_GLOBAL)));
      const mora90FiltradasAnio = (h.cartera_critica_90 || []).filter(matchAnio);
      const mora30FiltradasAnio = [...(h.mora_media_60 || []), ...(h.mora_temprana_30 || [])].filter(matchAnio);
      const errFiltradasAnio = (h.errores_digitacion || []).filter(matchAnio);

      // Contadores de pestañas sincronizados con el filtro de año activo
      const cntAllEl = document.getElementById('cnt_all');
      if (cntAllEl) cntAllEl.textContent = todasFiltradasAnio.length;
      const cntAnualEl = document.getElementById('cnt_anual');
      if (cntAnualEl) cntAnualEl.textContent = listaAnual.length;
      document.getElementById('cnt_jt').textContent = jtFiltradasAnio.length;
      document.getElementById('cnt_cero_real').textContent = ceroRealFiltradasAnio.length;
      document.getElementById('cnt_cero_mc').textContent = ceroMcFiltradasAnio.length;
      document.getElementById('cnt_mc_all').textContent = mcFiltradasAnio.length;
      document.getElementById('cnt_mora90').textContent = mora90FiltradasAnio.length;
      document.getElementById('cnt_mora30').textContent = mora30FiltradasAnio.length;
      document.getElementById('cnt_err').textContent = errFiltradasAnio.length;

      // Calcular KPIs dinámicos según el año seleccionado (o Total Histórico si TODOS)
      const factKpi = todasFiltradasAnio.reduce((acc, r) => acc + Number(r.VALORCURSO || 0), 0);
      const recKpi = todasFiltradasAnio.reduce((acc, r) => acc + Number(r.ABONOS || 0), 0);
      const pendKpi = todasFiltradasAnio.reduce((acc, r) => acc + Math.max(0, Number(r.VALORPENDIENTE || 0)), 0);
      const conSaldoKpi = todasFiltradasAnio.filter(r => Number(r.VALORPENDIENTE || 0) > 0).length;
      const pazSalvoKpi = todasFiltradasAnio.length - conSaldoKpi;
      const tasaRecKpi = factKpi > 0 ? ((recKpi / factKpi) * 100).toFixed(2) : '0.00';
      const tasaMoraKpi = factKpi > 0 ? ((pendKpi / factKpi) * 100).toFixed(2) : '0.00';
      const cedulasUnicasKpi = new Set(todasFiltradasAnio.map(r => r.NUMERODOCUMENTO || r.NUMEROMATRICULA)).size;
      const montoCeroRealKpi = ceroRealFiltradasAnio.reduce((acc, r) => acc + Math.max(0, Number(r.VALORPENDIENTE || 0)), 0);
      const clientesCeroRealKpi = new Set(ceroRealFiltradasAnio.map(r => r.NUMERODOCUMENTO)).size;
      const jtTotalMatAnio = (h.jt_todos || []).filter(matchAnio).length;
      const jtPendKpi = jtFiltradasAnio.reduce((acc, r) => acc + Math.max(0, Number(r.VALORPENDIENTE || 0)), 0);
      const jtCeroRealKpi = jtFiltradasAnio.filter(r => r.TIPO_RIESGO_CERO === 'RIESGO_CERO_REAL').length;
      const tagPeriodoKpi = FILTRO_ANIO_GLOBAL === 'TODOS' ? 'Histórico' : `Año ${FILTRO_ANIO_GLOBAL}`;

      const kpisHtml = `
        <div class="kpi-card">
          <div class="kpi-label">Total Facturado (${tagPeriodoKpi})</div>
          <div class="kpi-value">${fmtCOP(factKpi)}</div>
          <div class="kpi-sub"><b>${todasFiltradasAnio.length} matrículas</b> (${cedulasUnicasKpi} cédulas únicas)</div>
        </div>
        <div class="kpi-card success">
          <div class="kpi-label">Ingresos / Recaudo (${tagPeriodoKpi})</div>
          <div class="kpi-value" style="color:#34d399;">${fmtCOP(recKpi)}</div>
          <div class="kpi-sub">Tasa Recaudo: <b>${tasaRecKpi}%</b> (${pazSalvoKpi} al día)</div>
        </div>
        <div class="kpi-card danger">
          <div class="kpi-label">Cartera Pendiente (${tagPeriodoKpi})</div>
          <div class="kpi-value" style="color:#f87171;">${fmtCOP(pendKpi)}</div>
          <div class="kpi-sub"><b>${conSaldoKpi} matrículas</b> con saldo pendiente (${tasaMoraKpi}%)</div>
        </div>
        <div class="kpi-card danger">
          <div class="kpi-label">🚨 Riesgo $0 REAL (${tagPeriodoKpi})</div>
          <div class="kpi-value" style="color:#fca5a5;">${ceroRealFiltradasAnio.length} Mat. (${clientesCeroRealKpi} Clientes)</div>
          <div class="kpi-sub">$0 en todos sus cursos: <b>${fmtCOP(montoCeroRealKpi)}</b></div>
        </div>
        <div class="kpi-card purple">
          <div class="kpi-label">🔄 Clientes Multi-Curso (${tagPeriodoKpi})</div>
          <div class="kpi-value" style="color:#c4b5fd;">${mcFiltradasAnio.length} Clientes</div>
          <div class="kpi-sub"><b>${ceroMcFiltradasAnio.length} falsos $0</b> (abonaron en su 1ra matrícula)</div>
        </div>
        <div class="kpi-card orange">
          <div class="kpi-label">💛 Cartera Javier Torres (${tagPeriodoKpi})</div>
          <div class="kpi-value" style="color:#fdba74;">${fmtCOP(jtPendKpi)}</div>
          <div class="kpi-sub"><b>${jtFiltradasAnio.length} mat.</b> con saldo de ${jtTotalMatAnio} (${jtCeroRealKpi} en $0 real)</div>
        </div>
      `;
      document.getElementById('kpiGrid').innerHTML = kpisHtml;

      renderizarGraficas(h);
      renderizarTablaActiva();
    }

    function renderizarGraficas(h) {
      if (!h) return;
      const mode1 = (document.getElementById('chart1ModeSelect') || {}).value || 'ANIO_ACTUAL';
      const mode2 = (document.getElementById('chart2ModeSelect') || {}).value || 'CRECIMIENTO_ANUAL_DINERO';
      const mesesValidos = (h.mensual || []).filter(x => x.mes !== 'SIN_FECHA');
      const listaAnual = h.anual || [];

      if (chartMensualInstance) chartMensualInstance.destroy();
      const ctx1 = document.getElementById('chartMensual').getContext('2d');
      const NOMBRES_MESES_CORTOS = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
      const COLORES_ANIO = {
        '2024': { bg: 'rgba(245, 158, 11, 0.78)', border: '#f59e0b' },
        '2025': { bg: 'rgba(139, 92, 246, 0.82)', border: '#8b5cf6' },
        '2026': { bg: 'rgba(16, 185, 129, 0.85)', border: '#10b981' },
      };

      if (mode1.startsWith('COMPARAR_')) {
        // Comparativa Mes a Mes (Enero a Diciembre) entre Años (2024 vs 2025 vs 2026)
        const aniosUnicos = [...new Set(mesesValidos.map(m => (m.mes || '').slice(0, 4)).filter(Boolean))].sort();
        const esVentas = mode1 === 'COMPARAR_VENTAS_ANIOS';
        const esCartera = mode1 === 'COMPARAR_CARTERA_ANIOS';
        const datasetsComp = aniosUnicos.map(anio => {
          const col = COLORES_ANIO[anio] || { bg: 'rgba(59, 130, 246, 0.8)', border: '#3b82f6' };
          const valores12 = [];
          for (let mIdx = 1; mIdx <= 12; mIdx++) {
            const mm = String(mIdx).padStart(2, '0');
            const found = mesesValidos.find(x => x.mes === `${anio}-${mm}`);
            if (!found) {
              valores12.push(0);
            } else if (esVentas) {
              valores12.push(Math.round((found.facturado || 0) / 1000000 * 10) / 10);
            } else if (esCartera) {
              valores12.push(Math.round(Math.max(0, found.pendiente || 0) / 1000000 * 10) / 10);
            } else {
              valores12.push(found.total_matriculas || 0);
            }
          }
          return {
            label: esVentas ? `Ventas ${anio} ($ Millones)` : (esCartera ? `Cartera Pendiente ${anio} ($M)` : `Matrículas ${anio}`),
            data: valores12,
            backgroundColor: col.bg,
            borderColor: col.border,
            borderWidth: 2,
            borderRadius: 4,
            tension: 0.25,
          };
        });

        const titleEl = document.getElementById('chart1Title');
        if (titleEl) {
          titleEl.textContent = esVentas
            ? 'Gráfico 1: Comparativa de Ventas Facturadas Entre Años (Enero a Diciembre: 2024 vs 2025 vs 2026)'
            : (esCartera
                ? 'Gráfico 1: Comparativa de Cartera Pendiente Entre Años (2024 vs 2025 vs 2026)'
                : 'Gráfico 1: Comparativa de N° Matrículas Mensuales Entre Años (2024 vs 2025 vs 2026)');
        }

        chartMensualInstance = new Chart(ctx1, {
          type: 'bar',
          data: { labels: NOMBRES_MESES_CORTOS, datasets: datasetsComp },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { labels: { color: '#cbd5e1', font: { size: 11.5 } } } },
            scales: {
              x: { ticks: { color: '#94a3b8' }, grid: { color: 'rgba(255,255,255,0.04)' } },
              y: {
                position: 'left',
                beginAtZero: true,
                ticks: {
                  color: '#93c5fd',
                  callback: v => (esVentas || esCartera) ? ('$' + v + 'M') : v
                },
                grid: { color: 'rgba(255,255,255,0.06)' },
                title: {
                  display: true,
                  text: (esVentas || esCartera) ? 'Millones COP ($M)' : 'N° Matrículas',
                  color: '#93c5fd'
                }
              }
            }
          }
        });
      } else {
        // Vista de un año específico (2026, 2025, 2024) o línea de tiempo completa
        let anioTarget = '';
        if (mode1 === 'ANIO_ACTUAL') anioTarget = '2026';
        else if (mode1 === 'ANIO_2025') anioTarget = '2025';
        else if (mode1 === 'ANIO_2024') anioTarget = '2024';

        let mesesGraf = anioTarget
          ? mesesValidos.filter(x => String(x.mes || '').startsWith(anioTarget))
          : mesesValidos;
        if (mesesGraf.length === 0) mesesGraf = mesesValidos;

        const titleEl = document.getElementById('chart1Title');
        if (titleEl) {
          titleEl.textContent = anioTarget
            ? `Gráfico 1: Ventas, Matrículas y Cartera Pendiente por Mes — Año ${anioTarget}`
            : 'Gráfico 1: Evolución Histórica Mensual (2024 a 2026)';
        }

        const labels = mesesGraf.map(x => x.nombre_mes);
        const dataMat = mesesGraf.map(x => x.total_matriculas);
        const dataJT = mesesGraf.map(x => x.matriculas_jt);
        const dataCarteraMillones = mesesGraf.map(x => Math.round(Math.max(0, x.pendiente || 0) / 1000000 * 10) / 10);

        chartMensualInstance = new Chart(ctx1, {
          type: 'bar',
          data: {
            labels,
            datasets: [
              {
                label: 'Matrículas Totales Mes (Meta: 100)',
                data: dataMat,
                backgroundColor: 'rgba(59, 130, 246, 0.82)',
                borderColor: '#3b82f6',
                borderWidth: 1,
                borderRadius: 5,
                yAxisID: 'y',
              },
              {
                label: 'Matrículas Javier Torres (Meta: 30)',
                data: dataJT,
                backgroundColor: 'rgba(139, 92, 246, 0.85)',
                borderColor: '#8b5cf6',
                borderWidth: 1,
                borderRadius: 5,
                yAxisID: 'y',
              },
              {
                label: 'Cartera Pendiente Real Mes ($ Millones COP)',
                data: dataCarteraMillones,
                type: 'line',
                borderColor: '#ff7f0e',
                backgroundColor: 'rgba(255, 127, 14, 0.2)',
                borderWidth: 2.5,
                pointRadius: 4,
                tension: 0.3,
                yAxisID: 'y1',
              }
            ]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { labels: { color: '#cbd5e1', font: { size: 11.5 } } } },
            scales: {
              x: { ticks: { color: '#94a3b8' }, grid: { color: 'rgba(255,255,255,0.04)' } },
              y: { position: 'left', beginAtZero: true, ticks: { color: '#93c5fd' }, grid: { color: 'rgba(255,255,255,0.06)' }, title: { display: true, text: 'N° Matrículas', color: '#93c5fd' } },
              y1: { position: 'right', beginAtZero: true, ticks: { color: '#fdba74', callback: v => '$' + v + 'M' }, grid: { drawOnChartArea: false }, title: { display: true, text: 'Cartera Pendiente ($M)', color: '#fdba74' } }
            }
          }
        });
      }

      // GRÁFICO 2: Crecimiento Anual por Años (Ventas vs Ingresos vs Cartera) o Antigüedad de Mora
      if (chartCarteraInstance) chartCarteraInstance.destroy();
      const ctx2 = document.getElementById('chartCartera').getContext('2d');
      const title2El = document.getElementById('chart2Title');

      if (mode2 === 'CRECIMIENTO_ANUAL_DINERO' && listaAnual.length > 0) {
        if (title2El) title2El.textContent = 'Gráfico 2: Crecimiento Anual de Ventas, Ingresos y Cartera por Año';
        const labelsAnios = listaAnual.map(a => `Año ${a.anio}`);
        const factMill = listaAnual.map(a => Math.round((a.facturado || 0) / 1000000 * 10) / 10);
        const recMill = listaAnual.map(a => Math.round((a.recaudado || 0) / 1000000 * 10) / 10);
        const pendMill = listaAnual.map(a => Math.round(Math.max(0, a.pendiente || 0) / 1000000 * 10) / 10);

        chartCarteraInstance = new Chart(ctx2, {
          type: 'bar',
          data: {
            labels: labelsAnios,
            datasets: [
              {
                label: 'Ventas Facturadas ($M)',
                data: factMill,
                backgroundColor: 'rgba(59, 130, 246, 0.85)',
                borderColor: '#3b82f6',
                borderWidth: 1,
                borderRadius: 6,
              },
              {
                label: 'Ingresos Recaudados ($M)',
                data: recMill,
                backgroundColor: 'rgba(16, 185, 129, 0.85)',
                borderColor: '#10b981',
                borderWidth: 1,
                borderRadius: 6,
              },
              {
                label: 'Cartera Pendiente ($M)',
                data: pendMill,
                backgroundColor: 'rgba(239, 68, 68, 0.88)',
                borderColor: '#ef4444',
                borderWidth: 1,
                borderRadius: 6,
              }
            ]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { position: 'bottom', labels: { color: '#cbd5e1', font: { size: 11 } } } },
            scales: {
              x: { ticks: { color: '#e2e8f0', font: { weight: 'bold' } }, grid: { color: 'rgba(255,255,255,0.04)' } },
              y: {
                beginAtZero: true,
                ticks: { color: '#93c5fd', callback: v => '$' + v + 'M' },
                grid: { color: 'rgba(255,255,255,0.06)' },
                title: { display: true, text: 'Millones COP ($M)', color: '#93c5fd' }
              }
            }
          }
        });
      } else if (mode2 === 'CRECIMIENTO_ANUAL_MATRICULAS' && listaAnual.length > 0) {
        if (title2El) title2El.textContent = 'Gráfico 2: Crecimiento de Matrículas y Clientes por Año';
        chartCarteraInstance = new Chart(ctx2, {
          type: 'bar',
          data: {
            labels: listaAnual.map(a => `Año ${a.anio}`),
            datasets: [
              {
                label: 'Total Matrículas del Año',
                data: listaAnual.map(a => a.matriculas),
                backgroundColor: 'rgba(139, 92, 246, 0.85)',
                borderColor: '#8b5cf6',
                borderWidth: 1,
                borderRadius: 6,
              },
              {
                label: 'Clientes Únicos (Cédulas)',
                data: listaAnual.map(a => a.clientes_unicos),
                backgroundColor: 'rgba(59, 130, 246, 0.82)',
                borderColor: '#3b82f6',
                borderWidth: 1,
                borderRadius: 6,
              },
              {
                label: 'Matrículas con Saldo Pendiente',
                data: listaAnual.map(a => a.con_saldo),
                backgroundColor: 'rgba(245, 158, 11, 0.88)',
                borderColor: '#f59e0b',
                borderWidth: 1,
                borderRadius: 6,
              }
            ]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { position: 'bottom', labels: { color: '#cbd5e1', font: { size: 11 } } } },
            scales: {
              x: { ticks: { color: '#e2e8f0', font: { weight: 'bold' } }, grid: { color: 'rgba(255,255,255,0.04)' } },
              y: { beginAtZero: true, ticks: { color: '#c4b5fd' }, grid: { color: 'rgba(255,255,255,0.06)' } }
            }
          }
        });
      } else {
        if (title2El) title2El.textContent = 'Gráfico 2: Distribución de la Cartera por Antigüedad de Mora';
        const k = h.kpis;
        chartCarteraInstance = new Chart(ctx2, {
          type: 'doughnut',
          data: {
            labels: [
              `Crítica > 90 días (${k.mora_90_count})`,
              `Mora Media 61-90 días (${k.mora_60_count})`,
              `Mora Temprana 31-60 días (${k.mora_30_count})`,
              `Reciente <= 30 días (${k.mora_aldia_count})`
            ],
            datasets: [{
              data: [k.mora_90_monto, k.mora_60_monto, k.mora_30_monto, k.mora_aldia_monto],
              backgroundColor: ['#ef4444', '#ff7f0e', '#eab308', '#3b82f6'],
              borderWidth: 2,
              borderColor: '#131d31'
            }]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            cutout: '62%',
            plugins: {
              legend: { position: 'bottom', labels: { color: '#cbd5e1', font: { size: 11 } } }
            }
          }
        });
      }
    }

    function cambiarTab(tabKey, btnEl) {
      ACTIVE_TAB = tabKey;
      document.querySelectorAll('#tabsHeader .tab-btn').forEach(b => b.classList.remove('active'));
      if (btnEl) btnEl.classList.add('active');
      obtenerBusquedaLimpia('searchInput');
      renderizarTablaActiva();
    }

    function toggleExpander(rowId) {
      const el = document.getElementById(rowId);
      if (el) el.classList.toggle('open');
    }

    function renderizarTablaActiva() {
      if (!AUDIT_DATA || !AUDIT_DATA.hallazgos) return;
      const h = AUDIT_DATA.hallazgos;
      const q = obtenerBusquedaLimpia('searchInput');

      const thead = document.getElementById('auditThead');
      const tbody = document.getElementById('auditTbody');

      // Pestaña de Resumen y Crecimiento por Años (2024, 2025, 2026)
      if (ACTIVE_TAB === 'anual') {
        thead.innerHTML = `<tr>
          <th>Año</th><th>Matrículas Totales</th><th>Crecimiento Matrículas</th><th>Clientes Únicos</th>
          <th>Total Facturado (Ventas)</th><th>Crecimiento Ventas</th><th>Ingresos / Recaudo Efectivo</th>
          <th>% Recaudo</th><th>Cartera Pendiente que Quedó</th><th>Matrículas con Saldo</th><th>Riesgo $0 Real</th><th>Acción</th>
        </tr>`;
        const rowsAnual = (h.anual || []).filter(a => !q || String(a.anio).includes(q));
        document.getElementById('tableCountInfo').textContent = `Mostrando ${rowsAnual.length} años históricos en la Base de Datos`;
        tbody.innerHTML = rowsAnual.map(a => {
          const crecV = a.es_primer_anio
            ? '<span class="badge badge-info">Año Base</span>'
            : `<span class="badge ${a.crecimiento_ventas_pct >= 0 ? 'badge-success' : 'badge-danger'}">${a.crecimiento_ventas_pct >= 0 ? '▲ +' : '▼ '}${a.crecimiento_ventas_pct}%</span>`;
          const crecM = a.es_primer_anio
            ? '<span class="badge badge-info">Año Base</span>'
            : `<span class="badge ${a.crecimiento_matriculas_pct >= 0 ? 'badge-success' : 'badge-danger'}">${a.crecimiento_matriculas_pct >= 0 ? '▲ +' : '▼ '}${a.crecimiento_matriculas_pct}%</span>`;
          return `<tr>
            <td><b style="font-size:14px; color:#93c5fd;">📅 Año ${a.anio}</b></td>
            <td><b>${a.matriculas}</b></td>
            <td>${crecM}</td>
            <td>${a.clientes_unicos}</td>
            <td><b>${fmtCOP(a.facturado)}</b></td>
            <td>${crecV}</td>
            <td class="money-pos"><b>${fmtCOP(a.recaudado)}</b></td>
            <td><span class="badge badge-success">${a.tasa_recaudo_pct}%</span></td>
            <td class="${a.pendiente > 0 ? 'money-neg' : 'money-pos'}"><b>${fmtCOP(a.pendiente)}</b></td>
            <td><b>${a.con_saldo}</b> mat. (${a.tasa_morosidad_pct}%)</td>
            <td><span class="badge badge-danger">${a.abono_cero_real}</span></td>
            <td><button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11.5px;" onclick="cambiarFiltroAnioGlobal('${a.anio}'); cambiarTab('todas_matriculas', document.getElementById('tabBtnTodas'));">🔎 Ver Registros ${a.anio}</button></td>
          </tr>`;
        }).join('');
        return;
      }

      // Pestaña de Cumplimiento Mensual
      if (ACTIVE_TAB === 'mensual') {
        thead.innerHTML = `<tr>
          <th>Mes</th><th>Matrículas CEA</th><th>Meta CEA</th><th>Estado CEA</th>
          <th>Matrículas Javier Torres</th><th>Meta JT</th><th>Estado JT</th>
          <th>Total Facturado</th><th>Total Recaudado</th><th>Cartera Pendiente</th><th>Riesgo $0 Real</th>
        </tr>`;
        const rows = h.mensual.filter(m => {
          if (FILTRO_ANIO_GLOBAL !== 'TODOS' && !String(m.mes || '').startsWith(FILTRO_ANIO_GLOBAL)) return false;
          return !q || m.nombre_mes.toLowerCase().includes(q);
        });
        document.getElementById('tableCountInfo').textContent = `Mostrando ${rows.length} periodos mensuales`;
        tbody.innerHTML = rows.map(m => `<tr>
          <td><b>${m.nombre_mes}</b></td>
          <td><b>${m.total_matriculas}</b></td>
          <td>${m.meta_empresa}</td>
          <td><span class="badge ${m.estado_meta_empresa === 'CUMPLIDA' ? 'badge-success' : 'badge-warning'}">${m.cumplimiento_empresa_pct}% (${m.estado_meta_empresa})</span></td>
          <td><b>${m.matriculas_jt}</b></td>
          <td>${m.meta_jt}</td>
          <td><span class="badge ${m.estado_meta_jt === 'CUMPLIDA' ? 'badge-success' : 'badge-warning'}">${m.cumplimiento_jt_pct}% (${m.estado_meta_jt})</span></td>
          <td>${fmtCOP(m.facturado)}</td>
          <td class="money-pos">${fmtCOP(m.recaudado)}</td>
          <td class="${m.pendiente > 0 ? 'money-neg' : ''}">${fmtCOP(m.pendiente)}</td>
          <td><span class="badge badge-danger">${m.abono_cero_real_count}</span></td>
        </tr>`).join('');
        return;
      }

      // Pestaña de Consolidado por Convenios
      if (ACTIVE_TAB === 'convenios') {
        thead.innerHTML = `<tr>
          <th>Convenio / Canal</th><th>Matrículas</th><th>Clientes Únicos</th><th>Total Facturado</th>
          <th>Recaudado en Caja</th><th>% Recaudo</th><th>Cartera Pendiente</th><th>% Morosidad</th>
          <th>Deudores Activos</th><th>Riesgo $0 Real</th>
        </tr>`;
        const rows = h.convenios.filter(c => !q || c.convenio.toLowerCase().includes(q));
        document.getElementById('tableCountInfo').textContent = `Mostrando ${rows.length} convenios activos`;
        tbody.innerHTML = rows.map(c => `<tr>
          <td><b>${c.convenio}</b></td>
          <td><b>${c.matriculas}</b></td>
          <td>${c.clientes_unicos}</td>
          <td>${fmtCOP(c.facturado)}</td>
          <td class="money-pos">${fmtCOP(c.recaudado)}</td>
          <td><span class="badge badge-success">${c.tasa_recaudo}%</span></td>
          <td class="${c.pendiente > 0 ? 'money-neg' : ''}">${fmtCOP(c.pendiente)}</td>
          <td><span class="badge ${c.tasa_morosidad > 10 ? 'badge-danger' : 'badge-warning'}">${c.tasa_morosidad}%</span></td>
          <td>${c.con_saldo}</td>
          <td><span class="badge badge-danger">${c.abono_cero_real}</span></td>
        </tr>`).join('');
        return;
      }

      const sortMode = (document.getElementById('sortCarteraSelect') || {}).value || 'RECIENTES';
      const filterAbono = (document.getElementById('filterAbonoCarteraSelect') || {}).value || 'TODOS';

      // Pestaña de Clientes Multi-Curso Consolidados por Cédula
      if (ACTIVE_TAB === 'clientes_multicurso') {
        let rows = h.clientes_multicurso.filter(c => {
          if (FILTRO_ANIO_GLOBAL !== 'TODOS') {
            const tieneCursoEnAnio = (c.CURSOS_DETALLE || []).some(cd => String(cd.FECHAINSCRIPCION || '').startsWith(FILTRO_ANIO_GLOBAL));
            if (!tieneCursoEnAnio) return false;
          }
          const totAb = Number(c.TOTAL_ABONADO || 0);
          const salCl = Number(c.SALDO_REAL_CLIENTE || 0);
          if (filterAbono === 'SOLO_CON_SALDO' && salCl <= 0) return false;
          if (filterAbono === 'SOLO_CON_ABONO' && totAb <= 0) return false;
          if (filterAbono === 'SOLO_CERO_GLOBAL' && totAb > 0) return false;
          if (!q) return true;
          return `${c.NUMERODOCUMENTO} ${c.ALUMNO} ${c.CONVENIO_NORM} ${c.CATEGORIAS} ${c.MATRICULAS}`.toLowerCase().includes(q);
        });
        rows = [...rows].sort((a, b) => {
          const fa = String(a.FECHA_PRIMERA_INSC || '');
          const fb = String(b.FECHA_PRIMERA_INSC || '');
          if (sortMode === 'ANTIGUOS') return fa.localeCompare(fb);
          if (sortMode === 'CON_ABONO_PRIMERO') return Number(b.TOTAL_ABONADO || 0) - Number(a.TOTAL_ABONADO || 0) || fb.localeCompare(fa);
          if (sortMode === 'SIN_ABONO_PRIMERO') return Number(a.TOTAL_ABONADO || 0) - Number(b.TOTAL_ABONADO || 0) || fb.localeCompare(fa);
          if (sortMode === 'MAYOR_SALDO') return Number(b.SALDO_REAL_CLIENTE || 0) - Number(a.SALDO_REAL_CLIENTE || 0);
          return fb.localeCompare(fa);
        });
        const sumaSaldo = rows.reduce((a, b) => a + Number(b.SALDO_REAL_CLIENTE || 0), 0);
        document.getElementById('tableCountInfo').textContent =
          `Mostrando ${rows.length} Clientes Multi-Curso (2+ matrículas) | Saldo Real Consolidado: ${fmtCOP(sumaSaldo)} (Haz clic en una fila para ver el desglose)`;

        thead.innerHTML = `<tr>
          <th>Cédula / Doc</th><th>Alumno (Cliente)</th><th>Convenio</th><th>N° Cursos</th>
          <th>Combo Categorías</th><th>Matrículas Asociadas</th><th>Total Contratado (Cliente)</th>
          <th>Total Abonado (Caja Global)</th><th>Saldo Real Cliente</th><th>Antigüedad Máx.</th>
        </tr>`;

        tbody.innerHTML = rows.map((c, idx) => {
          const expId = `exp_mc_${idx}`;
          const cursosHtml = (c.CURSOS_DETALLE || []).map(cd => `
            <tr>
              <td><b>${cd.NUMEROMATRICULA}</b></td>
              <td><span class="badge">${cd.CATEGORIA}</span></td>
              <td>${cd.FECHAINSCRIPCION}</td>
              <td>${fmtCOP(cd.VALORCURSO)}</td>
              <td class="money-pos">${fmtCOP(cd.ABONOS_ORIGINAL)}</td>
              <td class="${cd.VALORPENDIENTE_ORIGINAL > 0 ? 'money-neg' : ''}">${fmtCOP(cd.VALORPENDIENTE_ORIGINAL)}</td>
              <td>${cd.ESTADO}</td>
            </tr>
          `).join('');

          const recibosHtml = (c.RECIBOS_DETALLE || []).map(rc => {
            const esOtro = !!rc.ES_OTRO_SERVICIO;
            const matCell = esOtro
              ? `<span class="badge badge-info" title="No suma ni descuenta del saldo del curso">🏷️ ${rc.CONCEPTO_SERVICIO || 'OTRO SERVICIO'}</span>`
              : (rc.NUMEROMATRICULA || '<span class="badge badge-warning">HUÉRFANO (Por Cédula)</span>');
            const valClass = esOtro ? 'style="color:#94a3b8;"' : 'class="money-pos"';
            const tipoCell = esOtro
              ? `${rc.TIPOPAGO || 'CAJA'} <small style="color:#94a3b8;">(No aplica a curso)</small>`
              : `${rc.TIPOPAGO || 'CAJA'}${rc.OBSERVACION && rc.OBSERVACION !== rc.TIPOPAGO ? ' • <small style="color:#94a3b8;">' + rc.OBSERVACION + '</small>' : ''}`;
            return `
            <tr${esOtro ? ' style="opacity:0.78;"' : ''}>
              <td><b>${rc.RECIBO}</b></td>
              <td>${rc.FECHA}</td>
              <td>${matCell}</td>
              <td ${valClass}>${fmtCOP(rc.VALOR)}</td>
              <td>${tipoCell}</td>
            </tr>`;
          }).join('') || '<tr><td colspan="5" style="color:var(--muted);">Sin recibos registrados</td></tr>';

          return `
            <tr class="data-row" onclick="toggleExpander('${expId}')">
              <td><code>${c.NUMERODOCUMENTO}</code></td>
              <td><b>🔍 ${c.ALUMNO}</b></td>
              <td>${c.CONVENIO_NORM}</td>
              <td><span class="badge badge-purple">${c.CANTIDAD_CURSOS} cursos</span></td>
              <td><b>${c.CATEGORIAS}</b></td>
              <td>${c.MATRICULAS}</td>
              <td>${fmtCOP(c.TOTAL_CONTRATADO)}</td>
              <td class="money-pos">${fmtCOP(c.TOTAL_ABONADO)}</td>
              <td class="${c.SALDO_REAL_CLIENTE > 0 ? 'money-neg' : 'money-pos'}">${fmtCOP(c.SALDO_REAL_CLIENTE)}</td>
              <td><span class="badge ${c.DIAS_ANTIGUEDAD_MAX > 90 ? 'badge-danger' : 'badge-warning'}">${c.DIAS_ANTIGUEDAD_MAX} días</span></td>
            </tr>
            <tr id="${expId}" class="expander-row">
              <td colspan="10">
                <div class="expander-box">
                  <div>
                    <b style="color:#93c5fd;">📚 Matrículas Simultáneas de ${c.ALUMNO} (Cédula: ${c.NUMERODOCUMENTO})</b>
                    <table class="mini-table">
                      <thead><tr><th>Matrícula</th><th>Cat.</th><th>Fecha Insc.</th><th>Valor Curso</th><th>Abono Reg.</th><th>Saldo Reg.</th><th>Estado</th></tr></thead>
                      <tbody>${cursosHtml}</tbody>
                    </table>
                  </div>
                  <div>
                    <b style="color:#6ee7b7;">🧾 Historial de Recibos de Caja y Abonos Aplicados a la Cédula</b>
                    <table class="mini-table">
                      <thead><tr><th>Recibo</th><th>Fecha</th><th>Matrícula</th><th>Valor Pagado</th><th>Medio / Concepto</th></tr></thead>
                      <tbody>${recibosHtml}</tbody>
                    </table>
                  </div>
                </div>
              </td>
            </tr>
          `;
        }).join('');
        return;
      }

      // Listados por Matrícula con Contexto Multi-Curso y Expander
      let sourceList = [];
      let showMotivo = false;
      if (ACTIVE_TAB === 'jt_cartera') sourceList = h.jt_cartera;
      else if (ACTIVE_TAB === 'todas_matriculas') sourceList = h.todas_matriculas || [];
      else if (ACTIVE_TAB === 'abono_cero_real') sourceList = h.abono_cero_real;
      else if (ACTIVE_TAB === 'abono_cero_multicurso') sourceList = h.abono_cero_multicurso;
      else if (ACTIVE_TAB === 'cartera_critica_90') sourceList = h.cartera_critica_90;
      else if (ACTIVE_TAB === 'mora_30_90') sourceList = [...h.mora_media_60, ...h.mora_temprana_30];
      else if (ACTIVE_TAB === 'errores_digitacion') {
        sourceList = h.errores_digitacion;
        showMotivo = true;
      }

      let filtered = sourceList.filter(r => {
        if (FILTRO_ANIO_GLOBAL !== 'TODOS' && obtenerAnioDeRegistro(r) !== FILTRO_ANIO_GLOBAL) return false;
        const abMat = Number(r.ABONOS || 0);
        const abGlobal = Number(r.TOTAL_ABONADO_CLIENTE || abMat || 0);
        const vpMat = Number(r.VALORPENDIENTE || 0);
        const tieneAbonoEnAlgunCurso = abMat > 0 || abGlobal > 0;
        if (filterAbono === 'SOLO_CON_SALDO' && vpMat <= 0) return false;
        if (filterAbono === 'SOLO_CON_ABONO' && !tieneAbonoEnAlgunCurso) return false;
        if (filterAbono === 'SOLO_CERO_GLOBAL' && tieneAbonoEnAlgunCurso) return false;
        if (!q) return true;
        const txt = `${r.NUMEROMATRICULA} ${r.NUMERODOCUMENTO} ${r.ALUMNO} ${r.CONVENIO_NORM} ${r.CATEGORIA} ${r.FECHAINSCRIPCION || ''} ${r.ETIQUETA_MULTICURSO || ''} ${r.MOTIVO_ERROR || ''}`.toLowerCase();
        return txt.includes(q);
      });

      const numMatOf = (x) => Number(String(x.NUMEROMATRICULA || '').replace(/\D+/g, '')) || 0;
      filtered = [...filtered].sort((a, b) => {
        const fa = String(a.FECHAINSCRIPCION || '');
        const fb = String(b.FECHAINSCRIPCION || '');
        const abA = Math.max(Number(a.ABONOS || 0), Number(a.TOTAL_ABONADO_CLIENTE || 0));
        const abB = Math.max(Number(b.ABONOS || 0), Number(b.TOTAL_ABONADO_CLIENTE || 0));
        const hasAbA = abA > 0 ? 1 : 0;
        const hasAbB = abB > 0 ? 1 : 0;
        if (sortMode === 'ANTIGUOS') {
          return fa.localeCompare(fb) || (numMatOf(a) - numMatOf(b));
        }
        if (sortMode === 'CON_ABONO_PRIMERO') {
          if (hasAbB !== hasAbA) return hasAbB - hasAbA;
          return fb.localeCompare(fa) || (numMatOf(b) - numMatOf(a));
        }
        if (sortMode === 'SIN_ABONO_PRIMERO') {
          if (hasAbA !== hasAbB) return hasAbA - hasAbB;
          return fb.localeCompare(fa) || (numMatOf(b) - numMatOf(a));
        }
        if (sortMode === 'MAYOR_SALDO') {
          return (Number(b.VALORPENDIENTE || 0) - Number(a.VALORPENDIENTE || 0)) || fb.localeCompare(fa);
        }
        // Por defecto: RECIENTES (de los más recientes a los más antiguos)
        return fb.localeCompare(fa) || (numMatOf(b) - numMatOf(a));
      });

      const totalSaldo = filtered.reduce((acc, r) => acc + Math.max(0, Number(r.VALORPENDIENTE || 0)), 0);
      const cntConAbono = filtered.filter(r => Number(r.ABONOS || 0) > 0 || Number(r.TOTAL_ABONADO_CLIENTE || 0) > 0).length;
      const cntCeroGlobal = filtered.length - cntConAbono;
      const LIMIT_RENDER = 600;
      const displayRows = filtered.slice(0, LIMIT_RENDER);
      const avisoLimit = filtered.length > LIMIT_RENDER ? ` (Mostrando primeros ${LIMIT_RENDER} — usa el buscador o filtro de año para acotar)` : '';
      document.getElementById('tableCountInfo').innerHTML =
        `Total en vista: <b>${filtered.length}</b> registros${avisoLimit} (<span style="color:#fde047; font-weight:700;">💛 ${cntConAbono} con abono</span> • <span style="color:#fca5a5; font-weight:700;">🚨 ${cntCeroGlobal} en $0 global</span>) | Cartera Pendiente Real: <b>${fmtCOP(totalSaldo)}</b>`;

      thead.innerHTML = `<tr>
        <th>Matrícula</th><th>Cédula / Doc</th><th>Alumno</th><th>Convenio</th>
        <th>Fecha Insc.</th><th>Cat.</th><th>Valor Curso</th><th>Abono Mat.</th>
        <th>Saldo Mat.</th><th>Contexto Cliente (Multi-Curso / Caja Global)</th>
        <th>Antigüedad</th><th>Estado / Editar</th>
        ${showMotivo ? '<th>Hallazgo / Error Detectado</th>' : ''}
      </tr>`;

      tbody.innerHTML = displayRows.map((r, idx) => {
        const expId = `exp_row_${idx}`;
        const abMat = Number(r.ABONOS || 0);
        const abGlobal = Number(r.TOTAL_ABONADO_CLIENTE || abMat || 0);
        const tieneAbonoOtroCurso = (abMat === 0 && abGlobal > 0);
        const tieneAlgunAbono = (abMat > 0 || abGlobal > 0);
        const rowClass = tieneAlgunAbono ? 'data-row row-has-abono' : 'data-row row-zero-global';

        let badgeCtx = `<span class="badge">${r.ETIQUETA_MULTICURSO || 'Curso Único'}</span>`;
        if (r.TIPO_RIESGO_CERO === 'RIESGO_CERO_REAL') {
          badgeCtx = `<span class="badge badge-danger">🚨 $0 Global (Sin abono en ningún curso)</span>`;
        } else if (r.TIPO_RIESGO_CERO === 'MULTICURSO_CON_ABONO' || tieneAbonoOtroCurso) {
          badgeCtx = `<span class="badge badge-warning" style="background:rgba(245,158,11,0.28); color:#fde047; border:1px solid #f59e0b; font-weight:800;">💛 SÍ TIENE ABONO • Combo ${r.CATEGORIAS_CLIENTE} (Abonó ${fmtCOP(abGlobal)} en otra cat.)</span>`;
        } else if (abMat > 0 && r.ES_MULTICURSO) {
          badgeCtx = `<span class="badge badge-warning" style="background:rgba(245,158,11,0.24); color:#fde047; border:1px solid #f59e0b;">💛 SÍ TIENE ABONO (${r.CATEGORIAS_CLIENTE}) • Pagó ${fmtCOP(abGlobal)}</span>`;
        } else if (abMat > 0) {
          badgeCtx = `<span class="badge badge-warning" style="background:rgba(245,158,11,0.24); color:#fde047; border:1px solid #f59e0b;">💛 SÍ TIENE ABONO (Abonó ${fmtCOP(abMat)})</span>`;
        } else if (r.ES_MULTICURSO) {
          badgeCtx = `<span class="badge badge-purple">👥 Multi-Curso (${r.CATEGORIAS_CLIENTE}) • Global: ${fmtCOP(r.SALDO_REAL_CLIENTE)}</span>`;
        }

        const abonoCellHtml = abMat > 0
          ? `<span class="money-warn" title="Abonó en esta categoría">💛 ${fmtCOP(abMat)}</span>`
          : (tieneAbonoOtroCurso
              ? `<span class="money-warn" title="En esta matrícula figura $0, pero abonó ${fmtCOP(abGlobal)} en su otra categoría (${r.CATEGORIAS_CLIENTE})">💛 $0 (Abonó ${fmtCOP(abGlobal)})</span>`
              : `<span class="money-neg">$0</span>`);

        const cursosHtml = (r.CURSOS_HERMANOS || []).map(cd => `
          <tr>
            <td><b>${cd.NUMEROMATRICULA}</b></td>
            <td><span class="badge">${cd.CATEGORIA}</span></td>
            <td>${cd.FECHAINSCRIPCION}</td>
            <td>${fmtCOP(cd.VALORCURSO)}</td>
            <td class="money-pos">${fmtCOP(cd.ABONOS_ORIGINAL)}</td>
            <td class="${cd.VALORPENDIENTE_ORIGINAL > 0 ? 'money-neg' : ''}">${fmtCOP(cd.VALORPENDIENTE_ORIGINAL)}</td>
            <td>${cd.ESTADO}</td>
          </tr>
        `).join('');

        const recibosHtml = (r.RECIBOS_CLIENTE || []).map(rc => {
          const esOtro = !!rc.ES_OTRO_SERVICIO;
          const matCell = esOtro
            ? `<span class="badge badge-info" title="No suma ni descuenta del saldo del curso">🏷️ ${rc.CONCEPTO_SERVICIO || 'OTRO SERVICIO'}</span>`
            : (rc.NUMEROMATRICULA || '<span class="badge badge-warning">HUÉRFANO (Cédula)</span>');
          const valClass = esOtro ? 'style="color:#94a3b8;"' : 'class="money-pos"';
          const tipoCell = esOtro
            ? `${rc.TIPOPAGO || 'CAJA'} <small style="color:#94a3b8;">(No aplica a curso)</small>`
            : `${rc.TIPOPAGO || 'CAJA'}${rc.OBSERVACION && rc.OBSERVACION !== rc.TIPOPAGO ? ' • <small style="color:#94a3b8;">' + rc.OBSERVACION + '</small>' : ''}`;
          return `
          <tr${esOtro ? ' style="opacity:0.78;"' : ''}>
            <td><b>${rc.RECIBO}</b></td>
            <td>${rc.FECHA}</td>
            <td>${matCell}</td>
            <td ${valClass}>${fmtCOP(rc.VALOR)}</td>
            <td>${tipoCell}</td>
          </tr>`;
        }).join('') || '<tr><td colspan="5" style="color:#fca5a5;">🚨 Sin recibos ni abonos registrados en caja ($0 Global)</td></tr>';

        return `
          <tr class="${rowClass}" onclick="toggleExpander('${expId}')">
            <td><b>${r.NUMEROMATRICULA}</b></td>
            <td><code>${r.NUMERODOCUMENTO}</code></td>
            <td><b>🔍 ${r.ALUMNO}</b></td>
            <td>${r.CONVENIO_NORM}</td>
            <td>${r.FECHAINSCRIPCION}</td>
            <td><span class="badge">${r.CATEGORIA}</span></td>
            <td>${fmtCOP(r.VALORCURSO)}</td>
            <td>${abonoCellHtml}</td>
            <td class="${Number(r.VALORPENDIENTE || 0) > 0 && !['INACTIVA','ANULADA','CANCELADA'].includes(String(r.ESTADO || '').toUpperCase()) ? 'money-neg' : 'money-pos'}">${fmtCOP(Math.max(0, ['INACTIVA','ANULADA','CANCELADA'].includes(String(r.ESTADO || '').toUpperCase()) ? 0 : Number(r.VALORPENDIENTE || 0)))}</td>
            <td>${badgeCtx}</td>
            <td><span class="badge ${r.DIAS_ANTIGUEDAD > 90 ? 'badge-danger' : (r.DIAS_ANTIGUEDAD > 30 ? 'badge-warning' : '')}">${r.DIAS_ANTIGUEDAD} días</span></td>
            <td>
              <div style="display:flex; align-items:center; gap:6px;">
                <span>${r.ESTADO}</span>
                <button type="button" class="btn btn-outline" style="padding:2px 7px; font-size:11px; border-color:#10b981; color:#6ee7b7;" onclick="event.stopPropagation(); cargarMatriculaEnEditorManual('${String(r.NUMEROMATRICULA || '').replace(/'/g, '')}')" title="Editar o registrar abono para esta matrícula">✏️ Editar</button>
              </div>
            </td>
            ${showMotivo ? `<td style="color:#fca5a5;font-weight:600;">${r.MOTIVO_ERROR}</td>` : ''}
          </tr>
          <tr id="${expId}" class="expander-row">
            <td colspan="${showMotivo ? 13 : 12}">
              <div class="expander-box">
                <div>
                  <b style="color:#93c5fd;">📊 Consolidado por Cédula (${r.NUMERODOCUMENTO}) — ${r.ALUMNO}</b>
                  <p style="font-size:12px; color:#cbd5e1; margin:4px 0;">
                    Total Contratado Cliente: <b>${fmtCOP(r.TOTAL_CONTRATADO_CLIENTE)}</b> |
                    Total Pagado Cliente: <b style="color:#34d399;">${fmtCOP(r.TOTAL_ABONADO_CLIENTE)}</b> |
                    Saldo Real Cliente: <b style="color:${Number(r.SALDO_REAL_CLIENTE || 0) > 0 ? '#f87171' : '#34d399'};">${fmtCOP(Math.max(0, Number(r.SALDO_REAL_CLIENTE || 0)))}</b>
                  </p>
                  <table class="mini-table">
                    <thead><tr><th>Matrícula</th><th>Cat.</th><th>Fecha Insc.</th><th>Valor Curso</th><th>Abono Reg.</th><th>Saldo Reg.</th><th>Estado</th></tr></thead>
                    <tbody>${cursosHtml}</tbody>
                  </table>
                </div>
                <div>
                  <b style="color:#6ee7b7;">🧾 Recibos de Caja Asociados a la Cédula (${r.NUMERODOCUMENTO})</b>
                  <table class="mini-table">
                    <thead><tr><th>N° Recibo</th><th>Fecha</th><th>Matrícula / Servicio</th><th>Valor</th><th>Medio de Pago / Obs.</th></tr></thead>
                    <tbody>${recibosHtml}</tbody>
                  </table>
                </div>
              </div>
            </td>
          </tr>
        `;
      }).join('');
    }

    document.getElementById('uploadForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const fileEl = document.getElementById('fileInput');
      const ingEl = document.getElementById('ingresosInput');
      const toast = document.getElementById('uploadToast');
      if (!fileEl.files.length && !ingEl.files.length) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Selecciona al menos un archivo: Matrículas, Ingresos (Recibos de Caja) o ambos.';
        return;
      }
      const fd = new FormData();
      if (fileEl.files.length) {
        fd.append('file', fileEl.files[0]);
      }
      if (ingEl.files.length) {
        fd.append('ingresos_file', ingEl.files[0]);
      }
      fd.append('periodicidad', document.getElementById('periodoInput').value);
      const modoBdEl = document.getElementById('modoBdInput');
      fd.append('modo_bd', modoBdEl ? modoBdEl.value : 'INCORPORAR');

      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Cargando archivos, conciliando recibos de caja y recalculando saldos...';

      try {
        const res = await fetch('/api/upload', { method: 'POST', body: fd });
        const data = await res.json();
        if (data.ok) {
          AUDIT_DATA = data;
          actualizarVista();
          await cargarBotOverview();
          fileEl.value = '';
          ingEl.value = '';
          toast.className = 'status-toast ok';
          const k = data.hallazgos.kpis;
          const ms = data.merge_stats || {};
          const ist = data.ingresos_stats || ms.ingresos_stats || (data.hallazgos.metadata || {}).ingresos_stats || null;
          let msg = '';
          if (ms.solo_ingresos && ist) {
            msg = `✅ Ingresos conciliados: ${ist.recibos_leidos || 0} recibos procesados • ${ist.matriculas_saldo_actualizado || 0} matrículas actualizaron abono (${ist.matriculas_pasaron_paz_y_salvo || 0} pasaron a Paz y Salvo $0) • ${ist.recibos_otros_servicios || 0} otros servicios (RUNT/Refuerzo/Refrendación) separados.`;
          } else if (ms.total_despues) {
            msg = `✅ Base Histórica actualizada: ${ms.total_despues} matrículas (+${ms.nuevos_insertados || 0} nuevas, ${ms.existentes_actualizados || 0} modificadas).`;
            if (ist && ist.recibos_leidos) {
              msg += ` 🧾 Ingresos: ${ist.recibos_leidos} recibos • ${ist.matriculas_con_recibos || 0} matrículas detalladas • ${ist.matriculas_pasaron_paz_y_salvo || 0} a Paz y Salvo ($0) • ${ist.recibos_otros_servicios || 0} otros servicios separados.`;
            }
          } else {
            msg = `✅ Auditado: ${k.total_matriculas} matrículas (${k.total_clientes_unicos} clientes únicos, ${k.clientes_multicurso_count} multi-curso).`;
          }
          toast.textContent = msg;
        } else {
          toast.className = 'status-toast err';
          toast.textContent = `❌ Error: ${data.error}`;
        }
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = `❌ Error de red: ${err}`;
      }
    });

    async function despacharEmail() {
      const email = document.getElementById('emailDestInput').value.trim();
      const toast = document.getElementById('dispatchToast');
      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Enviando informe por correo SMTP...';
      try {
        const res = await fetch('/api/send/email', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ email })
        });
        const data = await res.json();
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = (data.ok ? '✅ ' : '⚠️ ') + data.message;
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error: ' + err;
      }
    }

    async function despacharTelegram() {
      const chat_id = document.getElementById('tgChatInput').value.trim();
      const toast = document.getElementById('dispatchToast');
      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Enviando resumen + Excel + PDF a Telegram...';
      try {
        const res = await fetch('/api/send/telegram', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ chat_id })
        });
        const data = await res.json();
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = (data.ok ? '✅ ' : '⚠️ ') + data.message;
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error: ' + err;
      }
    }

    // =========================================================================
    // NAVEGACIÓN ENTRE LOS 5 MÓDULOS Y SINCRONIZACIÓN CON EL BOT / SHEETS
    // =========================================================================
    function cambiarModulo(modId, btnEl) {
      ACTIVE_MODULE = modId;
      document.querySelectorAll('.mod-section').forEach(s => s.classList.remove('active'));
      document.querySelectorAll('.mod-btn').forEach(b => b.classList.remove('active'));
      const target = document.getElementById(modId);
      if (target) target.classList.add('active');
      if (btnEl) btnEl.classList.add('active');
      if (CURRENT_USER && CURRENT_USER.rol !== 'ADMIN_TOTAL') {
        const modsOk = CURRENT_USER.modulos || [];
        if (!modsOk.includes(modId)) {
          alert('⛔ Tu perfil de usuario no tiene permiso para acceder a este módulo.');
          return;
        }
      }
      if (modId === 'mod_empleados') {
        cargarEmpleadosWeb();
      } else if (modId === 'mod_evaluacion') {
        cargarEvaluacionPedagogica(false);
      } else if (modId === 'mod_malla_teorica') {
        cargarMallaAcademica(false);
      } else if (modId === 'mod_agenda') {
        cargarAgendaWeb();
      } else if (modId === 'mod_whatsapp') {
        cargarWhatsappCrm();
      } else if (modId === 'mod_robot') {
        cargarBitacoraRobot();
      } else if (modId !== 'mod_cartera' && !BOT_DATA) {
        cargarBotOverview();
      }
    }

    function toggleSheetsDrawer() {
      document.getElementById('sheetsDrawer').classList.toggle('open');
    }

    function leerArchivoCredenciales(inputEl) {
      if (!inputEl.files || !inputEl.files.length) return;
      const reader = new FileReader();
      reader.onload = (ev) => {
        document.getElementById('credJsonInput').value = ev.target.result || '';
      };
      reader.readAsText(inputEl.files[0]);
    }

    async function conectarGoogleSheets() {
      const rawJson = document.getElementById('credJsonInput').value.trim();
      const toast = document.getElementById('sheetsToast');
      if (!rawJson) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Selecciona el archivo credentials.json o pega su contenido JSON.';
        return;
      }
      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Conectando con Google Sheets del Bot...';
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'conectar_sheets', credentials_json: rawJson })
        });
        const data = await res.json();
        const isOk = Array.isArray(data) ? Boolean(data[0]) : Boolean(data && data.ok);
        const msg = Array.isArray(data) ? String(data[1] || '') : String((data && (data.message || data.error)) || '');
        toast.className = isOk ? 'status-toast ok' : 'status-toast err';
        toast.textContent = (isOk ? '✅ ' : '❌ ') + msg;
        if (isOk) {
          await cargarBotOverview();
          setTimeout(() => {
            const dr = document.getElementById('sheetsDrawer');
            if (dr) dr.classList.remove('open');
          }, 900);
        }
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error: ' + err;
      }
    }

    let _BOT_OVERVIEW_INFLIGHT = null;

    async function cargarBotOverview(opciones = {}) {
      const omitirRunt = Boolean(opciones && opciones.omitirRunt);
      const forzarRunt = Boolean(opciones && opciones.forzarRunt);
      const forzarBot = Boolean(opciones && opciones.forzarBot);
      const nomPeriodo = (document.getElementById('nom_periodo') || {}).value || 'mes';
      const nomInst = (document.getElementById('nom_instructor') || {}).value || 'TODOS';
      const inasPeriodo = (document.getElementById('inas_periodo') || {}).value || 'todo';
      const inasEstado = (document.getElementById('inas_estado_filtro') || {}).value || 'TODOS';
      const pesvPeriodo = (document.getElementById('pesv_periodo') || {}).value || 'todo';
      const pesvPlaca = (document.getElementById('pesv_placa_filtro') || {}).value || 'TODAS';

      const qs = new URLSearchParams({
        periodo_nomina: nomPeriodo,
        instructor_nomina: nomInst,
        periodo_inasistencias: inasPeriodo,
        estado_inasistencias: inasEstado,
        periodo_mantenimientos: pesvPeriodo,
        placa_mantenimientos: pesvPlaca,
      });
      if (forzarBot) qs.set('forzar', '1');

      const reqKey = qs.toString();
      if (!forzarBot && _BOT_OVERVIEW_INFLIGHT && _BOT_OVERVIEW_INFLIGHT.key === reqKey) {
        return _BOT_OVERVIEW_INFLIGHT.promise;
      }

      const tarea = (async () => {
      try {
        const res = await fetch('/api/bot/overview?' + reqKey);
        const data = await res.json();
        if (!data.ok) return;
        if (BOT_DATA && BOT_DATA.clases && (BOT_DATA.clases.alumnos || []).length > 0 && data.clases && (data.clases.alumnos || []).length === 0) {
          // Si una consulta transitoria devolvió 0 alumnos pero ya teníamos alumnos cargados en memoria, conservar la lista previa
          data.clases = BOT_DATA.clases;
          data.alumnos = BOT_DATA.alumnos;
        }
        BOT_DATA = data;

        // Estado de Google Sheets en Menú Desplegable (y mantener oculto el cajón si ya cumplió su función de conectar)
        const lblSheets = document.getElementById('sheetsStatusLabel');
        const menuBadge = document.getElementById('menuSheetsBadge');
        const sheetsDr = document.getElementById('sheetsDrawer');
        if (data.sheets_conectado) {
          if (menuBadge) {
            menuBadge.className = 'badge badge-success';
            menuBadge.textContent = '🟢 Conectado';
          }
          if (lblSheets) {
            lblSheets.className = 'badge badge-success';
            lblSheets.textContent = '🟢 Sincronizado en Vivo con Google Sheets';
          }
          if (sheetsDr) {
            sheetsDr.classList.remove('open');
          }
        } else {
          if (menuBadge) {
            menuBadge.className = 'badge badge-warning';
            menuBadge.textContent = '🟡 Local';
          }
          if (lblSheets) {
            lblSheets.className = 'badge badge-warning';
            lblSheets.textContent = '🟡 Modo Base Local / Semilla Histórica (Clic para conectar Google Sheets en vivo)';
          }
        }

        // Actualizar badges de la barra de módulos
        document.getElementById('nav_badge_clases').textContent = `${data.clases.kpis.en_curso} Activos • ${data.clases.kpis.finalizados} Fin.`;
        document.getElementById('nav_badge_nomina').textContent = `${data.nomina.total_clases} Clases`;
        document.getElementById('nav_badge_inas').textContent = `${data.inasistencias.kpis.total} (${data.inasistencias.kpis.pendientes} Pend.)`;
        document.getElementById('nav_badge_pesv').textContent = `${data.mantenimientos.kpis.total} Mant.`;

        // Poblar datalist de alumnos en el Módulo 6 (Robot Gestor) y datalists globales de autocompletado
        const dlAl = document.getElementById('listaAlumnosRobot');
        const listaAl = (data.clases && data.clases.alumnos) ? data.clases.alumnos : [];
        if (dlAl && listaAl.length) {
          dlAl.innerHTML = listaAl.map(a =>
            `<option value="${a.cedula || a.nombre}|${a.categoria}">${a.nombre} (${a.categoria} - ${a.clases_completadas}/${a.total_requerido} - ${a.estado_curso})</option>`
          ).join('');
        }

        // Poblar datalists globales (Alumnos + Matrículas Excel + Inasistencias + Instructores)
        const mapNom = new Map();
        const mapCed = new Map();
        listaAl.forEach(a => {
          if (a.nombre) mapNom.set(a.nombre.toUpperCase(), a);
          if (a.cedula) mapCed.set(String(a.cedula), a);
        });
        if (AUDIT_DATA && AUDIT_DATA.hallazgos && AUDIT_DATA.hallazgos.todas_matriculas) {
          AUDIT_DATA.hallazgos.todas_matriculas.forEach(m => {
            const nomM = String(m.ALUMNO || '').trim();
            const docM = String(m.NUMERODOCUMENTO || '').trim();
            const catM = String(m.CATEGORIA || 'B1').trim();
            if (nomM && !mapNom.has(nomM.toUpperCase())) {
              mapNom.set(nomM.toUpperCase(), { cedula: docM, nombre: nomM, categoria: catM });
            }
            if (docM && !mapCed.has(docM)) {
              mapCed.set(docM, { cedula: docM, nombre: nomM, categoria: catM });
            }
          });
        }
        if (data.inasistencias && data.inasistencias.registros) {
          data.inasistencias.registros.forEach(r => {
            const nomI = String(r.alumno || '').trim();
            if (nomI && !mapNom.has(nomI.toUpperCase())) {
              mapNom.set(nomI.toUpperCase(), { cedula: r.cedula || '', nombre: nomI, categoria: r.categoria || 'B1' });
            }
          });
        }
        const dlNomGlobal = document.getElementById('dlAlumnosGlobal');
        if (dlNomGlobal) {
          dlNomGlobal.innerHTML = Array.from(mapNom.values()).slice(0, 600).map(a =>
            `<option value="${a.nombre}">${a.cedula ? 'CC ' + a.cedula + ' • ' : ''}${a.categoria || ''}</option>`
          ).join('');
        }
        const dlCedGlobal = document.getElementById('dlCedulasGlobal');
        if (dlCedGlobal) {
          dlCedGlobal.innerHTML = Array.from(mapCed.values()).slice(0, 600).map(a =>
            `<option value="${a.cedula}">${a.nombre} (${a.categoria || ''})</option>`
          ).join('');
        }
        const dlInstGlobal = document.getElementById('dlInstructoresGlobal');
        if (dlInstGlobal && data.nomina && data.nomina.instructores_disponibles) {
          dlInstGlobal.innerHTML = data.nomina.instructores_disponibles.map(i => `<option value="${i}"></option>`).join('');
        }
        const inFechaEl = document.getElementById('in_fecha');
        if (inFechaEl && !inFechaEl.value) {
          const hoy = new Date();
          inFechaEl.value = `${String(hoy.getDate()).padStart(2, '0')}/${String(hoy.getMonth() + 1).padStart(2, '0')}/${hoy.getFullYear()}`;
        }

        renderizarModuloClases();
        renderizarModuloNomina();
        renderizarModuloInasistencias();
        renderizarModuloPesv();
        cargarBitacoraRobot();
        if (RUNT_SHEET_DATA && Array.isArray(RUNT_SHEET_DATA.practica)) {
          aplicarPrioridadBotEnVivoRunt();
          actualizarKpisYContadoresRunt();
          renderizarTablaHojaRunt();
        }
        if (!omitirRunt && (forzarRunt || !RUNT_SHEET_DATA)) {
          await cargarPanoramaRuntDigital(forzarRunt);
        }
      } catch (err) {
        console.error('Error cargando panorama del bot:', err);
      } finally {
        if (_BOT_OVERVIEW_INFLIGHT && _BOT_OVERVIEW_INFLIGHT.key === reqKey) {
          _BOT_OVERVIEW_INFLIGHT = null;
        }
      }
      })();
      _BOT_OVERVIEW_INFLIGHT = { key: reqKey, promise: tarea };
      return tarea;
    }

    let RUNT_SHEET_DATA = null;
    let ACTIVE_RUNT_TAB = 'PENDIENTES_PRACTICA';
    let RUNT_SELECTED_FILAS = new Set();

    function toggleSeleccionFilaRunt(filaIdx, checked) {
      const f = Number(filaIdx);
      if (checked) RUNT_SELECTED_FILAS.add(f);
      else RUNT_SELECTED_FILAS.delete(f);
      actualizarBarraSeleccionRunt();
    }

    function toggleSeleccionarTodosRunt(checked) {
      const rows = obtenerFilasFiltradasPracticaRunt();
      rows.forEach(r => {
        if (checked) RUNT_SELECTED_FILAS.add(Number(r.fila));
        else RUNT_SELECTED_FILAS.delete(Number(r.fila));
      });
      renderizarTablaHojaRunt();
    }

    function limpiarSeleccionRunt() {
      RUNT_SELECTED_FILAS.clear();
      renderizarTablaHojaRunt();
    }

    function setHorasSeleccionRunt(h) {
      const el = document.getElementById('rn_sel_horas');
      if (el) el.value = h;
      actualizarBarraSeleccionRunt();
    }

    function setFechaSeleccionRunt(offsetDias = 0) {
      const el = document.getElementById('rn_sel_fecha');
      if (el) el.value = obtenerIsoFechaOffsetRunt(offsetDias);
    }

    function actualizarBarraSeleccionRunt() {
      const bar = document.getElementById('runtSeleccionBar');
      if (!bar) return;
      const visibles = obtenerFilasFiltradasPracticaRunt();
      const selVisibles = visibles.filter(r => RUNT_SELECTED_FILAS.has(Number(r.fila)));
      if (!selVisibles.length || ACTIVE_RUNT_TAB.startsWith('TAB_')) {
        bar.style.display = 'none';
        return;
      }
      bar.style.display = 'flex';
      const cntEl = document.getElementById('runtSelCountBadge');
      if (cntEl) cntEl.textContent = `☑️ ${selVisibles.length} seleccionado${selVisibles.length === 1 ? '' : 's'}`;

      const fEl = document.getElementById('rn_sel_fecha');
      if (fEl && !fEl.value) fEl.value = obtenerIsoFechaOffsetRunt(0);

      const tipo = ((document.getElementById('rn_sel_tipo') || {}).value || 'TEORIA').toUpperCase();
      const horas = Math.max(1, Number((document.getElementById('rn_sel_horas') || {}).value || 8));
      const nomTipo = tipo === 'TALLER' ? 'Taller' : (tipo === 'PRACTICA' ? 'Práctica' : 'Teoría');
      const btn = document.getElementById('btnSumarSeleccionRunt');
      if (btn) btn.textContent = `➕ Sumar +${horas}h ${nomTipo} (${selVisibles.length})`;
    }

    async function ejecutarSumaSeleccionadosRunt() {
      const visibles = obtenerFilasFiltradasPracticaRunt();
      const seleccionados = visibles.filter(r => RUNT_SELECTED_FILAS.has(Number(r.fila)));
      if (!seleccionados.length) {
        alert('⚠️ Marca al menos un alumno con ☑️ para sumarle clases.');
        return;
      }
      const tipo = ((document.getElementById('rn_sel_tipo') || {}).value || 'TEORIA').toUpperCase();
      const horas = Math.max(1, Math.min(40, Number((document.getElementById('rn_sel_horas') || {}).value || 8)));
      const fecha_cargue = (document.getElementById('rn_sel_fecha') || {}).value || obtenerIsoFechaOffsetRunt(0);
      const nomTipo = tipo === 'TALLER' ? 'Taller' : (tipo === 'PRACTICA' ? 'Práctica' : 'Teoría');

      // Construir vista previa exacta Antes → Después para cada alumno seleccionado
      const lineasPrev = [];
      const filasEnviar = [];
      seleccionados.forEach(r => {
        if (r.estado_runt === 'CARGADO RUNT') return;
        const actual = tipo === 'TALLER' ? Number(r.taller || 0) : (tipo === 'PRACTICA' ? Number(r.practica || 0) : Number(r.teoria || 0));
        const meta = tipo === 'TALLER' ? Number(r.meta_taller || 0) : (tipo === 'PRACTICA' ? Number(r.meta_practica || 0) : Number(r.meta_teoria || 0));
        const nuevo = Math.min(meta, actual + horas);
        if (nuevo > actual) {
          filasEnviar.push(Number(r.fila));
          lineasPrev.push(`• ${r.nombre} (${r.categoria}): ${actual} → ${nuevo}/${meta}h (+${nuevo - actual}h)`);
        } else {
          lineasPrev.push(`• ${r.nombre} (${r.categoria}): ya está en tope ${actual}/${meta}h (sin cambio)`);
        }
      });

      if (!filasEnviar.length) {
        alert(`⚠️ Los alumnos seleccionados ya tienen el 100% de ${nomTipo} completo (o ya figuran como CARGADO RUNT).`);
        return;
      }

      const preview = lineasPrev.slice(0, 12).join('\n') + (lineasPrev.length > 12 ? `\n... y ${lineasPrev.length - 12} alumno(s) más.` : '');
      const ok = confirm(
        `➕ SUMAR +${horas}h DE ${nomTipo.toUpperCase()} A ${filasEnviar.length} ALUMNO(S)\n` +
        `Fecha de cargue: ${fecha_cargue}\n\n` +
        `Detalle (se suma a lo que ya tiene cada alumno, sin pasar la meta):\n${preview}\n\n` +
        `¿Confirmas aplicar y guardar en Google Sheets?`
      );
      if (!ok) return;

      const toast = document.getElementById('runtSheetToast');
      const btn = document.getElementById('btnSumarSeleccionRunt');
      if (btn) btn.disabled = true;
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = `⏳ Sumando +${horas}h de ${nomTipo} a ${filasEnviar.length} alumno(s) y guardando en Google Sheets...`;
      }
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'runt_cargue_masivo',
            tipo,
            categoria: 'TODAS',
            modo_cupo: 'SUMA_EXACTA',
            horas_sumar: horas,
            fecha_cargue,
            filas: filasEnviar
          })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || 'Actualizado.';
        }
        RUNT_SELECTED_FILAS.clear();
        await cargarPanoramaRuntDigital(false);
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error sumando clases: ' + err;
        }
      } finally {
        if (btn) btn.disabled = false;
      }
    }

    async function ejecutarFijarFechaRegRuntSeleccionados() {
      const visibles = obtenerFilasFiltradasPracticaRunt();
      const seleccionados = visibles.filter(r => RUNT_SELECTED_FILAS.has(Number(r.fila)));
      if (!seleccionados.length) {
        alert('⚠️ Marca al menos un alumno con ☑️ para registrar la Fecha Registro RUNT (Columna G).');
        return;
      }
      const fecha_registro_runt = (document.getElementById('rn_sel_fecha') || {}).value || obtenerIsoFechaOffsetRunt(0);
      const preview = seleccionados.slice(0, 10).map(r => `• ${r.nombre} (${r.categoria}): ${r.fecha_registro_runt || '(Vacío)'} → ${fecha_registro_runt}`).join('\n')
        + (seleccionados.length > 10 ? `\n... y ${seleccionados.length - 10} alumno(s) más.` : '');
      const ok = confirm(
        `🏛️ REGISTRAR FECHA REGISTRO RUNT (COLUMNA G)\n\n` +
        `• Fecha a registrar: ${fecha_registro_runt}\n` +
        `• Total alumnos seleccionados: ${seleccionados.length}\n\n` +
        `${preview}\n\n` +
        `¿Confirmas guardar esta Fecha Registro RUNT en Google Sheets?`
      );
      if (!ok) return;

      const toast = document.getElementById('runtSheetToast');
      const btn = document.getElementById('btnFijarRegRuntSeleccion');
      if (btn) btn.disabled = true;
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = `⏳ Guardando Fecha Registro RUNT (${fecha_registro_runt}) para ${seleccionados.length} alumno(s)...`;
      }
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'runt_fijar_fecha_registro_masivo',
            fecha_registro_runt,
            filas: seleccionados.map(r => Number(r.fila))
          })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || 'Actualizado.';
        }
        RUNT_SELECTED_FILAS.clear();
        await cargarPanoramaRuntDigital(false);
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error guardando Fecha Registro RUNT: ' + err;
        }
      } finally {
        if (btn) btn.disabled = false;
      }
    }

    function ajustarFechaBatchRunt(offsetDias = 0) {
      const d = new Date();
      d.setDate(d.getDate() + Number(offsetDias || 0));
      const iso = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
      const elBatch = document.getElementById('rn_batch_fecha');
      const elForm = document.getElementById('rn_fecha_cargue');
      const elSel = document.getElementById('rn_sel_fecha');
      if (elBatch) elBatch.value = iso;
      if (elForm) elForm.value = iso;
      if (elSel) elSel.value = iso;
    }

    function sumarHorasInputFormulario(inputId, delta) {
      const el = document.getElementById(inputId);
      if (!el) return;
      const cat = (document.getElementById('rn_cat') || {}).value || 'A2';
      const metas = {
        'A1': { rn_teoria: 25, rn_taller: 3, rn_practica: 8 },
        'A2': { rn_teoria: 25, rn_taller: 3, rn_practica: 15 },
        'B1': { rn_teoria: 25, rn_taller: 5, rn_practica: 20 },
        'C1': { rn_teoria: 30, rn_taller: 5, rn_practica: 30 },
        'RECAT_C1': { rn_teoria: 8, rn_taller: 0, rn_practica: 8 }
      }[cat] || { rn_teoria: 30, rn_taller: 5, rn_practica: 30 };
      const tope = metas[inputId] !== undefined ? metas[inputId] : 30;
      const actual = Number(el.value || 0);
      el.value = Math.min(tope, actual + Number(delta || 0));
      const cg = document.getElementById('rn_cargue_diario');
      if (cg) {
        if (inputId === 'rn_teoria') cg.value = 'TEORIA';
        else if (inputId === 'rn_taller') cg.value = 'TALLER';
        else cg.value = 'PRACTICA';
      }
    }

    function esCargadoRunt(a) {
      const s = String((a && a.estado_runt) || '').toLowerCase();
      return s.includes('cargue') || s.includes('cargado');
    }

    function aplicarPrioridadBotEnVivoRunt() {
      if (!RUNT_SHEET_DATA || !Array.isArray(RUNT_SHEET_DATA.practica)) return;

      const tieneBot = Boolean(BOT_DATA && BOT_DATA.clases && Array.isArray(BOT_DATA.clases.alumnos));
      // Índice en vivo de alumnos ACTIVOS en Bot (Imagen 1: En Curso + Finalizaron sin Cargue RUNT)
      const activosDoc = new Map();
      const activosNom = new Map();
      if (tieneBot) {
        BOT_DATA.clases.alumnos.forEach(a => {
          if (esCargadoRunt(a)) return;
          const catA = String(a.categoria || '').toUpperCase().trim();
          const cedA = _normCedRuntMatch(a.cedula);
          const nomA = _normTextoRuntMatch(a.nombre);
          if (cedA) activosDoc.set(`${cedA}|${catA}`, a);
          if (nomA) activosNom.set(`${nomA}|${catA}`, a);
        });
      }

      let cntCargados = 0;
      let cntPendientes = 0;
      let cntTermSin = 0;
      let cntUrgPrac = 0;
      let cntDesfaseBot = 0;
      let cntPorVencer = 0;
      let cntVencidos = 0;

      RUNT_SHEET_DATA.practica.forEach(r => {
        const teo = Number(r.teoria || 0), mt = Number(r.meta_teoria || 0);
        const tal = Number(r.taller || 0), mtl = Number(r.meta_taller || 0);
        const prac = Number(r.practica || 0), mp = Number(r.meta_practica || 0);
        const tot = Number(r.clases_cargadas || (teo + tal + prac));
        const mtot = Number(r.meta_total || (mt + mtl + mp) || 1);
        const completo100 = (teo >= mt && tal >= mtl && prac >= mp) || (tot >= mtot);
        if (completo100) {
          r.estado_runt = 'CARGADO RUNT';
          r.semaforo_90 = 'COMPLETADO';
        }
        const esCarg = r.estado_runt === 'CARGADO RUNT';
        if (esCarg) cntCargados++;
        else {
          cntPendientes++;
          if (r.semaforo_90 === 'VENCIDO') { cntPorVencer++; cntVencidos++; }
          else if (r.semaforo_90 === 'POR_VENCER') { cntPorVencer++; }
        }

        const teoFalta = teo < mt;
        const talFalta = tal < mtl;
        const pracFalta = prac < mp;
        const faltaAlgo = teoFalta || talFalta || pracFalta;

        if (esCarg) {
          r.en_bot_practica = false;
          r.bot_termino_practica = false;
          r.es_terminado_sin_cargue = false;
          r.es_urgente_en_practica = false;
          r.es_prioridad_bot = false;
          r.orden_prioridad = 5;
          r.etiqueta_prioridad_op = '✅ 5. YA CERTIFICADO / CARGADO RUNT';
        } else if (tieneBot) {
          const catR = String(r.categoria || '').toUpperCase().trim();
          const cedR = _normCedRuntMatch(r.cedula);
          const nomR = _normTextoRuntMatch(r.nombre);
          const botAl = (cedR ? activosDoc.get(`${cedR}|${catR}`) : null)
            || (nomR ? activosNom.get(`${nomR}|${catR}`) : null)
            || null;

          if (botAl) {
            const pracBot = Math.max(Number(r.practica_bot || 0), Number(botAl.clases_completadas || 0));
            const metaP = Math.max(1, Number(r.meta_practica || botAl.total_requerido || 1));
            const avPct = Math.min(100, Math.max(Number(botAl.porcentaje_avance || 0), Math.round((pracBot / metaP) * 100)));
            const botTerm = String(botAl.estado_curso || '').toUpperCase() === 'FINALIZADO'
              || Number(botAl.porcentaje_avance || 0) >= 100
              || pracBot >= metaP;

            r.en_bot_practica = true;
            r.practica_bot = pracBot;
            r.pendiente_subir_bot = Math.max(0, pracBot - prac);
            r.bot_avance_pct = avPct;
            r.bot_termino_practica = botTerm;
            r.es_terminado_sin_cargue = Boolean(botTerm || !faltaAlgo);
            r.es_urgente_en_practica = Boolean(!r.es_terminado_sin_cargue && faltaAlgo);
            r.es_prioridad_bot = Boolean(r.es_terminado_sin_cargue || r.es_urgente_en_practica);
            r.orden_prioridad = r.es_terminado_sin_cargue ? 1 : 2;
            r.etiqueta_prioridad_op = r.es_terminado_sin_cargue
              ? '🔥 1. BOT TERMINÓ PRÁCTICA (PRIORIDAD #1)'
              : '🤖 2. EN PRÁCTICA BOT (PRIORIDAD <100%)';
          } else {
            // Estricto: si NO está en la lista activa del Bot (Imagen 1), NUNCA se prioriza ni resalta como urgente
            r.en_bot_practica = false;
            r.practica_bot = 0;
            r.pendiente_subir_bot = 0;
            r.bot_avance_pct = 0;
            r.bot_termino_practica = false;
            r.es_terminado_sin_cargue = false;
            r.es_urgente_en_practica = false;
            r.es_prioridad_bot = false;
            const pLow = String(r.prioridad || '').trim().toLowerCase();
            const tienePrioHoja = Boolean(pLow) && !['revisado', 'sin prioridad', '-'].includes(pLow);
            r.orden_prioridad = tienePrioHoja ? 3 : 4;
            r.etiqueta_prioridad_op = tienePrioHoja
              ? '⏳ 3. PENDIENTE RUNT (SIN ACTIVIDAD BOT)'
              : '⚪ 4. SIN PRIORIDAD / INACTIVO (SIN BOT)';
          }
        }

        if (r.es_terminado_sin_cargue) cntTermSin++;
        if (r.es_urgente_en_practica) cntUrgPrac++;
        if (!esCarg && Number(r.pendiente_subir_bot || 0) > 0) cntDesfaseBot++;
      });

      if (RUNT_SHEET_DATA.kpis) {
        RUNT_SHEET_DATA.kpis.cargados_runt = cntCargados;
        RUNT_SHEET_DATA.kpis.pendientes_runt = cntPendientes;
        RUNT_SHEET_DATA.kpis.por_vencer_o_vencidos = cntPorVencer;
        RUNT_SHEET_DATA.kpis.vencidos_sancion = cntVencidos;
        RUNT_SHEET_DATA.kpis.terminaron_sin_cargue = cntTermSin;
        RUNT_SHEET_DATA.kpis.urgentes_en_practica = cntUrgPrac;
        RUNT_SHEET_DATA.kpis.en_bot_prioridad = cntTermSin + cntUrgPrac;
        RUNT_SHEET_DATA.kpis.con_clases_bot_por_subir = cntDesfaseBot;
      }
    }

    function actualizarKpisYContadoresRunt() {
      if (!RUNT_SHEET_DATA) return;
      const k = RUNT_SHEET_DATA.kpis || {};
      const setCnt = (id, val) => { const el = document.getElementById(id); if (el) el.textContent = val; };
      setCnt('cnt_rn_pend', k.pendientes_runt || 0);
      setCnt('cnt_rn_bot_prio', k.en_bot_prioridad || 0);
      setCnt('cnt_rn_term_sin', k.terminaron_sin_cargue || 0);
      setCnt('cnt_rn_urg_prac', k.urgentes_en_practica || 0);
      setCnt('cnt_rn_vence', k.por_vencer_o_vencidos || 0);
      setCnt('cnt_rn_cargados', k.cargados_runt || 0);
      setCnt('cnt_rn_moto_teo', k.moto_sin_25_teoria || 0);
      setCnt('cnt_rn_moto_tal', k.moto_sin_3_taller || 0);
      setCnt('cnt_rn_carro_tt', k.carro_sin_teoria_taller || 0);
      setCnt('cnt_rn_bot', k.con_clases_bot_por_subir || 0);
      setCnt('cnt_rn_todos', k.total_practica || 0);
      setCnt('cnt_rn_norunt', k.no_runt_pendientes || 0);
      setCnt('cnt_rn_horarios', k.total_inicio_practica || 0);
      setCnt('cnt_rn_codigos', k.total_codigos_runt || 0);
      actualizarBotonVistaRunt();

      const kpiEl = document.getElementById('kpiRuntSheetGrid');
      if (kpiEl) {
        kpiEl.innerHTML = `
          <div class="kpi-card danger" style="cursor:pointer;" onclick="cambiarTabHojaRunt('BOT_PRIORIDAD_PRACTICA')">
            <div class="kpi-label">🤖 Prioridad Bot en Práctica (&lt;100%)</div>
            <div class="kpi-value" style="color:#fdba74;">${k.en_bot_prioridad || 0} Prioritarios</div>
            <div class="kpi-sub"><b>🔥 ${k.terminaron_sin_cargue || 0}</b> terminaron • <b>🚨 ${k.urgentes_en_practica || 0}</b> en práctica</div>
          </div>
          <div class="kpi-card purple" style="cursor:pointer;" onclick="cambiarTabHojaRunt('MOTO_SIN_25_TEORIA')">
            <div class="kpi-label">🏍️ Pendientes Teoría / Taller</div>
            <div class="kpi-value" style="color:#d8b4fe;">${k.moto_sin_25_teoria || 0} Sin 25h Teoría</div>
            <div class="kpi-sub"><b>${k.moto_sin_3_taller || 0}</b> sin taller • <b>${k.carro_sin_teoria_taller || 0}</b> carros</div>
          </div>
          <div class="kpi-card warning" style="cursor:pointer;" onclick="cambiarTabHojaRunt('POR_VENCER_90')">
            <div class="kpi-label">⏰ Por Vencer / Vencidos (90d)</div>
            <div class="kpi-value" style="color:#fca5a5;">${k.por_vencer_o_vencidos || 0} Alumnos</div>
            <div class="kpi-sub"><b>${k.vencidos_sancion || 0} vencidos</b> para reiniciar</div>
          </div>
          <div class="kpi-card success" style="cursor:pointer;" onclick="cambiarTabHojaRunt('CARGADOS_PRACTICA')">
            <div class="kpi-label">✅ Certificados en RUNT</div>
            <div class="kpi-value" style="color:#34d399;">${k.cargados_runt || 0} Cargados</div>
            <div class="kpi-sub"><b>${k.pendientes_runt || 0}</b> pendientes en total</div>
          </div>
        `;
      }
    }

    let _RUNT_FETCH_INFLIGHT = null;

    async function cargarPanoramaRuntDigital(forzar = false) {
      if (!forzar && _RUNT_FETCH_INFLIGHT) {
        return _RUNT_FETCH_INFLIGHT;
      }
      const tarea = (async () => {
      try {
        const elBatchF = document.getElementById('rn_batch_fecha');
        if (elBatchF && !elBatchF.value) ajustarFechaBatchRunt(0);
        const res = await fetch('/api/bot/runt_control?forzar=' + (forzar ? '1' : '0'));
        const data = await res.json();
        if (!data || !data.ok) return;
        RUNT_SHEET_DATA = data;
        aplicarPrioridadBotEnVivoRunt();

        const stBadge = document.getElementById('runtSheetStatusBadge');
        const extLink = document.getElementById('runtSheetExternalLink');
        if (extLink && data.sheet_url) extLink.href = data.sheet_url;
        if (stBadge) {
          stBadge.title = `Hoja Google Sheets ID: ${data.sheet_id || ''}`;
          if (data.conectado_en_vivo) {
            stBadge.className = 'badge badge-success';
            stBadge.textContent = '🟢 En vivo';
          } else {
            stBadge.className = 'badge badge-warning';
            stBadge.textContent = `🟡 Local (${data.kpis.total_practica || 0})`;
          }
        }

        poblarOpcionesFiltrosRunt();
        actualizarKpisYContadoresRunt();

        const bLimpTop = document.getElementById('cnt_btn_limpiar_norunt');
        if (bLimpTop) {
          const yaPracCnt = (data.no_runt || []).filter(nr => evaluarEstadoPracticaNoRunt(nr).yaEnPractica).length;
          bLimpTop.textContent = String(yaPracCnt);
          bLimpTop.className = yaPracCnt > 0 ? 'badge badge-danger' : 'badge';
        }

        renderizarTablaHojaRunt();
        // Refrescar tabla superior (Imagen 1) para excluir automáticamente alumnos que ya existen en la hoja Practica RUNT
        if (BOT_DATA && BOT_DATA.clases) renderizarModuloClases();
      } catch (err) {
        console.error('Error cargando hoja RUNT digital:', err);
      } finally {
        _RUNT_FETCH_INFLIGHT = null;
      }
      })();
      if (!forzar) _RUNT_FETCH_INFLIGHT = tarea;
      return tarea;
    }

    function cambiarTabHojaRunt(tabVal, btnEl) {
      ACTIVE_RUNT_TAB = tabVal;
      cerrarRuntVistasMenu();
      actualizarBotonVistaRunt();
      renderizarTablaHojaRunt();
    }

    function ajustarMetasFormularioRunt() {
      const cat = (document.getElementById('rn_cat') || {}).value || 'A2';
      const metas = {
        'A1': { t: 25, tl: 3, p: 8 },
        'A2': { t: 25, tl: 3, p: 15 },
        'B1': { t: 25, tl: 5, p: 20 },
        'C1': { t: 30, tl: 5, p: 30 },
        'RECAT_C1': { t: 8, tl: 0, p: 8 }
      }[cat] || { t: 25, tl: 3, p: 15 };
      const filaAct = Number((document.getElementById('rn_fila') || {}).value || 0);
      if (filaAct === 0) {
        document.getElementById('rn_teoria').value = metas.t;
        document.getElementById('rn_taller').value = metas.tl;
        document.getElementById('rn_practica').value = metas.p;
      }
    }

    function cargarFilaRuntEnFormulario(filaIdx) {
      if (!RUNT_SHEET_DATA || !RUNT_SHEET_DATA.practica) return;
      const item = RUNT_SHEET_DATA.practica.find(x => Number(x.fila) === Number(filaIdx));
      if (!item) return;
      document.getElementById('rn_fila').value = item.fila;
      document.getElementById('rn_cedula').value = item.cedula || '';
      document.getElementById('rn_nombre').value = item.nombre || '';
      document.getElementById('rn_cat').value = item.categoria || 'A2';
      document.getElementById('rn_prioridad').value = item.prioridad || '';
      document.getElementById('rn_fecha_mat').value = item.fecha_matricula || '';
      const v90El = document.getElementById('rn_vence_90');
      if (v90El) v90El.value = (item.vence_90_dias || '').slice(0, 10);
      const frEl = document.getElementById('rn_fecha_reg_runt');
      if (frEl) frEl.value = (item.fecha_registro_runt || '').slice(0, 10);
      document.getElementById('rn_teoria').value = item.teoria || 0;
      document.getElementById('rn_taller').value = item.taller || 0;
      document.getElementById('rn_practica').value = item.practica || 0;
      const fcEl = document.getElementById('rn_fecha_cargue');
      if (fcEl) fcEl.value = (item.fecha_cargue || '').slice(0, 10);
      document.getElementById('rn_cargue_diario').value = item.cargue_diario || '';
      const insEl = document.getElementById('rn_instructor');
      if (insEl) insEl.value = item.instructor || '';
      const hrEl = document.getElementById('rn_hora_reg');
      if (hrEl) hrEl.value = item.hora_registro || '';
      document.getElementById('rn_estado_runt').value = item.estado_runt || 'PENDIENTE RUNT';
      const badge = document.getElementById('runtEditRowBadge');
      if (badge) {
        badge.className = 'badge badge-info';
        badge.textContent = `✏️ Editando Fila #${item.fila}: ${item.nombre} (${item.categoria})`;
      }
      toggleRuntDrawer('individual', true);
      const cedEl = document.getElementById('rn_cedula');
      if (cedEl) cedEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }

    function autocompletarFormularioRuntSheet(origen) {
      if (!RUNT_SHEET_DATA || !RUNT_SHEET_DATA.practica) return;
      const cedVal = (document.getElementById('rn_cedula').value || '').trim();
      const nomVal = (document.getElementById('rn_nombre').value || '').trim().toUpperCase();
      const catVal = (document.getElementById('rn_cat').value || 'A2').trim();
      let match = null;
      if (origen === 'cedula' && cedVal.length >= 5) {
        match = RUNT_SHEET_DATA.practica.find(x => String(x.cedula) === cedVal && x.categoria === catVal)
          || RUNT_SHEET_DATA.practica.find(x => String(x.cedula) === cedVal);
      } else if (origen === 'nombre' && nomVal.length >= 4) {
        match = RUNT_SHEET_DATA.practica.find(x => String(x.nombre || '').toUpperCase() === nomVal && x.categoria === catVal)
          || RUNT_SHEET_DATA.practica.find(x => String(x.nombre || '').toUpperCase() === nomVal);
      }
      if (match) {
        document.getElementById('rn_fila').value = match.fila;
        if (origen === 'cedula' && match.nombre) document.getElementById('rn_nombre').value = match.nombre;
        if (origen === 'nombre' && match.cedula) document.getElementById('rn_cedula').value = match.cedula;
        document.getElementById('rn_cat').value = match.categoria || 'A2';
        document.getElementById('rn_prioridad').value = match.prioridad || '';
        if (match.fecha_matricula) document.getElementById('rn_fecha_mat').value = match.fecha_matricula;
        const v90El = document.getElementById('rn_vence_90');
        if (v90El) v90El.value = (match.vence_90_dias || '').slice(0, 10);
        const frEl = document.getElementById('rn_fecha_reg_runt');
        if (frEl) frEl.value = (match.fecha_registro_runt || '').slice(0, 10);
        document.getElementById('rn_teoria').value = match.teoria || 0;
        document.getElementById('rn_taller').value = match.taller || 0;
        document.getElementById('rn_practica').value = match.practica || 0;
        const fcEl = document.getElementById('rn_fecha_cargue');
        if (fcEl && match.fecha_cargue) fcEl.value = (match.fecha_cargue || '').slice(0, 10);
        const insEl = document.getElementById('rn_instructor');
        if (insEl) insEl.value = match.instructor || '';
        const hrEl = document.getElementById('rn_hora_reg');
        if (hrEl) hrEl.value = match.hora_registro || '';
        document.getElementById('rn_estado_runt').value = match.estado_runt || 'PENDIENTE RUNT';
        const badge = document.getElementById('runtEditRowBadge');
        if (badge) {
          badge.className = 'badge badge-info';
          badge.textContent = `✏️ Fila #${match.fila} encontrada (${match.nombre} - ${match.categoria})`;
        }
      } else {
        document.getElementById('rn_fila').value = '0';
      }
    }

    async function guardarRegistroHojaRunt(completarCienPorCiento = false) {
      const fila = Number(document.getElementById('rn_fila').value || 0);
      const cedula = document.getElementById('rn_cedula').value.trim();
      const nombre = document.getElementById('rn_nombre').value.trim();
      const categoria = document.getElementById('rn_cat').value;
      let prioridad = document.getElementById('rn_prioridad').value;
      const fecha_matricula = document.getElementById('rn_fecha_mat').value;
      const vence_90_dias = (document.getElementById('rn_vence_90') || {}).value || '';
      const fecha_registro_runt = (document.getElementById('rn_fecha_reg_runt') || {}).value || '';
      let teoria = Number(document.getElementById('rn_teoria').value || 0);
      let taller = Number(document.getElementById('rn_taller').value || 0);
      let practica = Number(document.getElementById('rn_practica').value || 0);
      let cargue_diario = document.getElementById('rn_cargue_diario').value;
      const instructor = ((document.getElementById('rn_instructor') || {}).value || '').trim();
      const hora_registro = ((document.getElementById('rn_hora_reg') || {}).value || '').trim();
      let estado_runt = document.getElementById('rn_estado_runt').value;
      const fecha_cargue = (document.getElementById('rn_fecha_cargue') || {}).value || (document.getElementById('rn_batch_fecha') || {}).value || '';
      const toast = document.getElementById('runtSheetToast');

      if (!cedula && !nombre) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Ingresa la Cédula o el Nombre del alumno.';
        return;
      }

      if (completarCienPorCiento) {
        const metas = {
          'A1': { t: 25, tl: 3, p: 8 },
          'A2': { t: 25, tl: 3, p: 15 },
          'B1': { t: 25, tl: 5, p: 20 },
          'C1': { t: 30, tl: 5, p: 30 },
          'RECAT_C1': { t: 8, tl: 0, p: 8 }
        }[categoria] || { t: 25, tl: 3, p: 15 };
        teoria = metas.t;
        taller = metas.tl;
        practica = metas.p;
        prioridad = 'Termino';
        estado_runt = 'CARGADO RUNT';
        if (!cargue_diario) cargue_diario = 'PRACTICA';
      }

      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Guardando conteo de horas en Hoja RUNT y sincronizando con Módulo 2...';

      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'runt_guardar_practica',
            fila, cedula, nombre, categoria, prioridad, fecha_matricula,
            vence_90_dias, fecha_registro_runt,
            teoria, taller, practica, cargue_diario, instructor, hora_registro, estado_runt, fecha_cargue
          })
        });
        const data = await res.json();
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = data.message || 'Actualizado.';
        if (data.ok) {
          await Promise.all([
            cargarPanoramaRuntDigital(false),
            cargarBotOverview({ omitirRunt: true }),
          ]);
        }
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error guardando en Hoja RUNT: ' + err;
      }
    }

    async function ejecutarCargueMasivoRunt(tipo) {
      const categoria = (document.getElementById('rn_batch_cat') || {}).value || 'A2';
      const modo_cupo = (document.getElementById('rn_batch_modo') || {}).value || 'MAX_8';
      const fecha_cargue = (document.getElementById('rn_batch_fecha') || {}).value || '';
      const toast = document.getElementById('runtSheetToast');

      const todasFilas = (RUNT_SHEET_DATA && RUNT_SHEET_DATA.practica) ? RUNT_SHEET_DATA.practica : [];
      const seleccionadasArr = Array.from(RUNT_SELECTED_FILAS);
      let candidatos = [];
      if (seleccionadasArr.length > 0) {
        candidatos = todasFilas.filter(r => RUNT_SELECTED_FILAS.has(Number(r.fila)) && r.estado_runt !== 'CARGADO RUNT');
      } else {
        candidatos = todasFilas.filter(r => {
          if (r.estado_runt === 'CARGADO RUNT') return false;
          if (categoria !== 'TODAS' && r.categoria !== categoria) return false;
          if (tipo === 'TEORIA') return r.teoria < r.meta_teoria;
          if (tipo === 'TALLER') return r.taller < r.meta_taller;
          return (r.teoria < r.meta_teoria) || (r.taller < r.meta_taller);
        });
      }

      if (!candidatos.length) {
        alert('⚠️ No hay alumnos seleccionados o pendientes que necesiten horas de ' + tipo + ' en la categoría ' + categoria + '.');
        return;
      }

      const previewLineas = candidatos.slice(0, 8).map(r => {
        const nTeo = (tipo === 'TEORIA' || tipo === 'TEORIA_Y_TALLER')
          ? (modo_cupo === 'COMPLETAR_META' ? r.meta_teoria : Math.min(r.meta_teoria, r.teoria + 8))
          : r.teoria;
        const nTal = (tipo === 'TALLER' || tipo === 'TEORIA_Y_TALLER')
          ? (modo_cupo === 'COMPLETAR_META' ? r.meta_taller : Math.min(r.meta_taller, r.taller + 8))
          : r.taller;
        return `• ${r.nombre} (${r.cedula}): Teoría ${r.teoria}→${nTeo}/${r.meta_teoria} | Taller ${r.taller}→${nTal}/${r.meta_taller}`;
      }).join('\n');

      const okConfirm = confirm(
        `🚀 CONFIRMAR CARGUE MASIVO DE ${tipo}\n\n` +
        `• Fecha de Cargue: ${fecha_cargue || 'Hoy'}\n` +
        `• Regla: ${modo_cupo === 'MAX_8' ? 'Sumar máx. +8 clases hoy (Tope RUNT)' : 'Completar 100% meta'}\n` +
        `• Total alumnos a actualizar: ${candidatos.length} ${seleccionadasArr.length > 0 ? '(Marcados con chulito ☑️)' : '(Categoría ' + categoria + ')'}\n\n` +
        `Vista previa:\n${previewLineas}${candidatos.length > 8 ? '\n...y ' + (candidatos.length - 8) + ' alumno(s) más.' : ''}\n\n` +
        `¿Confirmas aplicar este cargue masivo?`
      );
      if (!okConfirm) return;

      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = `⏳ Ejecutando Cargue Masivo de ${tipo} para ${candidatos.length} alumno(s)...`;
      }
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'runt_cargue_masivo',
            tipo,
            categoria,
            modo_cupo,
            fecha_cargue,
            filas: candidatos.map(r => r.fila)
          })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || 'Cargue masivo ejecutado.';
        }
        RUNT_SELECTED_FILAS.clear();
        await cargarPanoramaRuntDigital(false);
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error en cargue masivo: ' + err;
        }
      }
    }

    async function deshacerCargueMasivoRunt(modo = 'RESTAURAR_14_A2_ORIGINAL') {
      const seleccionadasArr = Array.from(RUNT_SELECTED_FILAS);
      let msgConfirm = '';
      if (modo === 'DESHACER_ULTIMO') {
        msgConfirm = `↩️ DESHACER EL ÚLTIMO LOTE SUMADO\n\n` +
          `Esto devolverá a los alumnos del último lote aplicado a las horas exactas que tenían antes de sumar.\n\n` +
          `¿Confirmas deshacer el último lote ahora?`;
      } else if (modo === 'RESTAR_8_TEORIA') {
        msgConfirm = seleccionadasArr.length > 0
          ? `¿Deseas restar -8 horas de Teoría a los ${seleccionadasArr.length} alumno(s) marcados con ☑️?`
          : `¿Deseas restar -8 horas de Teoría a los 14 alumnos de Moto A2 que recibieron el cargue masivo?`;
      } else {
        msgConfirm = `↩️ CORREGIR CARGUE MASIVO POR ERROR\n\n` +
          `Esto devolverá inmediatamente en Google Sheets y en el sistema a los 14 alumnos de Moto A2 (Diana Marcela Vivienscas, Angel Cárdenas, Cristo Humberto Llain, Jonathan González, Jesús Sebastián Suárez, Rosalía Plata, etc.) a sus horas originales exactas (16h, 8h, 24h, 0h) tal como estaban antes del cargue masivo.\n\n` +
          `¿Confirmas restaurar sus horas originales ahora?`;
      }
      if (!confirm(msgConfirm)) return;

      const toast = document.getElementById('runtSheetToast');
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = '⏳ Restaurando horas originales de los alumnos en Google Sheets y en el sistema...';
      }
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'runt_deshacer_masivo',
            modo,
            filas: seleccionadasArr
          })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || 'Horas restauradas.';
        }
        RUNT_SELECTED_FILAS.clear();
        await cargarPanoramaRuntDigital(false);
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error restaurando horas: ' + err;
        }
      }
    }

    async function sumarLotePracticaRunt(filaIdx, horasSumar = 8, completarTodo = false) {
      const fecha_cargue = (document.getElementById('rn_batch_fecha') || {}).value || (document.getElementById('rn_fecha_cargue') || {}).value || '';
      const toast = document.getElementById('runtSheetToast');
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'runt_sumar_practica_individual',
            fila: filaIdx,
            horas_sumar: horasSumar,
            completar_todo: completarTodo,
            fecha_cargue
          })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || '';
        }
        if (completarTodo) {
          await Promise.all([
            cargarPanoramaRuntDigital(false),
            cargarBotOverview({ omitirRunt: true }),
          ]);
        } else {
          await cargarPanoramaRuntDigital(false);
        }
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error sumando práctica: ' + err;
        }
      }
    }

    async function reiniciarCursoVencidoRunt(filaIdx, nombreAlumno, catAlumno) {
      const valorSancion = Number((document.getElementById('rn_sancion_valor') || {}).value || 50000);
      const nuevaFecha = (document.getElementById('rn_batch_fecha') || {}).value || '';
      const confirmar = confirm(
        `⚠️ REINICIO DE CURSO VENCIDO (90 DÍAS) + SANCIÓN ECONÓMICA\n\n` +
        `Alumno: ${nombreAlumno} (${catAlumno})\n` +
        `• Se reiniciará su vigencia de 90 días a partir de ${nuevaFecha || 'Hoy'}.\n` +
        `• Se reiniciará el conteo de clases reportadas en RUNT a 0h para volver a subirlas.\n` +
        `• Se generará automáticamente la Sanción Económica por $${valorSancion.toLocaleString('es-CO')} en Control de Pagos.\n\n` +
        `¿Confirmas el reinicio del reporte RUNT?`
      );
      if (!confirmar) return;
      const toast = document.getElementById('runtSheetToast');
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = `⏳ Reiniciando vigencia RUNT de ${nombreAlumno} y registrando sanción económica...`;
      }
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'runt_reiniciar_vencido',
            fila: filaIdx,
            valor_sancion: valorSancion,
            nueva_fecha: nuevaFecha,
            conservar_teoria: false
          })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || '';
        }
        await Promise.all([
          cargarPanoramaRuntDigital(false),
          cargarBotOverview({ omitirRunt: true }),
        ]);
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error reiniciando curso: ' + err;
        }
      }
    }

    function obtenerFilasFiltradasPracticaRunt(ignorarColKey = null, ignorarTabEstado = false) {
      if (!RUNT_SHEET_DATA || !RUNT_SHEET_DATA.practica) return [];
      const q = obtenerBusquedaLimpia('searchRuntSheetInput');
      const f = obtenerFiltrosColumnasRunt();
      let listP = RUNT_SHEET_DATA.practica || [];
      listP = listP.filter(r => {
        const esCarg = r.estado_runt === 'CARGADO RUNT';
        if (!ignorarTabEstado) {
          if (ACTIVE_RUNT_TAB === 'PENDIENTES_PRACTICA' && esCarg) return false;
          if (ACTIVE_RUNT_TAB === 'BOT_PRIORIDAD_PRACTICA' && !r.es_prioridad_bot) return false;
          if (ACTIVE_RUNT_TAB === 'TERMINARON_SIN_CARGUE' && !r.es_terminado_sin_cargue) return false;
          if (ACTIVE_RUNT_TAB === 'URGENTES_EN_PRACTICA' && !r.es_urgente_en_practica) return false;
          if (ACTIVE_RUNT_TAB === 'MOTO_SIN_25_TEORIA' && (esCarg || !['A1', 'A2'].includes(r.categoria) || r.teoria >= r.meta_teoria)) return false;
          if (ACTIVE_RUNT_TAB === 'MOTO_SIN_3_TALLER' && (esCarg || !['A1', 'A2'].includes(r.categoria) || r.taller >= r.meta_taller)) return false;
          if (ACTIVE_RUNT_TAB === 'CARRO_SIN_TEO_TAL' && (esCarg || !['B1', 'C1', 'RECAT_C1'].includes(r.categoria) || (r.teoria >= r.meta_teoria && r.taller >= r.meta_taller))) return false;
          if (ACTIVE_RUNT_TAB === 'CARGADOS_PRACTICA' && !esCarg) return false;
          if (ACTIVE_RUNT_TAB === 'DESFASE_BOT' && (esCarg || (r.pendiente_subir_bot || 0) <= 0)) return false;
          if (ACTIVE_RUNT_TAB === 'POR_VENCER_90' && (esCarg || !['POR_VENCER', 'VENCIDO'].includes(r.semaforo_90))) return false;
        }

        // Filtros del menú rápido + columnas
        if (f.actividad && ignorarColKey !== 'estado_runt') {
          const estRow = esCarg ? 'CARGADO RUNT' : 'PENDIENTE RUNT';
          if (estRow !== f.actividad) return false;
        }
        if (f.categoria && ignorarColKey !== 'categoria' && String(r.categoria || '').toUpperCase() !== f.categoria.toUpperCase()) return false;
        if (f.prioridad && ignorarColKey !== 'prioridad') {
          const prVal = String(r.prioridad || '').trim();
          if (f.prioridad === '__SIN__' ? prVal !== '' : prVal.toLowerCase() !== f.prioridad.toLowerCase()) return false;
        }
        if (f.fecha_mat && ignorarColKey !== 'fecha_matricula' && !String(r.fecha_matricula || '').toLowerCase().includes(f.fecha_mat.toLowerCase())) return false;
        if (f.vence_90 && ignorarColKey !== 'vence_90_dias' && !String(r.vence_90_dias || '').toLowerCase().includes(f.vence_90.toLowerCase())) return false;
        if (f.fecha_reg && ignorarColKey !== 'fecha_registro_runt') {
          const frVal = String(r.fecha_registro_runt || '').trim();
          if (f.fecha_reg === '__SIN__' ? frVal !== '' : !frVal.toLowerCase().includes(f.fecha_reg.toLowerCase())) return false;
        }
        if (f.vigencia && ignorarColKey !== 'vigencia') {
          const sem = String(r.semaforo_90 || 'VIGENTE').toUpperCase();
          if (f.vigencia === 'VIGENTE' && (sem === 'VENCIDO' || sem === 'POR_VENCER')) return false;
          if (f.vigencia === 'POR_VENCER' && sem !== 'POR_VENCER') return false;
          if (f.vigencia === 'VENCIDO' && sem !== 'VENCIDO') return false;
        }
        if (f.teoria && ignorarColKey !== 'teoria') {
          const t = Number(r.teoria || 0), mt = Number(r.meta_teoria || 0);
          if (f.teoria === 'COMPLETA' && t < mt) return false;
          if (f.teoria === 'INCOMPLETA' && t >= mt) return false;
          if (f.teoria === 'CERO' && t !== 0) return false;
          if (f.teoria === 'CON_HORAS' && t <= 0) return false;
        }
        if (f.taller && ignorarColKey !== 'taller') {
          const tl = Number(r.taller || 0), mtl = Number(r.meta_taller || 0);
          if (f.taller === 'COMPLETO' && tl < mtl) return false;
          if (f.taller === 'INCOMPLETO' && tl >= mtl) return false;
          if (f.taller === 'CERO' && tl !== 0) return false;
          if (f.taller === 'CON_HORAS' && tl <= 0) return false;
        }
        if (f.practica && ignorarColKey !== 'practica') {
          const p = Number(r.practica || 0), mp = Number(r.meta_practica || 0);
          if (f.practica === 'COMPLETA' && p < mp) return false;
          if (f.practica === 'INCOMPLETA' && p >= mp) return false;
          if (f.practica === 'CON_BOT' && Number(r.pendiente_subir_bot || 0) <= 0) return false;
          if (f.practica === 'CERO' && p !== 0) return false;
          if (f.practica === 'CON_HORAS' && p <= 0) return false;
        }
        if (f.clases_cargadas && ignorarColKey !== 'clases_cargadas') {
          const cc = Number(r.clases_cargadas || 0), mtot = Number(r.meta_total || 1);
          if (f.clases_cargadas === 'COMPLETO_100' && cc < mtot) return false;
          if (f.clases_cargadas === 'PARCIAL' && (cc <= 0 || cc >= mtot)) return false;
          if (f.clases_cargadas === 'CERO' && cc !== 0) return false;
          if (f.clases_cargadas === 'MIN_25' && cc < 25) return false;
          if (f.clases_cargadas === 'MIN_40' && cc < 40) return false;
        }
        if (f.instructor && ignorarColKey !== 'instructor') {
          const insVal = String(r.instructor || '').trim();
          if (f.instructor === '__SIN__' ? insVal !== '' : insVal.toLowerCase() !== f.instructor.toLowerCase()) return false;
        }
        if (f.hora_reg && ignorarColKey !== 'hora_registro') {
          const hrVal = String(r.hora_registro || '').trim();
          if (f.hora_reg === '__SIN__' ? hrVal !== '' : hrVal.toLowerCase() !== f.hora_reg.toLowerCase()) return false;
        }
        if (f.fecha_cargue && ignorarColKey !== 'fecha_cargue') {
          const fcVal = String(r.fecha_cargue || '').trim();
          if (f.fecha_cargue === '__SIN__' ? fcVal !== '' : !fcVal.includes(f.fecha_cargue)) return false;
        }
        if (f.cargue_diario && ignorarColKey !== 'cargue_diario') {
          const cdVal = String(r.cargue_diario || '').trim().toUpperCase();
          if (f.cargue_diario === '__SIN__') {
            if (cdVal !== '') return false;
          } else if (['PRACTICA', 'TEORIA', 'TALLER', 'COMPLETO'].includes(f.cargue_diario)) {
            if (!cdVal.includes(f.cargue_diario)) return false;
          } else if (cdVal !== f.cargue_diario.toUpperCase()) {
            return false;
          }
        }

        // Filtros multi-casilla estilo Google Sheets (combinables en AND entre todas las columnas)
        for (const [colKey, allowedSet] of Object.entries(RUNT_COL_FILTERS)) {
          if (colKey === ignorarColKey || !allowedSet) continue;
          const v = valorColumnaRunt(r, colKey);
          if (!allowedSet.has(v)) return false;
        }

        if (!q) return true;
        return `${r.nombre} ${r.cedula} ${r.categoria} ${r.prioridad} ${r.estado_runt} ${r.cargue_diario} ${r.vigente_texto} ${r.etiqueta_prioridad_op || ''} ${r.instructor || ''} ${r.hora_registro || ''} ${r.fecha_matricula || ''} ${r.vence_90_dias || ''} ${r.fecha_registro_runt || ''} ${r.fecha_cargue || ''}`.toLowerCase().includes(q);
      });

      // Ordenamiento por columna estilo Sheets o por Prioridad Operativa por defecto
      if (RUNT_COL_SORT.col && RUNT_COL_META[RUNT_COL_SORT.col]) {
        const meta = RUNT_COL_META[RUNT_COL_SORT.col];
        const mult = RUNT_COL_SORT.dir === 'desc' ? -1 : 1;
        listP = [...listP].sort((a, b) => {
          const va = valorColumnaRunt(a, RUNT_COL_SORT.col);
          const vb = valorColumnaRunt(b, RUNT_COL_SORT.col);
          if (va === vb) return 0;
          if (va === '__VACIO__') return 1;
          if (vb === '__VACIO__') return -1;
          if (meta.numeric) return (Number(va) - Number(vb)) * mult;
          return va.localeCompare(vb, 'es') * mult;
        });
      } else {
        listP = [...listP].sort((a, b) => {
          const pa = Number(a.orden_prioridad || 4);
          const pb = Number(b.orden_prioridad || 4);
          if (pa !== pb) return pa - pb;
          // Dentro de alumnos activos en Bot (prioridad 1 y 2), ordenar primero los más cercanos a terminar práctica
          if (pa <= 2) {
            const avA = Number(a.bot_avance_pct || 0);
            const avB = Number(b.bot_avance_pct || 0);
            if (avA !== avB) return avB - avA;
          }
          const da = a.dias_restantes_90 !== null && a.dias_restantes_90 !== undefined ? Number(a.dias_restantes_90) : 999;
          const db = b.dias_restantes_90 !== null && b.dias_restantes_90 !== undefined ? Number(b.dias_restantes_90) : 999;
          return da - db;
        });
      }
      return listP;
    }

    async function copiarCedulasFiltroActualRunt() {
      let rows = obtenerFilasFiltradasPracticaRunt();
      if (RUNT_SELECTED_FILAS.size > 0) {
        const selRows = rows.filter(r => RUNT_SELECTED_FILAS.has(Number(r.fila)));
        if (selRows.length > 0) rows = selRows;
      }
      if (!rows.length) {
        alert('⚠️ No hay alumnos seleccionados o en el filtro actual para copiar.');
        return;
      }
      const lineas = rows.map(r => `${r.cedula}\t${r.nombre}\t${r.categoria}\tTeo:${r.teoria}/${r.meta_teoria}\tTal:${r.taller}/${r.meta_taller}\tPrac:${r.practica}/${r.meta_practica}`).join('\n');
      const soloCedulas = rows.map(r => r.cedula).filter(Boolean).join('\n');
      try {
        await navigator.clipboard.writeText(soloCedulas);
        const toast = document.getElementById('runtSheetToast');
        if (toast) {
          toast.className = 'status-toast ok';
          toast.textContent = `📋 Copiadas ${rows.length} cédulas al portapapeles listas para pegar en el cargue masivo de RUNT.`;
        }
      } catch (_) {
        prompt('Copia las cédulas para RUNT:', soloCedulas || lineas);
      }
    }

    async function marcarCargadoHojaRuntRapido(filaIdx, marcarCargado = true) {
      if (!RUNT_SHEET_DATA || !RUNT_SHEET_DATA.practica) return;
      const item = RUNT_SHEET_DATA.practica.find(x => Number(x.fila) === Number(filaIdx));
      if (!item) return;
      const payload = {
        action: 'runt_guardar_practica',
        fila: item.fila,
        cedula: item.cedula,
        nombre: item.nombre,
        categoria: item.categoria,
        prioridad: marcarCargado ? 'Termino' : (item.prioridad || ''),
        fecha_matricula: item.fecha_matricula || '',
        vence_90_dias: item.vence_90_dias || '',
        fecha_registro_runt: item.fecha_registro_runt || '',
        teoria: marcarCargado ? item.meta_teoria : item.teoria,
        taller: marcarCargado ? item.meta_taller : item.taller,
        practica: marcarCargado ? item.meta_practica : (item.practica || 0),
        instructor: item.instructor || '',
        cargue_diario: marcarCargado ? 'PRACTICA' : item.cargue_diario,
        estado_runt: marcarCargado ? 'CARGADO RUNT' : 'PENDIENTE RUNT',
        forzar_pendiente: !marcarCargado
      };
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
      });
      const data = await res.json();
      const toast = document.getElementById('runtSheetToast');
      if (toast) {
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = data.message || '';
      }
      await Promise.all([
        cargarPanoramaRuntDigital(false),
        cargarBotOverview({ omitirRunt: true }),
      ]);
    }

    async function sincronizarHorasBotHaciaHojaRunt() {
      const toast = document.getElementById('runtSheetToast');
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = '⏳ Cruzando clases prácticas del Bot de Telegram con la hoja RUNT...';
      }
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'runt_sincronizar_bot' })
      });
      const data = await res.json();
      if (toast) {
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = data.message || '';
      }
      await cargarPanoramaRuntDigital(false);
    }

    async function cambiarEstadoPestanaNoRunt(filaIdx, nuevoEstado) {
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'runt_cambiar_no_runt', fila: filaIdx, estado_registro: nuevoEstado })
      });
      const data = await res.json();
      const toast = document.getElementById('runtSheetToast');
      if (toast) {
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = data.message || '';
      }
      await cargarPanoramaRuntDigital(false);
    }

    function renderizarTablaHojaRunt() {
      if (!RUNT_SHEET_DATA) return;
      const q = obtenerBusquedaLimpia('searchRuntSheetInput');
      const thead = document.getElementById('runtSheetThead');
      const tbody = document.getElementById('runtSheetTbody');
      const infoEl = document.getElementById('runtSheetCountInfo');
      if (!thead || !tbody) return;

      if (ACTIVE_RUNT_TAB === 'TAB_NO_RUNT') {
        const allNoRunt = (RUNT_SHEET_DATA.no_runt || []).map(r => ({
          ...r,
          _evalPrac: evaluarEstadoPracticaNoRunt(r)
        }));
        const cntRegFalta = allNoRunt.filter(r => r._evalPrac.pendientePasar).length;
        const cntYaPrac = allNoRunt.filter(r => r._evalPrac.yaEnPractica).length;
        const cntSinReg = allNoRunt.filter(r => !r._evalPrac.esReg && !r._evalPrac.yaEnPractica).length;

        const rows = allNoRunt.filter(r => {
          const ev = r._evalPrac;
          if (NO_RUNT_SUBFILTRO === 'REGISTRADO_FALTA' && !ev.pendientePasar) return false;
          if (NO_RUNT_SUBFILTRO === 'YA_EN_PRACTICA' && !ev.yaEnPractica) return false;
          if (NO_RUNT_SUBFILTRO === 'SIN_REGISTRO' && (ev.esReg || ev.yaEnPractica)) return false;
          if (!q) return true;
          const pracTxt = ev.yaEnPractica ? 'ya esta en practica' : (ev.pendientePasar ? 'registrado falta pasar practica' : '');
          return `${r.nombre} ${r.cedula} ${r.categoria} ${r.estado_registro} ${r.novedad} ${pracTxt}`.toLowerCase().includes(q);
        });

        const pillStyle = (key) => NO_RUNT_SUBFILTRO === key
          ? 'background:#2563eb; color:#fff; border-color:#3b82f6; font-weight:700;'
          : 'background:rgba(15,23,42,0.55); color:#cbd5e1; border-color:rgba(148,163,184,0.3);';
        infoEl.innerHTML = `
          <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
            <span>Pestaña <b>"No runt"</b> — Mostrando <b>${rows.length}</b>:</span>
            <button type="button" class="btn btn-outline" style="padding:2px 8px; font-size:11px; ${pillStyle('TODOS')}" onclick="cambiarSubfiltroNoRunt('TODOS')">Todos (${allNoRunt.length})</button>
            <button type="button" class="btn btn-outline" style="padding:2px 8px; font-size:11px; ${pillStyle('REGISTRADO_FALTA')}" onclick="cambiarSubfiltroNoRunt('REGISTRADO_FALTA')">🆕 REGISTRADO falta Practica (${cntRegFalta})</button>
            <button type="button" class="btn btn-outline" style="padding:2px 8px; font-size:11px; ${pillStyle('YA_EN_PRACTICA')}" onclick="cambiarSubfiltroNoRunt('YA_EN_PRACTICA')">✅ Ya en Practica (${cntYaPrac})</button>
            <button type="button" class="btn btn-outline" style="padding:2px 8px; font-size:11px; ${pillStyle('SIN_REGISTRO')}" onclick="cambiarSubfiltroNoRunt('SIN_REGISTRO')">🚫 Sin Registro (${cntSinReg})</button>
            <button type="button" class="btn ${cntYaPrac > 0 ? 'btn-danger' : 'btn-outline'}" style="padding:3px 10px; font-size:11px; font-weight:700; margin-left:auto;" title="Elimina de la pestaña 'No runt' las filas cuyos alumnos ya tienen todas sus categorías en 'Practica' (conserva combos incompletos)" onclick="limpiarNoRuntYaEnPractica(${cntYaPrac})">🧹 Limpiar ya pasados (${cntYaPrac})</button>
          </div>
        `;
        thead.innerHTML = `<tr>
          <th>Fila</th><th>Fecha Reporte</th><th>Nombre y Apellido</th><th>Cédula</th><th>Tipo Doc.</th>
          <th>Cat.</th><th>Fecha Matrícula</th><th>Fecha Registro RUNT</th><th>Estado Registro</th><th>Estado en Practica (Auto)</th><th>Acción 1 Clic</th>
        </tr>`;
        tbody.innerHTML = rows.map(r => {
          const ev = r._evalPrac;
          const esReg = ev.esReg;
          const rowCls = ev.yaEnPractica ? 'row-sem-verde' : (ev.pendientePasar ? 'row-sem-amarillo' : (esReg ? 'row-sem-verde' : 'row-sem-rojo'));
          const safeNom = (r.nombre || '').replace(/'/g, "\\'");
          const safeCed = (r.cedula || '').replace(/'/g, "\\'");
          const safeFMat = (r.fecha_matricula || '').replace(/'/g, "\\'");
          const safeFRunt = (r.fecha_registro_runt || '').replace(/'/g, "\\'");

          let estadoPracHtml = `<span style="font-size:11px; color:var(--muted);">⏳ Sin registro RUNT</span>`;
          if (ev.yaEnPractica) {
            const detBadges = ev.enPractica.map(d =>
              `<button type="button" class="badge badge-success" style="cursor:pointer; border:1px solid rgba(16,185,129,0.5);" title="Clic para abrir este alumno en el editor de Practica (Fila #${d.fila})" onclick="cargarFilaRuntEnFormulario(${d.fila})">✅ YA ESTÁ EN PRACTICA • ${d.categoria} (#${d.fila} • ${d.clases_cargadas}/${d.meta_total}h)</button>`
            ).join(' ');
            estadoPracHtml = `<div style="display:flex; gap:4px; flex-wrap:wrap;">${detBadges}</div>`;
          } else if (ev.parcialEnPractica) {
            const yaTxt = ev.enPractica.map(d => `<span class="badge badge-success" style="font-size:10.5px;">✅ ${d.categoria} ya en Practica (#${d.fila})</span>`).join(' ');
            const falTxt = ev.faltanPractica.map(c => `<span class="badge badge-warning" style="font-size:10.5px;">⚠️ Falta ${c}</span>`).join(' ');
            estadoPracHtml = `<div style="display:flex; gap:4px; flex-wrap:wrap;">${yaTxt} ${falTxt}</div>`;
          } else if (ev.pendientePasar) {
            estadoPracHtml = `<span class="badge badge-warning" style="font-weight:700;">🆕 REGISTRADO — Falta pasar a Practica</span>`;
          }

          const btnsPasar = ev.pendientePasar
            ? ev.faltanPractica.map(catF =>
                `<button type="button" class="btn btn-primary" style="padding:4px 8px; font-size:11px;" title="Abrir formulario prellenado para pasar ${r.nombre} (${catF}) manualmente a la pestaña Practica" onclick="prepararAltaEnHojaRuntDesdeAlumno('${safeCed}', '${safeNom}', '${catF}', '${safeFMat}', '${safeFRunt}', '')">➕ Pasar ${catF} a Practica</button>`
              ).join(' ')
            : '';

          return `<tr class="${rowCls}">
            <td><code>#${r.fila}</code></td>
            <td>${r.timestamp || '-'}</td>
            <td>
              <b>${r.nombre || 'SIN NOMBRE'}</b>
              ${r.novedad ? `<div style="font-size:10.5px; color:#fde047;">📝 ${r.novedad}</div>` : ''}
            </td>
            <td><code>${r.cedula}</code></td>
            <td>${r.tipo_documento}</td>
            <td><span class="badge badge-info">${r.categoria}</span></td>
            <td>${r.fecha_matricula || '-'}</td>
            <td>${r.fecha_registro_runt || '-'}</td>
            <td><span class="badge ${esReg ? 'badge-success' : 'badge-danger'}">${r.estado_registro}</span></td>
            <td>${estadoPracHtml}</td>
            <td>
              <div style="display:flex; gap:4px; flex-wrap:wrap; align-items:center;">
                ${btnsPasar}
                ${esReg
                  ? `<button type="button" class="btn btn-outline" style="padding:4px 8px; font-size:11px;" onclick="cambiarEstadoPestanaNoRunt(${r.fila}, 'SIN REGISTRO')">↩️ Marcar Sin Registro</button>`
                  : `<button type="button" class="btn btn-success" style="padding:4px 8px; font-size:11px;" onclick="cambiarEstadoPestanaNoRunt(${r.fila}, 'REGISTRADO')">✅ Marcar REGISTRADO</button>`}
              </div>
            </td>
          </tr>`;
        }).join('') || '<tr><td colspan="11" style="text-align:center; padding:18px; color:var(--muted);">Sin registros que coincidan con este filtro en la pestaña No runt.</td></tr>';
        return;
      }

      if (ACTIVE_RUNT_TAB === 'TAB_INICIO_PRACTICA') {
        const rows = (RUNT_SHEET_DATA.inicio_practica || []).filter(r => {
          if (!q) return true;
          return `${r.nombre} ${r.cedula} ${r.categoria} ${r.novedades} ${r.horarios_practica}`.toLowerCase().includes(q);
        });
        infoEl.textContent = `Pestaña "Inicio Practica" — Mostrando ${rows.length} respuestas de disponibilidad de horarios y novedades`;
        thead.innerHTML = `<tr>
          <th>Fecha Formulario</th><th>Alumno</th><th>Cédula</th><th>Categoría</th><th>Novedades (Saldo / Viaje / Embarazo)</th><th>Mis Horarios de Práctica</th>
        </tr>`;
        tbody.innerHTML = rows.map(r => `<tr>
          <td>${r.fecha || '-'}</td>
          <td><b>${r.nombre}</b></td>
          <td><code>${r.cedula}</code></td>
          <td><span class="badge badge-info">${r.categoria}</span></td>
          <td>${r.novedades ? `<span class="badge badge-warning">${r.novedades}</span>` : '-'}</td>
          <td style="white-space:normal; max-width:420px; font-size:11.5px; color:#cbd5e1;">${r.horarios_practica || '-'}</td>
        </tr>`).join('') || '<tr><td colspan="6" style="text-align:center; padding:18px; color:var(--muted);">Sin registros.</td></tr>';
        return;
      }

      if (ACTIVE_RUNT_TAB === 'TAB_CODIGOS_RUNT') {
        const rows = (RUNT_SHEET_DATA.codigos_runt || []).filter(r => {
          if (!q) return true;
          return `${r.nombre} ${r.cedula} ${r.codigo_runt} ${r.responsable}`.toLowerCase().includes(q);
        });
        infoEl.textContent = `Pestaña "Codigo de Runt" — Mostrando ${rows.length} códigos asignados`;
        thead.innerHTML = `<tr>
          <th>N°</th><th>Alumno</th><th>Cédula</th><th>Fecha</th><th>Código RUNT</th><th>Responsable</th>
        </tr>`;
        tbody.innerHTML = rows.map(r => `<tr>
          <td><b>#${r.numeracion || r.fila}</b></td>
          <td><b>${r.nombre || '-'}</b></td>
          <td><code>${r.cedula || '-'}</code></td>
          <td>${r.fecha || '-'}</td>
          <td><code style="color:#fde047; font-weight:700;">${r.codigo_runt || '-'}</code></td>
          <td>${r.responsable ? `<span class="badge badge-purple">${r.responsable}</span>` : '-'}</td>
        </tr>`).join('') || '<tr><td colspan="6" style="text-align:center; padding:18px; color:var(--muted);">Sin códigos.</td></tr>';
        return;
      }

      // Pestaña principal 'Practica' (ordenada por Prioridad Operativa de Certificación y con filtros masivos Teoría/Taller)
      const listP = obtenerFilasFiltradasPracticaRunt();
      renderizarChipsFiltrosRunt(listP.length);
      actualizarBarraSeleccionRunt();

      const titulosTabRunt = {
        'PENDIENTES_PRACTICA': '📋 Todos los Pendientes RUNT (Prioridad: 1° Bot Terminaron → 2° Bot en Práctica <100% → 3° Otros Pendientes sin Bot)',
        'BOT_PRIORIDAD_PRACTICA': '🤖 PRIORIDAD DE CARGUE: Alumnos activos en Práctica del Bot que aún no tienen el 100% (Teoría + Taller + Práctica)',
        'TERMINARON_SIN_CARGUE': '🔥 PRIORIDAD #1: Alumnos activos del Bot que YA TERMINARON Práctica y falta cargue manual RUNT',
        'URGENTES_EN_PRACTICA': '🤖 PRIORIDAD #2: Alumnos activos en Práctica del Bot pendientes de Teoría, Taller o Práctica',
        'MOTO_SIN_25_TEORIA': '🏍️ FILTRO MASIVO MOTO (A2/A1): Alumnos que Aún NO Tienen las 25 Clases Teóricas',
        'MOTO_SIN_3_TALLER': '🔧 FILTRO MASIVO MOTO (A2/A1): Alumnos que Aún NO Tienen las 3 Clases de Taller',
        'CARRO_SIN_TEO_TAL': '🚗 FILTRO MASIVO CARRO (B1/C1): Alumnos sin Completar Teoría o Taller',
        'DESFASE_BOT': '🔄 Alumnos con Horas Prácticas Nuevas en el Bot Pendientes de Subir a RUNT',
        'POR_VENCER_90': '💸 Alumnos Vencidos o Por Vencer (90 Días) — Usa "🔄 Reiniciar + Sanción" si venció el plazo',
        'CARGADOS_PRACTICA': '✅ Alumnos con Cargue 100% Realizado en RUNT',
        'TODOS_PRACTICA': '📚 Histórico Completo Pestaña Practica'
      };
      infoEl.innerHTML = `${titulosTabRunt[ACTIVE_RUNT_TAB] || 'Pestaña "Practica"'} — Mostrando <b>${listP.length}</b> alumnos`;

      const todosMarcados = listP.length > 0 && listP.every(r => RUNT_SELECTED_FILAS.has(Number(r.fila)));
      const thBtn = (colKey, label) => {
        const fAct = obtenerFiltrosColumnasRunt();
        const menuMap = {
          categoria: fAct.categoria,
          prioridad: fAct.prioridad,
          fecha_matricula: fAct.fecha_mat,
          vence_90_dias: fAct.vence_90,
          fecha_registro_runt: fAct.fecha_reg,
          vigencia: fAct.vigencia,
          teoria: fAct.teoria,
          taller: fAct.taller,
          practica: fAct.practica,
          clases_cargadas: fAct.clases_cargadas,
          estado_runt: fAct.actividad,
          fecha_cargue: fAct.fecha_cargue || fAct.cargue_diario || fAct.instructor || fAct.hora_reg,
        };
        const isAct = Boolean(RUNT_COL_FILTERS[colKey] || menuMap[colKey] || RUNT_COL_SORT.col === colKey);
        const ico = RUNT_COL_SORT.col === colKey ? (RUNT_COL_SORT.dir === 'asc' ? '↑' : '↓') : (isAct ? '▼' : '▾');
        return `<th>${label}<button type="button" class="th-filter-btn ${isAct ? 'active' : ''}" onclick="abrirPopoverColumnaRunt('${colKey}', this, event)" title="Filtrar u ordenar por ${label} (estilo Google Sheets)">${ico}</button></th>`;
      };
      thead.innerHTML = `<tr>
        <th style="width:36px; text-align:center;">
          <input type="checkbox" ${todosMarcados ? 'checked' : ''} title="Seleccionar / Desmarcar todos los alumnos de este filtro" onchange="toggleSeleccionarTodosRunt(this.checked)" style="width:16px; height:16px; cursor:pointer;" />
        </th>
        ${thBtn('nombre', 'Alumno')}
        ${thBtn('cedula', 'Cédula')}
        ${thBtn('categoria', 'Cat.')}
        ${thBtn('prioridad', 'Prioridad')}
        ${thBtn('fecha_matricula', 'Fecha Mat.')}
        ${thBtn('vence_90_dias', 'Vence 90 Días')}
        ${thBtn('fecha_registro_runt', 'Fecha Reg. RUNT')}
        ${thBtn('vigencia', 'Vigencia')}
        ${thBtn('teoria', '📘 Teoría')}
        ${thBtn('taller', '🔧 Taller')}
        ${thBtn('practica', '🚗 Práctica')}
        ${thBtn('clases_cargadas', 'Σ Cargadas')}
        ${thBtn('estado_runt', 'Actividad RUNT')}
        ${thBtn('fecha_cargue', 'Fecha Cargue')}
        <th>Acciones Rápidas</th>
      </tr>`;

      tbody.innerHTML = listP.map(r => {
        const esCarg = r.estado_runt === 'CARGADO RUNT';
        let trClass = esCarg ? 'row-sem-verde' : '';
        if (!esCarg && r.es_terminado_sin_cargue) trClass = 'row-sem-rojo';
        else if (!esCarg && r.es_urgente_en_practica) trClass = 'row-sem-amarillo';

        let badgeVig = `<span class="badge badge-success">${r.vigente_texto || '✅ VIGENTE'}</span>`;
        if (esCarg || r.semaforo_90 === 'COMPLETADO') {
          badgeVig = `<span class="badge badge-success">✅ COMPLETADO</span>`;
        } else if (r.semaforo_90 === 'VENCIDO') {
          badgeVig = `<span class="badge badge-danger">❌ VENCIDO ${r.dias_restantes_90 !== null ? '(' + r.dias_restantes_90 + 'd)' : ''}</span>`;
        } else if (r.semaforo_90 === 'POR_VENCER') {
          badgeVig = `<span class="badge badge-warning">⚠️ POR VENCER (${r.dias_restantes_90}d)</span>`;
        } else if (r.dias_restantes_90 !== null) {
          badgeVig = `<span class="badge badge-success">✅ VIGENTE (${r.dias_restantes_90}d)</span>`;
        }

        let badgePrioridad = r.prioridad
          ? `<span class="badge">${r.prioridad}</span>`
          : `<span style="color:var(--muted); font-size:11px;">—</span>`;
        if (r.es_terminado_sin_cargue) {
          badgePrioridad = `<span class="badge badge-danger" style="background:rgba(249,115,22,0.28); color:#fed7aa; border-color:#f97316; font-weight:800;">🔥 1. BOT TERMINÓ (FALTA RUNT)</span>`;
        } else if (r.es_urgente_en_practica) {
          const avTxt = r.practica_bot > 0 ? ` (${r.practica_bot}/${r.meta_practica}h)` : '';
          badgePrioridad = `<span class="badge badge-info" style="font-weight:800;">🤖 2. EN PRÁCTICA BOT${avTxt}</span>`;
        } else if (esCarg) {
          badgePrioridad = `<span class="badge badge-success">✅ CERTIFICADO</span>`;
        }

        const teoFalta = r.teoria < r.meta_teoria;
        const talFalta = r.taller < r.meta_taller;
        const pracFalta = r.practica < r.meta_practica;

        const pracHtml = r.pendiente_subir_bot > 0
          ? `<b style="color:#fde047;">${r.practica}/${r.meta_practica}</b> <span class="badge badge-info" title="El Bot de Clases ya tiene ${r.practica_bot}h dictadas (+${r.pendiente_subir_bot}h por subir a RUNT)">🤖 Bot: ${r.practica_bot}h (+${r.pendiente_subir_bot})</span>`
          : `<b style="color:${r.practica >= r.meta_practica ? '#34d399' : '#fde047'};">${r.practica}/${r.meta_practica}</b>` + (pracFalta ? ` <span style="font-size:10.5px; color:#94a3b8;">(Faltan ${r.practica_faltante}h)</span>` : '');

        const safeNom = (r.nombre || '').replace(/'/g, "\\'");
        const btnPrac8 = (!esCarg && pracFalta)
          ? `<button type="button" class="btn btn-outline" style="padding:3px 7px; font-size:10.5px; border-color:#38bdf8; color:#38bdf8;" title="Reportar lote individual de hasta +8 clases prácticas en la fecha seleccionada arriba" onclick="sumarLotePracticaRunt(${r.fila}, 8, false)">+8h Prác.</button>`
          : '';
        const btnPrac2 = (!esCarg && pracFalta)
          ? `<button type="button" class="btn btn-outline" style="padding:3px 7px; font-size:10.5px;" title="Reportar +2 clases prácticas en la fecha seleccionada arriba" onclick="sumarLotePracticaRunt(${r.fila}, 2, false)">+2h</button>`
          : '';
        const btnReinicioSancion = (!esCarg && (r.semaforo_90 === 'VENCIDO' || r.semaforo_90 === 'POR_VENCER' || ACTIVE_RUNT_TAB === 'POR_VENCER_90'))
          ? `<button type="button" class="btn btn-danger" style="padding:3px 7px; font-size:10.5px;" title="El curso venció: Reinicia las horas RUNT a 0, crea nuevo plazo de 90 días y registra la sanción económica al alumno" onclick="reiniciarCursoVencidoRunt(${r.fila}, '${safeNom}', '${r.categoria}')">💸 Reiniciar + Sanción</button>`
          : '';
        const isChecked = RUNT_SELECTED_FILAS.has(Number(r.fila));

        return `<tr class="${trClass}">
          <td style="text-align:center;">
            <input type="checkbox" ${isChecked ? 'checked' : ''} onchange="toggleSeleccionFilaRunt(${r.fila}, this.checked)" style="width:16px; height:16px; cursor:pointer;" />
          </td>
          <td><b>${r.nombre}</b></td>
          <td><code>${r.cedula}</code></td>
          <td><span class="badge badge-info">${r.categoria_raw || r.categoria}</span></td>
          <td>${badgePrioridad}</td>
          <td style="white-space:nowrap;">${r.fecha_matricula || '-'}</td>
          <td style="color:#fde047; font-weight:600; white-space:nowrap;">${r.vence_90_dias || '-'}</td>
          <td style="color:#7dd3fc; font-weight:600; white-space:nowrap;" title="${(r.fecha_registro_runt_raw || r.fecha_registro_runt || 'Sin Fecha Registro RUNT (Columna G)').replace(/"/g, '&quot;')}">${r.fecha_registro_runt || '<span style="color:var(--muted); font-weight:400;">-</span>'}</td>
          <td>${badgeVig}</td>
          <td style="text-align:center;">
            <b style="color:${!teoFalta ? '#34d399' : '#f87171'};">${r.teoria}/${r.meta_teoria}</b>
            ${teoFalta ? `<div style="font-size:10px; color:#fca5a5;">Faltan ${r.teoria_faltante}h</div>` : ''}
          </td>
          <td style="text-align:center;">
            <b style="color:${!talFalta ? '#34d399' : '#f87171'};">${r.taller}/${r.meta_taller}</b>
            ${talFalta ? `<div style="font-size:10px; color:#fca5a5;">Faltan ${r.taller_faltante}h</div>` : ''}
          </td>
          <td>${pracHtml}</td>
          <td>
            <b>${r.clases_cargadas}/${r.meta_total}</b> (${r.porcentaje_runt}%)
          </td>
          <td>
            <span class="badge ${esCarg ? 'badge-success' : 'badge-danger'}">${esCarg ? '✅ CARGADO RUNT' : '⚠️ PENDIENTE RUNT'}</span>
          </td>
          <td>
            ${r.fecha_cargue ? `<span style="font-size:11px; color:#fde047; font-weight:600;">📅 ${r.fecha_cargue}</span>` : '<span style="font-size:11px; color:var(--muted);">-</span>'}
            ${r.cargue_diario ? `<div><span class="badge badge-info" style="font-size:10px;">${r.cargue_diario}</span></div>` : ''}
            ${(r.instructor || r.hora_registro) ? `<div style="font-size:10px; color:#94a3b8;" title="Instructor / Hora registro">${[r.instructor, r.hora_registro].filter(Boolean).join(' • ')}</div>` : ''}
          </td>
          <td>
            <div style="display:flex; gap:4px; flex-wrap:wrap; align-items:center;">
              ${btnPrac2}
              ${btnPrac8}
              <button type="button" class="btn btn-outline" style="padding:3px 7px; font-size:10.5px;" onclick="cargarFilaRuntEnFormulario(${r.fila})">✏️ Editar</button>
              ${esCarg
                ? `<button type="button" class="btn btn-outline" style="padding:3px 7px; font-size:10.5px;" onclick="marcarCargadoHojaRuntRapido(${r.fila}, false)">↩️ Pendiente</button>`
                : `<button type="button" class="btn btn-success" style="padding:3px 7px; font-size:10.5px;" title="Ponerse al día (100% Teoría+Taller+Práctica) y marcar ✅ CARGADO RUNT" onclick="marcarCargadoHojaRuntRapido(${r.fila}, true)">✅ CARGADO RUNT</button>`}
              ${btnReinicioSancion}
            </div>
          </td>
        </tr>`;
      }).join('') || '<tr><td colspan="16" style="text-align:center; padding:18px; color:var(--muted);">No hay alumnos que coincidan con este filtro en la hoja RUNT.</td></tr>';
    }

    function cambiarSubTabClases(filtroVal, btnEl) {
      const sel = document.getElementById('filtroAlertaCartera');
      if (sel) sel.value = filtroVal;
      document.querySelectorAll('#clasesTabsHeader .tab-btn').forEach(b => b.classList.remove('active'));
      const mapIdx = {
        'PENDIENTE_RUNT': 0,
        'SEMAFORO_ROJO': 1,
        'SEMAFORO_AMARILLO': 2,
        'CARGADOS_RUNT': 3,
        'EN_CURSO': 4,
        'FINALIZADOS': 5,
        'CON_SALDO': 6,
        'CERO_REAL': 7,
        'TODOS': 8
      };
      if (btnEl) {
        btnEl.classList.add('active');
      } else {
        const btns = document.querySelectorAll('#clasesTabsHeader .tab-btn');
        if (btns[mapIdx[filtroVal] || 0]) btns[mapIdx[filtroVal] || 0].classList.add('active');
      }
      if (filtroVal === 'SEMAFORO_ROJO' || filtroVal === 'SEMAFORO_AMARILLO') {
        const sortSel = document.getElementById('sortClasesSelect');
        if (sortSel) sortSel.value = 'SEMAFORO_URGENCIA';
      }
      renderizarModuloClases();
    }

    function _normTextoRuntMatch(txt) {
      return String(txt || '')
        .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
        .toUpperCase().replace(/\s+/g, ' ').trim();
    }

    function _normCedRuntMatch(ced) {
      return String(ced || '').replace(/\D+/g, '').trim();
    }

    function buscarEnHojaPracticaRunt(alumno) {
      if (!RUNT_SHEET_DATA || !Array.isArray(RUNT_SHEET_DATA.practica)) return null;
      const cedA = _normCedRuntMatch(alumno.cedula);
      const nomA = _normTextoRuntMatch(alumno.nombre);
      const catA = String(alumno.categoria || '').toUpperCase().trim();
      return RUNT_SHEET_DATA.practica.find(r => {
        const catR = String(r.categoria || '').toUpperCase().trim();
        if (catA && catR && catA !== catR) return false;
        const cedR = _normCedRuntMatch(r.cedula);
        if (cedA && cedR && cedA === cedR) return true;
        const nomR = _normTextoRuntMatch(r.nombre);
        return Boolean(nomA && nomR && (nomA === nomR || nomR.includes(nomA) || nomA.includes(nomR)));
      }) || null;
    }

    let NO_RUNT_SUBFILTRO = 'TODOS';

    function cambiarSubfiltroNoRunt(val) {
      NO_RUNT_SUBFILTRO = val || 'TODOS';
      renderizarTablaHojaRunt();
    }

    function normalizarCatRuntJs(catRaw) {
      const s = String(catRaw || '').toUpperCase().replace(/\s+/g, ' ').trim();
      if (s.includes('RECAT') && s.includes('C1')) return 'RECAT_C1';
      if (s.includes('A1')) return 'A1';
      if (s.includes('A2')) return 'A2';
      if (s.includes('B1')) return 'B1';
      if (s.includes('C1')) return 'C1';
      return s || 'A2';
    }

    function dividirCategoriasRunt(catRaw) {
      const s = String(catRaw || '').toUpperCase().trim();
      if (!s) return ['A2'];
      const partes = s.split(/[-/,+&]|\bY\b/i).map(p => p.trim()).filter(Boolean);
      const out = [];
      partes.forEach(p => {
        const c = normalizarCatRuntJs(p);
        if (c && !out.includes(c)) out.push(c);
      });
      return out.length ? out : [normalizarCatRuntJs(s)];
    }

    function evaluarEstadoPracticaNoRunt(nr) {
      const estU = String((nr && nr.estado_registro) || '').toUpperCase();
      const esReg = estU.includes('REGISTRADO') && !estU.includes('SIN');
      const cats = dividirCategoriasRunt(nr && nr.categoria);
      const enPractica = [];
      const faltanPractica = [];
      cats.forEach(cat => {
        const m = buscarEnHojaPracticaRunt({ cedula: nr.cedula, nombre: nr.nombre, categoria: cat });
        if (m) {
          enPractica.push({
            categoria: cat,
            fila: m.fila,
            clases_cargadas: m.clases_cargadas || 0,
            meta_total: m.meta_total || 0,
            estado_runt: m.estado_runt || ''
          });
        } else {
          faltanPractica.push(cat);
        }
      });
      const yaEnPractica = enPractica.length > 0 && faltanPractica.length === 0;
      const parcialEnPractica = enPractica.length > 0 && faltanPractica.length > 0;
      const pendientePasar = esReg && faltanPractica.length > 0;
      return { esReg, cats, enPractica, faltanPractica, yaEnPractica, parcialEnPractica, pendientePasar };
    }

    function obtenerPendientesDesdeNoRunt(alumnosBotExistentes = []) {
      if (!RUNT_SHEET_DATA || !Array.isArray(RUNT_SHEET_DATA.no_runt)) return [];
      const yaEnBotPend = new Set();
      (alumnosBotExistentes || []).forEach(a => {
        const esCarg = String(a.estado_runt || '').toLowerCase().includes('cargue') || String(a.estado_runt || '').toLowerCase().includes('cargado');
        if (esCarg || buscarEnHojaPracticaRunt(a)) return;
        const catA = normalizarCatRuntJs(a.categoria);
        const cedA = _normCedRuntMatch(a.cedula);
        const nomA = _normTextoRuntMatch(a.nombre);
        if (cedA) yaEnBotPend.add(`D:${cedA}|${catA}`);
        if (nomA) yaEnBotPend.add(`N:${nomA}|${catA}`);
      });

      const vistos = new Set();
      const metasPrac = { A1: 8, A2: 15, B1: 20, C1: 30, RECAT_C1: 8 };
      const out = [];
      RUNT_SHEET_DATA.no_runt.forEach(nr => {
        const ev = evaluarEstadoPracticaNoRunt(nr);
        if (!ev.pendientePasar) return;
        const cedN = _normCedRuntMatch(nr.cedula);
        const nomN = _normTextoRuntMatch(nr.nombre);
        ev.faltanPractica.forEach(cat => {
          const keyD = cedN ? `D:${cedN}|${cat}` : '';
          const keyN = nomN ? `N:${nomN}|${cat}` : '';
          if ((keyD && (vistos.has(keyD) || yaEnBotPend.has(keyD))) || (keyN && (vistos.has(keyN) || yaEnBotPend.has(keyN)))) {
            return;
          }
          if (keyD) vistos.add(keyD);
          if (keyN) vistos.add(keyN);
          const metaP = metasPrac[cat] || 15;
          out.push({
            _origen_no_runt: true,
            _fila_no_runt: nr.fila,
            cedula: nr.cedula || '',
            nombre: nr.nombre || 'SIN NOMBRE',
            categoria: cat,
            categoria_no_runt_raw: nr.categoria || cat,
            tipo_documento: nr.tipo_documento || 'CC',
            fecha_matricula: nr.fecha_matricula || '',
            fecha_primera_clase: nr.fecha_matricula || '',
            fecha_registro_runt: nr.fecha_registro_runt || '',
            novedad_no_runt: nr.novedad || '',
            estado_runt: 'No Registrado RUNT',
            formato_codigo: 'Desde No RUNT',
            clases_completadas: 0,
            total_requerido: metaP,
            clases_faltantes: metaP,
            porcentaje_avance: 0,
            porcentaje_faltante: 100,
            estado_curso: 'REGISTRADO RUNT',
            alerta_cartera: 'NO_CRUZADO',
            alerta_texto: 'Pendiente pasar manual',
            saldo_cartera: 0,
            semaforo_color: 'AMARILLO',
            semaforo_etiqueta: '📋 Desde No RUNT (REGISTRADO)',
            semaforo_detalle: 'Listo para cargar en plataforma y pasar a Practica',
            dias_transcurridos_90: 0,
            dias_restantes_90: 90,
            urgencia_score: 50
          });
        });
      });
      return out;
    }

    function verAlumnoEnNoRunt(cedula) {
      ACTIVE_RUNT_TAB = 'TAB_NO_RUNT';
      NO_RUNT_SUBFILTRO = 'TODOS';
      const inp = document.getElementById('searchRuntSheetInput');
      if (inp) inp.value = cedula || '';
      actualizarBotonVistaRunt();
      renderizarTablaHojaRunt();
      const tbl = document.getElementById('runtSheetThead');
      if (tbl) tbl.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }

    async function prepararAltaEnHojaRuntDesdeAlumno(cedula, nombre, categoria, fechaRef, fechaRegRunt = '', prioridadInit = 'EN PRACTICA') {
      const cedLimpia = String(cedula || '').trim();
      const nomLimpio = String(nombre || '').trim().toUpperCase();
      const catLimpia = normalizarCatRuntJs(categoria || 'A2');

      // Buscar fecha de matrícula y fecha registro RUNT en No runt o Cartera si no venían completas
      let fMat = String(fechaRef || '').slice(0, 10);
      let fRegRunt = String(fechaRegRunt || '').slice(0, 10);
      if (RUNT_SHEET_DATA && Array.isArray(RUNT_SHEET_DATA.no_runt)) {
        const cedN = _normCedRuntMatch(cedLimpia);
        const nomN = _normTextoRuntMatch(nomLimpio);
        const mNr = RUNT_SHEET_DATA.no_runt.find(nr => {
          const cN = _normCedRuntMatch(nr.cedula);
          const nN = _normTextoRuntMatch(nr.nombre);
          return (cedN && cN && cedN === cN) || (nomN && nN && (nomN === nN || nN.includes(nomN) || nomN.includes(nN)));
        });
        if (mNr) {
          if (mNr.fecha_matricula) fMat = String(mNr.fecha_matricula).slice(0, 10);
          if (!fRegRunt && mNr.fecha_registro_runt) fRegRunt = String(mNr.fecha_registro_runt).slice(0, 10);
        }
      }
      if (!fRegRunt) fRegRunt = obtenerIsoFechaOffsetRunt(0);
      const prioFinal = prioridadInit !== undefined ? String(prioridadInit) : '';

      const okConfirm = confirm(
        `➕ PASAR DIRECTAMENTE A LA PESTAÑA "Practica" (GOOGLE SHEETS)\n\n` +
        `• Alumno: ${nomLimpio || cedLimpia}\n` +
        `• Cédula: ${cedLimpia || 'S/D'}\n` +
        `• Categoría: ${catLimpia}\n` +
        `• Fecha Matrícula: ${fMat || '(sin fecha)'}\n` +
        `• Fecha Registro RUNT: ${fRegRunt}\n` +
        `• Prioridad: ${prioFinal || '(Sin prioridad)'}\n` +
        `• Horas iniciales: Teoría 0 • Taller 0 • Práctica 0 (⚠️ PENDIENTE RUNT)\n\n` +
        `¿Confirmas agregarlo ahora mismo a Google Sheets → Practica?`
      );
      if (!okConfirm) return;

      const toast = document.getElementById('runtSheetToast');
      const clasesToast = document.getElementById('clasesStatusToast');
      const setMsg = (ok, txt) => {
        if (toast) { toast.className = ok ? 'status-toast ok' : 'status-toast err'; toast.textContent = txt; }
        if (clasesToast) { clasesToast.className = ok ? 'status-toast ok' : 'status-toast err'; clasesToast.textContent = txt; }
      };
      setMsg(true, `⏳ Agregando a ${nomLimpio || cedLimpia} (${catLimpia}) en BD Americana 2 → Practica...`);

      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'runt_guardar_practica',
            fila: 0,
            cedula: cedLimpia,
            nombre: nomLimpio,
            categoria: catLimpia,
            prioridad: prioFinal,
            fecha_matricula: fMat,
            fecha_registro_runt: fRegRunt,
            teoria: 0,
            taller: 0,
            practica: 0,
            cargue_diario: '',
            estado_runt: 'PENDIENTE RUNT',
            sin_fecha_cargue: true,
            limpiar_no_runt: true
          })
        });
        const data = await res.json();
        if (!data || !data.ok) {
          const errMsg = (data && data.message) || 'No se pudo guardar en Google Sheets.';
          setMsg(false, '❌ ' + errMsg);
          alert('❌ Error al pasar a Practica:\n' + errMsg);
          return;
        }
        let extraNr = '';
        if (Number(data.no_runt_eliminadas || 0) > 0) {
          extraNr = `\n🧹 Eliminado automáticamente de la pestaña "No runt" (${data.no_runt_eliminadas} fila${Number(data.no_runt_eliminadas) === 1 ? '' : 's'}).`;
        } else if (Array.isArray(data.no_runt_pendientes_combo) && data.no_runt_pendientes_combo.length > 0) {
          extraNr = `\nℹ️ Conservado en "No runt" porque aún falta pasar: ${data.no_runt_pendientes_combo.join(', ')}.`;
        }
        const okMsg = (data.guardado_google_sheets
          ? `✅ ${nomLimpio} (${catLimpia}) agregado directamente a Google Sheets → Practica (Fila #${data.fila}).`
          : `✅ ${nomLimpio} (${catLimpia}) agregado en el sistema (Fila #${data.fila}).`) + extraNr;
        setMsg(true, okMsg.replace(/\n/g, ' • '));
        await Promise.all([
          cargarPanoramaRuntDigital(true),
          cargarBotOverview({ omitirRunt: true }),
        ]);
        alert(okMsg);
      } catch (err) {
        setMsg(false, '❌ Error pasando a Practica: ' + err);
        alert('❌ Error de conexión al pasar a Practica: ' + err);
      }
    }

    async function sincronizarBotYRuntEnVivo(btnEl) {
      const btn = btnEl || document.getElementById('btnSyncBotYRunt');
      const toast = document.getElementById('clasesStatusToast');
      const prevTxt = btn ? btn.textContent : '🔄 Sincronizar con Bot y RUNT';
      if (btn) {
        btn.disabled = true;
        btn.textContent = '⏳ Sincronizando...';
      }
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = '⏳ Leyendo en vivo Google Sheets (Bot + Practica + No runt)...';
      }
      try {
        await cargarBotOverview({ forzarBot: true, forzarRunt: true });
        const hora = new Date().toLocaleTimeString('es-CO', { hour12: false });
        const pendTxt = (document.getElementById('cnt_cl_runt_pend') || {}).textContent || '0';
        const limpTxt = (document.getElementById('cnt_btn_limpiar_norunt') || {}).textContent || '0';
        if (toast) {
          toast.className = 'status-toast ok';
          toast.textContent = `✅ Sincronizado en vivo (${hora}) • Faltan en Hoja RUNT: ${pendTxt} • Listos para limpiar en "No runt": ${limpTxt}`;
        }
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error sincronizando con Bot y RUNT: ' + err;
        }
      } finally {
        if (btn) {
          btn.disabled = false;
          btn.textContent = prevTxt;
        }
      }
    }

    async function limpiarNoRuntYaEnPractica(cntEsperado = null) {
      const cntCalc = cntEsperado !== null && cntEsperado !== undefined
        ? Number(cntEsperado)
        : ((RUNT_SHEET_DATA && Array.isArray(RUNT_SHEET_DATA.no_runt))
            ? RUNT_SHEET_DATA.no_runt.filter(nr => evaluarEstadoPracticaNoRunt(nr).yaEnPractica).length
            : 0);
      const okConfirm = confirm(
        `🧹 LIMPIAR PESTAÑA "No runt" (GOOGLE SHEETS)\n\n` +
        `Se revisará en vivo la pestaña "No runt" y se eliminarán las ${cntCalc > 0 ? cntCalc + ' ' : ''}fila(s) cuyos alumnos YA tienen TODAS sus categorías registradas en la pestaña "Practica".\n\n` +
        `• Los combos (ej. A2 - B1) donde todavía falte alguna categoría se conservarán seguros.\n\n` +
        `¿Confirmas ejecutar esta limpieza ahora?`
      );
      if (!okConfirm) return;
      const toast = document.getElementById('runtSheetToast');
      const clasesToast = document.getElementById('clasesStatusToast');
      const setMsg = (ok, txt) => {
        if (toast) { toast.className = ok ? 'status-toast ok' : 'status-toast err'; toast.textContent = txt; }
        if (clasesToast) { clasesToast.className = ok ? 'status-toast ok' : 'status-toast err'; clasesToast.textContent = txt; }
      };
      setMsg(true, '⏳ Limpiando filas de "No runt" que ya están en "Practica"...');
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'runt_limpiar_no_runt' })
        });
        const data = await res.json();
        if (!data || !data.ok) {
          const errMsg = (data && data.message) || 'No se pudo limpiar la pestaña No runt.';
          setMsg(false, '❌ ' + errMsg);
          alert('❌ ' + errMsg);
          return;
        }
        setMsg(true, data.message || '✅ Limpieza completada.');
        await Promise.all([
          cargarPanoramaRuntDigital(true),
          cargarBotOverview({ omitirRunt: true }),
        ]);
        alert(data.message || '✅ Limpieza completada.');
      } catch (err) {
        setMsg(false, '❌ Error limpiando No runt: ' + err);
        alert('❌ Error de conexión al limpiar No runt: ' + err);
      }
    }

    function renderizarModuloClases() {
      if (!BOT_DATA || !BOT_DATA.clases) return;
      const kc = BOT_DATA.clases.kpis;
      const todosAl = BOT_DATA.clases.alumnos || [];

      const esCargadoRunt = (a) => String(a.estado_runt || '').toLowerCase().includes('cargue') || String(a.estado_runt || '').toLowerCase().includes('cargado');
      const enHojaPracticaRunt = (a) => Boolean(buscarEnHojaPracticaRunt(a));
      const pendientesDesdeNoRunt = obtenerPendientesDesdeNoRunt(todosAl);

      // Contadores para las sub-pestañas (Faltan en Hoja RUNT incluye Bot + No RUNT en estado REGISTRADO que aún no están en Practica)
      const cntRuntPendBot = todosAl.filter(a => !esCargadoRunt(a) && !enHojaPracticaRunt(a)).length;
      const cntRuntPendNoRunt = pendientesDesdeNoRunt.length;
      const cntRuntPend = cntRuntPendBot + cntRuntPendNoRunt;
      const cntEnHojaRunt = todosAl.filter(a => !esCargadoRunt(a) && enHojaPracticaRunt(a)).length;
      const cntRuntOk = todosAl.filter(a => esCargadoRunt(a)).length;
      const cntActivos = todosAl.filter(a => a.estado_curso !== 'FINALIZADO' && !esCargadoRunt(a)).length;
      const cntFin = todosAl.filter(a => a.estado_curso === 'FINALIZADO' && !esCargadoRunt(a)).length;
      const cntSaldo = todosAl.filter(a => !esCargadoRunt(a) && (a.saldo_cartera || 0) > 0).length;
      const cntCero = todosAl.filter(a => !esCargadoRunt(a) && a.alerta_cartera === 'RIESGO_CERO_REAL').length;
      const cntSemRojo = todosAl.filter(a => !esCargadoRunt(a) && a.estado_curso !== 'FINALIZADO' && a.semaforo_color === 'ROJO').length;
      const cntSemAmarillo = todosAl.filter(a => !esCargadoRunt(a) && a.estado_curso !== 'FINALIZADO' && a.semaforo_color === 'AMARILLO').length;
      const cntSemVerde = todosAl.filter(a => !esCargadoRunt(a) && (a.semaforo_color === 'VERDE' || a.estado_curso === 'FINALIZADO')).length;

      const elRuntPend = document.getElementById('cnt_cl_runt_pend');
      const elSemRojo = document.getElementById('cnt_cl_sem_rojo');
      const elSemAmarillo = document.getElementById('cnt_cl_sem_amarillo');
      const elRuntOk = document.getElementById('cnt_cl_runt_ok');
      const elAct = document.getElementById('cnt_cl_activos');
      const elFin = document.getElementById('cnt_cl_fin');
      const elSal = document.getElementById('cnt_cl_saldo');
      const elCer = document.getElementById('cnt_cl_cero');
      const elTod = document.getElementById('cnt_cl_todos');
      if (elRuntPend) elRuntPend.textContent = cntRuntPend;
      if (elSemRojo) elSemRojo.textContent = cntSemRojo;
      if (elSemAmarillo) elSemAmarillo.textContent = cntSemAmarillo;
      if (elRuntOk) elRuntOk.textContent = cntRuntOk;
      if (elAct) elAct.textContent = cntActivos;
      if (elFin) elFin.textContent = cntFin;
      if (elSal) elSal.textContent = cntSaldo;
      if (elCer) elCer.textContent = cntCero;
      if (elTod) elTod.textContent = todosAl.length;

      document.getElementById('kpiClasesGrid').innerHTML = `
        <div class="kpi-card danger" style="cursor:pointer;" onclick="cambiarSubTabClases('SEMAFORO_ROJO')" title="Haz clic para ver los alumnos en riesgo crítico de perder el curso por vencimiento de los 90 días">
          <div class="kpi-label">🔴 Semáforo Crítico / Próximos a Vencer (90 Días)</div>
          <div class="kpi-value" style="color:#fca5a5;">${cntSemRojo} En Riesgo</div>
          <div class="kpi-sub"><b>🟡 ${cntSemAmarillo} en alerta preventiva</b> • <b>🟢 ${cntSemVerde} a tiempo</b> (clic para filtrar)</div>
        </div>
        <div class="kpi-card warning" style="cursor:pointer;" onclick="cambiarSubTabClases('PENDIENTE_RUNT')">
          <div class="kpi-label">⏳ Faltan por Registrar en Hoja RUNT</div>
          <div class="kpi-value" style="color:#fde68a;">${cntRuntPend} Sin Registrar</div>
          <div class="kpi-sub"><b>🤖 ${cntRuntPendBot} del Bot</b> • <b>📋 ${cntRuntPendNoRunt} de No RUNT (REGISTRADO)</b> • ${cntEnHojaRunt} ya en Practica</div>
        </div>
        <div class="kpi-card success" style="cursor:pointer;" onclick="cambiarSubTabClases('CARGADOS_RUNT')">
          <div class="kpi-label">✅ Ya Cargados en RUNT (Ocultos del Filtro)</div>
          <div class="kpi-value" style="color:#34d399;">${cntRuntOk} Cargados</div>
          <div class="kpi-sub">Control independiente por categoría (<b>A2</b> vs <b>B1/C1</b>)</div>
        </div>
        <div class="kpi-card" style="cursor:pointer;" onclick="cambiarSubTabClases('CON_SALDO')">
          <div class="kpi-label">⚠️ Pendientes RUNT con Saldo en Cartera</div>
          <div class="kpi-value" style="color:#60a5fa;">${cntSaldo} Alumnos</div>
          <div class="kpi-sub"><b>${kc.total_sesiones_registradas} sesiones</b> registradas en total</div>
        </div>
      `;

      const q = obtenerBusquedaLimpia('searchClasesInput');
      const catF = document.getElementById('filtroCatClases').value;
      const alertaF = document.getElementById('filtroAlertaCartera').value || 'PENDIENTE_RUNT';

      // Sincronizar pestaña visual activa con el select
      const mapIdx = {
        'PENDIENTE_RUNT': 0,
        'SEMAFORO_ROJO': 1,
        'SEMAFORO_AMARILLO': 2,
        'CARGADOS_RUNT': 3,
        'EN_CURSO': 4,
        'FINALIZADOS': 5,
        'CON_SALDO': 6,
        'CERO_REAL': 7,
        'TODOS': 8
      };
      const tabBtns = document.querySelectorAll('#clasesTabsHeader .tab-btn');
      tabBtns.forEach((b, idx) => {
        if (idx === mapIdx[alertaF]) b.classList.add('active');
        else b.classList.remove('active');
      });

      let rows = todosAl.filter(a => {
        if (catF !== 'TODAS' && a.categoria !== catF) return false;
        const yaRunt = esCargadoRunt(a);
        const yaEnPracticaSheet = enHojaPracticaRunt(a);
        if (alertaF === 'PENDIENTE_RUNT' && (yaRunt || yaEnPracticaSheet)) return false;
        if (alertaF === 'SEMAFORO_ROJO' && (yaRunt || a.estado_curso === 'FINALIZADO' || a.semaforo_color !== 'ROJO')) return false;
        if (alertaF === 'SEMAFORO_AMARILLO' && (yaRunt || a.estado_curso === 'FINALIZADO' || a.semaforo_color !== 'AMARILLO')) return false;
        if (alertaF === 'CARGADOS_RUNT' && !yaRunt) return false;
        if (alertaF === 'EN_CURSO' && (a.estado_curso === 'FINALIZADO' || yaRunt)) return false;
        if (alertaF === 'FINALIZADOS' && (a.estado_curso !== 'FINALIZADO' || yaRunt)) return false;
        if (alertaF === 'CON_SALDO' && (yaRunt || (a.saldo_cartera || 0) <= 0)) return false;
        if (alertaF === 'CERO_REAL' && (yaRunt || a.alerta_cartera !== 'RIESGO_CERO_REAL')) return false;
        if (!q) return true;
        return `${a.cedula} ${a.nombre} ${a.categoria} ${a.formato_codigo} ${a.estado_runt || ''} ${a.semaforo_etiqueta || ''} ${a.semaforo_detalle || ''}`.toLowerCase().includes(q);
      });

      // Incluir automáticamente los alumnos marcados REGISTRADO en la pestaña "No runt" que aún no existen en "Practica"
      if (alertaF === 'PENDIENTE_RUNT' && pendientesDesdeNoRunt.length) {
        const extraNoRunt = pendientesDesdeNoRunt.filter(a => {
          if (catF !== 'TODAS' && a.categoria !== catF) return false;
          if (!q) return true;
          return `${a.cedula} ${a.nombre} ${a.categoria} ${a.categoria_no_runt_raw || ''} ${a.novedad_no_runt || ''} no runt registrado`.toLowerCase().includes(q);
        });
        rows = [...extraNoRunt, ...rows];
      }

      const sortClases = (document.getElementById('sortClasesSelect') || {}).value || 'RECIENTES';
      if (sortClases === 'ANTIGUOS') {
        rows = [...rows].reverse();
      } else if (sortClases === 'AVANCE_DESC') {
        rows = [...rows].sort((a, b) => Number(b.porcentaje_avance || 0) - Number(a.porcentaje_avance || 0));
      } else if (sortClases === 'SEMAFORO_URGENCIA') {
        rows = [...rows].sort((a, b) => Number(b.urgencia_score || 0) - Number(a.urgencia_score || 0));
      } else if (sortClases === 'MENOS_DIAS') {
        rows = [...rows].sort((a, b) => {
          const da = a.estado_curso === 'FINALIZADO' ? 9999 : Number(a.dias_restantes_90 ?? 90);
          const db = b.estado_curso === 'FINALIZADO' ? 9999 : Number(b.dias_restantes_90 ?? 90);
          return da - db;
        });
      }

      const etiquetasVista = {
        'PENDIENTE_RUNT': '⏳ Alumnos del Bot y de "No runt" (REGISTRADO) que AÚN NO están en la pestaña "Practica" — Pasar manualmente tras cargar en plataforma',
        'SEMAFORO_ROJO': '🔴 SEMÁFORO CRÍTICO (90 DÍAS): Alumnos Próximos a Vencer o con Alto % de Clases Faltantes',
        'SEMAFORO_AMARILLO': '🟡 SEMÁFORO EN ALERTA PREVENTIVA (90 DÍAS): Alumnos que Requieren Acelerar Programación',
        'CARGADOS_RUNT': '✅ Alumnos con Cargue RUNT Realizado',
        'EN_CURSO': '🟢 Alumnos Activos en Curso (< 100% y Pendientes RUNT)',
        'FINALIZADOS': '🎓 Alumnos con 100% Clases Terminadas (Pendientes de Cargue RUNT)',
        'CON_SALDO': '⚠️ Alumnos Pendientes RUNT con Saldo en Cartera',
        'CERO_REAL': '🚨 Alumnos con Abono $0 Global',
        'TODOS': '📚 Histórico Completo (Pendientes RUNT + Cargados RUNT)'
      };
      document.getElementById('clasesCountInfo').innerHTML =
        `${etiquetasVista[alertaF] || ''} — Mostrando <b>${rows.length}</b> (<span style="color:#fca5a5;">🔴 ${cntSemRojo} críticos</span> • <span style="color:#fde047;">🟡 ${cntSemAmarillo} en alerta</span> • <span style="color:#6ee7b7;">🟢 ${cntSemVerde} a tiempo</span>)`;

      document.getElementById('clasesTbody').innerHTML = rows.map(a => {
        if (a._origen_no_runt) {
          const safeNombre = (a.nombre || '').replace(/'/g, "\\'");
          const safeCedula = (a.cedula || '').replace(/'/g, "\\'");
          const safeFMat = (a.fecha_matricula || '').replace(/'/g, "\\'");
          const safeFRunt = (a.fecha_registro_runt || '').replace(/'/g, "\\'");
          return `<tr class="row-sem-amarillo">
            <td><code>${a.cedula || 'S/D'}</code></td>
            <td>
              <b>${a.nombre}</b>
              <div style="font-size:10.5px; color:#fde047;">📋 Origen: Pestaña "No runt" (Fila #${a._fila_no_runt})${a.novedad_no_runt ? ' • ' + a.novedad_no_runt : ''}</div>
            </td>
            <td><span class="badge badge-info">${a.categoria}</span></td>
            <td>
              <div style="min-width:195px;">
                <span class="badge badge-warning" style="font-weight:800;">📋 Desde No RUNT (REGISTRADO)</span>
                <div style="font-size:10.5px; color:#cbd5e1; margin-top:3px;">Matrícula: <b>${a.fecha_matricula || '-'}</b> • Reg. RUNT: <b>${a.fecha_registro_runt || '-'}</b></div>
              </div>
            </td>
            <td>
              <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
                <span class="badge badge-warning">🆕 No está en Practica</span>
                <button type="button" class="btn btn-primary" style="padding:4px 8px; font-size:11px;" title="Después de cargarlo en tu otra plataforma, pásalo manualmente a la pestaña Practica" onclick="prepararAltaEnHojaRuntDesdeAlumno('${safeCedula}', '${safeNombre}', '${a.categoria}', '${safeFMat}', '${safeFRunt}', '')">➕ Pasar a Hoja RUNT</button>
              </div>
            </td>
            <td><span class="badge badge-purple">No RUNT (${a.tipo_documento || 'CC'})</span></td>
            <td><b>0/${a.total_requerido}</b> (0%)<div style="font-size:10.5px; color:#94a3b8;">Pendiente alta manual</div></td>
            <td><span class="badge badge-success">REGISTRADO RUNT</span></td>
            <td><span class="badge">Pendiente plataforma</span></td>
            <td style="color:var(--muted);">-</td>
            <td>
              <div style="display:flex; gap:5px; align-items:center; flex-wrap:wrap;">
                <button type="button" class="btn btn-primary" style="padding:5px 9px; font-size:11px;" onclick="prepararAltaEnHojaRuntDesdeAlumno('${safeCedula}', '${safeNombre}', '${a.categoria}', '${safeFMat}', '${safeFRunt}', '')">➕ Pasar a Practica</button>
                <button type="button" class="btn btn-outline" style="padding:5px 8px; font-size:11px;" onclick="verAlumnoEnNoRunt('${safeCedula}')">🔍 Ver en No RUNT</button>
              </div>
            </td>
          </tr>`;
        }
        let badgeCartera = `<span class="badge badge-success">${a.alerta_texto || '✅ PAZ Y SALVO'}</span>`;
        if (a.alerta_cartera === 'RIESGO_CERO_REAL') {
          badgeCartera = `<span class="badge badge-danger">${a.alerta_texto}</span>`;
        } else if (a.alerta_cartera === 'MORA_CRITICA_90') {
          badgeCartera = `<span class="badge badge-danger">${a.alerta_texto}</span>`;
        } else if (a.alerta_cartera === 'CON_SALDO') {
          badgeCartera = `<span class="badge badge-warning">${a.alerta_texto}</span>`;
        } else if (a.alerta_cartera === 'NO_CRUZADO') {
          badgeCartera = `<span class="badge">Curso Práctico Activo</span>`;
        }

        const yaRunt = esCargadoRunt(a);
        const matchRuntHoja = buscarEnHojaPracticaRunt(a);
        const safeNombre = (a.nombre || '').replace(/'/g, "\\'");
        const safeCedula = (a.cedula || a.nombre || '').replace(/'/g, "\\'");
        const safeFechaRef = (a.fecha_primera_clase || '').replace(/'/g, "\\'");
        const badgeRunt = yaRunt
          ? `<span class="badge badge-success" title="${a.fecha_runt || ''}">✅ Cargue RUNT</span>`
          : (matchRuntHoja
            ? `<span class="badge badge-info" title="Ya existe en BD Americana 2 → Practica (Fila #${matchRuntHoja.fila})">📋 En Practica (${matchRuntHoja.clases_cargadas}/${matchRuntHoja.meta_total}h)</span>`
            : `<span class="badge badge-warning">🆕 No está en Hoja RUNT</span>`);
        const btnRuntAccion = yaRunt
          ? `<button type="button" class="btn btn-outline" style="padding:4px 8px; font-size:11px;" title="Devolver a No Registrado RUNT para que vuelva a aparecer en pendientes" onclick="cambiarEstadoRuntWeb('${safeCedula}', '${safeNombre}', '${a.categoria}', 'No Registrado RUNT')">↩️ Quitar RUNT</button>`
          : (matchRuntHoja
            ? `<button type="button" class="btn btn-success" style="padding:4px 8px; font-size:11px;" title="Confirmar Cargue RUNT 100% de esta categoría (${a.categoria})" onclick="cambiarEstadoRuntWeb('${safeCedula}', '${safeNombre}', '${a.categoria}', 'Cargue RUNT')">✅ Cargue RUNT</button>`
            : `<button type="button" class="btn btn-primary" style="padding:4px 8px; font-size:11px;" title="Agregar este alumno directamente a la pestaña Practica de la hoja RUNT" onclick="prepararAltaEnHojaRuntDesdeAlumno('${safeCedula}', '${safeNombre}', '${a.categoria}', '${safeFechaRef}')">➕ Pasar a Hoja RUNT</button>`);

        // Renderizado visual del Semáforo de 90 Días (Desde 1ra Clase Práctica)
        const semColor = a.semaforo_color || 'AZUL';
        let semBadgeClass = 'badge-info';
        let semBarColor = '#3b82f6';
        let trSemClass = '';
        if (semColor === 'ROJO') {
          semBadgeClass = 'badge-danger';
          semBarColor = '#ef4444';
          trSemClass = 'row-sem-rojo';
        } else if (semColor === 'AMARILLO') {
          semBadgeClass = 'badge-warning';
          semBarColor = '#f59e0b';
          trSemClass = 'row-sem-amarillo';
        } else if (semColor === 'VERDE') {
          semBadgeClass = 'badge-success';
          semBarColor = '#10b981';
          trSemClass = 'row-sem-verde';
        }
        const diasTrans = Math.min(90, Math.max(0, Number(a.dias_transcurridos_90 || 0)));
        const pctTiempo90 = Math.min(100, Math.round((diasTrans / 90) * 100));
        const infoFechas90 = a.fecha_primera_clase
          ? `<div style="font-size:10.5px; color:#94a3b8; margin-top:2px;">1ra clase: <b>${a.fecha_primera_clase}</b> → Vence: <b style="color:#e2e8f0;">${a.fecha_vencimiento_90 || '-'}</b> (${a.dias_transcurridos_90}d/90d)</div>`
          : `<div style="font-size:10.5px; color:#94a3b8; margin-top:2px;">Sin 1ra clase fechada • Faltan ${a.clases_faltantes || 0} clases (${a.porcentaje_faltante || 0}%)</div>`;
        const semaforoCellHtml = `
          <div style="min-width:195px;">
            <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">
              <span class="badge ${semBadgeClass}" style="font-weight:800;">${a.semaforo_etiqueta || '⚪ En Curso'}</span>
              <span style="font-size:11px; color:${semColor === 'ROJO' ? '#fca5a5' : (semColor === 'AMARILLO' ? '#fde047' : '#cbd5e1')}; font-weight:700;">${a.semaforo_detalle || ''}</span>
            </div>
            <div class="semaforo-bar-wrap" title="Tiempo consumido del plazo de 90 días: ${diasTrans}/90 días (${pctTiempo90}%) vs Avance de clases: ${a.porcentaje_avance}%">
              <div class="semaforo-bar-fill" style="width:${pctTiempo90}%; background:${semBarColor};"></div>
            </div>
            ${infoFechas90}
          </div>
        `;

        const qParam = encodeURIComponent(a.cedula || a.nombre);
        const catParam = encodeURIComponent(a.categoria || 'A2');

        return `<tr class="${trSemClass}">
          <td><code>${a.cedula || 'S/D'}</code></td>
          <td><b>${a.nombre}</b></td>
          <td><span class="badge badge-info">${a.categoria}</span></td>
          <td>${semaforoCellHtml}</td>
          <td>
            <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
              ${badgeRunt}
              ${btnRuntAccion}
            </div>
          </td>
          <td><b>${a.formato_codigo}</b></td>
          <td>
            <div class="progress-bar-wrap"><div class="progress-bar-fill" style="width:${a.porcentaje_avance}%;"></div></div>
            <b>${a.clases_completadas}/${a.total_requerido}</b> (${a.porcentaje_avance}%)
            <div style="font-size:10.5px; color:${(a.porcentaje_faltante || 0) >= 80 ? '#fca5a5' : '#94a3b8'};">Faltan <b>${a.clases_faltantes ?? (a.total_requerido - a.clases_completadas)}</b> cl. (${a.porcentaje_faltante ?? (100 - a.porcentaje_avance)}%)</div>
          </td>
          <td><span class="badge ${a.estado_curso === 'FINALIZADO' ? 'badge-success' : 'badge-purple'}">${a.estado_curso}</span></td>
          <td>${badgeCartera}</td>
          <td class="${(a.saldo_cartera || 0) > 0 ? 'money-neg' : 'money-pos'}">${fmtCOP(a.saldo_cartera || 0)}</td>
          <td>
            <div style="display:flex; gap:5px; align-items:center; flex-wrap:wrap;">
              <button type="button" class="btn btn-outline" style="padding:5px 8px; font-size:11px;" title="Editar cualquier dato del alumno o registrar clase" onclick="cargarAlumnoEnFormularios('${safeCedula}', '${safeNombre}', '${a.categoria}', ${a.clases_completadas || 0}, ${a.total_requerido || 15}, '${a.estado_runt || 'No Registrado RUNT'}', '${(a.estado_curso || 'En curso').replace(/'/g, "\\'")}', '${(a.fecha_runt || '').replace(/'/g, "\\'")}', '${(a.fecha_primera_clase || '').replace(/'/g, "\\'")}')">✏️ Editar</button>
              <a href="/api/bot/pdf/alumno?q=${qParam}&cat=${catParam}" class="btn btn-primary" style="padding:5px 9px; font-size:11px;" title="Descargar Ficha Oficial PDF">📄 PDF ${a.formato_codigo}</a>
              <button type="button" class="btn btn-outline" style="padding:5px 7px; font-size:11px;" title="Enviar PDF F-59/F-62 al Telegram del CEA" onclick="enviarPdfAlumnoTelegram('${safeCedula}', '${safeNombre}', '${a.categoria}')">✈️</button>
              <button type="button" class="btn btn-success" style="padding:5px 7px; font-size:11px;" title="Enviar recordatorio de vencimiento 90 días y avance por WhatsApp al alumno" onclick="enviarInfoAlumnoWhatsApp('${safeCedula}', '${safeNombre}', '${a.categoria}', '${a.clases_completadas}/${a.total_requerido} (${a.porcentaje_avance}%)', ${a.saldo_cartera || 0}, '${a.dias_restantes_90 ?? 90}', '${a.fecha_vencimiento_90 || ''}', '${a.clases_faltantes ?? 0}')">📲</button>
            </div>
          </td>
        </tr>`;
      }).join('') || '<tr><td colspan="11" style="text-align:center; color:var(--muted); padding:20px;">No hay alumnos que coincidan con el filtro seleccionado.</td></tr>';
    }

    function renderizarModuloNomina() {
      if (!BOT_DATA || !BOT_DATA.nomina) return;
      const nm = BOT_DATA.nomina;

      // Poblar selector de instructores conservando selección
      const selInst = document.getElementById('nom_instructor');
      const currentVal = selInst.value || 'TODOS';
      const listaInst = nm.instructores_disponibles || [];
      selInst.innerHTML = '<option value="TODOS">👥 Todos los Instructores</option>' +
        listaInst.map(i => `<option value="${i}" ${i === currentVal ? 'selected' : ''}>👨‍🏫 ${i}</option>`).join('');

      document.getElementById('kpiNominaGrid').innerHTML = `
        <div class="kpi-card">
          <div class="kpi-label">Periodo Consultado</div>
          <div class="kpi-value" style="font-size:18px;">${nm.titulo_periodo}</div>
          <div class="kpi-sub">Filtro: <b>${nm.instructor_filtro}</b></div>
        </div>
        <div class="kpi-card purple">
          <div class="kpi-label">Total Clases Prácticas (Horas)</div>
          <div class="kpi-value" style="color:#c4b5fd;">${nm.total_clases} Clases</div>
          <div class="kpi-sub"><b>${nm.total_sesiones} sesiones</b> registradas</div>
        </div>
        <div class="kpi-card success">
          <div class="kpi-label">✅ Envíos A Tiempo (Min 18-28 / 40-50)</div>
          <div class="kpi-value" style="color:#34d399;">${nm.a_tiempo}</div>
          <div class="kpi-sub">Cumplen ventana oficial del CEA</div>
        </div>
        <div class="kpi-card danger">
          <div class="kpi-label">⚠️ Envíos Fuera de Horario</div>
          <div class="kpi-value" style="color:#fca5a5;">${nm.fuera_horario}</div>
          <div class="kpi-sub">Antes o después del minuto permitido</div>
        </div>
      `;

      const perCode = document.getElementById('nom_periodo').value || 'mes';
      document.getElementById('nominaResumenTbody').innerHTML = (nm.resumen_instructores || []).map(r => {
        const catsTxt = Object.entries(r.categorias || {}).map(([k, v]) => `${k}: <b>${v}</b>`).join(' • ');
        const instEnc = encodeURIComponent(r.instructor);
        return `<tr>
          <td><b>👨‍🏫 ${r.instructor}</b></td>
          <td>${r.sesiones} sesiones</td>
          <td><span class="badge badge-purple" style="font-size:12.5px;">${r.clases_dictadas} clases</span></td>
          <td><span class="badge badge-success">${r.a_tiempo} a tiempo</span></td>
          <td><span class="badge ${r.fuera_horario > 0 ? 'badge-danger' : ''}">${r.fuera_horario} fuera de hora</span></td>
          <td>${catsTxt || 'S/D'}</td>
          <td>
            <a href="/api/bot/pdf/nomina?instructor=${instEnc}&periodo=${perCode}" class="btn btn-outline" style="padding:5px 10px; font-size:11.5px;">📄 PDF Liquidación</a>
          </td>
        </tr>`;
      }).join('') || '<tr><td colspan="7" style="text-align:center; color:var(--muted);">Sin registros en este periodo</td></tr>';

      const q = obtenerBusquedaLimpia('searchNominaInput');
      const detRows = (nm.detalle_clases || []).filter(d => {
        if (!q) return true;
        return `${d.fecha} ${d.instructor} ${d.alumno} ${d.cedula} ${d.categoria} ${d.estado_validacion}`.toLowerCase().includes(q);
      });

      document.getElementById('nominaDetalleTbody').innerHTML = detRows.map(d => {
        const okHora = d.estado_validacion.includes('A TIEMPO');
        return `<tr>
          <td>${d.fecha}</td>
          <td><code>${d.hora}</code></td>
          <td><b>${d.instructor}</b></td>
          <td><code>${d.cedula}</code></td>
          <td>${d.alumno}</td>
          <td><span class="badge">${d.categoria}</span></td>
          <td><b>${d.clases}</b></td>
          <td>${d.num_clases}</td>
          <td><span class="badge ${okHora ? 'badge-success' : 'badge-warning'}">${d.estado_validacion}</span></td>
          <td style="color:var(--muted); font-size:11.5px;">${d.detalle_validacion}</td>
        </tr>`;
      }).join('') || '<tr><td colspan="10" style="text-align:center; color:var(--muted);">No hay sesiones registradas para este filtro.</td></tr>';

      const cierres = BOT_DATA.cierres_jornada || [];
      document.getElementById('cntCierresBadge').textContent = `${cierres.length} cierres`;
      document.getElementById('cierresTbody').innerHTML = cierres.map(c => `<tr>
        <td>${c.fecha}</td>
        <td><code>${c.hora}</code></td>
        <td><b>${c.instructor}</b></td>
        <td><span class="badge badge-success">${c.estado || 'CERRADA'}</span></td>
        <td>${c.drive_link ? `<a href="${c.drive_link}" target="_blank" style="color:#60a5fa;">🔗 Ver Foto Agenda</a>` : 'Registrada en Bot'}</td>
      </tr>`).join('') || '<tr><td colspan="5" style="text-align:center; color:var(--muted);">Sin cierres de jornada recientes.</td></tr>';
    }

    function renderizarModuloInasistencias() {
      if (!BOT_DATA || !BOT_DATA.inasistencias) return;
      const ki = BOT_DATA.inasistencias.kpis;
      document.getElementById('kpiInasGrid').innerHTML = `
        <div class="kpi-card">
          <div class="kpi-label">Total Inasistencias (${BOT_DATA.inasistencias.titulo_periodo})</div>
          <div class="kpi-value">${ki.total}</div>
          <div class="kpi-sub">Registradas en Bot y Google Sheets</div>
        </div>
        <div class="kpi-card danger">
          <div class="kpi-label">⏳ Pendientes de Pago</div>
          <div class="kpi-value" style="color:#fca5a5;">${ki.pendientes}</div>
          <div class="kpi-sub">Alumnos por cancelar multa de inasistencia</div>
        </div>
        <div class="kpi-card success">
          <div class="kpi-label">💵 Cancelaron en Efectivo</div>
          <div class="kpi-value" style="color:#34d399;">${ki.efectivo}</div>
          <div class="kpi-sub">Pagadas en caja física</div>
        </div>
        <div class="kpi-card purple">
          <div class="kpi-label">🏦 Cancelaron por Transferencia</div>
          <div class="kpi-value" style="color:#c4b5fd;">${ki.transferencia}</div>
          <div class="kpi-sub">Pagadas por banco / Nequi / Daviplata</div>
        </div>
      `;

      const q = obtenerBusquedaLimpia('searchInasInput');
      const rows = (BOT_DATA.inasistencias.registros || []).filter(r => {
        if (!q) return true;
        return `${r.fecha} ${r.alumno} ${r.categoria} ${r.instructor} ${r.estado_pago}`.toLowerCase().includes(q);
      });

      document.getElementById('inasCountInfo').textContent = `Mostrando ${rows.length} inasistencias`;

      document.getElementById('inasTbody').innerHTML = rows.map(r => {
        const estUp = (r.estado_pago || '').toUpperCase();
        let badgeEst = `<span class="badge badge-danger">⏳ ${r.estado_pago}</span>`;
        if (estUp.includes('EFECTIVO')) badgeEst = `<span class="badge badge-success">💵 ${r.estado_pago}</span>`;
        else if (estUp.includes('TRASFERENCIA') || estUp.includes('TRANSFERENCIA')) badgeEst = `<span class="badge badge-info">🏦 ${r.estado_pago}</span>`;

        const alEnc = encodeURIComponent(r.alumno);
        return `<tr>
          <td><code>#${r.fila}</code></td>
          <td><b>${r.fecha}</b></td>
          <td><b>${r.alumno}</b></td>
          <td><span class="badge">${r.categoria}</span></td>
          <td>${r.hora}</td>
          <td>${r.instructor}</td>
          <td>${badgeEst}</td>
          <td>
            <div style="display:flex; gap:4px;">
              <button type="button" class="btn btn-success" style="padding:4px 8px; font-size:11px;" onclick="cambiarEstadoInasistencia(${r.fila}, 'Cancelo Efectivo')">💵 Efectivo</button>
              <button type="button" class="btn btn-primary" style="padding:4px 8px; font-size:11px;" onclick="cambiarEstadoInasistencia(${r.fila}, 'Cancelo Trasferencia')">🏦 Transf.</button>
              <button type="button" class="btn btn-outline" style="padding:4px 8px; font-size:11px;" onclick="cambiarEstadoInasistencia(${r.fila}, 'Pendiente Pago')">⏳ Pend.</button>
            </div>
          </td>
          <td>
            <a href="/api/bot/pdf/inasistencias?alumno=${alEnc}" class="btn btn-outline" style="padding:4px 9px; font-size:11.5px;">📄 PDF Alumno</a>
          </td>
        </tr>`;
      }).join('') || '<tr><td colspan="9" style="text-align:center; color:var(--muted);">No hay inasistencias para este filtro.</td></tr>';
    }

    function renderizarModuloPesv() {
      if (!BOT_DATA || !BOT_DATA.mantenimientos) return;
      const km = BOT_DATA.mantenimientos.kpis;
      const flota = BOT_DATA.mantenimientos.flota_activa || [];

      document.getElementById('kpiPesvGrid').innerHTML = `
        <div class="kpi-card">
          <div class="kpi-label">Total Intervenciones (${BOT_DATA.mantenimientos.titulo_periodo})</div>
          <div class="kpi-value">${km.total}</div>
          <div class="kpi-sub">Formato Oficial <b>SISI-F2-08</b></div>
        </div>
        <div class="kpi-card success">
          <div class="kpi-label">🟢 Mantenimientos Preventivos</div>
          <div class="kpi-value" style="color:#34d399;">${km.preventivos}</div>
          <div class="kpi-sub">Cambio aceite, filtros, alineación, revisión</div>
        </div>
        <div class="kpi-card orange">
          <div class="kpi-label">🟠 Mantenimientos Correctivos</div>
          <div class="kpi-value" style="color:#fdba74;">${km.correctivos}</div>
          <div class="kpi-sub">Reparación de frenos, embrague, llantas, etc.</div>
        </div>
        <div class="kpi-card purple">
          <div class="kpi-label">🚘 Vehículos Activos en Flota PESV</div>
          <div class="kpi-value" style="color:#c4b5fd;">${flota.length} Vehículos</div>
          <div class="kpi-sub">${km.vehiculos_intervenidos} intervenidos en el periodo</div>
        </div>
      `;

      // Poblar selectores de placas
      const selMtPlaca = document.getElementById('mt_placa');
      selMtPlaca.innerHTML = flota.map(v => `<option value="${v.placa}">${v.icono} ${v.placa} (${v.categoria} - ${v.marca})</option>`).join('');

      const selFiltroPlaca = document.getElementById('pesv_placa_filtro');
      const curPlaca = selFiltroPlaca.value || 'TODAS';
      selFiltroPlaca.innerHTML = '<option value="TODAS">🚘 Todas las Placas</option>' +
        flota.map(v => `<option value="${v.placa}" ${v.placa === curPlaca ? 'selected' : ''}>${v.icono} ${v.placa}</option>`).join('');

      // Chips de flota activa con opción de retiro
      document.getElementById('flotaChipsWrap').innerHTML = flota.map(v => `
        <span class="badge badge-info" style="padding:5px 10px; font-size:12px; display:inline-flex; align-items:center; gap:6px;">
          ${v.icono} <b>${v.placa}</b> (${v.categoria})
          <button type="button" onclick="retirarVehiculoWeb('${v.placa}')" title="Retirar vehículo de flota activa" style="background:none; border:none; color:#fca5a5; cursor:pointer; font-weight:800;">×</button>
        </span>
      `).join('');

      const q = obtenerBusquedaLimpia('searchPesvInput');
      const rows = (BOT_DATA.mantenimientos.registros || []).filter(r => {
        if (!q) return true;
        return `${r.id} ${r.fecha} ${r.placa} ${r.tipo_mantenimiento} ${r.actividad} ${r.taller} ${r.mecanico}`.toLowerCase().includes(q);
      });

      document.getElementById('pesvCountInfo').textContent = `Mostrando ${rows.length} mantenimientos registrados`;
      const perCode = document.getElementById('pesv_periodo').value || 'todo';

      document.getElementById('pesvTbody').innerHTML = rows.map(r => {
        const isPrev = (r.tipo_mantenimiento || '').toUpperCase().includes('PREVENTIVO');
        return `<tr>
          <td><code>${r.id}</code></td>
          <td><b>${r.fecha}</b></td>
          <td><span class="badge badge-info"><b>${r.placa}</b></span></td>
          <td>${r.tipo_vehiculo}</td>
          <td><span class="badge ${isPrev ? 'badge-success' : 'badge-warning'}">${r.tipo_mantenimiento}</span></td>
          <td><code>${r.kilometraje} km</code></td>
          <td style="white-space:normal; max-width:340px;"><b>${r.actividad}</b></td>
          <td>${r.taller}</td>
          <td>${r.mecanico}</td>
          <td>
            <a href="/api/bot/pdf/mantenimientos?periodo=${perCode}&placa=${encodeURIComponent(r.placa)}" class="btn btn-outline" style="padding:4px 9px; font-size:11.5px;">📄 SISI-F2-08</a>
          </td>
        </tr>`;
      }).join('') || '<tr><td colspan="10" style="text-align:center; color:var(--muted);">No hay mantenimientos para este filtro.</td></tr>';
    }

    function buscarCandidatoAlumno(qVal, campo) {
      const q = String(qVal || '').trim().toLowerCase();
      if (!q || q.length < 3) return null;
      const listaBot = (BOT_DATA && BOT_DATA.clases && BOT_DATA.clases.alumnos) ? BOT_DATA.clases.alumnos : [];
      let hit = listaBot.find(a => campo === 'cedula'
        ? String(a.cedula || '').toLowerCase() === q
        : String(a.nombre || '').toLowerCase() === q
      );
      if (!hit) {
        hit = listaBot.find(a => campo === 'cedula'
          ? String(a.cedula || '').toLowerCase().startsWith(q)
          : String(a.nombre || '').toLowerCase().includes(q)
        );
      }
      if (hit) return hit;
      if (AUDIT_DATA && AUDIT_DATA.hallazgos && AUDIT_DATA.hallazgos.todas_matriculas) {
        const m = AUDIT_DATA.hallazgos.todas_matriculas.find(r => campo === 'cedula'
          ? String(r.NUMERODOCUMENTO || '').toLowerCase() === q
          : String(r.ALUMNO || '').toLowerCase() === q
        );
        if (m) {
          return {
            cedula: String(m.NUMERODOCUMENTO || ''),
            nombre: String(m.ALUMNO || ''),
            categoria: String(m.CATEGORIA || 'A2'),
            clases_completadas: 0,
            total_requerido: 15
          };
        }
      }
      return null;
    }

    function autocompletarFormularioAlumno(origen) {
      const cedEl = document.getElementById('al_cedula');
      const nomEl = document.getElementById('al_nombre');
      const catEl = document.getElementById('al_cat');
      const qVal = origen === 'cedula' ? cedEl.value : nomEl.value;
      const cand = buscarCandidatoAlumno(qVal, origen);
      if (cand) {
        if (origen === 'cedula' && cand.nombre && !nomEl.value) nomEl.value = cand.nombre;
        if (origen === 'nombre' && cand.cedula) cedEl.value = cand.cedula;
        if (cand.categoria && ['A1', 'A2', 'B1', 'C1', 'RECAT_C1'].includes(cand.categoria)) {
          catEl.value = cand.categoria;
        }
      }
      const searchEl = document.getElementById('searchClasesInput');
      if (searchEl && qVal.trim().length >= 3) {
        searchEl.value = qVal.trim();
        renderizarModuloClases();
      } else if (searchEl && qVal.trim().length === 0) {
        searchEl.value = '';
        renderizarModuloClases();
      }
    }

    function buscarAlumnoDesdeFormulario() {
      const q = (document.getElementById('al_cedula').value || document.getElementById('al_nombre').value || '').trim();
      const searchEl = document.getElementById('searchClasesInput');
      if (searchEl) {
        searchEl.value = q;
        cambiarSubTabClases('TODOS');
      }
    }

    function autocompletarFormularioClase(origen) {
      const cedEl = document.getElementById('cl_cedula');
      const nomEl = document.getElementById('cl_alumno');
      const catEl = document.getElementById('cl_cat');
      const numsEl = document.getElementById('cl_nums');
      const qVal = origen === 'cedula' ? cedEl.value : nomEl.value;
      const cand = buscarCandidatoAlumno(qVal, origen);
      if (cand) {
        if (origen === 'cedula' && cand.nombre) nomEl.value = cand.nombre;
        if (origen === 'nombre' && cand.cedula) cedEl.value = cand.cedula;
        if (cand.categoria && ['A1', 'A2', 'B1', 'C1', 'RECAT_C1'].includes(cand.categoria)) {
          catEl.value = cand.categoria;
        }
        const sig = Math.min((cand.total_requerido || 15), (cand.clases_completadas || 0) + 1);
        const sig2 = Math.min((cand.total_requerido || 15), sig + 1);
        numsEl.value = sig < sig2 ? `${sig}, ${sig2}` : `${sig}`;
      }
    }

    function limpiarFormularioAlumnoWeb() {
      ['al_orig_cedula', 'al_orig_nombre', 'al_orig_cat', 'al_cedula', 'al_nombre', 'al_fecha_runt', 'al_fecha_primera_clase', 'al_tel'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
      });
      const catEl = document.getElementById('al_cat');
      if (catEl) catEl.value = 'A2';
      const estEl = document.getElementById('al_estado');
      if (estEl) estEl.value = 'En curso';
      const runtEl = document.getElementById('al_runt');
      if (runtEl) runtEl.value = 'No Registrado RUNT';
      const b = document.getElementById('alumnoEditBadge');
      if (b) { b.className = 'badge badge-info'; b.textContent = 'Nuevo alumno'; }
    }

    function cargarAlumnoEnFormularios(cedula, nombre, categoria, completadas, requeridas, estadoRunt, estadoCurso, fechaRunt, fechaPrimeraClase) {
      document.getElementById('al_orig_cedula').value = cedula || '';
      document.getElementById('al_orig_nombre').value = nombre || '';
      document.getElementById('al_orig_cat').value = categoria || '';

      document.getElementById('al_cedula').value = cedula || '';
      document.getElementById('al_nombre').value = nombre || '';
      if (categoria) document.getElementById('al_cat').value = categoria;
      const estEl = document.getElementById('al_estado');
      if (estEl && estadoCurso) {
        const estUp = String(estadoCurso).toUpperCase();
        if (estUp.includes('FINAL')) estEl.value = 'FINALIZADO';
        else if (estUp.includes('SUSP')) estEl.value = 'Suspendido';
        else if (estUp.includes('RETIR')) estEl.value = 'Retirado';
        else estEl.value = 'En curso';
      }
      const runtEl = document.getElementById('al_runt');
      if (runtEl && estadoRunt) {
        runtEl.value = String(estadoRunt).toLowerCase().includes('cargue') ? 'Cargue RUNT' : 'No Registrado RUNT';
      }
      const frEl = document.getElementById('al_fecha_runt');
      if (frEl) frEl.value = fechaRunt || '';
      const fpEl = document.getElementById('al_fecha_primera_clase');
      if (fpEl) fpEl.value = (fechaPrimeraClase || '').slice(0, 10);

      const b = document.getElementById('alumnoEditBadge');
      if (b) {
        b.className = 'badge badge-warning';
        b.textContent = `✏️ Editando: ${nombre} (${categoria})`;
      }

      document.getElementById('cl_cedula').value = cedula || '';
      document.getElementById('cl_alumno').value = nombre || '';
      if (categoria) document.getElementById('cl_cat').value = categoria;
      const sig = Math.min((requeridas || 15), (completadas || 0) + 1);
      const sig2 = Math.min((requeridas || 15), sig + 1);
      document.getElementById('cl_nums').value = sig < sig2 ? `${sig}, ${sig2}` : `${sig}`;

      const toast = document.getElementById('alumnoToast');
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = `✏️ Editando a ${nombre} (${categoria} - CC ${cedula}). Puedes modificar cualquier campo (Cédula, Nombre, Categoría, Estado, RUNT, Fecha 1ra clase o Teléfono) y pulsar "💾 Guardar Cambios del Alumno".`;
      }
      window.scrollTo({ top: 120, behavior: 'smooth' });
    }

    async function cambiarEstadoRuntWeb(cedula, nombre, categoria, nuevoEstadoRunt) {
      const toast = document.getElementById('alumnoToast');
      const clasesToast = document.getElementById('clasesStatusToast');
      const setMsg = (ok, txt) => {
        if (toast) { toast.className = ok ? 'status-toast ok' : 'status-toast err'; toast.textContent = txt; }
        if (clasesToast) { clasesToast.className = ok ? 'status-toast ok' : 'status-toast err'; clasesToast.textContent = txt; }
      };
      setMsg(true, `⏳ Actualizando estado RUNT de ${nombre || cedula} (${categoria}) a "${nuevoEstadoRunt}"...`);
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'estado_runt_alumno',
            cedula,
            nombre,
            categoria,
            estado_runt: nuevoEstadoRunt
          })
        });
        const rawTxt = await res.text();
        let data = {};
        try { data = JSON.parse(rawTxt); } catch (_) { data = { ok: false, message: rawTxt.slice(0, 180) }; }
        setMsg(Boolean(data.ok), (data.ok ? '✅ ' : '❌ ') + (data.message || 'Estado RUNT actualizado.'));
        if (data.ok) await cargarBotOverview({ forzarBot: true, forzarRunt: true });
      } catch (err) {
        setMsg(false, '❌ Error actualizando RUNT: ' + err);
      }
    }

    async function marcarCargueRuntDesdeFormulario() {
      const cedula = document.getElementById('al_cedula').value.trim();
      const nombre = document.getElementById('al_nombre').value.trim();
      const categoria = document.getElementById('al_cat').value;
      const toast = document.getElementById('alumnoToast');
      if (!cedula && !nombre) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Escribe o selecciona primero la Cédula o Nombre del alumno.';
        return;
      }
      const runtEl = document.getElementById('al_runt');
      if (runtEl) runtEl.value = 'Cargue RUNT';
      await cambiarEstadoRuntWeb(cedula, nombre, categoria, 'Cargue RUNT');
    }

    function autocompletarYFiltrarInasistencia(val) {
      const q = String(val || '').trim();
      const searchInas = document.getElementById('searchInasInput');
      if (searchInas) {
        searchInas.value = q;
        renderizarModuloInasistencias();
      }
      if (q.length < 3) return;
      const qLow = q.toLowerCase();
      const regsInas = (BOT_DATA && BOT_DATA.inasistencias && BOT_DATA.inasistencias.registros) ? BOT_DATA.inasistencias.registros : [];
      const hitInas = regsInas.find(r => String(r.alumno || '').toLowerCase() === qLow) || regsInas.find(r => String(r.alumno || '').toLowerCase().includes(qLow));
      if (hitInas) {
        if (hitInas.categoria && ['A1', 'A2', 'B1', 'C1'].includes(hitInas.categoria)) {
          document.getElementById('in_cat').value = hitInas.categoria;
        }
        if (hitInas.instructor && !document.getElementById('in_instructor').value) {
          document.getElementById('in_instructor').value = hitInas.instructor;
        }
        if (hitInas.hora && (!document.getElementById('in_hora').value || document.getElementById('in_hora').value === '6:00 a 8:00 AM')) {
          document.getElementById('in_hora').value = hitInas.hora;
        }
        const toast = document.getElementById('inasToast');
        if (toast) {
          toast.className = 'status-toast ok';
          toast.textContent = `🔎 Encontrada inasistencia #${hitInas.fila} de ${hitInas.alumno} (${hitInas.fecha} - Instructor: ${hitInas.instructor || 'S/D'} - Estado actual: ${hitInas.estado_pago}). Elige el Estado de Pago y haz clic en '🔄 Actualizar Estado de Pago de Este Alumno' o usa los botones de la tabla inferior.`;
        }
        return;
      }
      const candAl = buscarCandidatoAlumno(q, 'nombre');
      if (candAl && candAl.categoria && ['A1', 'A2', 'B1', 'C1'].includes(candAl.categoria)) {
        document.getElementById('in_cat').value = candAl.categoria;
      }
    }

    async function actualizarPagoAlumnoSeleccionadoInas() {
      const nom = (document.getElementById('in_alumno').value || '').trim().toLowerCase();
      const nuevoEstado = document.getElementById('in_estado').value;
      const toast = document.getElementById('inasToast');
      if (!nom) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Escribe el nombre del alumno para buscar su inasistencia y actualizar su estado de pago.';
        return;
      }
      const regsInas = (BOT_DATA && BOT_DATA.inasistencias && BOT_DATA.inasistencias.registros) ? BOT_DATA.inasistencias.registros : [];
      const coincidencias = regsInas.filter(r => String(r.alumno || '').toLowerCase().includes(nom));
      if (!coincidencias.length) {
        toast.className = 'status-toast err';
        toast.textContent = `⚠️ No se encontró una inasistencia previa para "${document.getElementById('in_alumno').value}". Si deseas crear una nueva, completa el Instructor y haz clic en '💾 Registrar Nueva Inasistencia'.`;
        return;
      }
      const target = coincidencias.find(r => String(r.estado_pago || '').toLowerCase().includes('pendiente')) || coincidencias[0];
      toast.className = 'status-toast ok';
      toast.textContent = `⏳ Actualizando inasistencia #${target.fila} de ${target.alumno} a "${nuevoEstado}" en Google Sheets...`;
      await cambiarEstadoInasistencia(target.fila, nuevoEstado);
      toast.className = 'status-toast ok';
      toast.textContent = `✅ Inasistencia #${target.fila} de ${target.alumno} actualizada a "${nuevoEstado}" en Google Sheets.`;
    }

    async function registrarAlumnoWeb() {
      const cedula = document.getElementById('al_cedula').value.trim();
      const nombre = document.getElementById('al_nombre').value.trim();
      const categoria = document.getElementById('al_cat').value;
      const estado = (document.getElementById('al_estado') || {}).value || 'En curso';
      const estado_runt = (document.getElementById('al_runt') || {}).value || 'No Registrado RUNT';
      const fecha_runt = ((document.getElementById('al_fecha_runt') || {}).value || '').trim();
      const fecha_primera_clase = ((document.getElementById('al_fecha_primera_clase') || {}).value || '').trim();
      const telefono = document.getElementById('al_tel').value.trim();
      const orig_cedula = ((document.getElementById('al_orig_cedula') || {}).value || '').trim();
      const orig_nombre = ((document.getElementById('al_orig_nombre') || {}).value || '').trim();
      const orig_categoria = ((document.getElementById('al_orig_cat') || {}).value || '').trim();
      const toast = document.getElementById('alumnoToast');
      if (!cedula || !nombre) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Ingresa Cédula y Nombre del alumno.';
        return;
      }
      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Guardando y sincronizando todos los datos del alumno en Google Sheets...';
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'registrar_alumno',
            cedula, nombre, categoria, estado, estado_runt,
            fecha_runt, fecha_primera_clase, telefono,
            orig_cedula, orig_nombre, orig_categoria
          })
        });
        const rawTxt = await res.text();
        let data = {};
        try { data = JSON.parse(rawTxt); } catch (_) { data = { ok: false, message: 'Respuesta inesperada del servidor: ' + rawTxt.slice(0, 120) }; }
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
        if (data.ok) {
          document.getElementById('al_orig_cedula').value = cedula;
          document.getElementById('al_orig_nombre').value = nombre;
          document.getElementById('al_orig_cat').value = categoria;
          await cargarBotOverview();
        }
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error de red: ' + err;
      }
    }

    async function registrarClaseWeb() {
      const cedula = document.getElementById('cl_cedula').value.trim();
      const alumno = document.getElementById('cl_alumno').value.trim();
      const categoria = document.getElementById('cl_cat').value;
      const instructor = document.getElementById('cl_instructor').value.trim();
      const clases_str = document.getElementById('cl_nums').value.trim();
      const toast = document.getElementById('claseToast');
      if (!cedula || !alumno || !instructor) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Completa Cédula, Nombre e Instructor.';
        return;
      }
      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Registrando clase práctica en Google Sheets...';
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'registrar_clase', cedula, alumno, categoria, instructor, clases_str })
        });
        const rawTxt = await res.text();
        let data = {};
        try { data = JSON.parse(rawTxt); } catch (_) { data = { ok: false, message: 'Respuesta inesperada del servidor: ' + rawTxt.slice(0, 120) }; }
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
        if (data.ok) await cargarBotOverview();
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error de red: ' + err;
      }
    }

    async function registrarInasistenciaWeb() {
      const fecha_clase = document.getElementById('in_fecha').value.trim();
      const alumno = document.getElementById('in_alumno').value.trim();
      const categoria = document.getElementById('in_cat').value;
      const hora_programada = document.getElementById('in_hora').value.trim() || 'No especificada';
      const instructor = document.getElementById('in_instructor').value.trim() || 'POR ASIGNAR';
      const estado_pago = document.getElementById('in_estado').value;
      const toast = document.getElementById('inasToast');
      if (!alumno) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Ingresa el nombre del alumno.';
        return;
      }
      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Registrando inasistencia en Google Sheets...';
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'registrar_inasistencia',
            fecha_clase, alumno, categoria, hora_programada, instructor, estado_pago
          })
        });
        const data = await res.json();
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = (data.ok ? '✅ ' : '❌ ') + data.message;
        if (data.ok) await cargarBotOverview();
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error de red: ' + err;
      }
    }

    async function cambiarEstadoInasistencia(filaSheet, nuevoEstado) {
      const toast = document.getElementById('inasToast');
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'estado_inasistencia', fila: filaSheet, estado_pago: nuevoEstado })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
        }
        if (data.ok) await cargarBotOverview();
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error actualizando estado: ' + err;
        }
      }
    }

    async function registrarMantenimientoWeb() {
      const placa = document.getElementById('mt_placa').value;
      const tipo_mantenimiento = document.getElementById('mt_tipo').value;
      const kilometraje = document.getElementById('mt_km').value.trim();
      const taller = document.getElementById('mt_taller').value.trim();
      const mecanico = document.getElementById('mt_mecanico').value.trim();
      const actividad = document.getElementById('mt_actividad').value.trim();
      const toast = document.getElementById('mtToast');
      if (!placa || !actividad) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Selecciona la placa y describe la actividad realizada.';
        return;
      }
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'registrar_mantenimiento',
          placa, tipo_mantenimiento, kilometraje, taller, mecanico, actividad
        })
      });
      const data = await res.json();
      toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
      toast.textContent = (data.ok ? '✅ ' : '❌ ') + data.message;
      if (data.ok) cargarBotOverview();
    }

    async function agregarVehiculoWeb() {
      const placa = document.getElementById('vh_placa').value.trim().toUpperCase();
      const tipo = document.getElementById('vh_tipo').value;
      const categoria = document.getElementById('vh_cat').value.trim().toUpperCase();
      const marca = document.getElementById('vh_marca').value.trim().toUpperCase();
      const toast = document.getElementById('vhToast');
      if (!placa) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Ingresa la placa del vehículo.';
        return;
      }
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'vehiculo_agregar', placa, tipo, categoria, marca })
      });
      const data = await res.json();
      toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
      toast.textContent = (data.ok ? '✅ ' : '❌ ') + data.message;
      if (data.ok) cargarBotOverview();
    }

    async function retirarVehiculoWeb(placa) {
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'vehiculo_retirar', placa })
      });
      const data = await res.json();
      if (data.ok) cargarBotOverview();
    }

    function descargarPdfNomina() {
      const per = document.getElementById('nom_periodo').value || 'mes';
      const inst = document.getElementById('nom_instructor').value || 'TODOS';
      window.location.href = `/api/bot/pdf/nomina?instructor=${encodeURIComponent(inst)}&periodo=${encodeURIComponent(per)}`;
    }

    function descargarPdfInasistenciasGeneral() {
      const per = document.getElementById('inas_periodo').value || 'todo';
      const est = document.getElementById('inas_estado_filtro').value || 'TODOS';
      window.location.href = `/api/bot/pdf/inasistencias?periodo=${encodeURIComponent(per)}&estado=${encodeURIComponent(est)}`;
    }

    function descargarPdfPesv() {
      const per = document.getElementById('pesv_periodo').value || 'todo';
      const placa = document.getElementById('pesv_placa_filtro').value || 'TODAS';
      window.location.href = `/api/bot/pdf/mantenimientos?periodo=${encodeURIComponent(per)}&placa=${encodeURIComponent(placa)}`;
    }

    // =========================================================================
    // MÓDULO 6: ROBOT GESTOR DE ARCHIVOS Y DESPACHO MULTICANAL (TELEGRAM + WA)
    // =========================================================================
    async function enviarPdfAlumnoTelegram(cedulaOrNombre, nombre, cat) {
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'robot_despachar_reporte',
            reporte: 'FICHA_ALUMNO',
            alumno_q: cedulaOrNombre,
            categoria: cat,
            canal: 'TELEGRAM'
          })
        });
        const data = await res.json();
        alert((data.ok ? '✅ ' : '❌ ') + (data.message || ''));
        cargarBitacoraRobot();
      } catch (err) {
        alert('❌ Error enviando a Telegram: ' + err);
      }
    }

    function enviarInfoAlumnoWhatsApp(cedulaOrNombre, nombre, cat, avance, saldo, diasRest90, fechaVenc90, clasesFalt) {
      const tel = (document.getElementById('rb_wa_phone') || {}).value || '573134908073';
      const cleanTel = tel.replace(/\D+/g, '') || '573134908073';
      const pdfUrl = `${window.location.origin}/api/bot/pdf/alumno?q=${encodeURIComponent(cedulaOrNombre)}&cat=${encodeURIComponent(cat)}`;
      const lineaPlazo = fechaVenc90
        ? `🚦 *Vigencia 90 Días (Desde 1ra Clase):* Quedan *${diasRest90} días* (Vence: ${fechaVenc90}) • Faltan *${clasesFalt} clases* por programar.`
        : `🚦 *Clases Pendientes:* Faltan *${clasesFalt || 0} clases* dentro del plazo reglamentario de 90 días.`;
      const msg = [
        `🎓 *CEA AUTO ORIENTE — CONTROL DE VIGENCIA 90 DÍAS Y CLASES PRÁCTICAS*`,
        `👤 *Alumno:* ${nombre}`,
        `🪪 *Cédula:* ${cedulaOrNombre}`,
        `🏍️ *Categoría:* ${cat}`,
        `📊 *Avance Clases:* ${avance}`,
        lineaPlazo,
        `💰 *Saldo Cartera:* ${fmtCOP(saldo || 0)}`,
        `📄 *Descargar Ficha Oficial PDF:* ${pdfUrl}`
      ].join('\n');
      window.open(`https://wa.me/${cleanTel}?text=${encodeURIComponent(msg)}`, '_blank');
    }

    async function despacharReporteRobot(canalRaw) {
      const canal = String(canalRaw || 'TELEGRAM').trim().toUpperCase();
      const reporte = ((document.getElementById('rb_tipo_reporte') || {}).value || 'cartera_pdf').trim().toUpperCase();
      const criterioRaw = ((document.getElementById('rb_criterio') || document.getElementById('rb_alumno_select') || {}).value || '').trim();
      const [alumno_q, categoria] = criterioRaw.includes('|') ? criterioRaw.split('|') : [criterioRaw, 'A2'];
      const chat_id = ((document.getElementById('rb_tg_chat') || document.getElementById('rb_chat_id') || {}).value || '1567561963').trim();
      const wa_phone = ((document.getElementById('rb_wa_phone') || {}).value || '3155680575').trim();
      const toast = document.getElementById('robotDispatchToast') || document.getElementById('rbDespachoToast');

      let waWin = null;
      if (canal === 'WHATSAPP' || canal === 'AMBOS') {
        waWin = window.open('about:blank', '_blank');
      }

      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = '⏳ Generando documento oficial, clasificando en Archivo_Procesado y despachando...';
      }

      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'robot_despachar_reporte',
            reporte,
            alumno_q: (alumno_q || '').trim(),
            categoria: (categoria || 'A2').trim(),
            canal,
            chat_id,
            wa_phone
          })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          let htmlMsg = `<span>${data.ok ? '✅ ' : '❌ '}${data.message || ''}</span>`;
          if (data.download_url) {
            htmlMsg += ` &nbsp;<a href="${data.download_url}" target="_blank" class="btn btn-outline" style="padding:3px 9px; font-size:11px; margin-left:6px;">📥 Descargar Archivo</a>`;
          }
          if (data.wa_url) {
            htmlMsg += ` &nbsp;<a href="${data.wa_url}" target="_blank" class="btn btn-success" style="padding:3px 9px; font-size:11px; margin-left:6px;">📲 Abrir WhatsApp</a>`;
          }
          toast.innerHTML = htmlMsg;
        }
        if (data.wa_url && (canal === 'WHATSAPP' || canal === 'AMBOS')) {
          if (waWin && !waWin.closed) {
            waWin.location.href = data.wa_url;
          } else {
            window.open(data.wa_url, '_blank');
          }
        } else if (waWin && !waWin.closed) {
          waWin.close();
        }
        cargarBitacoraRobot();
      } catch (err) {
        if (waWin && !waWin.closed) waWin.close();
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error: ' + err;
        }
      }
    }

    async function guardarConfigRobot() {
      const tg_token = ((document.getElementById('cfg_tg_token') || {}).value || '').trim();
      const tg_chat = ((document.getElementById('cfg_tg_chat') || {}).value || '1567561963').trim();
      const wa_url = ((document.getElementById('cfg_wa_url') || {}).value || '').trim();
      const wa_token = ((document.getElementById('cfg_wa_token') || {}).value || '').trim();
      const wa_phone = ((document.getElementById('cfg_wa_phone') || document.getElementById('rb_wa_phone') || {}).value || '3155680575').trim();
      const toast = document.getElementById('robotCfgToast') || document.getElementById('cfgRobotToast');

      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = '⏳ Guardando configuración del Robot y conectando con Telegram...';
      }

      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'robot_guardar_config',
          tg_token, tg_chat, wa_url, wa_token, wa_phone
        })
      });
      const data = await res.json();
      if (toast) {
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
      }
    }

    async function cargarBitacoraRobot() {
      try {
        const res = await fetch('/api/bot/robot_log');
        const data = await res.json();
        if (!data.ok) return;

        const cfg = data.config || {};
        if (cfg.tg_chat && document.getElementById('cfg_tg_chat') && !document.getElementById('cfg_tg_chat').value) {
          document.getElementById('cfg_tg_chat').value = cfg.tg_chat;
        }
        if (cfg.wa_phone && document.getElementById('rb_wa_phone') && !document.getElementById('rb_wa_phone').value) {
          document.getElementById('rb_wa_phone').value = cfg.wa_phone;
        }
        if (cfg.wa_url && document.getElementById('cfg_wa_url') && !document.getElementById('cfg_wa_url').value) {
          document.getElementById('cfg_wa_url').value = cfg.wa_url;
        }

        const logs = data.bitacora || [];
        const cntEl = document.getElementById('cntRobotLogs');
        if (cntEl) cntEl.textContent = `${logs.length} procesados`;

        const tbody = document.getElementById('robotLogTbody');
        if (tbody) {
          tbody.innerHTML = logs.map(l => {
            const isErr = String(l.estado || '').includes('Error');
            return `<tr>
              <td><code>${l.fecha}</code></td>
              <td><b>${l.archivo_original}</b></td>
              <td><span class="badge badge-info">${l.tipo_clasificado}</span></td>
              <td><code style="font-size:11px; color:#93c5fd;">${l.ruta_respaldo}</code></td>
              <td><span class="badge badge-purple">${l.canal}</span></td>
              <td><span class="badge ${isErr ? 'badge-warning' : 'badge-success'}">${l.estado}</span></td>
            </tr>`;
          }).join('') || '<tr><td colspan="6" style="text-align:center; color:var(--muted); padding:18px;">Aún no se han clasificado archivos en esta sesión. Usa el clasificador o despacha cualquier reporte arriba.</td></tr>';
        }
      } catch (err) {
        console.error('Error cargando bitácora del robot:', err);
      }
    }

    const rbForm = document.getElementById('robotUploadForm');
    if (rbForm) {
      rbForm.addEventListener('submit', async (ev) => {
        ev.preventDefault();
        const fileIn = document.getElementById('rb_file_input') || document.getElementById('rbFileInput');
        const rawCanal = ((document.getElementById('rb_auto_tg') || document.getElementById('rbUploadAccion') || {}).value || 'TELEGRAM').toUpperCase();
        const canal = rawCanal === 'SI' ? 'TELEGRAM' : (rawCanal === 'NO' ? 'SOLO_CLASIFICAR' : rawCanal);
        const chat_id = ((document.getElementById('rb_tg_chat') || document.getElementById('rb_chat_id') || {}).value || '1567561963').trim();
        const wa_phone = ((document.getElementById('rb_wa_phone') || {}).value || '3155680575').trim();
        const toast = document.getElementById('robotUploadToast') || document.getElementById('rbUploadToast');

        if (!fileIn || !fileIn.files || !fileIn.files.length) {
          if (toast) {
            toast.className = 'status-toast err';
            toast.textContent = '⚠️ Selecciona un archivo (.pdf, .xlsx, .jpg, .png) primero.';
          }
          return;
        }

        let waWin = null;
        if (canal === 'WHATSAPP' || canal === 'AMBOS') {
          waWin = window.open('about:blank', '_blank');
        }

        if (toast) {
          toast.className = 'status-toast ok';
          toast.textContent = '⏳ Clasificando archivo en Archivo_Procesado y ejecutando despacho...';
        }

        const fd = new FormData();
        fd.append('file', fileIn.files[0]);
        fd.append('canal', canal);
        fd.append('chat_id', chat_id);
        fd.append('wa_phone', wa_phone);

        try {
          const res = await fetch('/api/bot/robot_upload', { method: 'POST', body: fd });
          const data = await res.json();
          if (toast) {
            toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
            let htmlMsg = `<span>${data.ok ? '✅ ' : '❌ '}${data.message || ''}</span>`;
            if (data.wa_url) {
              htmlMsg += ` &nbsp;<a href="${data.wa_url}" target="_blank" class="btn btn-success" style="padding:3px 9px; font-size:11px; margin-left:6px;">📲 Abrir WhatsApp</a>`;
            }
            toast.innerHTML = htmlMsg;
          }
          if (data.wa_url && (canal === 'WHATSAPP' || canal === 'AMBOS')) {
            if (waWin && !waWin.closed) {
              waWin.location.href = data.wa_url;
            } else {
              window.open(data.wa_url, '_blank');
            }
          } else if (waWin && !waWin.closed) {
            waWin.close();
          }
          cargarBitacoraRobot();
        } catch (err) {
          if (waWin && !waWin.closed) waWin.close();
          if (toast) {
            toast.className = 'status-toast err';
            toast.textContent = '❌ Error: ' + err;
          }
        }
      });
    }

    // =========================================================================
    // MÓDULO 7: BOT DE AGENDA, GOOGLE CALENDAR Y BAÚL DIGITAL INTEGRADO
    // =========================================================================
    let AGENDA_DATA = null;

    function leerTokenCalendarArchivo(inputEl) {
      if (!inputEl.files || !inputEl.files.length) return;
      const reader = new FileReader();
      reader.onload = (ev) => {
        const el = document.getElementById('ag_cfg_gcal');
        if (el) el.value = ev.target.result || '';
      };
      reader.readAsText(inputEl.files[0]);
    }

    async function conectarAgendaTelegramYCalendar() {
      const tg_token = (document.getElementById('ag_cfg_token') || {}).value.trim() || '';
      const chat_id = (document.getElementById('ag_cfg_chat') || {}).value.trim() || '1567561963';
      const calendar_token_json = (document.getElementById('ag_cfg_gcal') || {}).value.trim() || '';
      const toast = document.getElementById('agConfigToast');

      toast.className = 'status-toast ok';
      toast.textContent = '⏳ Conectando Bot de Agenda Telegram + Google Calendar y sincronizando eventos...';

      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'agenda_conectar_config',
            tg_token,
            chat_id,
            calendar_token_json
          })
        });
        const data = await res.json();
        toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
        toast.textContent = (data.ok ? '✅ ' : '⚠️ ') + (data.message || '');
        if (document.getElementById('ag_chat_id') && chat_id) {
          document.getElementById('ag_chat_id').value = chat_id;
        }
        cargarAgendaWeb();
      } catch (err) {
        toast.className = 'status-toast err';
        toast.textContent = '❌ Error: ' + err;
      }
    }

    async function cargarAgendaWeb() {
      try {
        const res = await fetch('/api/bot/agenda');
        const data = await res.json();
        if (!data.ok) return;
        AGENDA_DATA = data;
        const ka = data.kpis;
        const bAg = document.getElementById('nav_badge_agenda');
        if (bAg) bAg.textContent = `${ka.total_hoy} Hoy • ${ka.total_baul || 0} Baúl`;
        const lblHoy = document.getElementById('lblFechaHoyAgenda');
        if (lblHoy) lblHoy.textContent = data.fecha_hoy;
        const gcalBadge = document.getElementById('gcalStatusBadge');
        if (gcalBadge) {
          const calStr = data.calendar_conectado ? '🟢 Calendar Conectado' : '🟡 Calendar Local';
          const tgStr = data.bot_token_configurado ? '🟢 Bot TG Activo' : '🔴 Falta Token TG';
          gcalBadge.className = (data.calendar_conectado && data.bot_token_configurado) ? 'badge badge-success' : 'badge badge-purple';
          gcalBadge.textContent = `${calStr} • ${tgStr}`;
        }
        if (data.chat_id_actual) {
          if (document.getElementById('ag_cfg_chat') && !document.getElementById('ag_cfg_chat').value) {
            document.getElementById('ag_cfg_chat').value = data.chat_id_actual;
          }
          if (document.getElementById('ag_chat_id') && !document.getElementById('ag_chat_id').value) {
            document.getElementById('ag_chat_id').value = data.chat_id_actual;
          }
        }

        const kpiEl = document.getElementById('kpiAgendaGrid');
        if (kpiEl) {
          kpiEl.innerHTML = `
            <div class="kpi-card">
              <div class="kpi-label">☀️ Actividades para Hoy (${data.fecha_hoy})</div>
              <div class="kpi-value" style="color:#60a5fa;">${ka.total_hoy} Eventos</div>
              <div class="kpi-sub">Con recordatorio automático a Telegram (10m antes)</div>
            </div>
            <div class="kpi-card purple">
              <div class="kpi-label">📅 Eventos Próximos 7 Días</div>
              <div class="kpi-value" style="color:#c4b5fd;">${ka.total_semana} Eventos</div>
              <div class="kpi-sub">Sincronizados con Google Calendar y Bot</div>
            </div>
            <div class="kpi-card success">
              <div class="kpi-label">🔁 Rutinas Diarias + Puntuales</div>
              <div class="kpi-value" style="color:#34d399;">${ka.recurrentes_diarios} Diarias • ${ka.puntuales} Punt.</div>
              <div class="kpi-sub">Auditoría, Remarketing y Reuniones</div>
            </div>
            <div class="kpi-card warning">
              <div class="kpi-label">🗄️ Elementos en Baúl Digital</div>
              <div class="kpi-value" style="color:#fde68a;">${ka.total_baul || 0} Guardados</div>
              <div class="kpi-sub">Sincronizados con <code>/baul</code> en Telegram</div>
            </div>
          `;
        }

        const tbHoy = document.getElementById('agendaHoyTbody');
        if (tbHoy) {
          tbHoy.innerHTML = (data.eventos_hoy || []).map(e => {
            const safeTit = (e.titulo || '').replace(/'/g, "\\'");
            return `<tr>
              <td><code>${e.hora}</code></td>
              <td><b>${e.titulo}</b></td>
              <td><span class="badge ${e.tipo === 'DIARIO' ? 'badge-purple' : 'badge-info'}">${e.tipo}</span></td>
              <td>${e.responsable || 'CEA'}</td>
              <td>
                <button type="button" class="btn btn-primary" style="padding:4px 8px; font-size:11px;" onclick="recordarEventoTelegramWeb('${safeTit}', '${e.fecha}', '${e.hora}', '${e.responsable || 'CEA'}')">🔔 Telegram</button>
              </td>
            </tr>`;
          }).join('') || '<tr><td colspan="5" style="text-align:center; color:var(--muted);">🌴 No tienes actividades agendadas para hoy.</td></tr>';
        }

        const tbSem = document.getElementById('agendaSemanaTbody');
        if (tbSem) {
          tbSem.innerHTML = (data.eventos_semana || []).map(e => {
            const safeTit = (e.titulo || '').replace(/'/g, "\\'");
            return `<tr>
              <td><b>${e.fecha}</b></td>
              <td><code>${e.hora}</code></td>
              <td><b>${e.titulo}</b></td>
              <td>${e.duracion_min || 60} min</td>
              <td><span class="badge ${e.tipo === 'DIARIO' ? 'badge-purple' : 'badge-info'}">${e.tipo}</span></td>
              <td>${e.responsable || 'CEA'}</td>
              <td><span class="badge badge-success">${e.estado || 'PROGRAMADO'}</span></td>
              <td>
                <div style="display:flex; gap:5px;">
                  <button type="button" class="btn btn-outline" style="padding:4px 8px; font-size:11px;" onclick="recordarEventoTelegramWeb('${safeTit}', '${e.fecha}', '${e.hora}', '${e.responsable || 'CEA'}')">🔔 Recordar TG</button>
                  <button type="button" class="btn btn-danger" style="padding:4px 8px; font-size:11px;" onclick="eliminarEventoAgendaWeb('${e.id}')">🗑️</button>
                </div>
              </td>
            </tr>`;
          }).join('') || '<tr><td colspan="8" style="text-align:center; color:var(--muted);">No hay eventos programados en los próximos 7 días.</td></tr>';
        }

        const tbBaul = document.getElementById('baulTbody');
        if (tbBaul) {
          tbBaul.innerHTML = (data.baul_items || []).map(b => `<tr>
            <td><span class="badge badge-purple">${b.categoria || 'NOTA'}</span></td>
            <td><b>${b.titulo || ''}</b></td>
            <td style="white-space:normal; max-width:420px;">${b.contenido || ''}</td>
            <td><code>${b.fecha || ''}</code></td>
            <td><span class="badge badge-info">${b.origen || 'Web'}</span></td>
            <td>
              <div style="display:flex; gap:5px;">
                <button type="button" class="btn btn-primary" style="padding:4px 8px; font-size:11px;" onclick="enviarItemBaulTelegramWeb('${b.id}')">✈️ Enviar a TG</button>
                <button type="button" class="btn btn-danger" style="padding:4px 8px; font-size:11px;" onclick="eliminarItemBaulWeb('${b.id}')">🗑️</button>
              </div>
            </td>
          </tr>`).join('') || '<tr><td colspan="6" style="text-align:center; color:var(--muted);">Tu Baúl Digital está vacío. Agrega una nota arriba o escribe <code>/baul</code> en el Bot de Telegram.</td></tr>';
        }
      } catch (err) {
        console.error('Error cargando agenda:', err);
      }
    }

    async function crearEventoAgendaWeb() {
      const titulo = document.getElementById('ag_titulo').value.trim();
      const fecha = document.getElementById('ag_fecha').value;
      const hora = document.getElementById('ag_hora').value;
      const duracion_min = document.getElementById('ag_duracion').value;
      const tipo = document.getElementById('ag_tipo').value;
      const responsable = document.getElementById('ag_responsable').value.trim();
      const chat_id = document.getElementById('ag_chat_id').value.trim();
      const toast = document.getElementById('agendaToast');

      if (!titulo) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Escribe el título o actividad del evento.';
        return;
      }
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'agenda_crear_evento',
          titulo, fecha, hora, duracion_min,
          es_diario: tipo === 'DIARIO',
          responsable, chat_id
        })
      });
      const data = await res.json();
      toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
      toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
      if (data.ok) {
        document.getElementById('ag_titulo').value = '';
        cargarAgendaWeb();
      }
    }

    async function recordarEventoTelegramWeb(titulo, fecha, hora, responsable) {
      const chat_id = (document.getElementById('ag_chat_id') || {}).value || (document.getElementById('ag_cfg_chat') || {}).value || '1567561963';
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'agenda_recordar_telegram', titulo, fecha, hora, responsable, chat_id })
      });
      const data = await res.json();
      alert((data.ok ? '✅ ' : '⚠️ ') + (data.message || ''));
    }

    async function eliminarEventoAgendaWeb(id) {
      await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'agenda_eliminar_evento', id })
      });
      cargarAgendaWeb();
    }

    async function guardarItemBaulWeb() {
      const categoria = document.getElementById('baul_cat').value;
      const titulo = document.getElementById('baul_titulo').value.trim();
      const contenido = document.getElementById('baul_contenido').value.trim();
      const chat_id = (document.getElementById('ag_cfg_chat') || {}).value || '1567561963';
      const toast = document.getElementById('baulToast');
      if (!titulo && !contenido) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Escribe el título y el contenido para guardar en el Baúl.';
        return;
      }
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'baul_guardar_item', categoria, titulo, contenido, chat_id })
      });
      const data = await res.json();
      toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
      toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
      if (data.ok) {
        document.getElementById('baul_titulo').value = '';
        document.getElementById('baul_contenido').value = '';
        cargarAgendaWeb();
      }
    }

    async function enviarItemBaulTelegramWeb(id) {
      const chat_id = (document.getElementById('ag_cfg_chat') || {}).value || '1567561963';
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'baul_enviar_telegram', id, chat_id })
      });
      const data = await res.json();
      alert((data.ok ? '✅ ' : '⚠️ ') + (data.message || ''));
    }

    async function eliminarItemBaulWeb(id) {
      await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'baul_eliminar_item', id })
      });
      cargarAgendaWeb();
    }

    // =========================================================================
    // MÓDULO 8: CRM WHATSAPP IA, ESTADÍSTICAS DE ABANDONO Y REMARKETING
    // =========================================================================
    let WA_CRM_DATA = null;

    async function cargarWhatsappCrm() {
      try {
        const res = await fetch('/api/bot/whatsapp_crm');
        const data = await res.json();
        if (!data.ok) return;
        WA_CRM_DATA = data;

        const kw = data.kpis;
        const bWa = document.getElementById('nav_badge_wa');
        if (bWa) bWa.textContent = `${kw.sin_concluir_total} Pend. (${kw.tasa_abandono_ia_pct}%)`;

        const selPlant = document.getElementById('wa_plantilla_sel');
        const txtPlant = document.getElementById('wa_plantilla_txt');
        if (selPlant && txtPlant && data.plantillas && !txtPlant.value) {
          const cod = selPlant.value || 'IA_RECUPERACION_50';
          if (data.plantillas[cod]) txtPlant.value = data.plantillas[cod].texto;
        }

        renderizarModuloWhatsapp();
      } catch (err) {
        console.error('Error cargando CRM WhatsApp IA:', err);
      }
    }

    function cambiarPlantillaRemarketing() {
      if (!WA_CRM_DATA || !WA_CRM_DATA.plantillas) return;
      const cod = document.getElementById('wa_plantilla_sel').value;
      const p = WA_CRM_DATA.plantillas[cod];
      if (p) document.getElementById('wa_plantilla_txt').value = p.texto;
    }

    async function guardarPlantillaRemarketingWeb() {
      const codigo = document.getElementById('wa_plantilla_sel').value;
      const texto = document.getElementById('wa_plantilla_txt').value.trim();
      const toast = document.getElementById('waPlantillaToast');
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'wa_guardar_plantilla', codigo, texto })
      });
      const data = await res.json();
      toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
      toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
      cargarWhatsappCrm();
    }

    function renderizarModuloWhatsapp() {
      if (!WA_CRM_DATA) return;
      const kw = WA_CRM_DATA.kpis;
      const kpiEl = document.getElementById('kpiWhatsappGrid');
      if (kpiEl) {
        kpiEl.innerHTML = `
          <div class="kpi-card">
            <div class="kpi-label">💬 Total Consultas WhatsApp IA</div>
            <div class="kpi-value">${kw.total_consultas} Prospectos</div>
            <div class="kpi-sub">Anuncios FB/IG (<code>fb.me</code>) y Chat Directo</div>
          </div>
          <div class="kpi-card warning">
            <div class="kpi-label">🟢 Atendidos por IA — Sin Concluir</div>
            <div class="kpi-value" style="color:#fde68a;">${kw.pendientes_ia} (${kw.tasa_abandono_ia_pct}%)</div>
            <div class="kpi-sub">Preguntaron, la IA respondió y quedaron ahí</div>
          </div>
          <div class="kpi-card danger">
            <div class="kpi-label">🔴 Piden Asesor + 📲 En Remarketing</div>
            <div class="kpi-value" style="color:#fca5a5;">${kw.transferidos_asesor} Asesor • ${kw.en_remarketing} RMK</div>
            <div class="kpi-sub">Potencial por cerrar: <b>${fmtCOP(kw.ingreso_potencial_pendiente)}</b></div>
          </div>
          <div class="kpi-card success">
            <div class="kpi-label">✅ Matriculados (Conversión Real)</div>
            <div class="kpi-value" style="color:#34d399;">${kw.matriculados} (${kw.tasa_conversion_pct}%)</div>
            <div class="kpi-sub">Cerrado en caja: <b>${fmtCOP(kw.ingreso_cerrado_real)}</b></div>
          </div>
        `;
      }

      const filtroEst = (document.getElementById('wa_filtro_estado') || {}).value || 'SIN_CONCLUIR';
      const q = obtenerBusquedaLimpia('searchWhatsappInput');

      const rows = (WA_CRM_DATA.leads || []).filter(l => {
        if (filtroEst === 'SIN_CONCLUIR' && (l.estado_ia === 'MATRICULADO' || l.estado_ia === 'DESCARTADO')) return false;
        if (filtroEst !== 'TODOS' && filtroEst !== 'SIN_CONCLUIR' && l.estado_ia !== filtroEst) return false;
        if (!q) return true;
        return `${l.telefono} ${l.nombre} ${l.categoria_interes} ${l.ultimo_mensaje_cliente} ${l.notas}`.toLowerCase().includes(q);
      });

      const infoEl = document.getElementById('waCountInfo');
      if (infoEl) infoEl.textContent = `Mostrando ${rows.length} prospectos en este filtro`;

      const tbody = document.getElementById('waLeadsTbody');
      if (!tbody) return;
      tbody.innerHTML = rows.map(l => {
        let badgeEst = '<span class="badge badge-warning">🟢 Responde la IA (Sin concluir)</span>';
        if (l.estado_ia === 'TRANSFERENCIA_ASESOR') {
          badgeEst = '<span class="badge badge-danger">🔴 Transferencia de IA (Asesor)</span>';
        } else if (l.estado_ia === 'REMARKETING_ENVIADO') {
          badgeEst = '<span class="badge badge-purple">📲 Remarketing Enviado</span>';
        } else if (l.estado_ia === 'MATRICULADO') {
          badgeEst = `<span class="badge badge-success">✅ MATRICULADO (${l.matricula_cruzada || 'Cerrado'})</span>`;
        } else if (l.estado_ia === 'DESCARTADO') {
          badgeEst = '<span class="badge">❄️ Descartado</span>';
        }

        const safeNombre = (l.nombre || '').replace(/'/g, "\\'");
        const safeCat = (l.categoria_interes || 'A2').replace(/'/g, "\\'");

        return `<tr>
          <td><code>+${l.telefono}</code></td>
          <td><b>${l.nombre}</b><br><span style="font-size:11px; color:var(--muted);">${l.origen || ''}</span></td>
          <td><span class="badge badge-info">${l.categoria_interes}</span></td>
          <td class="money-pos">${fmtCOP(l.valor_estimado || 0)}</td>
          <td>${badgeEst}</td>
          <td style="white-space:normal; max-width:290px; font-size:11.5px;">
            <b>Cliente:</b> "${l.ultimo_mensaje_cliente || ''}"<br>
            <span style="color:#93c5fd;"><b>IA:</b> ${l.ultima_respuesta_ia || ''}</span>
          </td>
          <td><code>${l.fecha_ultimo_contacto || l.fecha_consulta || ''}</code></td>
          <td style="text-align:center;"><span class="badge">${l.intentos_remarketing || 0} envíos</span></td>
          <td>
            <div style="display:flex; gap:5px; flex-wrap:wrap;">
              <button type="button" class="btn btn-success" style="padding:5px 9px; font-size:11px;" onclick="enviarRemarketingIndividual('${l.id}', '${l.telefono}', '${safeNombre}', '${safeCat}')">📲 Enviar Plantilla WA</button>
              <button type="button" class="btn btn-primary" style="padding:5px 7px; font-size:11px;" title="Marcar como Matriculado" onclick="cambiarEstadoLeadWeb('${l.id}', 'MATRICULADO')">✅ Cerró</button>
              <button type="button" class="btn btn-outline" style="padding:5px 7px; font-size:11px;" title="Marcar en Transferencia Asesor" onclick="cambiarEstadoLeadWeb('${l.id}', 'TRANSFERENCIA_ASESOR')">🔴</button>
            </div>
          </td>
        </tr>`;
      }).join('') || '<tr><td colspan="9" style="text-align:center; color:var(--muted); padding:20px;">No hay prospectos en este filtro.</td></tr>';
    }

    async function enviarRemarketingIndividual(leadId, telefono, nombre, categoria) {
      let plantilla = (document.getElementById('wa_plantilla_txt') || {}).value || '';
      if (!plantilla && WA_CRM_DATA && WA_CRM_DATA.plantillas) {
        plantilla = WA_CRM_DATA.plantillas.IA_RECUPERACION_50.texto;
      }
      const cleanNombre = (nombre || 'futuro conductor').replace(/\(.*\)/g, '').trim();
      const msg = plantilla
        .replace(/\{nombre\}/gi, cleanNombre)
        .replace(/\{categoria\}/gi, categoria || 'Moto A2 / Carro B1');

      const cleanTel = (telefono || '').replace(/\D+/g, '');
      window.open(`https://wa.me/${cleanTel}?text=${encodeURIComponent(msg)}`, '_blank');

      await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'wa_cambiar_estado',
          id: leadId,
          estado_ia: 'REMARKETING_ENVIADO',
          incrementar_remarketing: true
        })
      });
      cargarWhatsappCrm();
    }

    function lanzarSiguienteRemarketingPendiente() {
      if (!WA_CRM_DATA || !WA_CRM_DATA.leads) return;
      const pendiente = WA_CRM_DATA.leads.find(l => l.estado_ia === 'RESPONDE_IA_PENDIENTE' || l.estado_ia === 'TRANSFERENCIA_ASESOR');
      if (!pendiente) {
        alert('🎉 ¡Excelente! Todos los clientes pendientes de la IA ya recibieron su mensaje de remarketing.');
        return;
      }
      enviarRemarketingIndividual(pendiente.id, pendiente.telefono, pendiente.nombre, pendiente.categoria_interes);
    }

    async function registrarLeadWhatsappWeb() {
      const telefono = document.getElementById('wa_tel').value.trim();
      const nombre = document.getElementById('wa_nombre').value.trim();
      const categoria_interes = document.getElementById('wa_cat').value;
      const estado_ia = document.getElementById('wa_estado').value;
      const ultimo_mensaje_cliente = document.getElementById('wa_msg').value.trim();
      const toast = document.getElementById('waLeadToast');

      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'wa_registrar_lead',
          telefono, nombre, categoria_interes, estado_ia, ultimo_mensaje_cliente
        })
      });
      const data = await res.json();
      toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
      toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
      if (data.ok) {
        document.getElementById('wa_tel').value = '';
        document.getElementById('wa_nombre').value = '';
        document.getElementById('wa_msg').value = '';
        cargarWhatsappCrm();
      }
    }

    async function importarLoteWhatsappWeb() {
      const texto = document.getElementById('wa_lote_txt').value.trim();
      const categoria_default = document.getElementById('wa_cat').value || 'A2';
      const toast = document.getElementById('waLeadToast');
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'wa_importar_lote', texto, categoria_default })
      });
      const data = await res.json();
      toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
      toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
      if (data.ok) {
        document.getElementById('wa_lote_txt').value = '';
        cargarWhatsappCrm();
      }
    }

    async function cambiarEstadoLeadWeb(leadId, nuevoEstado) {
      await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'wa_cambiar_estado', id: leadId, estado_ia: nuevoEstado })
      });
      cargarWhatsappCrm();
    }

    // Inicializar fecha por defecto de inasistencia y agenda hoy
    (function initDefaults() {
      const hoy = new Date();
      const dd = String(hoy.getDate()).padStart(2, '0');
      const mm = String(hoy.getMonth() + 1).padStart(2, '0');
      const yyyy = hoy.getFullYear();
      const inFecha = document.getElementById('in_fecha');
      if (inFecha) inFecha.value = `${dd}/${mm}/${yyyy}`;
      const agFecha = document.getElementById('ag_fecha');
      if (agFecha) agFecha.value = `${yyyy}-${mm}-${dd}`;
    })();

    let CURRENT_USER = null;
    let EMPLEADOS_DATA = null;

    const MAPA_NOMBRES_MODULOS = {
      mod_cartera: '💰 1. Cartera',
      mod_clases: '🎓 2. Clases y Alumnos',
      mod_nomina: '👨‍🏫 3. Profesores / Nómina',
      mod_inasistencias: '🚫 4. Inasistencias',
      mod_pesv: '🔧 5. Mantenimientos PESV',
      mod_robot: '🤖 6. Robot',
      mod_agenda: '📅 7. Agenda + Baúl',
      mod_whatsapp: '💬 8. WhatsApp IA',
      mod_empleados: '👥 9. Empleados',
      mod_evaluacion: '⭐ 10. Evaluación y Progreso',
      mod_malla_teorica: '🗓️ 11. Malla Teórica 8 Días'
    };

    async function cargarSesionUsuario() {
      try {
        const res = await fetch('/api/me');
        const data = await res.json();
        if (!data.ok || !data.user) return;
        CURRENT_USER = data.user;
        const badge = document.getElementById('userSessionBadge');
        if (badge) {
          badge.innerHTML = `👤 <b>${CURRENT_USER.nombre}</b> (<code>${CURRENT_USER.username}</code> • ${CURRENT_USER.rol})`;
        }

        const modulosPermitidos = CURRENT_USER.modulos || ['mod_cartera','mod_clases','mod_nomina','mod_inasistencias','mod_pesv'];
        const esAdminTotal = CURRENT_USER.rol === 'ADMIN_TOTAL';

        // Mostrar u ocultar botones de navegación según permisos del empleado
        let primerModuloPermitido = null;
        let primerBtnPermitido = null;
        document.querySelectorAll('.mod-btn[data-mod]').forEach(btn => {
          const mId = btn.getAttribute('data-mod');
          if (esAdminTotal || modulosPermitidos.includes(mId)) {
            btn.style.display = 'flex';
            if (!primerModuloPermitido) {
              primerModuloPermitido = mId;
              primerBtnPermitido = btn;
            }
          } else {
            btn.style.display = 'none';
          }
        });

        // Ocultar botones administrativos sensibles si no es ADMIN_TOTAL
        document.querySelectorAll('.admin-only-btn').forEach(el => {
          const disp = el.classList.contains('header-dropdown-item') ? 'flex' : (el.classList.contains('header-dropdown-divider') || el.classList.contains('header-dropdown-section') ? 'block' : 'inline-flex');
          el.style.display = esAdminTotal ? disp : 'none';
        });
        document.querySelectorAll('.cartera-only-btn').forEach(el => {
          const disp = el.classList.contains('header-dropdown-item') ? 'flex' : (el.classList.contains('header-dropdown-divider') || el.classList.contains('header-dropdown-section') ? 'block' : 'inline-flex');
          el.style.display = (esAdminTotal || modulosPermitidos.includes('mod_cartera')) ? disp : 'none';
        });

        // Si el módulo activo actual no está permitido para este empleado, saltar al primero permitido
        if (!esAdminTotal && !modulosPermitidos.includes(ACTIVE_MODULE) && primerModuloPermitido) {
          cambiarModulo(primerModuloPermitido, primerBtnPermitido);
        }
      } catch (err) {
        console.error('Error verificando sesión:', err);
      }
    }

    function marcarModulosEmpleado(listaMods) {
      document.querySelectorAll('.emp-mod-chk').forEach(chk => {
        chk.checked = listaMods.includes(chk.value);
      });
    }

    function aplicarPlantillaRolEmpleado(rol) {
      if (rol === 'RECEPCIONISTA') {
        marcarModulosEmpleado(['mod_clases','mod_nomina','mod_inasistencias','mod_pesv','mod_evaluacion','mod_malla_teorica']);
      } else if (rol === 'COORDINACION') {
        marcarModulosEmpleado(['mod_clases','mod_nomina','mod_inasistencias','mod_evaluacion','mod_malla_teorica']);
      } else if (rol === 'PESV') {
        marcarModulosEmpleado(['mod_pesv']);
      } else if (rol === 'SOLO_CLASES') {
        marcarModulosEmpleado(['mod_clases','mod_nomina','mod_evaluacion','mod_malla_teorica']);
      } else if (rol === 'ADMIN_TOTAL') {
        marcarModulosEmpleado(['mod_cartera','mod_clases','mod_nomina','mod_inasistencias','mod_pesv','mod_robot','mod_agenda','mod_whatsapp','mod_empleados','mod_evaluacion','mod_malla_teorica']);
      }
    }

    async function cargarEmpleadosWeb() {
      try {
        const res = await fetch('/api/empleados');
        const data = await res.json();
        if (!data.ok) return;
        EMPLEADOS_DATA = data;
        const lista = data.empleados || [];
        const logs = data.bitacora || [];

        const kTot = document.getElementById('emp_kpi_total');
        if (kTot) kTot.textContent = lista.length;
        const kRec = document.getElementById('emp_kpi_recepcion');
        if (kRec) kRec.textContent = lista.filter(u => u.rol === 'RECEPCIONISTA' || u.rol === 'PESV').length;
        const kProf = document.getElementById('emp_kpi_profesores');
        if (kProf) kProf.textContent = lista.filter(u => (u.modulos || []).includes('mod_nomina')).length;
        const kLogs = document.getElementById('emp_kpi_logs');
        if (kLogs) kLogs.textContent = logs.length;
        const navEmp = document.getElementById('nav_badge_emp');
        if (navEmp) navEmp.textContent = `${lista.length} Usuarios`;

        const tbody = document.getElementById('empleadosTbody');
        if (tbody) {
          tbody.innerHTML = lista.map(u => {
            const modsBadges = (u.modulos || []).map(m => `<span class="badge badge-info" style="margin:2px;">${MAPA_NOMBRES_MODULOS[m] || m}</span>`).join(' ');
            const safeUser = (u.username || '').replace(/'/g, "\'");
            const safePass = (u.password || '').replace(/'/g, "\'");
            const safeNom = (u.nombre || '').replace(/'/g, "\'");
            const modsJson = JSON.stringify(u.modulos || []).replace(/"/g, '&quot;');
            return `<tr>
              <td><b><code>${u.username}</code></b></td>
              <td><code>${u.password}</code></td>
              <td><b>${u.nombre}</b></td>
              <td><span class="badge badge-purple">${u.rol}</span></td>
              <td style="white-space:normal; max-width:420px;">${modsBadges}</td>
              <td>
                <div style="display:flex; gap:6px; flex-wrap:wrap;">
                  <button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px;" onclick="cargarEmpleadoEnFormulario('${safeUser}', '${safePass}', '${safeNom}', '${u.rol}', ${modsJson})">✏️ Editar</button>
                  <button type="button" class="btn btn-success" style="padding:4px 9px; font-size:11px;" onclick="copiarCredencialesEmpleado('${safeUser}', '${safePass}', '${safeNom}')">📲 Copiar Acceso</button>
                  ${u.rol !== 'ADMIN_TOTAL' ? `<button type="button" class="btn btn-danger" style="padding:4px 9px; font-size:11px;" onclick="eliminarEmpleadoWeb('${safeUser}')">🗑️</button>` : ''}
                </div>
              </td>
            </tr>`;
          }).join('');
        }

        const logTbody = document.getElementById('bitacoraEmpleadosTbody');
        if (logTbody) {
          logTbody.innerHTML = logs.map(l => `<tr>
            <td><code>${l.fecha}</code></td>
            <td><b><code>${l.username}</code></b></td>
            <td>${l.nombre}</td>
            <td><span class="badge">${l.rol}</span></td>
            <td><span class="badge badge-info">${l.accion}</span></td>
            <td style="white-space:normal;">${l.detalle}</td>
          </tr>`).join('') || '<tr><td colspan="6" style="text-align:center; color:var(--muted); padding:16px;">Aún no hay acciones registradas en la bitácora.</td></tr>';
        }
      } catch (err) {
        console.error('Error cargando empleados:', err);
      }
    }

    function cargarEmpleadoEnFormulario(username, password, nombre, rol, modulos) {
      document.getElementById('emp_user').value = username;
      document.getElementById('emp_pass').value = password;
      document.getElementById('emp_nombre').value = nombre;
      document.getElementById('emp_rol').value = rol || 'RECEPCIONISTA';
      marcarModulosEmpleado(modulos || []);
    }

    function copiarCredencialesEmpleado(username, password, nombre) {
      const txt = `🔐 *ACCESO PLATAFORMA ADMINISTRATIVA — CEA AUTO ORIENTE*\n👤 *Empleado(a):* ${nombre}\n🌐 *Enlace:* ${window.location.origin}\n🆔 *Usuario:* ${username}\n🔑 *Contraseña:* ${password}`;
      navigator.clipboard.writeText(txt).then(() => {
        alert('✅ Credenciales copiadas al portapapeles listas para pegar en WhatsApp o Telegram.');
      }).catch(() => {
        prompt('Copia las credenciales:', txt);
      });
    }

    async function guardarEmpleadoWeb() {
      const username = document.getElementById('emp_user').value.trim();
      const password = document.getElementById('emp_pass').value.trim();
      const nombre = document.getElementById('emp_nombre').value.trim();
      const rol = document.getElementById('emp_rol').value;
      const modulos = [];
      document.querySelectorAll('.emp-mod-chk:checked').forEach(chk => modulos.push(chk.value));
      const toast = document.getElementById('empToast');

      if (!username || !password || !nombre) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Completa el Usuario, Contraseña y Nombre del empleado(a).';
        return;
      }
      if (!modulos.length) {
        toast.className = 'status-toast err';
        toast.textContent = '⚠️ Selecciona al menos un módulo permitido.';
        return;
      }

      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'empleado_guardar',
          username, password, nombre, rol, modulos
        })
      });
      const data = await res.json();
      toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
      toast.textContent = (data.ok ? '✅ ' : '❌ ') + (data.message || '');
      if (data.ok) {
        cargarEmpleadosWeb();
      }
    }

    async function eliminarEmpleadoWeb(username) {
      if (!confirm(`¿Seguro que deseas eliminar la cuenta '${username}'?`)) return;
      const res = await fetch('/api/bot/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'empleado_eliminar', username })
      });
      const data = await res.json();
      if (data.ok) cargarEmpleadosWeb();
      else alert(data.message || 'No se pudo eliminar');
    }

    // =========================================================================
    // MÓDULO 10: EVALUACIÓN DOCENTE (GOOGLE FORM) Y PROGRESO PEDAGÓGICO ALUMNOS
    // =========================================================================
    let EVAL_PED_DATA = null;
    let PED_FILTRO_ALUMNOS = 'EN_CURSO';
    let PED_ALUMNO_SELECCIONADO = null; // { documento, nombre, categoria }
    let PED_NIVEL_SEL = 'AVANZA_BIEN';
    let PED_RECS_SEL = new Set();
    let PED_FORTS_SEL = new Set();
    let _EVAL_FETCH_INFLIGHT = null;

    document.addEventListener('click', (ev) => {
      if (!ev.target.closest || !ev.target.closest('.obs-dd-wrap')) {
        document.querySelectorAll('.obs-dd-menu.open').forEach(m => m.classList.remove('open'));
      }
    });

    function _escHtmlEval(txt) {
      return String(txt || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    }

    function cambiarSubTabEvaluacion(subTab, btnEl) {
      const pProg = document.getElementById('subTabPedProgreso');
      const pDoc = document.getElementById('subTabPedDocentes');
      const bProg = document.getElementById('btnSubTabPedProgreso');
      const bDoc = document.getElementById('btnSubTabPedDocentes');
      if (pProg) pProg.style.display = subTab === 'progreso' ? 'block' : 'none';
      if (pDoc) pDoc.style.display = subTab === 'docentes' ? 'block' : 'none';
      if (bProg) bProg.classList.toggle('active', subTab === 'progreso');
      if (bDoc) bDoc.classList.toggle('active', subTab === 'docentes');
      if (!EVAL_PED_DATA) cargarEvaluacionPedagogica(false);
    }

    function obtenerUrlFormularioEvaluacion(nombreAlumno = '', instructor = '', modalidad = '') {
      const base = `${window.location.origin}/evaluar`;
      const qs = new URLSearchParams();
      if (modalidad) qs.set('m', modalidad);
      if (nombreAlumno) qs.set('a', nombreAlumno);
      if (instructor) qs.set('i', instructor);
      const qStr = qs.toString();
      return qStr ? `${base}?${qStr}` : base;
    }

    async function copiarLinkEvaluacionDocente(modalidad = '', nombreAlumno = '') {
      const instSel = nombreAlumno ? ((document.getElementById('pedObsInstructor') || {}).value || '').trim() : '';
      const modFin = modalidad || (nombreAlumno ? 'PRACTICA' : '');
      const url = obtenerUrlFormularioEvaluacion(nombreAlumno, instSel, modFin);
      const toast = document.getElementById('evalGlobalToast');
      const etq = nombreAlumno ? `personalizado para ${nombreAlumno} ` : (modalidad === 'PRACTICA' ? 'de Práctica ' : (modalidad === 'TEORIA' ? 'de Teoría ' : (modalidad === 'TALLER' ? 'de Taller ' : '')));
      try {
        await navigator.clipboard.writeText(url);
        if (toast) {
          toast.className = 'status-toast ok';
          toast.textContent = `🔗 Link ${etq}copiado al portapapeles (${url}). ¡Pégalo directo en tu WhatsApp con Ctrl+V!`;
        }
      } catch (_) {
        prompt('Copia este link de calificación:', url);
      }
    }

    async function copiarMensajeLinkEvaluacion(nombreAlumno = '', modalidad = '') {
      const instSel = ((document.getElementById('pedObsInstructor') || {}).value || '').trim();
      const modDef = modalidad || (nombreAlumno ? 'PRACTICA' : '');
      const url = obtenerUrlFormularioEvaluacion(nombreAlumno, instSel, modDef);
      const saludo = nombreAlumno ? `Hola ${nombreAlumno}` : 'Hola';
      const msg = `${saludo}, gracias por tu clase de hoy en CEA Auto Oriente. Por favor califica a tu instructor en 30 segundos en este enlace oficial: ${url}`;
      const toast = document.getElementById('evalGlobalToast');
      try {
        await navigator.clipboard.writeText(msg);
        if (toast) {
          toast.className = 'status-toast ok';
          toast.textContent = `📋 Mensaje + Link ${nombreAlumno ? 'personalizado para ' + nombreAlumno + ' ' : ''}copiado. Ve a tu pestaña de WhatsApp Business ya abierta y pega con Ctrl+V.`;
        }
      } catch (_) {
        prompt('Copia este mensaje para pegar en WhatsApp:', msg);
      }
    }

    function compartirLinkEvaluacionWhatsApp(nombreAlumno = '', modalidad = '') {
      // Para evitar la pantalla intermedia de api.whatsapp.com, copia el mensaje listo al portapapeles
      copiarMensajeLinkEvaluacion(nombreAlumno, modalidad);
    }

    async function cargarEvaluacionPedagogica(forzar = false) {
      if (!forzar && _EVAL_FETCH_INFLIGHT) return _EVAL_FETCH_INFLIGHT;
      const badge = document.getElementById('evalStatusBadge');
      if (badge) badge.textContent = '⏳ Sincronizando...';

      const tarea = (async () => {
        try {
          const res = await fetch('/api/bot/evaluacion_pedagogica?forzar=' + (forzar ? '1' : '0'));
          const data = await res.json();
          if (!data || !data.ok) return;
          EVAL_PED_DATA = data;

          const ev = data.evaluacion_docente || {};
          const kp = data.kpis_pedagogicos || {};
          const kev = ev.kpis || {};

          if (badge) {
            if (ev.conectado_en_vivo) {
              badge.className = 'badge badge-success';
              badge.textContent = `🟢 En vivo (${kev.total_respuestas || 0} eval.)`;
            } else {
              badge.className = 'badge badge-warning';
              badge.textContent = `🟡 Respaldo (${kev.total_respuestas || 0} eval.)`;
            }
          }
          const navEv = document.getElementById('nav_badge_eval');
          if (navEv) navEv.textContent = `⭐ ${kev.promedio_global || 0}`;

          // Actualizar enlaces del formulario automático (/evaluar) y hoja
          const urlTxt = document.getElementById('evalFormUrlText');
          const urlOpen = document.getElementById('evalFormOpenLink');
          const shOpen = document.getElementById('evalSheetOpenLink');
          const autoUrl = obtenerUrlFormularioEvaluacion();
          if (urlTxt) urlTxt.textContent = autoUrl;
          if (urlOpen) urlOpen.href = autoUrl;
          if (shOpen && ev.sheet_url) shOpen.href = ev.sheet_url;

          // KPIs Pedagógicos
          const setTxt = (id, v) => { const el = document.getElementById(id); if (el) el.textContent = v; };
          setTxt('ped_kpi_alumnos', kp.total_alumnos_seguimiento || 0);
          setTxt('ped_kpi_refuerzos', kp.alumnos_con_refuerzo || 0);
          setTxt('ped_kpi_obs', kp.total_observaciones || 0);
          setTxt('ped_kpi_superados', kp.refuerzos_superados || 0);

          // KPIs Evaluación Docente
          setTxt('ev_kpi_total', kev.total_respuestas || 0);
          setTxt('ev_kpi_promedio', `${Number(kev.promedio_global || 0).toFixed(2)} / 5`);
          setTxt('ev_kpi_excelencia', `${kev.pct_excelencia || 0}%`);
          setTxt('ev_kpi_alertas', kev.total_alertas || 0);

          renderizarListaAlumnosPedagogia();
          renderizarObsRecientesPedagogia();
          renderizarDirectorioInstructoresEval();
          actualizarVistaEvaluacionPorPeriodo();

          // Re-seleccionar alumno activo si existía para refrescar su ficha (priorizando EN_CURSO)
          if (PED_ALUMNO_SELECCIONADO) {
            const match = (data.alumnos_progreso || []).find(a =>
              (PED_ALUMNO_SELECCIONADO.documento && a.documento === PED_ALUMNO_SELECCIONADO.documento && a.categoria === PED_ALUMNO_SELECCIONADO.categoria)
              || (a.nombre === PED_ALUMNO_SELECCIONADO.nombre && a.categoria === PED_ALUMNO_SELECCIONADO.categoria)
            );
            if (match) renderizarFichaAlumnoPedagogia(match, false);
          } else {
            const primeroActivo = (data.alumnos_progreso || []).find(a => a.estado_curso !== 'FINALIZADO') || (data.alumnos_progreso || [])[0];
            if (primeroActivo) renderizarFichaAlumnoPedagogia(primeroActivo, true);
          }
        } catch (err) {
          console.error('Error cargando Evaluación y Progreso:', err);
          if (badge) {
            badge.className = 'badge badge-danger';
            badge.textContent = '❌ Error cargando';
          }
        } finally {
          _EVAL_FETCH_INFLIGHT = null;
        }
      })();
      if (!forzar) _EVAL_FETCH_INFLIGHT = tarea;
      return tarea;
    }

    function cambiarFiltroAlumnosPed(filtro, btnEl) {
      PED_FILTRO_ALUMNOS = filtro;
      document.querySelectorAll('.ped-filtro-btn').forEach(b => {
        b.style.background = '';
        b.style.color = b.getAttribute('data-f') === 'CON_REFUERZO' ? '#fde68a' : '';
      });
      if (btnEl) {
        btnEl.style.background = 'rgba(59,130,246,0.25)';
        btnEl.style.color = '#fff';
      }
      renderizarListaAlumnosPedagogia();
    }

    function renderizarListaAlumnosPedagogia() {
      const cont = document.getElementById('pedListaAlumnos');
      const cntEl = document.getElementById('pedListaCountBadge');
      if (!cont || !EVAL_PED_DATA) return;
      const q = ((document.getElementById('pedSearchAlumno') || {}).value || '').trim().toLowerCase();
      const todos = EVAL_PED_DATA.alumnos_progreso || [];
      const filtrados = todos.filter(a => {
        if (PED_FILTRO_ALUMNOS === 'CON_REFUERZO' && !a.tiene_refuerzo_pendiente) return false;
        if (PED_FILTRO_ALUMNOS === 'EN_CURSO' && a.estado_curso === 'FINALIZADO') return false;
        if (PED_FILTRO_ALUMNOS === 'FINALIZADOS' && a.estado_curso !== 'FINALIZADO') return false;
        if (!q) return true;
        return `${a.nombre} ${a.documento} ${a.categoria} ${(a.recomendaciones_pendientes || []).map(x => x.tema).join(' ')}`.toLowerCase().includes(q);
      });
      if (cntEl) cntEl.textContent = filtrados.length;

      cont.innerHTML = filtrados.slice(0, 160).map((a, i) => {
        const isSel = PED_ALUMNO_SELECCIONADO
          && PED_ALUMNO_SELECCIONADO.nombre === a.nombre
          && PED_ALUMNO_SELECCIONADO.categoria === a.categoria;
        const recsHtml = (a.recomendaciones_pendientes || []).slice(0, 2).map(rc =>
          `<span class="badge badge-warning" style="font-size:10px; padding:2px 6px;">${_escHtmlEval(rc.tema)}${rc.veces > 1 ? ' ×' + rc.veces : ''}</span>`
        ).join(' ');
        const extraRec = (a.recomendaciones_pendientes || []).length > 2
          ? `<span style="font-size:10px; color:#fde68a;">+${a.recomendaciones_pendientes.length - 2} más</span>` : '';
        const safeKey = encodeURIComponent(JSON.stringify({ documento: a.documento, nombre: a.nombre, categoria: a.categoria }));
        return `<div class="progreso-al-item ${isSel ? 'active' : ''}" onclick="seleccionarAlumnoPedagogia('${safeKey}')">
          <div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">
            <b style="font-size:12.5px; color:#f8fafc;">${_escHtmlEval(a.nombre || a.documento)}</b>
            <span class="badge badge-info" style="font-size:10.5px;">${_escHtmlEval(a.categoria)}</span>
          </div>
          <div style="display:flex; justify-content:space-between; align-items:center; margin-top:4px; font-size:11px; color:#94a3b8;">
            <span>CC ${_escHtmlEval(a.documento || 'S/D')}</span>
            <span style="color:${a.porcentaje >= 100 ? '#34d399' : '#7dd3fc'}; font-weight:700;">${a.clases_completadas}/${a.total_requerido} cl. (${a.porcentaje}%)</span>
          </div>
          <div class="progress-bar-wrap" style="width:100%; height:6px; margin:5px 0 0 0;">
            <div class="progress-bar-fill" style="width:${a.porcentaje}%;"></div>
          </div>
          ${recsHtml ? `<div style="display:flex; flex-wrap:wrap; gap:4px; margin-top:6px;">${recsHtml} ${extraRec}</div>` : ''}
        </div>`;
      }).join('') || '<div style="text-align:center; padding:20px; color:var(--muted); font-size:12px;">No hay alumnos que coincidan con este filtro.</div>';
    }

    function seleccionarAlumnoPedagogia(encodedKey) {
      if (!EVAL_PED_DATA) return;
      try {
        const key = JSON.parse(decodeURIComponent(encodedKey));
        const match = (EVAL_PED_DATA.alumnos_progreso || []).find(a =>
          (key.documento && a.documento === key.documento && a.categoria === key.categoria)
          || (a.nombre === key.nombre && a.categoria === key.categoria)
        );
        if (match) {
          renderizarFichaAlumnoPedagogia(match, true);
          renderizarListaAlumnosPedagogia();
        }
      } catch (e) { console.error(e); }
    }

    function renderizarFichaAlumnoPedagogia(alumno, resetSeleccion = true) {
      const panel = document.getElementById('pedFichaAlumnoPanel');
      if (!panel || !alumno || !EVAL_PED_DATA) return;
      PED_ALUMNO_SELECCIONADO = { documento: alumno.documento, nombre: alumno.nombre, categoria: alumno.categoria };

      if (resetSeleccion) {
        PED_NIVEL_SEL = 'AVANZA_BIEN';
        PED_RECS_SEL = new Set();
        PED_FORTS_SEL = new Set();
      }

      const catg = EVAL_PED_DATA.catalogos || {};
      const listaRecs = alumno.es_moto ? (catg.recomendaciones_moto || []) : (catg.recomendaciones_carro || []);
      const listaForts = catg.fortalezas || [];
      const listaNiveles = catg.niveles || [];
      const sig = alumno.siguiente_clase || {};

      // Opciones de instructores: SOLO los instructores ACTIVOS del directorio (incluye nuevos y excluye retirados)
      const instActivos = Array.isArray(EVAL_PED_DATA.instructores_activos) && EVAL_PED_DATA.instructores_activos.length
        ? EVAL_PED_DATA.instructores_activos
        : ((BOT_DATA && BOT_DATA.nomina && Array.isArray(BOT_DATA.nomina.instructores_disponibles)) ? BOT_DATA.nomina.instructores_disponibles : []);
      const instOpts = instActivos.map(i => `<option value="${_escHtmlEval(i)}">${_escHtmlEval(i)}</option>`).join('');

      const pendientesHtml = (alumno.recomendaciones_pendientes || []).length
        ? `<div style="background:rgba(245,158,11,0.12); border:1px solid #f59e0b; border-radius:10px; padding:11px 13px; margin-bottom:14px;">
            <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap; margin-bottom:7px;">
              <b style="color:#fde68a; font-size:12.5px;">⚠️ Enfoque / Repasos Pendientes de Clases Anteriores (Integrar sin descuidar el objetivo del día)</b>
              <button type="button" class="btn btn-success" style="padding:4px 9px; font-size:11px;" onclick="marcarRefuerzoSuperadoWeb('', '${_escHtmlEval(alumno.documento)}', '${_escHtmlEval(alumno.nombre).replace(/'/g, "\\'")}', '${_escHtmlEval(alumno.categoria)}')">✅ Marcar Todo Superado</button>
            </div>
            <div style="display:flex; flex-wrap:wrap; gap:6px;">
              ${alumno.recomendaciones_pendientes.map(r => `<span class="badge badge-warning" style="font-size:12px; padding:5px 10px;">${_escHtmlEval(r.tema)}${r.veces > 1 ? ' (repetido ' + r.veces + ' veces)' : ''}</span>`).join('')}
            </div>
          </div>`
        : `<div style="background:rgba(16,185,129,0.10); border:1px solid rgba(16,185,129,0.4); border-radius:10px; padding:9px 13px; margin-bottom:14px; font-size:12px; color:#6ee7b7;">
            ✅ Este alumno no tiene repasos pendientes de clases anteriores. Puede avanzar con el tema oficial programado.
          </div>`;

      const histHtml = (alumno.historial_observaciones || []).length
        ? alumno.historial_observaciones.map(h => {
            const lvlMap = {
              AVANZA_BIEN: '<span class="badge badge-success">🟢 Avanza bien</span>',
              REFORZAR: '<span class="badge badge-warning">🟡 Reforzar</span>',
              PRIORITARIO: '<span class="badge badge-danger">🔴 Repaso prioritario</span>',
            };
            const isPend = h.estado_refuerzo === 'PENDIENTE';
            return `<div style="padding:9px 11px; border-radius:8px; background:#09101d; border:1px solid #1e2d4a; display:flex; justify-content:space-between; align-items:flex-start; gap:8px; flex-wrap:wrap;">
              <div style="flex:1; min-width:220px;">
                <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap; margin-bottom:4px;">
                  <span style="font-size:11.5px; color:#93c5fd; font-weight:700;">📅 ${_escHtmlEval(h.fecha || h.timestamp)}</span>
                  ${h.clase_num ? `<span class="badge badge-info">Clase #${_escHtmlEval(h.clase_num)}</span>` : ''}
                  ${lvlMap[h.nivel_avance] || ''}
                  <span style="font-size:11px; color:#94a3b8;">👨‍🏫 ${_escHtmlEval(h.instructor)}</span>
                </div>
                <div style="font-size:12px; color:#e2e8f0;">
                  <b>Recomendaciones:</b> ${(h.recomendaciones || []).map(x => _escHtmlEval(x)).join(' • ') || '—'}
                </div>
                ${(h.fortalezas || []).length ? `<div style="font-size:11px; color:#6ee7b7; margin-top:2px;"><b>Fortalezas:</b> ${h.fortalezas.map(x => _escHtmlEval(x)).join(' • ')}</div>` : ''}
              </div>
              <div>
                ${isPend
                  ? `<button type="button" class="btn btn-outline" style="padding:4px 8px; font-size:11px; border-color:#10b981; color:#6ee7b7;" onclick="marcarRefuerzoSuperadoWeb('${_escHtmlEval(h.id_obs)}', '', '', '')">✅ Ya superado</button>`
                  : `<span class="badge badge-success">✅ Superado</span>`}
              </div>
            </div>`;
          }).join('')
        : '<div style="font-size:12px; color:var(--muted); text-align:center; padding:12px;">Aún no hay observaciones registradas para este alumno.</div>';

      panel.innerHTML = `
        <!-- Encabezado Progreso del Alumno -->
        <div style="display:flex; justify-content:space-between; align-items:flex-start; gap:10px; flex-wrap:wrap; border-bottom:1px solid #1e2d4a; padding-bottom:12px; margin-bottom:12px;">
          <div>
            <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
              <h3 style="margin:0; font-size:16px; color:#fff;">${_escHtmlEval(alumno.nombre)}</h3>
              <span class="badge badge-info">${_escHtmlEval(alumno.categoria)} ${alumno.es_moto ? '🏍️ Moto' : '🚗 Carro'}</span>
              <span class="badge ${alumno.estado_curso === 'FINALIZADO' ? 'badge-success' : 'badge-purple'}">${_escHtmlEval(alumno.estado_curso)}</span>
            </div>
            <div style="font-size:12px; color:#94a3b8; margin-top:4px;">
              Cédula: <code>${_escHtmlEval(alumno.documento || 'S/D')}</code> &nbsp;•&nbsp;
              Progreso Práctico: <b style="color:#7dd3fc;">${alumno.clases_completadas} / ${alumno.total_requerido} clases (${alumno.porcentaje}%)</b>
            </div>
          </div>
          <div style="display:flex; gap:6px; flex-wrap:wrap;">
            <button type="button" class="btn btn-success" style="padding:6px 11px; font-size:11.5px; font-weight:700;" title="Copia el mensaje con el link pre-llenado para pegar directo en tu WhatsApp ya abierto (Ctrl+V)" onclick="copiarMensajeLinkEvaluacion('${_escHtmlEval(alumno.nombre).replace(/'/g, "\\'")}', 'PRACTICA')">📋 Copiar Mensaje + Link (Alumno)</button>
            <button type="button" class="btn btn-outline" style="padding:6px 10px; font-size:11.5px; border-color:#38bdf8; color:#bae6fd;" title="Copia solo el link personalizado del alumno" onclick="copiarLinkEvaluacionDocente('PRACTICA', '${_escHtmlEval(alumno.nombre).replace(/'/g, "\\'")}')">🔗 Solo Link</button>
          </div>
        </div>

        <!-- Objetivo Oficial de la Próxima Clase -->
        <div style="background:linear-gradient(135deg, rgba(37,99,235,0.18), rgba(14,165,233,0.12)); border:1px solid #38bdf8; border-radius:10px; padding:11px 14px; margin-bottom:12px;">
          <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;">
            <b style="color:#bae6fd; font-size:12.5px;">🎯 Objetivo Oficial Próxima Clase (Clase #${sig.siguiente_num || 1} • ${(sig.etapa || 'vía').toUpperCase()})</b>
            ${sig.codigo_formato ? `<span class="badge badge-info" style="font-size:10.5px;">${_escHtmlEval(sig.codigo_formato)}</span>` : ''}
          </div>
          <div style="font-size:12.5px; color:#f1f5f9; margin-top:5px; line-height:1.45;">
            ${_escHtmlEval(sig.tema || 'Tema oficial del programa')}
          </div>
        </div>

        <!-- Alertas de Refuerzos Pendientes -->
        ${pendientesHtml}

        <!-- Registro Rápido de Observación SIN ESCRIBIR (Listas Desplegables Ordenadas) -->
        <div style="background:#09101d; border:1px solid #283a5e; border-radius:10px; padding:14px; margin-bottom:14px;">
          <div style="font-size:13px; font-weight:800; color:#fff; margin-bottom:10px;">
            ⚡ Registrar Observación de la Clase (Solo Seleccionar — Sin Escribir)
          </div>
          <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(190px, 1fr)); gap:10px; margin-bottom:12px;">
            <div>
              <label class="field-label">👨‍🏫 Instructor que dicta la clase</label>
              <select id="pedObsInstructor">
                <option value="">— Seleccionar instructor —</option>
                ${instOpts}
              </select>
            </div>
            <div>
              <label class="field-label">🔢 Número de Clase</label>
              <input type="number" id="pedObsClaseNum" min="1" max="40" value="${Math.max(1, Number(sig.siguiente_num || 1))}" />
            </div>
          </div>

          <div style="margin-bottom:12px;">
            <label class="field-label">1. ¿Cómo avanzó el alumno en esta clase?</label>
            <div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:5px;">
              ${listaNiveles.map(n => `
                <button type="button" class="nivel-btn ${PED_NIVEL_SEL === n.id ? 'selected-' + n.color : ''}" onclick="seleccionarNivelPed('${n.id}', '${n.color}', this)">
                  ${_escHtmlEval(n.label)}
                </button>
              `).join('')}
            </div>
          </div>

          <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(250px, 1fr)); gap:12px; margin-bottom:14px;">
            <div>
              <label class="field-label">2. Recomendaciones / Temas a repasar próxima clase:</label>
              <div class="obs-dd-wrap">
                <button type="button" class="obs-dd-btn" id="pedRecsDdBtn" onclick="toggleObsDropdown('pedRecsDdMenu', event)">
                  <span id="pedRecsDdLabel">📋 Seleccionar recomendaciones (0)</span>
                  <span style="opacity:0.8;">▾</span>
                </button>
                <div class="obs-dd-menu" id="pedRecsDdMenu" onclick="event.stopPropagation()">
                  ${listaRecs.map(rc => `
                    <label class="obs-dd-item">
                      <input type="checkbox" class="ped-rec-chk" value="${_escHtmlEval(rc)}" ${PED_RECS_SEL.has(rc) ? 'checked' : ''} onchange="onToggleRecChkPed(this)" />
                      <span>${_escHtmlEval(rc)}</span>
                    </label>
                  `).join('')}
                  <div style="display:flex; justify-content:flex-end; border-top:1px solid #1e2d4a; padding-top:6px; margin-top:4px;">
                    <button type="button" class="btn btn-primary" style="padding:4px 12px; font-size:11.5px;" onclick="document.getElementById('pedRecsDdMenu').classList.remove('open')">✅ Listo</button>
                  </div>
                </div>
              </div>
              <div class="obs-dd-sel-bar" id="pedRecsSelBar"></div>
            </div>

            <div>
              <label class="field-label">3. Fortalezas observadas (opcional):</label>
              <div class="obs-dd-wrap">
                <button type="button" class="obs-dd-btn" id="pedFortsDdBtn" onclick="toggleObsDropdown('pedFortsDdMenu', event)">
                  <span id="pedFortsDdLabel">👍 Seleccionar fortalezas (0)</span>
                  <span style="opacity:0.8;">▾</span>
                </button>
                <div class="obs-dd-menu" id="pedFortsDdMenu" onclick="event.stopPropagation()">
                  ${listaForts.map(ft => `
                    <label class="obs-dd-item">
                      <input type="checkbox" class="ped-fort-chk" value="${_escHtmlEval(ft)}" ${PED_FORTS_SEL.has(ft) ? 'checked' : ''} onchange="onToggleFortChkPed(this)" />
                      <span>${_escHtmlEval(ft)}</span>
                    </label>
                  `).join('')}
                  <div style="display:flex; justify-content:flex-end; border-top:1px solid #1e2d4a; padding-top:6px; margin-top:4px;">
                    <button type="button" class="btn btn-primary" style="padding:4px 12px; font-size:11.5px;" onclick="document.getElementById('pedFortsDdMenu').classList.remove('open')">✅ Listo</button>
                  </div>
                </div>
              </div>
              <div class="obs-dd-sel-bar" id="pedFortsSelBar"></div>
            </div>
          </div>

          <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
            <button type="button" class="btn btn-primary" id="btnGuardarObsPed" style="padding:9px 18px; font-weight:700;" onclick="guardarObservacionPedagogicaWeb()">💾 Guardar Observación (Sin Escribir)</button>
            <span id="pedObsSaveToast" style="font-size:12px; color:#93c5fd;"></span>
          </div>
        </div>

        <!-- Historial Pedagógico del Alumno -->
        <div>
          <div style="font-size:12.5px; font-weight:700; color:#cbd5e1; margin-bottom:8px;">📜 Historial de Observaciones de ${_escHtmlEval(alumno.nombre)}</div>
          <div style="display:flex; flex-direction:column; gap:7px; max-height:240px; overflow-y:auto;">
            ${histHtml}
          </div>
        </div>
      `;
      renderizarResumenSeleccionObsPed();
    }

    function toggleObsDropdown(menuId, ev) {
      if (ev) ev.stopPropagation();
      document.querySelectorAll('.obs-dd-menu.open').forEach(m => {
        if (m.id !== menuId) m.classList.remove('open');
      });
      const el = document.getElementById(menuId);
      if (el) el.classList.toggle('open');
    }

    function renderizarResumenSeleccionObsPed() {
      const lblRec = document.getElementById('pedRecsDdLabel');
      const barRec = document.getElementById('pedRecsSelBar');
      const arrRec = Array.from(PED_RECS_SEL);
      if (lblRec) lblRec.textContent = arrRec.length ? `📋 ${arrRec.length} tema(s) seleccionado(s)` : '📋 Seleccionar recomendaciones (0)';
      if (barRec) {
        barRec.innerHTML = arrRec.map(v => `<span class="badge badge-warning" style="display:inline-flex; align-items:center; gap:5px; font-size:11px; padding:3px 8px;">${_escHtmlEval(v)} <button type="button" onclick="quitarRecSelPed('${_escHtmlEval(v).replace(/'/g, "\\'")}')" style="background:none; border:none; color:#fef3c7; cursor:pointer; font-weight:800; padding:0;">✖</button></span>`).join('');
      }
      const lblFort = document.getElementById('pedFortsDdLabel');
      const barFort = document.getElementById('pedFortsSelBar');
      const arrFort = Array.from(PED_FORTS_SEL);
      if (lblFort) lblFort.textContent = arrFort.length ? `👍 ${arrFort.length} fortaleza(s) seleccionada(s)` : '👍 Seleccionar fortalezas (0)';
      if (barFort) {
        barFort.innerHTML = arrFort.map(v => `<span class="badge badge-success" style="display:inline-flex; align-items:center; gap:5px; font-size:11px; padding:3px 8px;">${_escHtmlEval(v)} <button type="button" onclick="quitarFortSelPed('${_escHtmlEval(v).replace(/'/g, "\\'")}')" style="background:none; border:none; color:#d1fae5; cursor:pointer; font-weight:800; padding:0;">✖</button></span>`).join('');
      }
    }

    function onToggleRecChkPed(chkEl) {
      const val = chkEl.value || '';
      if (!val) return;
      if (val.includes('Sin pendientes')) {
        if (chkEl.checked) {
          PED_RECS_SEL.clear();
          PED_RECS_SEL.add(val);
          document.querySelectorAll('#pedRecsDdMenu .ped-rec-chk').forEach(c => { c.checked = (c.value === val); });
        } else {
          PED_RECS_SEL.delete(val);
        }
      } else {
        Array.from(PED_RECS_SEL).forEach(x => { if (x.includes('Sin pendientes')) PED_RECS_SEL.delete(x); });
        document.querySelectorAll('#pedRecsDdMenu .ped-rec-chk').forEach(c => { if (c.value.includes('Sin pendientes')) c.checked = false; });
        if (chkEl.checked) PED_RECS_SEL.add(val);
        else PED_RECS_SEL.delete(val);
      }
      renderizarResumenSeleccionObsPed();
    }

    function quitarRecSelPed(val) {
      PED_RECS_SEL.delete(val);
      document.querySelectorAll('#pedRecsDdMenu .ped-rec-chk').forEach(c => { if (c.value === val) c.checked = false; });
      renderizarResumenSeleccionObsPed();
    }

    function onToggleFortChkPed(chkEl) {
      const val = chkEl.value || '';
      if (!val) return;
      if (chkEl.checked) PED_FORTS_SEL.add(val);
      else PED_FORTS_SEL.delete(val);
      renderizarResumenSeleccionObsPed();
    }

    function quitarFortSelPed(val) {
      PED_FORTS_SEL.delete(val);
      document.querySelectorAll('#pedFortsDdMenu .ped-fort-chk').forEach(c => { if (c.value === val) c.checked = false; });
      renderizarResumenSeleccionObsPed();
    }

    function seleccionarNivelPed(nivelId, color, btnEl) {
      PED_NIVEL_SEL = nivelId;
      document.querySelectorAll('#pedFichaAlumnoPanel .nivel-btn').forEach(b => {
        b.classList.remove('selected-success', 'selected-warning', 'selected-danger');
      });
      if (btnEl) btnEl.classList.add('selected-' + color);
    }

    async function guardarObservacionPedagogicaWeb() {
      if (!PED_ALUMNO_SELECCIONADO) return;
      const inst = ((document.getElementById('pedObsInstructor') || {}).value || '').trim()
        || (CURRENT_USER && CURRENT_USER.nombre ? CURRENT_USER.nombre : 'INSTRUCTOR CEA');
      const claseNum = ((document.getElementById('pedObsClaseNum') || {}).value || '').trim();
      const btn = document.getElementById('btnGuardarObsPed');
      const toast = document.getElementById('pedObsSaveToast');
      if (btn) btn.disabled = true;
      if (toast) toast.textContent = '⏳ Guardando observación en Google Sheets...';
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'guardar_observacion_pedagogica',
            documento: PED_ALUMNO_SELECCIONADO.documento,
            nombre_alumno: PED_ALUMNO_SELECCIONADO.nombre,
            categoria: PED_ALUMNO_SELECCIONADO.categoria,
            clase_num: claseNum,
            instructor: inst,
            nivel_avance: PED_NIVEL_SEL,
            recomendaciones: Array.from(PED_RECS_SEL),
            fortalezas: Array.from(PED_FORTS_SEL),
          })
        });
        const data = await res.json();
        if (toast) toast.textContent = data.message || (data.ok ? '✅ Guardado.' : '❌ Error');
        if (data.ok) {
          PED_RECS_SEL.clear();
          PED_FORTS_SEL.clear();
          await cargarEvaluacionPedagogica(false);
        }
      } catch (err) {
        if (toast) toast.textContent = '❌ Error guardando observación: ' + err;
      } finally {
        if (btn) btn.disabled = false;
      }
    }

    async function marcarRefuerzoSuperadoWeb(idObs, doc, nom, cat) {
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'marcar_refuerzo_superado',
            id_obs: idObs || '',
            documento: doc || '',
            nombre_alumno: nom || '',
            categoria: cat || ''
          })
        });
        const data = await res.json();
        const toast = document.getElementById('evalGlobalToast');
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || '';
        }
        await cargarEvaluacionPedagogica(false);
      } catch (err) {
        alert('Error actualizando estado del refuerzo: ' + err);
      }
    }

    function renderizarObsRecientesPedagogia() {
      const tbody = document.getElementById('pedObsRecientesTbody');
      const badge = document.getElementById('pedObsRecientesBadge');
      if (!tbody || !EVAL_PED_DATA) return;
      const lista = EVAL_PED_DATA.observaciones_recientes || [];
      if (badge) badge.textContent = `${lista.length} registros`;
      const lvlBadge = {
        AVANZA_BIEN: '<span class="badge badge-success">🟢 Bien</span>',
        REFORZAR: '<span class="badge badge-warning">🟡 Reforzar</span>',
        PRIORITARIO: '<span class="badge badge-danger">🔴 Prioritario</span>',
      };
      tbody.innerHTML = lista.slice(0, 60).map(o => `<tr>
        <td style="white-space:nowrap;">${_escHtmlEval(o.fecha || o.timestamp)}</td>
        <td><b>${_escHtmlEval(o.nombre_alumno)}</b><div style="font-size:10.5px; color:#94a3b8;">${_escHtmlEval(o.documento)}</div></td>
        <td><span class="badge badge-info">${_escHtmlEval(o.categoria)}</span> ${o.clase_num ? 'Cl.#' + _escHtmlEval(o.clase_num) : ''}</td>
        <td>${_escHtmlEval(o.instructor)}</td>
        <td>${lvlBadge[o.nivel_avance] || _escHtmlEval(o.nivel_avance)}</td>
        <td style="white-space:normal; max-width:300px; font-size:11.5px;">${(o.recomendaciones || []).map(x => _escHtmlEval(x)).join(' • ')}</td>
        <td>${o.estado_refuerzo === 'PENDIENTE' ? '<span class="badge badge-warning">⚠️ Pendiente</span>' : '<span class="badge badge-success">✅ Superado</span>'}</td>
      </tr>`).join('') || '<tr><td colspan="7" style="text-align:center; padding:16px; color:var(--muted);">Aún no hay observaciones pedagógicas registradas. Selecciona un alumno arriba para registrar la primera en 2 clics.</td></tr>';
    }

    function toggleDrawerInstructoresEval(forzarAbrir = null) {
      const dr = document.getElementById('evalInstructoresDrawer');
      if (!dr) return;
      if (forzarAbrir === true) dr.classList.add('open');
      else if (forzarAbrir === false) dr.classList.remove('open');
      else dr.classList.toggle('open');
      if (dr.classList.contains('open')) {
        if (!EVAL_PED_DATA) cargarEvaluacionPedagogica(false);
        else renderizarDirectorioInstructoresEval();
      }
    }

    function renderizarDirectorioInstructoresEval() {
      const tbody = document.getElementById('evalDirectorioInstTbody');
      if (!tbody || !EVAL_PED_DATA) return;
      const dir = EVAL_PED_DATA.directorio_instructores || [];
      const activosCnt = dir.filter(d => d.estado === 'ACTIVO').length;
      const retiradosCnt = dir.filter(d => d.estado !== 'ACTIVO').length;
      const bAct = document.getElementById('evalInstActivosBadge');
      const bRet = document.getElementById('evalInstRetiradosBadge');
      if (bAct) bAct.textContent = `${activosCnt} Activos`;
      if (bRet) bRet.textContent = `${retiradosCnt} Retirados`;

      tbody.innerHTML = dir.map(d => {
        const esAct = d.estado === 'ACTIVO';
        const safeNom = _escHtmlEval(d.instructor).replace(/'/g, "\\'");
        const safeTipo = _escHtmlEval(d.tipo || 'PRÁCTICO / TEÓRICO').replace(/'/g, "\\'");
        return `<tr style="${esAct ? '' : 'opacity:0.72;'}">
          <td><b>${_escHtmlEval(d.instructor)}</b></td>
          <td><span class="badge badge-info" style="font-size:10.5px;">${_escHtmlEval(d.tipo || 'PRÁCTICO / TEÓRICO')}</span></td>
          <td>${esAct ? '<span class="badge badge-success">🟢 ACTIVO</span>' : '<span class="badge badge-danger">🚫 RETIRADO</span>'}</td>
          <td><b>${d.total_evaluaciones || 0}</b></td>
          <td>${d.total_evaluaciones > 0 ? `<span class="badge badge-warning">⭐ ${Number(d.promedio || 0).toFixed(2)}</span>` : '<span style="color:var(--muted); font-size:11px;">Nuevo / Sin eval.</span>'}</td>
          <td style="white-space:nowrap;">${_escHtmlEval(d.ultima_fecha || '—')}</td>
          <td>
            ${esAct
              ? `<button type="button" class="btn btn-outline" style="padding:4px 9px; font-size:11px; border-color:#ef4444; color:#fca5a5;" onclick="cambiarEstadoInstructorEval('${safeNom}', 'RETIRADO', '${safeTipo}')">🚫 Marcar Retirado</button>`
              : `<button type="button" class="btn btn-success" style="padding:4px 9px; font-size:11px;" onclick="cambiarEstadoInstructorEval('${safeNom}', 'ACTIVO', '${safeTipo}')">✅ Reactivar</button>`}
          </td>
        </tr>`;
      }).join('') || '<tr><td colspan="7" style="text-align:center; padding:14px; color:var(--muted);">Sin instructores registrados.</td></tr>';
    }

    async function agregarInstructorNuevoEval() {
      const nomEl = document.getElementById('evalNuevoInstNombre');
      const tipoEl = document.getElementById('evalNuevoInstTipo');
      const nombre = ((nomEl || {}).value || '').trim();
      const tipo = ((tipoEl || {}).value || 'PRÁCTICO / TEÓRICO').trim();
      if (!nombre) {
        alert('⚠️ Ingresa el nombre del nuevo instructor.');
        return;
      }
      await cambiarEstadoInstructorEval(nombre, 'ACTIVO', tipo);
      if (nomEl) nomEl.value = '';
    }

    async function cambiarEstadoInstructorEval(nombre, nuevoEstado, tipo = 'PRÁCTICO / TEÓRICO') {
      const toast = document.getElementById('evalGlobalToast');
      if (toast) {
        toast.className = 'status-toast ok';
        toast.textContent = `⏳ Actualizando instructor ${nombre} a ${nuevoEstado}...`;
      }
      try {
        const res = await fetch('/api/bot/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'gestionar_instructor_evaluacion',
            nombre,
            estado: nuevoEstado,
            tipo
          })
        });
        const data = await res.json();
        if (toast) {
          toast.className = data.ok ? 'status-toast ok' : 'status-toast err';
          toast.textContent = data.message || '';
        }
        await cargarEvaluacionPedagogica(false);
      } catch (err) {
        if (toast) {
          toast.className = 'status-toast err';
          toast.textContent = '❌ Error actualizando instructor: ' + err;
        }
      }
    }

    function obtenerRespuestasPeriodoEvaluacion() {
      if (!EVAL_PED_DATA || !EVAL_PED_DATA.evaluacion_docente) return [];
      const todas = EVAL_PED_DATA.evaluacion_docente.respuestas || [];
      const per = ((document.getElementById('evFiltroPeriodo') || {}).value || '30D').toUpperCase();
      if (per === 'TODO') return todas;
      const hoyIso = obtenerIsoFechaOffsetRunt(0);
      const minFecha = per === 'HOY'
        ? hoyIso
        : (per === '7D' ? obtenerIsoFechaOffsetRunt(-7) : (per === 'MES' ? hoyIso.slice(0, 7) + '-01' : obtenerIsoFechaOffsetRunt(-30)));
      const filt = todas.filter(r => (r.fecha || '') >= minFecha);
      return filt;
    }

    function calcularRankingDesdeRespuestas(listaResp) {
      const porProf = {};
      listaResp.forEach(r => {
        const p = r.instructor;
        if (!p || p === 'SIN ESPECIFICAR') return;
        const m = String(r.modalidad || 'TEORIA').toUpperCase();
        const agg = porProf[p] || (porProf[p] = {
          instructor: p, total: 0, suma: 0, exc: 0, alertas: 0, ult: '', cSum: {}, cCnt: {}, porMod: {}
        });
        const prom = Number(r.promedio || 0);
        agg.total++; agg.suma += prom;
        if (prom >= 4.5) agg.exc++;
        if (r.tiene_alerta) agg.alertas++;
        if ((r.fecha || '') > agg.ult) agg.ult = r.fecha || '';
        Object.entries(r.criterios || {}).forEach(([k, v]) => {
          agg.cSum[k] = (agg.cSum[k] || 0) + Number(v || 0);
          agg.cCnt[k] = (agg.cCnt[k] || 0) + 1;
        });
        const ma = agg.porMod[m] || (agg.porMod[m] = { total: 0, suma: 0, exc: 0, alertas: 0, ult: '', cSum: {}, cCnt: {} });
        ma.total++; ma.suma += prom;
        if (prom >= 4.5) ma.exc++;
        if (r.tiene_alerta) ma.alertas++;
        if ((r.fecha || '') > ma.ult) ma.ult = r.fecha || '';
        Object.entries(r.criterios || {}).forEach(([k, v]) => {
          ma.cSum[k] = (ma.cSum[k] || 0) + Number(v || 0);
          ma.cCnt[k] = (ma.cCnt[k] || 0) + 1;
        });
      });
      const out = {};
      Object.values(porProf).forEach(a => {
        const crit = {};
        Object.keys(a.cSum).forEach(k => { crit[k] = Number((a.cSum[k] / Math.max(1, a.cCnt[k])).toFixed(2)); });
        const pm = {};
        Object.entries(a.porMod).forEach(([mk, ma]) => {
          const mc = {};
          Object.keys(ma.cSum).forEach(k => { mc[k] = Number((ma.cSum[k] / Math.max(1, ma.cCnt[k])).toFixed(2)); });
          pm[mk] = {
            total_evaluaciones: ma.total,
            promedio: Number((ma.suma / Math.max(1, ma.total)).toFixed(2)),
            pct_excelencia: Math.round((ma.exc / Math.max(1, ma.total)) * 100),
            alertas: ma.alertas,
            ultima_fecha: ma.ult,
            criterios: mc,
          };
        });
        out[a.instructor] = {
          instructor: a.instructor,
          total_evaluaciones: a.total,
          promedio: Number((a.suma / Math.max(1, a.total)).toFixed(2)),
          pct_excelencia: Math.round((a.exc / Math.max(1, a.total)) * 100),
          alertas: a.alertas,
          ultima_fecha: a.ult,
          criterios: crit,
          por_modalidad: pm,
        };
      });
      return out;
    }

    function actualizarVistaEvaluacionPorPeriodo() {
      const listaPer = obtenerRespuestasPeriodoEvaluacion();
      const tot = listaPer.length;
      const prom = tot ? (listaPer.reduce((s, r) => s + Number(r.promedio || 0), 0) / tot) : 0;
      const exc = tot ? Math.round((listaPer.filter(r => Number(r.promedio || 0) >= 4.5).length / tot) * 100) : 0;
      const al = listaPer.filter(r => r.tiene_alerta).length;
      const setTxt = (id, v) => { const el = document.getElementById(id); if (el) el.textContent = v; };
      setTxt('ev_kpi_total', tot);
      setTxt('ev_kpi_promedio', `${prom.toFixed(2)} / 5`);
      setTxt('ev_kpi_excelencia', `${exc}%`);
      setTxt('ev_kpi_alertas', al);
      renderizarRankingEvaluacionDocente();
      poblarFiltroInstructoresEvaluacion();
      renderizarRespuestasEvaluacion();
    }

    function renderizarRankingEvaluacionDocente() {
      const tbody = document.getElementById('evRankingTbody');
      const badge = document.getElementById('evRankingBadge');
      if (!tbody || !EVAL_PED_DATA || !EVAL_PED_DATA.evaluacion_docente) return;
      const fEst = ((document.getElementById('evFiltroEstadoInst') || {}).value || 'ACTIVO').toUpperCase();
      const fMod = ((document.getElementById('evFiltroModalidadRank') || {}).value || 'TODAS').toUpperCase();
      const per = ((document.getElementById('evFiltroPeriodo') || {}).value || '30D').toUpperCase();
      const dir = EVAL_PED_DATA.directorio_instructores || [];

      const mapRank = new Map();
      if (per === 'TODO') {
        (EVAL_PED_DATA.evaluacion_docente.ranking_instructores || []).forEach(r => mapRank.set(r.instructor, r));
      } else {
        const dynMap = calcularRankingDesdeRespuestas(obtenerRespuestasPeriodoEvaluacion());
        Object.values(dynMap).forEach(r => mapRank.set(r.instructor, r));
      }
      const filasMostrar = [];
      dir.forEach(d => {
        if (fEst === 'ACTIVO' && d.estado !== 'ACTIVO') return;
        if (fEst === 'RETIRADO' && d.estado !== 'RETIRADO') return;
        const r = mapRank.get(d.instructor);
        const pm = (r && r.por_modalidad) ? r.por_modalidad : {};
        if (fMod !== 'TODAS') {
          const mDat = pm[fMod];
          if (mDat) {
            filasMostrar.push({
              instructor: d.instructor,
              estado: d.estado,
              tipo: d.tipo,
              total_evaluaciones: mDat.total_evaluaciones || 0,
              promedio: mDat.promedio || 0,
              pct_excelencia: mDat.pct_excelencia || 0,
              alertas: mDat.alertas || 0,
              ultima_fecha: mDat.ultima_fecha || '',
              criterios: mDat.criterios || {},
              por_modalidad: pm,
            });
          } else if (fEst === 'ACTIVO') {
            filasMostrar.push({
              instructor: d.instructor,
              estado: d.estado,
              tipo: d.tipo,
              total_evaluaciones: 0,
              promedio: 0,
              pct_excelencia: 0,
              alertas: 0,
              ultima_fecha: '',
              criterios: {},
              por_modalidad: pm,
            });
          }
          return;
        }
        if (r) {
          filasMostrar.push({ ...r, estado: d.estado, tipo: d.tipo, por_modalidad: pm });
        } else if (fEst !== 'RETIRADO') {
          filasMostrar.push({
            instructor: d.instructor,
            estado: d.estado,
            tipo: d.tipo,
            total_evaluaciones: 0,
            promedio: 0,
            pct_excelencia: 0,
            alertas: 0,
            ultima_fecha: '',
            criterios: {},
            por_modalidad: {},
          });
        }
      });

      filasMostrar.sort((a, b) => {
        const aHas = a.total_evaluaciones > 0 ? 0 : 1;
        const bHas = b.total_evaluaciones > 0 ? 0 : 1;
        if (aHas !== bHas) return aHas - bHas;
        const aTop = a.total_evaluaciones >= 5 ? 0 : 1;
        const bTop = b.total_evaluaciones >= 5 ? 0 : 1;
        if (aTop !== bTop) return aTop - bTop;
        if (b.promedio !== a.promedio) return b.promedio - a.promedio;
        return b.total_evaluaciones - a.total_evaluaciones;
      });

      if (badge) badge.textContent = `${filasMostrar.length} instructores`;
      const fmtC = (val) => val ? `<span style="color:${val >= 4.5 ? '#34d399' : (val >= 3.8 ? '#fde047' : '#f87171')}; font-weight:700;">${Number(val).toFixed(1)}</span>` : '<span style="color:var(--muted);">—</span>';
      const fmtModPill = (mObj) => {
        if (!mObj || !mObj.total_evaluaciones) return '<span style="color:var(--muted); font-size:11px;">—</span>';
        const p = Number(mObj.promedio || 0);
        const cls = p >= 4.5 ? 'badge-success' : (p >= 3.8 ? 'badge-warning' : 'badge-danger');
        return `<span class="badge ${cls}" style="font-size:11px;">⭐ ${p.toFixed(2)} <span style="opacity:0.8;">(${mObj.total_evaluaciones})</span></span>`;
      };
      tbody.innerHTML = filasMostrar.map((r, idx) => {
        const c = r.criterios || {};
        const pm = r.por_modalidad || {};
        const atenCel = (c.atencion && c.celular) ? ((c.atencion + c.celular) / 2) : (c.atencion || c.celular || 0);
        const safeInst = _escHtmlEval(r.instructor).replace(/'/g, "\\'");
        const safeTipo = _escHtmlEval(r.tipo || 'PRÁCTICO / TEÓRICO').replace(/'/g, "\\'");
        const esAct = r.estado !== 'RETIRADO';
        const promHtml = r.total_evaluaciones > 0
          ? `<span class="badge ${r.promedio >= 4.5 ? 'badge-success' : (r.promedio >= 3.8 ? 'badge-warning' : 'badge-danger')}" style="font-size:12px;">⭐ ${Number(r.promedio).toFixed(2)}</span>`
          : `<span class="badge badge-info" style="font-size:11px;">🆕 0 eval.</span>`;
        return `<tr style="cursor:pointer; ${esAct ? '' : 'opacity:0.72;'}" onclick="filtrarRespuestasPorInstructor('${safeInst}')">
          <td><b>#${idx + 1}</b></td>
          <td><b>${_escHtmlEval(r.instructor)}</b></td>
          <td>${esAct ? '<span class="badge badge-success" style="font-size:10.5px;">🟢 Activo</span>' : '<span class="badge badge-danger" style="font-size:10.5px;">🚫 Retirado</span>'}</td>
          <td><b>${r.total_evaluaciones}</b></td>
          <td>${promHtml}</td>
          <td>${fmtModPill(pm.PRACTICA)}</td>
          <td>${fmtModPill(pm.TEORIA)}</td>
          <td>${fmtC(c.trato)}</td>
          <td>${fmtC(c.tiempo)}</td>
          <td>${fmtC(c.objetivos)}</td>
          <td>${fmtC(atenCel)}</td>
          <td>${fmtC(c.claridad)}</td>
          <td>${r.alertas > 0 ? `<span class="badge badge-danger">🚨 ${r.alertas}</span>` : '<span class="badge badge-success">0</span>'}</td>
          <td onclick="event.stopPropagation()">
            ${esAct
              ? `<button type="button" class="btn btn-outline" style="padding:3px 7px; font-size:10.5px; border-color:#ef4444; color:#fca5a5;" title="Marcar como instructor retirado" onclick="cambiarEstadoInstructorEval('${safeInst}', 'RETIRADO', '${safeTipo}')">🚫 Retirar</button>`
              : `<button type="button" class="btn btn-success" style="padding:3px 7px; font-size:10.5px;" title="Reactivar instructor" onclick="cambiarEstadoInstructorEval('${safeInst}', 'ACTIVO', '${safeTipo}')">✅ Activar</button>`}
          </td>
        </tr>`;
      }).join('') || '<tr><td colspan="14" style="text-align:center; padding:16px; color:var(--muted);">No hay instructores en este filtro.</td></tr>';
    }

    function poblarFiltroInstructoresEvaluacion() {
      const sel = document.getElementById('evFiltroInstructor');
      if (!sel || !EVAL_PED_DATA || !EVAL_PED_DATA.evaluacion_docente) return;
      const prev = sel.value;
      const rank = EVAL_PED_DATA.evaluacion_docente.ranking_instructores || [];
      sel.innerHTML = '<option value="">Todos los instructores</option>' + rank.map(r =>
        `<option value="${_escHtmlEval(r.instructor)}">${_escHtmlEval(r.instructor)} (${r.total_evaluaciones} eval. • ⭐${Number(r.promedio).toFixed(2)})</option>`
      ).join('');
      if (prev && Array.from(sel.options).some(o => o.value === prev)) sel.value = prev;
    }

    function filtrarRespuestasPorInstructor(instName) {
      const sel = document.getElementById('evFiltroInstructor');
      if (sel) {
        sel.value = instName;
        renderizarRespuestasEvaluacion();
        sel.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    }

    function renderizarRespuestasEvaluacion() {
      const tbody = document.getElementById('evRespuestasTbody');
      if (!tbody || !EVAL_PED_DATA || !EVAL_PED_DATA.evaluacion_docente) return;
      const fMod = ((document.getElementById('evFiltroModalidadResp') || {}).value || 'TODAS').toUpperCase();
      const fInst = ((document.getElementById('evFiltroInstructor') || {}).value || '').trim();
      const fTipo = ((document.getElementById('evFiltroTipo') || {}).value || 'TODAS').trim();
      const q = ((document.getElementById('evSearchInput') || {}).value || '').trim().toLowerCase();
      const lista = obtenerRespuestasPeriodoEvaluacion().filter(r => {
        const modR = String(r.modalidad || 'TEORIA').toUpperCase();
        if (fMod !== 'TODAS' && modR !== fMod) return false;
        if (fInst && r.instructor !== fInst) return false;
        if (fTipo === 'ALERTAS' && !r.tiene_alerta) return false;
        if (fTipo === 'EXCELENTES' && Number(r.promedio || 0) < 4.5) return false;
        if (!q) return true;
        return `${r.alumno} ${r.instructor} ${modR} ${r.comentario || ''} ${(r.alertas_detalle || []).join(' ')}`.toLowerCase().includes(q);
      });
      const modBadge = (m) => {
        const mu = String(m || 'TEORIA').toUpperCase();
        if (mu === 'PRACTICA') return '<span class="badge badge-info">🚗 Práctica</span>';
        if (mu === 'TALLER') return '<span class="badge badge-warning">🔧 Taller</span>';
        return '<span class="badge badge-purple">📘 Teoría</span>';
      };
      tbody.innerHTML = lista.slice(0, 150).map(r => `<tr class="${r.tiene_alerta ? 'row-sem-amarillo' : ''}">
        <td style="white-space:nowrap;">${_escHtmlEval(r.fecha_hora || r.fecha || r.timestamp)}</td>
        <td>${modBadge(r.modalidad)}</td>
        <td><b>${_escHtmlEval(r.alumno)}</b></td>
        <td>${_escHtmlEval(r.instructor)}</td>
        <td><span class="badge ${r.promedio >= 4.5 ? 'badge-success' : (r.promedio >= 3.8 ? 'badge-warning' : 'badge-danger')}">⭐ ${Number(r.promedio).toFixed(2)}</span></td>
        <td style="white-space:normal; max-width:320px; font-size:11.5px;">
          ${(r.alertas_detalle || []).length
            ? r.alertas_detalle.map(d => `<div style="color:#fca5a5;">🚨 ${_escHtmlEval(d)}</div>`).join('')
            : (r.tiene_alerta
                ? '<span class="badge badge-warning">📝 Revisar comentario</span>'
                : (r.comentario_positivo ? '<span class="badge badge-success">💬 Felicitación / Positivo</span>' : '<span class="badge badge-success">✅ Excelente desempeño</span>'))}
        </td>
        <td style="white-space:normal; max-width:300px; font-size:11.5px; color:#e2e8f0;">${_escHtmlEval(r.comentario || '—')}</td>
      </tr>`).join('') || '<tr><td colspan="7" style="text-align:center; padding:16px; color:var(--muted);">No hay respuestas en este período o filtro (cambia el selector de Período arriba si deseas ver Todo el Histórico).</td></tr>';
    }

    cargarSesionUsuario();
    cargarDatos();
    cargarBotOverview();
    cargarAgendaWeb();
    cargarWhatsappCrm();
    cargarEmpleadosWeb();

    // Guardián anti-autocompletado tardío del gestor de contraseñas del navegador
    [350, 1000, 2200].forEach(delayMs => {
      setTimeout(() => {
        ['searchInput', 'searchClasesInput', 'searchNominaInput', 'searchInasInput', 'searchPesvInput', 'searchWhatsappInput'].forEach(id => {
          const el = document.getElementById(id);
          if (el && el.value) {
            const prev = el.value;
            obtenerBusquedaLimpia(id);
            if (el.value !== prev) {
              if (id === 'searchInput') renderizarTablaActiva();
              else if (id === 'searchClasesInput') renderizarModuloClases();
              else if (id === 'searchNominaInput') renderizarModuloNomina();
              else if (id === 'searchInasInput') renderizarModuloInasistencias();
              else if (id === 'searchPesvInput') renderizarModuloPesv();
              else if (id === 'searchWhatsappInput') renderizarModuloWhatsapp();
            }
          }
        });
      }, delayMs);
    });
    // =========================================================================
    // MÓDULO 11: MALLA TEÓRICA INTELIGENTE (8 DÍAS + CSP + GOOGLE CALENDAR)
    // =========================================================================
    let MALLA_DATA = null;
    let MALLA_FILTRO_CAT = 'TODAS';
    const MALLA_DIAS_ES = ['Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb', 'Dom'];
    const MALLA_COLORS_HEX = {
      '1': '#5c6bc0',
      '2': '#16a34a',
      '3': '#7e22ce',
      '4': '#d96b64',
      '5': '#ca8a04',
      '6': '#ea580c',
      '7': '#0284c7',
      '8': '#475569',
      '9': '#3730a3',
      '10': '#15803d',
      '11': '#dc2626'
    };

    function escHtml(s) {
      return String(s == null ? '' : s)
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('"', '&quot;')
        .replaceAll("'", '&#39;');
    }

    function _mallaToast(msg, isErr) {
      const el = document.getElementById('mallaGlobalToast');
      if (!el) return;
      el.className = isErr ? 'status-toast err' : 'status-toast ok';
      el.textContent = msg;
    }

    function _mallaMostrarAlertaApi(errInfo) {
      const box = document.getElementById('mallaApiAlertBox');
      if (!box) return;
      if (!errInfo || !errInfo.mensaje) {
        box.style.display = 'none';
        box.innerHTML = '';
        return;
      }
      let html = '<b>⚠️ Diagnóstico Google Calendar API:</b> ' + escHtml(errInfo.mensaje);
      if (errInfo.enable_url) {
        html += ' <a href="' + escHtml(errInfo.enable_url) + '" target="_blank" rel="noopener" class="btn btn-primary" style="padding:4px 10px; font-size:11.5px; margin-left:8px; text-decoration:none;">⚡ Activar Google Calendar API aquí</a>';
      }
      box.innerHTML = html;
      box.style.display = 'block';
    }

    function cambiarSubTabMalla(tabName, btnEl) {
      ['grilla', 'catalogo', 'historico', 'config'].forEach(t => {
        const div = document.getElementById('mallaSub' + t.charAt(0).toUpperCase() + t.slice(1));
        if (div) div.style.display = (t === tabName) ? 'block' : 'none';
      });
      ['btnMallaTabGrilla', 'btnMallaTabCatalogo', 'btnMallaTabHistorico', 'btnMallaTabConfig'].forEach(id => {
        const b = document.getElementById(id);
        if (b) b.classList.remove('active');
      });
      if (btnEl) btnEl.classList.add('active');
      if (tabName === 'historico') cargarHistorialMalla();
    }

    async function cargarMallaAcademica(checkGcal) {
      try {
        const url = '/api/malla/panorama' + (checkGcal ? '?check_gcal=1' : '');
        const res = await fetch(url);
        const data = await res.json();
        if (!data.ok) {
          _mallaToast('❌ ' + (data.error || data.message || 'Error cargando Malla Teórica.'), true);
          return;
        }
        MALLA_DATA = data;
        renderizarPanoramaMalla();
      } catch (err) {
        _mallaToast('❌ Error de red cargando Malla Teórica: ' + err, true);
      }
    }

    function renderizarPanoramaMalla() {
      if (!MALLA_DATA) return;
      const sa = MALLA_DATA.service_account || {};
      const cfg = MALLA_DATA.config || {};
      const gcal = MALLA_DATA.gcal_status || {};

      // Badges de Service Account y estado
      const saBadge = document.getElementById('mallaSaStatusBadge');
      if (saBadge) {
        if (gcal.checked && gcal.connected) {
          saBadge.className = 'badge badge-success';
          saBadge.textContent = '🟢 Google Calendar Conectado (' + (gcal.calendars || []).length + ' cal)';
        } else if (gcal.checked && !gcal.connected) {
          saBadge.className = 'badge badge-warning';
          saBadge.textContent = '🟠 SA Lista • Revisar API GCal';
        } else if (sa.configured) {
          saBadge.className = 'badge badge-info';
          saBadge.textContent = '🔐 SA: ' + (sa.client_email || 'Configurada').split('@')[0];
        } else {
          saBadge.className = 'badge badge-danger';
          saBadge.textContent = '🔴 Sin credentials.json';
        }
      }
      if (gcal.checked && gcal.error_info) {
        _mallaMostrarAlertaApi(gcal.error_info);
      } else if (gcal.checked && gcal.connected) {
        _mallaMostrarAlertaApi(null);
      }

      // Config tab fields
      const elSaEmail = document.getElementById('mallaCfgSaEmail');
      if (elSaEmail) elSaEmail.textContent = sa.client_email || 'No detectada';
      const elSaProj = document.getElementById('mallaCfgSaProject');
      if (elSaProj) elSaProj.textContent = sa.project_id || '-';
      const elSaSrc = document.getElementById('mallaCfgSaSource');
      if (elSaSrc) elSaSrc.textContent = sa.source || '-';

      const elCalId = document.getElementById('mallaCfgPrimaryCalId');
      if (elCalId && !elCalId.value) elCalId.value = cfg.primary_calendar_id || '';
      const elInst = document.getElementById('mallaCfgInstructores');
      if (elInst) elInst.value = (cfg.instructores || []).join(', ');
      const elAulas = document.getElementById('mallaCfgAulas');
      if (elAulas) elAulas.value = (cfg.aulas || ['Salón Teoría 1']).join(', ');
      const elFest = document.getElementById('mallaCfgFestivos');
      if (elFest) elFest.value = (cfg.festivos || []).join(', ');

      const elFechaIni = document.getElementById('mallaFechaInicio');
      if (elFechaIni && !elFechaIni.value) elFechaIni.value = MALLA_DATA.proximo_lunes || '';

      // Selector de borradores guardados
      const selBorr = document.getElementById('mallaSelectBorrador');
      const borrList = MALLA_DATA.borradores || [];
      const bAct = MALLA_DATA.borrador_activo;
      if (selBorr) {
        if (!borrList.length) {
          selBorr.innerHTML = '<option value="">-- Sin borradores aún --</option>';
        } else {
          selBorr.innerHTML = borrList.map(b => {
            const ic = b.semaforo === 'VERDE' ? '🟢' : (b.semaforo === 'AMARILLO' ? '🟡' : '🔴');
            const sel = (bAct && String(bAct.id) === String(b.id)) ? 'selected' : '';
            return '<option value="' + b.id + '" ' + sel + '>' + ic + ' #' + b.id + ' ' + escHtml(b.nombre) + ' (' + b.estado + ')</option>';
          }).join('');
        }
      }

      // Badge en barra superior de módulos
      const navBadge = document.getElementById('nav_badge_malla');
      if (navBadge && bAct) {
        navBadge.style.display = 'inline-block';
        navBadge.textContent = (bAct.semaforo === 'VERDE' ? '🟢 ' : (bAct.semaforo === 'AMARILLO' ? '🟡 ' : '🔴 ')) + (bAct.dias_habiles || 8) + 'd';
      }

      renderizarCatalogoMalla();
      renderizarFranjasMalla();
      renderizarBorradorActivoMalla();
    }

    function renderizarCatalogoMalla() {
      const mats = (MALLA_DATA && MALLA_DATA.materias) ? MALLA_DATA.materias : [];
      const badge = document.getElementById('mallaCatalogoCountBadge');
      if (badge) badge.textContent = mats.length + ' materias';

      const selEdit = document.getElementById('mallaEditMateriaSelect');
      if (selEdit) {
        selEdit.innerHTML = mats.map(m => '<option value="' + escHtml(m.codigo) + '">' + escHtml(m.codigo) + ' — ' + escHtml(m.titulo_canonico) + '</option>').join('');
      }

      const tbody = document.getElementById('mallaCatalogoTbody');
      if (!tbody) return;
      tbody.innerHTML = mats.map(m => {
        const hex = MALLA_COLORS_HEX[String(m.color_id || '7')] || '#0284c7';
        const cats = (m.categorias || []).map(c => '<span class="badge badge-info" style="margin-right:3px;">' + escHtml(c) + '</span>').join('');
        const oblBtn = m.obligatoria
          ? '<span class="badge badge-success">✅ Obligatoria</span>'
          : '<span class="badge badge-warning">Opcional</span>';
        return '<tr>'
          + '<td><span style="display:inline-block;width:10px;height:10px;border-radius:3px;background:' + hex + ';margin-right:6px;"></span><code>' + escHtml(m.codigo) + '</code></td>'
          + '<td><b>' + escHtml(m.modulo_base) + '</b> #' + (m.sesion_num || 1) + '</td>'
          + '<td style="font-size:12px;">' + escHtml(m.titulo_canonico) + '</td>'
          + '<td>' + cats + '</td>'
          + '<td>' + oblBtn + '</td>'
          + '<td style="text-align:center;"><b>' + (m.frecuencia_historica || 0) + '</b></td>'
          + '<td>' + escHtml(m.instructor_default || 'Rotativo') + '</td>'
          + '<td style="white-space:nowrap;">'
          + `<button type="button" class="btn btn-outline" style="padding:3px 7px; font-size:11px; margin-right:4px;" onclick="toggleObligatoriaMateriaMalla('${escHtml(m.codigo)}')">${m.obligatoria ? 'Pausar' : 'Activar'}</button>`
          + `<button type="button" class="btn btn-danger" style="padding:3px 7px; font-size:11px;" onclick="eliminarMateriaCatalogoMalla('${escHtml(m.codigo)}')">🗑️</button>`
          + '</td>'
          + '</tr>';
      }).join('');
    }

    function renderizarFranjasMalla() {
      const frs = (MALLA_DATA && MALLA_DATA.franjas) ? MALLA_DATA.franjas : [];
      const tbody = document.getElementById('mallaFranjasTbody');
      if (!tbody) return;
      tbody.innerHTML = frs.map(f => {
        const badge = f.es_receso
          ? '<span class="badge badge-warning">☕ RECESO</span>'
          : (f.jornada === 'MAÑANA' ? '<span class="badge badge-info">🌅 MAÑANA</span>' : '<span class="badge badge-purple">🌇 TARDE</span>');
        return '<tr>'
          + '<td><b>' + (f.tipo_dia === 'SABADO' ? 'Sábado' : 'Lunes a Viernes') + '</b></td>'
          + '<td><code>' + escHtml(f.hora_inicio) + ' – ' + escHtml(f.hora_fin) + '</code></td>'
          + '<td>' + badge + '</td>'
          + '<td>' + escHtml(f.etiqueta || '') + '</td>'
          + '</tr>';
      }).join('');
    }

    function filtrarVistaCategoriaMalla(cat, btnEl) {
      MALLA_FILTRO_CAT = cat;
      document.querySelectorAll('.malla-cat-filter').forEach(b => b.classList.remove('active'));
      if (btnEl) btnEl.classList.add('active');
      renderizarBorradorActivoMalla();
    }

    function renderizarBorradorActivoMalla() {
      const borrador = MALLA_DATA ? MALLA_DATA.borrador_activo : null;
      const semCont = document.getElementById('mallaSemaforoContainer');
      const grillaVacia = document.getElementById('mallaGrillaVacia');
      const grillaWrap = document.getElementById('mallaGrillaWrap');
      const instBar = document.getElementById('mallaInstructoresBar');

      if (!borrador || !borrador.sesiones || !borrador.sesiones.length) {
        if (semCont) semCont.style.display = 'none';
        if (grillaVacia) grillaVacia.style.display = 'block';
        if (grillaWrap) grillaWrap.style.display = 'none';
        if (instBar) instBar.style.display = 'none';
        return;
      }

      if (semCont) semCont.style.display = 'block';
      if (grillaVacia) grillaVacia.style.display = 'none';
      if (grillaWrap) grillaWrap.style.display = 'block';

      const val = borrador.validacion || {};
      const sem = val.semaforo || borrador.semaforo || 'AMARILLO';
      const banner = document.getElementById('mallaSemaforoBanner');
      if (banner) banner.className = 'malla-semaforo-banner malla-sem-' + sem;

      const pill = document.getElementById('mallaSemaforoPill');
      if (pill) {
        if (sem === 'VERDE') pill.textContent = '🟢 SEMÁFORO VERDE — APTO PARA PUBLICAR';
        else if (sem === 'AMARILLO') pill.textContent = '🟡 SEMÁFORO AMARILLO — REVISAR ADVERTENCIAS';
        else pill.textContent = '🔴 SEMÁFORO ROJO — CONFLICTOS BLOQUEANTES';
      }

      const scBadge = document.getElementById('mallaScoreBadge');
      if (scBadge) scBadge.textContent = 'Score CSP: ' + (val.score_optimizacion || 0) + '/100';
      const djBadge = document.getElementById('mallaDobleJornadaBadge');
      if (djBadge) djBadge.textContent = 'Doble Jornada (AM+PM): ' + (val.pct_doble_jornada || 0) + '%';
      const estBadge = document.getElementById('mallaEstadoBorradorBadge');
      if (estBadge) {
        estBadge.textContent = borrador.estado === 'PUBLICADO' ? '✅ PUBLICADO EN GCAL' : '📝 BORRADOR #' + borrador.id;
        estBadge.className = borrador.estado === 'PUBLICADO' ? 'badge badge-success' : 'badge badge-warning';
      }

      const subEl = document.getElementById('mallaSemaforoSub');
      if (subEl) {
        subEl.textContent = borrador.nombre + ' • ' + (val.total_clases_programadas || 0) + ' clases teóricas • '
          + (val.colisiones_paralelo || 0) + ' colisiones paralelo • '
          + (val.colisiones_instructor || 0) + ' choques instructor.';
      }

      // Tarjetas de cobertura por categoría
      const covRow = document.getElementById('mallaCoberturaCategoriasRow');
      const cob = val.cobertura_categorias || {};
      const catMeta = {
        A2: { label: '🏍️ Moto A2', color: '#a78bfa' },
        B1: { label: '🚗 Particular B1', color: '#38bdf8' },
        C1: { label: '🚕 Público C1', color: '#f87171' }
      };
      if (covRow) {
        covRow.innerHTML = Object.keys(cob).map(cat => {
          const c = cob[cat];
          const cm = catMeta[cat] || { label: cat, color: '#60a5fa' };
          const barColor = c.cumple_max_dias ? '#22c55e' : (c.porcentaje >= 80 ? '#eab308' : '#ef4444');
          const diasTxt = c.dias_para_completar != null
            ? 'Ciclo completo en <b>' + c.dias_para_completar + ' / ' + (val.dias_habiles_max || 8) + ' días hábiles</b>'
            : '<span style="color:#fca5a5;">Faltan ' + (c.faltantes || []).length + ' materias</span>';
          return '<div class="malla-cat-pill">'
            + '<div style="display:flex; justify-content:space-between; align-items:center;">'
            + '<b style="color:' + cm.color + ';">' + cm.label + '</b>'
            + '<span class="badge ' + (c.cumple_max_dias ? 'badge-success' : 'badge-danger') + '">' + c.cubiertas + '/' + c.total_requeridas + ' (' + c.porcentaje + '%)</span>'
            + '</div>'
            + '<div class="malla-progress-bar"><div class="malla-progress-fill" style="width:' + c.porcentaje + '%; background:' + barColor + ';"></div></div>'
            + '<div style="font-size:11.5px; color:#cbd5e1; display:flex; justify-content:space-between; gap:6px; flex-wrap:wrap;">'
            + '<span>' + diasTxt + '</span>'
            + '<span style="color:#94a3b8;">🌅 ' + (c.cobertura_manana || 0) + ' • 🌇 ' + (c.cobertura_tarde || 0) + '</span>'
            + '</div>'
            + '</div>';
        }).join('');
      }

      // Alertas y advertencias del Constraint Validator
      const alertBox = document.getElementById('mallaAlertasValidatorBox');
      const crit = val.alertas_criticas || [];
      const adv = val.advertencias || [];
      if (alertBox) {
        if (!crit.length && !adv.length) {
          alertBox.style.display = 'none';
          alertBox.innerHTML = '';
        } else {
          let aHtml = '<div style="background:#09101d; border:1px solid ' + (crit.length ? '#ef4444' : '#eab308') + '; border-radius:10px; padding:10px 12px; font-size:12px;">';
          crit.forEach(x => {
            aHtml += '<div style="color:#fca5a5; margin-bottom:4px;">🔴 <b>[' + escHtml(x.regla) + ']</b> ' + escHtml(x.mensaje) + '</div>';
          });
          adv.forEach(x => {
            aHtml += '<div style="color:#fde047; margin-bottom:4px;">🟡 <b>[' + escHtml(x.regla) + ']</b> ' + escHtml(x.mensaje) + '</div>';
          });
          aHtml += '</div>';
          alertBox.innerHTML = aHtml;
          alertBox.style.display = 'block';
        }
      }

      // Construir cuadrícula visual: Columnas = fechas únicas, Filas = franjas lógicas (6 bloques por día)
      const sesiones = borrador.sesiones || [];
      const fechasMap = {};
      sesiones.forEach(s => {
        if (!fechasMap[s.fecha]) {
          fechasMap[s.fecha] = { fecha: s.fecha, dia_indice: s.dia_indice, dia_semana: s.dia_semana };
        }
      });
      const diasCols = Object.values(fechasMap).sort((a, b) => a.fecha.localeCompare(b.fecha));

      // Filas estandarizadas matching Google Calendar (alineando Sáb 13:00/15:00 con bloques Tarde 1/2)
      const filasDef = [
        { key: 'B1', label: '6:00 – 7:30 AM', match: h => h < '07:45' },
        { key: 'B2', label: '8:00 – 9:30 AM', match: h => h >= '07:45' && h < '09:45' },
        { key: 'B3', label: '10:00 – 11:30 AM', match: h => h >= '09:45' && h < '11:55' },
        { key: 'REC', label: '12:00 – 1:30 PM (Receso)', match: h => h >= '11:55' && h < '12:55' },
        { key: 'B4', label: '2:00 – 3:30 PM (Sáb 1:00)', match: h => h >= '12:55' && h < '14:55' },
        { key: 'B5', label: '4:00 – 5:30 PM (Sáb 3:00)', match: h => h >= '14:55' }
      ];

      let html = '<table class="malla-grid-table"><thead><tr><th class="malla-hora-col">Franja</th>';
      diasCols.forEach(d => {
        const nomDia = MALLA_DIAS_ES[d.dia_semana] || '';
        const esSab = d.dia_semana === 5;
        html += '<th style="' + (esSab ? 'border-color:#38bdf8;' : '') + '">'
          + '<div style="font-size:10.5px; color:#38bdf8; text-transform:uppercase;">Día ' + d.dia_indice + ' • ' + nomDia + '</div>'
          + '<div style="font-size:13px; font-weight:800;">' + escHtml(d.fecha) + '</div>'
          + '</th>';
      });
      html += '</tr></thead><tbody>';

      filasDef.forEach(fila => {
        html += '<tr><td class="malla-hora-cell">' + escHtml(fila.label) + '</td>';
        diasCols.forEach(d => {
          const items = sesiones.filter(s => s.fecha === d.fecha && fila.match(s.hora_inicio));
          html += '<td>';
          if (!items.length) {
            html += '<div style="font-size:10.5px; color:#334155; text-align:center; padding:14px 4px;">—</div>';
          } else {
            items.forEach(s => {
              if (s.tipo_evento === 'RECESO') {
                html += '<div class="malla-card receso-card"><div class="malla-card-title">☕ ' + escHtml(s.titulo_evento) + '</div><div style="font-size:10px;opacity:.85;">' + escHtml(s.hora_inicio) + '–' + escHtml(s.hora_fin) + '</div></div>';
              } else {
                const bg = MALLA_COLORS_HEX[String(s.color_id || '7')] || '#0284c7';
                const cats = s.categorias || [];
                const dimmed = (MALLA_FILTRO_CAT !== 'TODAS' && !cats.includes(MALLA_FILTRO_CAT)) ? ' dimmed' : '';
                const syncIc = s.gcal_event_id ? '✅ ' : '';
                html += '<div class="malla-card' + dimmed + '" style="background:' + bg + ';" onclick="abrirEditorSesionMalla(' + s.id + ')" title="Clic para editar esta sesión">'
                  + '<div class="malla-card-title">' + syncIc + escHtml(s.titulo_evento) + '</div>'
                  + '<div class="malla-card-meta">'
                  + '<span>🕒 ' + escHtml(s.hora_inicio) + '–' + escHtml(s.hora_fin) + '</span>'
                  + '<span>👨‍🏫 ' + escHtml(s.instructor || 'Sin asignar') + '</span>'
                  + '</div>'
                  + '<div class="malla-card-meta" style="margin-top:2px; opacity:.85;">'
                  + '<span>🏫 ' + escHtml(s.aula || 'Salón 1') + '</span>'
                  + '<span>' + escHtml(cats.join('·')) + '</span>'
                  + '</div>'
                  + '</div>';
              }
            });
          }
          html += '</td>';
        });
        html += '</tr>';
      });
      html += '</tbody></table>';
      grillaWrap.innerHTML = html;

      // Barra de carga por instructor
      const carga = val.carga_instructores || {};
      const instKeys = Object.keys(carga);
      if (instBar && instKeys.length) {
        instBar.style.display = 'block';
        instBar.innerHTML = '<b style="color:#93c5fd; margin-right:8px;">👨‍🏫 Rotación y Carga Docente del Ciclo:</b> '
          + instKeys.map(k => '<span class="badge badge-purple" style="margin-right:6px;">' + escHtml(k) + ': ' + carga[k] + ' clases</span>').join('');
      }
    }

    function abrirEditorSesionMalla(sesionId) {
      if (!MALLA_DATA || !MALLA_DATA.borrador_activo) return;
      const ses = (MALLA_DATA.borrador_activo.sesiones || []).find(x => String(x.id) === String(sesionId));
      if (!ses) return;
      document.getElementById('mallaEditSesionId').value = ses.id;
      document.getElementById('mallaEditTituloHeader').textContent = '✏️ Editar Sesión: ' + ses.fecha + ' (' + ses.hora_inicio + '–' + ses.hora_fin + ')';
      document.getElementById('mallaEditMateriaSelect').value = ses.materia_codigo || '';
      document.getElementById('mallaEditInstructor').value = ses.instructor || '';
      document.getElementById('mallaEditAula').value = ses.aula || 'Salón Teoría 1';
      const panel = document.getElementById('mallaEditorSesionPanel');
      if (panel) {
        panel.style.display = 'block';
        panel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      }
    }

    function cerrarEditorSesionMalla() {
      const panel = document.getElementById('mallaEditorSesionPanel');
      if (panel) panel.style.display = 'none';
    }

    async function guardarEdicionSesionMalla() {
      const sesId = Number(document.getElementById('mallaEditSesionId').value || 0);
      if (!sesId) return;
      _mallaToast('⏳ Actualizando sesión y revalidando restricciones CSP...', false);
      try {
        const res = await fetch('/api/malla/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'actualizar_sesion_borrador',
            sesion_id: sesId,
            materia_codigo: document.getElementById('mallaEditMateriaSelect').value,
            instructor: document.getElementById('mallaEditInstructor').value.trim(),
            aula: document.getElementById('mallaEditAula').value.trim()
          })
        });
        const data = await res.json();
        if (data.ok && data.borrador) {
          MALLA_DATA.borrador_activo = data.borrador;
          cerrarEditorSesionMalla();
          renderizarBorradorActivoMalla();
          _mallaToast('✅ ' + (data.message || 'Sesión actualizada.'), false);
        } else {
          _mallaToast('⚠️ ' + (data.message || 'No se pudo actualizar.'), true);
        }
      } catch (err) {
        _mallaToast('❌ Error: ' + err, true);
      }
    }

    async function eliminarSesionMalla() {
      const sesId = Number(document.getElementById('mallaEditSesionId').value || 0);
      if (!sesId) return;
      if (!confirm('¿Quitar esta clase de la franja? El Constraint Validator verificará si alguna materia queda huérfana.')) return;
      try {
        const res = await fetch('/api/malla/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'actualizar_sesion_borrador', sesion_id: sesId, eliminar: true })
        });
        const data = await res.json();
        if (data.ok && data.borrador) {
          MALLA_DATA.borrador_activo = data.borrador;
          cerrarEditorSesionMalla();
          renderizarBorradorActivoMalla();
          _mallaToast('✅ Clase retirada y restricciones revalidadas.', false);
        }
      } catch (err) {
        _mallaToast('❌ Error: ' + err, true);
      }
    }

    async function generarBorradorMalla(aleatorio) {
      const fechaIni = document.getElementById('mallaFechaInicio').value || (MALLA_DATA && MALLA_DATA.proximo_lunes) || '';
      const diasHab = Number(document.getElementById('mallaDiasHabiles').value || 8);
      const numAulas = Number(document.getElementById('mallaNumAulas').value || 1);
      const incSab = document.getElementById('mallaIncluirSabado').checked;
      const incRec = document.getElementById('mallaIncluirReceso').checked;
      const cfg = (MALLA_DATA && MALLA_DATA.config) ? MALLA_DATA.config : {};
      const aulasBase = (cfg.aulas && cfg.aulas.length) ? cfg.aulas.slice() : ['Salón Teoría 1'];
      while (aulasBase.length < numAulas) aulasBase.push('Salón Teoría ' + (aulasBase.length + 1));

      _mallaToast('🧠 Ejecutando motor CSP de 8 días hábiles...', false);
      try {
        const res = await fetch('/api/malla/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'generar_borrador',
            fecha_inicio: fechaIni,
            dias_habiles: diasHab,
            incluir_sabado: incSab,
            incluir_receso: incRec,
            aulas: aulasBase.slice(0, numAulas),
            instructores: cfg.instructores || null,
            festivos: cfg.festivos || [],
            semilla: aleatorio ? Math.floor(Math.random() * 999999) : null
          })
        });
        const data = await res.json();
        if (data.ok) {
          await cargarMallaAcademica(false);
          _mallaToast('✅ ' + (data.message || 'Malla generada correctamente.'), false);
        } else {
          _mallaToast('⚠️ ' + (data.message || 'No se pudo generar la malla.'), true);
        }
      } catch (err) {
        _mallaToast('❌ Error generando malla: ' + err, true);
      }
    }

    async function seleccionarBorradorMalla(bid) {
      if (!bid) return;
      try {
        const res = await fetch('/api/malla/borrador?id=' + encodeURIComponent(bid));
        const data = await res.json();
        if (data.ok && data.borrador && MALLA_DATA) {
          MALLA_DATA.borrador_activo = data.borrador;
          renderizarBorradorActivoMalla();
        }
      } catch (err) {
        _mallaToast('❌ Error cargando borrador: ' + err, true);
      }
    }

    async function revalidarBorradorActual() {
      if (!MALLA_DATA || !MALLA_DATA.borrador_activo) return;
      const res = await fetch('/api/malla/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'validar_borrador', borrador_id: MALLA_DATA.borrador_activo.id })
      });
      const data = await res.json();
      if (data.ok && data.borrador) {
        MALLA_DATA.borrador_activo = data.borrador;
        renderizarBorradorActivoMalla();
        _mallaToast('✅ ' + data.message, false);
      }
    }

    async function publicarBorradorMallaGCal(forzar) {
      if (!MALLA_DATA || !MALLA_DATA.borrador_activo) {
        _mallaToast('⚠️ Primero genera un borrador de malla de 8 días.', true);
        return;
      }
      const b = MALLA_DATA.borrador_activo;
      const limpiar = document.getElementById('mallaLimpiarPrevios') ? document.getElementById('mallaLimpiarPrevios').checked : true;
      const calId = (document.getElementById('mallaCfgPrimaryCalId') ? document.getElementById('mallaCfgPrimaryCalId').value.trim() : '') || (MALLA_DATA.config && MALLA_DATA.config.primary_calendar_id) || '';
      if (!calId) {
        _mallaToast('⚠️ Primero configura tu Calendar ID destino en la sub-pestaña "⚙️ Conexión Google Calendar".', true);
        cambiarSubTabMalla('config', document.getElementById('btnMallaTabConfig'));
        return;
      }
      if (!forzar && !confirm('¿Publicar el borrador "' + b.nombre + '" (' + (b.sesiones || []).length + ' eventos) en el Google Calendar "' + calId + '"?')) return;

      _mallaToast('🚀 Publicando eventos en Google Calendar...', false);
      try {
        const res = await fetch('/api/malla/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'publicar_google_calendar',
            borrador_id: b.id,
            calendar_id: calId,
            limpiar_previos_malla: limpiar,
            forzar_con_alertas: Boolean(forzar)
          })
        });
        const data = await res.json();
        if (data.error_info) _mallaMostrarAlertaApi(data.error_info);
        if (data.ok) {
          if (data.borrador) MALLA_DATA.borrador_activo = data.borrador;
          renderizarBorradorActivoMalla();
          _mallaToast('✅ ' + data.message, false);
        } else {
          _mallaToast('⚠️ ' + (data.message || 'Error publicando en Google Calendar.'), true);
        }
      } catch (err) {
        _mallaToast('❌ Error de red publicando: ' + err, true);
      }
    }

    async function sincronizarHistoricoMalla() {
      _mallaToast('📥 Conectando con Google Calendar API y parseando histórico...', false);
      try {
        const res = await fetch('/api/malla/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'sincronizar_historico', dias_atras: 90, dias_adelante: 21 })
        });
        const data = await res.json();
        if (data.error_info) _mallaMostrarAlertaApi(data.error_info);
        if (data.ok) {
          _mallaMostrarAlertaApi(null);
          await cargarMallaAcademica(false);
          await cargarHistorialMalla();
          _mallaToast('✅ ' + data.message, false);
        } else {
          _mallaToast('⚠️ ' + (data.message || 'No se pudo sincronizar.'), true);
        }
      } catch (err) {
        _mallaToast('❌ Error sincronizando: ' + err, true);
      }
    }

    async function cargarPlantillaRealCeaMalla() {
      _mallaToast('🧪 Cargando y parseando Semana 49 real CEA Auto Oriente en SQLite...', false);
      try {
        const res = await fetch('/api/malla/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'cargar_plantilla_real' })
        });
        const data = await res.json();
        if (data.ok) {
          await cargarMallaAcademica(false);
          await cargarHistorialMalla();
          _mallaToast('✅ ' + data.message, false);
        } else {
          _mallaToast('⚠️ ' + (data.message || 'Error cargando plantilla.'), true);
        }
      } catch (err) {
        _mallaToast('❌ Error: ' + err, true);
      }
    }

    async function cargarHistorialMalla() {
      const tipo = document.getElementById('mallaHistFiltroTipo') ? document.getElementById('mallaHistFiltroTipo').value : 'TODOS';
      try {
        const res = await fetch('/api/malla/historial?tipo=' + encodeURIComponent(tipo) + '&limit=300');
        const data = await res.json();
        if (!data.ok) return;
        const st = data.estadisticas || {};
        const pt = st.por_tipo || {};
        const elTot = document.getElementById('mallaHistTotal');
        if (elTot) elTot.textContent = st.total_eventos || 0;
        const elRng = document.getElementById('mallaHistRango');
        if (elRng) elRng.textContent = st.fecha_min ? (st.fecha_min + ' al ' + st.fecha_max + (st.solo_demo ? ' (Plantilla CEA)' : ' (Google Calendar)')) : 'Sin eventos aún';
        const elTeo = document.getElementById('mallaHistTeoria');
        if (elTeo) elTeo.textContent = pt.CLASE_TEORICA || 0;
        const elIns = document.getElementById('mallaHistInst');
        if (elIns) elIns.textContent = pt.INSTRUCTOR_AUX || 0;
        const elBlq = document.getElementById('mallaHistBloq');
        if (elBlq) elBlq.textContent = (pt.BLOQUEO || 0) + (pt.RECESO || 0);

        const tbody = document.getElementById('mallaHistoricoTbody');
        if (!tbody) return;
        const evs = data.eventos || [];
        if (!evs.length) {
          tbody.innerHTML = '<tr><td colspan="7" style="text-align:center; padding:20px; color:#94a3b8;">No hay eventos históricos aún. Pulsa "🔄 Sincronizar desde GCal" o "🧪 Cargar Semana 49 Real".</td></tr>';
          return;
        }
        tbody.innerHTML = evs.map(e => {
          const badgeMap = {
            CLASE_TEORICA: '<span class="badge badge-success">📘 Teoría</span>',
            INSTRUCTOR_AUX: '<span class="badge badge-purple">👨‍🏫 Instructor</span>',
            BLOQUEO: '<span class="badge badge-danger">🚫 Bloqueo</span>',
            RECESO: '<span class="badge badge-warning">☕ Receso</span>',
            OTRO: '<span class="badge badge-info">Otro</span>'
          };
          return '<tr>'
            + '<td><b>' + escHtml(e.fecha) + '</b></td>'
            + '<td><code>' + escHtml(e.hora_inicio) + '–' + escHtml(e.hora_fin) + '</code></td>'
            + '<td>' + (badgeMap[e.tipo_evento] || escHtml(e.tipo_evento)) + '</td>'
            + '<td style="font-size:12px;">' + escHtml(e.summary_raw) + '</td>'
            + '<td><code>' + escHtml(e.materia_codigo || '-') + '</code></td>'
            + '<td>' + escHtml((e.categorias || []).join(', ') || '-') + '</td>'
            + '<td>' + escHtml(e.instructor || '-') + '</td>'
            + '</tr>';
        }).join('');
      } catch (err) {
        console.error('Error cargando historial malla:', err);
      }
    }

    async function guardarMateriaCatalogoMalla() {
      const mod = document.getElementById('matCatModulo').value;
      const ses = Number(document.getElementById('matCatSesion').value || 1);
      const tit = document.getElementById('matCatTitulo').value.trim();
      const col = document.getElementById('matCatColor').value;
      const inst = document.getElementById('matCatInstructor').value.trim();
      const cats = Array.from(document.querySelectorAll('.mat-cat-chk:checked')).map(x => x.value);
      const mods = [];
      if (cats.includes('A2')) mods.push('MOTO');
      if (cats.includes('B1')) mods.push('PARTICULAR');
      if (cats.includes('C1')) mods.push('PUBLICO');

      const res = await fetch('/api/malla/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'guardar_materia',
          modulo_base: mod,
          sesion_num: ses,
          titulo_canonico: tit || (mod + ' ' + ses + '---' + mods.join('-')),
          color_id: col,
          categorias: cats.length ? cats : ['A2', 'B1', 'C1'],
          modalidades: mods.length ? mods : ['MOTO', 'PARTICULAR', 'PUBLICO'],
          instructor_default: inst,
          obligatoria: true
        })
      });
      const data = await res.json();
      if (data.ok && MALLA_DATA) {
        MALLA_DATA.materias = data.materias || MALLA_DATA.materias;
        document.getElementById('matCatTitulo').value = '';
        renderizarCatalogoMalla();
        _mallaToast('✅ ' + data.message, false);
      } else {
        _mallaToast('⚠️ ' + (data.message || 'No se pudo guardar.'), true);
      }
    }

    async function toggleObligatoriaMateriaMalla(codigo) {
      if (!MALLA_DATA) return;
      const m = (MALLA_DATA.materias || []).find(x => x.codigo === codigo);
      if (!m) return;
      const res = await fetch('/api/malla/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'guardar_materia',
          codigo: m.codigo,
          modulo_base: m.modulo_base,
          sesion_num: m.sesion_num,
          titulo_canonico: m.titulo_canonico,
          modalidades: m.modalidades,
          categorias: m.categorias,
          color_id: m.color_id,
          obligatoria: !m.obligatoria
        })
      });
      const data = await res.json();
      if (data.ok) {
        MALLA_DATA.materias = data.materias || MALLA_DATA.materias;
        renderizarCatalogoMalla();
        _mallaToast('✅ Estado de obligatoriedad actualizado para ' + codigo, false);
      }
    }

    async function eliminarMateriaCatalogoMalla(codigo) {
      if (!confirm('¿Eliminar la materia ' + codigo + ' del catálogo?')) return;
      const res = await fetch('/api/malla/action', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'eliminar_materia', codigo: codigo })
      });
      const data = await res.json();
      if (data.ok && MALLA_DATA) {
        MALLA_DATA.materias = data.materias || [];
        renderizarCatalogoMalla();
        _mallaToast('✅ ' + data.message, false);
      }
    }

    async function probarConexionGCalMalla() {
      _mallaToast('🔍 Probando conexión con Google Calendar API (Service Account)...', false);
      try {
        const res = await fetch('/api/malla/calendars');
        const data = await res.json();
        if (data.error_info) _mallaMostrarAlertaApi(data.error_info);
        const wrap = document.getElementById('mallaDiscoveredCalsWrap');
        if (data.ok && data.connected) {
          _mallaMostrarAlertaApi(null);
          const cals = data.calendars || [];
          if (wrap) {
            wrap.style.display = 'block';
            if (!cals.length) {
              wrap.innerHTML = '✅ Conexión exitosa con la API. Si aún no aparecen calendarios en la lista, pega tu <b>Calendar ID</b> arriba (ej. <code>autorientecea@gmail.com</code>) y pulsa <b>Guardar y Verificar</b>.';
            } else {
              wrap.innerHTML = '<b>✅ Calendarios detectados (clic para usar):</b><div style="margin-top:6px; display:flex; flex-wrap:wrap; gap:6px;">'
                + cals.map(c => `<button type="button" class="btn btn-outline" style="padding:4px 8px; font-size:11.5px;" onclick="document.getElementById('mallaCfgPrimaryCalId').value='${escHtml(c.id)}'">📅 ${escHtml(c.summary)} (${escHtml(c.accessRole)})</button>`).join('')
                + '</div>';
            }
          }
          _mallaToast('✅ Google Calendar API conectada (' + cals.length + ' calendario(s) detectados).', false);
        } else {
          _mallaToast('⚠️ ' + ((data.error_info && data.error_info.mensaje) || 'No se pudo conectar.'), true);
        }
      } catch (err) {
        _mallaToast('❌ Error probando conexión: ' + err, true);
      }
    }

    async function guardarConfigCalendarioMalla() {
      const primId = document.getElementById('mallaCfgPrimaryCalId').value.trim();
      const insts = document.getElementById('mallaCfgInstructores').value.split(',').map(x => x.trim()).filter(Boolean);
      const aulas = document.getElementById('mallaCfgAulas').value.split(',').map(x => x.trim()).filter(Boolean);
      const fests = document.getElementById('mallaCfgFestivos').value.split(',').map(x => x.trim()).filter(Boolean);

      _mallaToast('💾 Guardando configuración y verificando acceso al calendario...', false);
      try {
        const res = await fetch('/api/malla/action', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'guardar_config_calendario',
            primary_calendar_id: primId,
            instructores: insts,
            aulas: aulas,
            festivos: fests,
            verificar_ahora: Boolean(primId)
          })
        });
        const data = await res.json();
        if (data.verificacion && data.verificacion.error_info) {
          _mallaMostrarAlertaApi(data.verificacion.error_info);
        } else if (data.verificacion && data.verificacion.ok) {
          _mallaMostrarAlertaApi(null);
        }
        await cargarMallaAcademica(false);
        _mallaToast((data.verificacion && !data.verificacion.ok ? '⚠️ ' : '✅ ') + (data.message || 'Configuración guardada.'), Boolean(data.verificacion && !data.verificacion.ok));
      } catch (err) {
        _mallaToast('❌ Error guardando configuración: ' + err, true);
      }
    }
  </script>
</body>
</html>
"""


class AuditorWebHandler(BaseHTTPRequestHandler):
    def _send_json(self, data: Dict[str, Any], status: int = 200, extra_headers: Optional[Dict[str, str]] = None) -> None:
        if isinstance(data, dict):
            if "error" in data and "message" not in data:
                data["message"] = str(data["error"])
            elif "mensaje" in data and "message" not in data:
                data["message"] = str(data["mensaje"])
            elif "message" in data and "error" not in data and not data.get("ok", True):
                data["error"] = str(data["message"])
        raw = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(raw)

    def _get_current_user(self) -> Optional[Dict[str, Any]]:
        cookie_hdr = self.headers.get("Cookie", "")
        if not cookie_hdr:
            return None
        c = SimpleCookie()
        try:
            c.load(cookie_hdr)
        except Exception:
            return None
        if COOKIE_NAME not in c:
            return None
        return _obtener_perfil_desde_token(c[COOKIE_NAME].value)

    def _is_authenticated(self) -> bool:
        return self._get_current_user() is not None

    def do_GET(self) -> None:
        if self.path == "/health":
            self._send_json({"ok": True, "service": "Auditor CEA Auto Oriente Multi-Curso"})
            return

        if self.path == "/logout":
            self.send_response(302)
            self.send_header("Location", "/login")
            self.send_header("Set-Cookie", f"{COOKIE_NAME}=; Path=/; HttpOnly; Max-Age=0; SameSite=Lax")
            self.end_headers()
            return

        if self.path == "/login":
            raw = HTML_LOGIN.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
            return

        # =====================================================================
        # SERVICIO EN LÍNEA 24/7: OBSERVATORIO NACIONAL DE SEGURIDAD VIAL (ANSV)
        # =====================================================================
        if self.path.startswith("/observatorio"):
            u_obs = self._get_current_user()
            es_admin_obs = bool(u_obs and u_obs.get("rol") == "ADMIN_TOTAL")
            raw = observatorio_vial_cea.renderizar_html_observatorio(es_admin=es_admin_obs).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
            return

        if self.path.startswith("/api/observatorio/logo"):
            rutas_logo = [
                BASE_DIR / "fallecidos" / "fallecidos" / "LOGO PEQUEÑO.png",
                BASE_DIR / "fallecidos" / "LOGO PEQUEÑO.png",
                BASE_DIR / "LOGO PEQUEÑO.png",
                BASE_DIR / "logo_autooriente.png",
                BASE_DIR / "SUBIR_A_GITHUB" / "logo_autooriente.png",
            ]
            logo_bytes = b""
            for rl in rutas_logo:
                if rl.exists():
                    logo_bytes = rl.read_bytes()
                    break
            if logo_bytes:
                self.send_response(200)
                self.send_header("Content-Type", "image/png")
                self.send_header("Content-Length", str(len(logo_bytes)))
                self.end_headers()
                self.wfile.write(logo_bytes)
            else:
                self.send_response(404)
                self.end_headers()
            return

        if self.path.startswith("/api/observatorio/data"):
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)
            anio = (qs.get("anio", ["Todos"])[0] or "Todos").strip()
            depto = (qs.get("departamento", ["Todos"])[0] or "Todos").strip()
            muni = (qs.get("municipio", ["Todos"])[0] or "Todos").strip()
            actor = (qs.get("actor_vial", ["Todos"])[0] or "Todos").strip()
            sexo = (qs.get("sexo", ["Todos"])[0] or "Todos").strip()
            res_obs = observatorio_vial_cea.observatorio_service.consultar(
                anio=anio,
                departamento=depto,
                municipio=muni,
                actor_vial=actor,
                sexo=sexo,
            )
            self._send_json(res_obs)
            return

        if self.path == "/evaluar" or self.path.startswith("/evaluar?"):
            raw_ev = HTML_EVALUACION_PUBLICA.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw_ev)))
            self.end_headers()
            self.wfile.write(raw_ev)
            return

        if self.path.startswith("/api/public/evaluacion_config"):
            try:
                cfg_pub = evaluacion_pedagogica_cea.evaluacion_service.obtener_config_formulario_publico()
                self._send_json(cfg_pub)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if not self._is_authenticated():
            if self.path.startswith("/api/"):
                self._send_json({"ok": False, "error": "Sesión expirada o no autorizada."}, 401)
            else:
                raw = HTML_LOGIN.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)
            return

        if self.path in ("/", "/index.html"):
            u_curr = self._get_current_user() or {
                "username": "recepcion",
                "nombre": "Recepción",
                "rol": "RECEPCIONISTA",
                "modulos": ["mod_clases", "mod_nomina", "mod_inasistencias", "mod_pesv"],
            }
            es_admin_total = u_curr.get("rol") == "ADMIN_TOTAL"
            mods_permitidos = u_curr.get("modulos") or ["mod_clases", "mod_nomina", "mod_inasistencias", "mod_pesv"]
            todos_ids = [m["id"] for m in MODULOS_CATALOGO]
            mods_ocultos = [] if es_admin_total else [m for m in todos_ids if m not in mods_permitidos]

            reglas_css = []
            for m_hide in mods_ocultos:
                reglas_css.append(f'#{m_hide}, .mod-btn[data-mod="{m_hide}"] {{ display: none !important; }}')
            if not es_admin_total:
                reglas_css.append('.admin-only-btn, #sheetsDrawer, #tarifasDrawer, #ansvAdminDrawer { display: none !important; }')
            if not es_admin_total and "mod_cartera" not in mods_permitidos:
                reglas_css.append('.cartera-only-btn { display: none !important; }')

            u_safe = {k: v for k, v in u_curr.items() if k != "password"}
            primer_mod = "mod_cartera" if (es_admin_total or "mod_cartera" in mods_permitidos) else (mods_permitidos[0] if mods_permitidos else "mod_clases")

            html_custom = HTML_DASHBOARD
            # Si el usuario no tiene permiso para mod_cartera, activar desde el servidor su primer módulo permitido
            if primer_mod != "mod_cartera":
                html_custom = html_custom.replace(
                    '<button type="button" class="mod-btn active" data-mod="mod_cartera"',
                    '<button type="button" class="mod-btn" data-mod="mod_cartera"',
                    1,
                )
                html_custom = html_custom.replace(
                    f'<button type="button" class="mod-btn" data-mod="{primer_mod}"',
                    f'<button type="button" class="mod-btn active" data-mod="{primer_mod}"',
                    1,
                )
                html_custom = html_custom.replace(
                    '<div id="mod_cartera" class="mod-section active">',
                    '<div id="mod_cartera" class="mod-section">',
                    1,
                )
                html_custom = html_custom.replace(
                    f'<div id="{primer_mod}" class="mod-section">',
                    f'<div id="{primer_mod}" class="mod-section active">',
                    1,
                )
                html_custom = html_custom.replace(
                    "let ACTIVE_MODULE = 'mod_cartera';",
                    f"let ACTIVE_MODULE = '{primer_mod}';",
                    1,
                )

            inject_head = (
                f"<style id='server-role-lock'>{' '.join(reglas_css)}</style>"
                f"<script>window.__INITIAL_USER__ = {json.dumps(u_safe, ensure_ascii=False)};</script>"
            )
            html_custom = html_custom.replace("</head>", inject_head + "</head>", 1)

            raw = html_custom.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
            return

        if self.path == "/api/me":
            u_curr = self._get_current_user()
            if not u_curr:
                self._send_json({"ok": False, "error": "No autenticado"}, 401)
                return
            u_safe = dict(u_curr)
            u_safe.pop("password", None)
            self._send_json({"ok": True, "user": u_safe})
            return

        if self.path == "/api/empleados":
            u_curr = self._get_current_user()
            if not u_curr:
                self._send_json({"ok": False, "error": "No autenticado"}, 401)
                return
            usuarios_map = _cargar_usuarios_empleados()
            lista_emp = list(usuarios_map.values())
            if u_curr.get("rol") != "ADMIN_TOTAL":
                # Si no es admin total, ocultar contraseñas de otros usuarios
                lista_emp = [
                    {**x, "password": "***"} for x in lista_emp if x.get("username") == u_curr.get("username")
                ]
            self._send_json({
                "ok": True,
                "empleados": lista_emp,
                "bitacora": _cargar_bitacora_empleados(),
            })
            return

        if self.path == "/api/data":
            u_curr = self._get_current_user() or {}
            if u_curr.get("rol") != "ADMIN_TOTAL" and "mod_cartera" not in (u_curr.get("modulos") or []):
                self._send_json({"ok": False, "restricted": True, "error": "Módulo financiero restringido a Gerencia."}, 403)
                return
            self._send_json({
                "ok": True,
                "filename": STATE["filename"],
                "ingresos_filename": STATE["ingresos_filename"],
                "periodicidad": STATE["periodicidad"],
                "updated_at": STATE["updated_at"],
                "tarifas_base": STATE["tarifas_base"],
                "hallazgos": STATE["hallazgos"],
            })
            return

        if self.path.startswith("/api/download/excel"):
            u_curr = self._get_current_user() or {}
            if u_curr.get("rol") != "ADMIN_TOTAL" and "mod_cartera" not in (u_curr.get("modulos") or []):
                self._send_json({"ok": False, "error": "Descarga financiera restringida a Gerencia."}, 403)
                return
            excel_bytes = STATE.get("excel_bytes") or b""
            fecha_str = datetime.date.today().strftime("%Y%m%d")
            fname = f"Auditoria_CEA_{STATE['periodicidad']}_{fecha_str}.xlsx"
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.send_header("Content-Length", str(len(excel_bytes)))
            self.end_headers()
            self.wfile.write(excel_bytes)
            return

        if self.path.startswith("/api/download/pdf"):
            u_curr = self._get_current_user() or {}
            if u_curr.get("rol") != "ADMIN_TOTAL" and "mod_cartera" not in (u_curr.get("modulos") or []):
                self._send_json({"ok": False, "error": "Descarga financiera restringida a Gerencia."}, 403)
                return
            pdf_bytes = STATE.get("pdf_bytes") or b""
            fecha_str = datetime.date.today().strftime("%Y%m%d")
            fname = f"Resumen_Ejecutivo_CEA_{STATE['periodicidad']}_{fecha_str}.pdf"
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.send_header("Content-Length", str(len(pdf_bytes)))
            self.end_headers()
            self.wfile.write(pdf_bytes)
            return

        if self.path.startswith("/api/bot/overview"):
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)
            if (qs.get("forzar", ["0"])[0] or "0").strip() == "1":
                try:
                    with clases_core.sheets_service._cache_lock:
                        clases_core.sheets_service._cache_lecturas.clear()
                except Exception:
                    pass
            p_nomina = (qs.get("periodo_nomina", ["mes"])[0] or "mes").strip()
            inst_nomina = (qs.get("instructor_nomina", ["TODOS"])[0] or "TODOS").strip()
            p_inas = (qs.get("periodo_inasistencias", ["todo"])[0] or "todo").strip()
            est_inas = (qs.get("estado_inasistencias", ["TODOS"])[0] or "TODOS").strip()
            p_mant = (qs.get("periodo_mantenimientos", ["todo"])[0] or "todo").strip()
            placa_mant = (qs.get("placa_mantenimientos", ["TODAS"])[0] or "TODAS").strip()

            panorama = clases_core.sheets_service.obtener_panorama_web(
                periodo_nomina=p_nomina,
                instructor_nomina=inst_nomina,
                periodo_inasistencias=p_inas,
                estado_inasistencias=est_inas,
                periodo_mantenimientos=p_mant,
                placa_mantenimientos=placa_mant,
                hallazgos_cartera=STATE.get("hallazgos") if ((self._get_current_user() or {}).get("rol") == "ADMIN_TOTAL" or "mod_cartera" in ((self._get_current_user() or {}).get("modulos") or [])) else None,
            )
            self._send_json(panorama)
            return

        if self.path.startswith("/api/bot/pdf/alumno"):
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)
            q_val = (qs.get("q", [""])[0] or "").strip()
            cat_val = (qs.get("cat", ["A2"])[0] or "A2").strip().upper()
            res_al = clases_core.sheets_service.obtener_historial_alumno(q_val)
            alumno = res_al.get("alumno") or {"cedula": q_val, "nombre": q_val or "ALUMNO CEA", "categoria": cat_val, "telefono": ""}
            if cat_val and cat_val in clases_core.FORMATOS_OFICIALES:
                alumno["categoria"] = cat_val
            registros = [
                r for r in (res_al.get("registros") or [])
                if not cat_val or str(r.get("categoria", "")).strip().upper() == cat_val
            ] or (res_al.get("registros") or [])
            pdf_buf = clases_core.generar_pdf_seguimiento(alumno, registros)
            pdf_bytes = pdf_buf.getvalue()
            safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", str(alumno.get("nombre", "Alumno")))
            fname = f"Seguimiento_Clases_{alumno.get('categoria', 'CEA')}_{safe_name}.pdf"
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.send_header("Content-Length", str(len(pdf_bytes)))
            self.end_headers()
            self.wfile.write(pdf_bytes)
            return

        if self.path.startswith("/api/bot/pdf/nomina"):
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)
            inst = (qs.get("instructor", ["TODOS"])[0] or "TODOS").strip()
            periodo = (qs.get("periodo", ["mes"])[0] or "mes").strip()
            reporte = clases_core.sheets_service.obtener_clases_por_instructor_periodo(inst, periodo)
            pdf_buf = clases_core.generar_pdf_liquidacion_instructor(reporte)
            pdf_bytes = pdf_buf.getvalue()
            safe_inst = re.sub(r"[^A-Za-z0-9_-]+", "_", inst)
            fname = f"Nomina_Liquidacion_{safe_inst}_{periodo}.pdf"
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.send_header("Content-Length", str(len(pdf_bytes)))
            self.end_headers()
            self.wfile.write(pdf_bytes)
            return

        if self.path.startswith("/api/bot/pdf/inasistencias"):
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)
            alumno_q = (qs.get("alumno", [""])[0] or "").strip()
            if alumno_q:
                datos_al = clases_core.sheets_service.buscar_inasistencias_alumno(alumno_q)
                pdf_buf = clases_core.generar_pdf_inasistencias_individual(datos_al)
                safe_al = re.sub(r"[^A-Za-z0-9_-]+", "_", alumno_q)
                fname = f"Inasistencias_Alumno_{safe_al}.pdf"
            else:
                periodo = (qs.get("periodo", ["todo"])[0] or "todo").strip()
                estado = (qs.get("estado", ["TODOS"])[0] or "TODOS").strip()
                datos_per = clases_core.sheets_service.obtener_inasistencias_periodo(periodo, estado)
                pdf_buf = clases_core.generar_pdf_inasistencias_periodo(datos_per)
                fname = f"Reporte_Inasistencias_{periodo}_{estado}.pdf"
            pdf_bytes = pdf_buf.getvalue()
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.send_header("Content-Length", str(len(pdf_bytes)))
            self.end_headers()
            self.wfile.write(pdf_bytes)
            return

        if self.path.startswith("/api/bot/pdf/mantenimientos"):
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)
            periodo = (qs.get("periodo", ["todo"])[0] or "todo").strip()
            placa = (qs.get("placa", ["TODAS"])[0] or "TODAS").strip()
            datos_mt = clases_core.sheets_service.obtener_mantenimientos_periodo(periodo, placa)
            pdf_buf = clases_core.generar_pdf_mantenimientos_pesv(datos_mt)
            pdf_bytes = pdf_buf.getvalue()
            fname = f"PESV_SISI_F2_08_{placa}_{periodo}.pdf"
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.send_header("Content-Length", str(len(pdf_bytes)))
            self.end_headers()
            self.wfile.write(pdf_bytes)
            return

        if self.path.startswith("/api/bot/robot_log"):
            cfg = _cargar_robot_config()
            cfg_safe = {
                "tg_chat": cfg.get("tg_chat", ""),
                "wa_url": cfg.get("wa_url", ""),
                "wa_phone": cfg.get("wa_phone", ""),
            }
            self._send_json({
                "ok": True,
                "config": cfg_safe,
                "bitacora": _cargar_robot_bitacora(),
            })
            return

        if self.path.startswith("/api/bot/download_robot_script"):
            script_path = BASE_DIR / "robot_gestor_cea.py"
            if script_path.exists():
                raw_script = script_path.read_bytes()
            else:
                raw_script = b"# robot_gestor_cea.py\n"
            self.send_response(200)
            self.send_header("Content-Type", "text/x-python; charset=utf-8")
            self.send_header("Content-Disposition", 'attachment; filename="robot_gestor_cea.py"')
            self.send_header("Content-Length", str(len(raw_script)))
            self.end_headers()
            self.wfile.write(raw_script)
            return

        if self.path.startswith("/api/bot/download_agenda_script"):
            script_path = BASE_DIR / "bot_agenda_cea.py"
            if script_path.exists():
                raw_script = script_path.read_bytes()
            else:
                raw_script = b"# bot_agenda_cea.py\n"
            self.send_response(200)
            self.send_header("Content-Type", "text/x-python; charset=utf-8")
            self.send_header("Content-Disposition", 'attachment; filename="bot_agenda_cea.py"')
            self.send_header("Content-Length", str(len(raw_script)))
            self.end_headers()
            self.wfile.write(raw_script)
            return

        if self.path.startswith("/api/bot/agenda"):
            try:
                res_ag = bot_agenda_cea.obtener_panorama_agenda_web()
                self._send_json(res_ag)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path.startswith("/api/bot/whatsapp_crm"):
            try:
                res_wa = crm_whatsapp_cea.obtener_panorama_whatsapp_crm(STATE.get("hallazgos"))
                self._send_json(res_wa)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path.startswith("/api/bot/evaluacion_pedagogica"):
            try:
                parsed = urllib.parse.urlparse(self.path)
                qs = urllib.parse.parse_qs(parsed.query)
                forzar = (qs.get("forzar", ["0"])[0] == "1")
                res_ev = evaluacion_pedagogica_cea.evaluacion_service.obtener_panorama_pedagogico(forzar=forzar)
                self._send_json(res_ev)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path.startswith("/api/bot/runt_control"):
            try:
                parsed = urllib.parse.urlparse(self.path)
                qs = urllib.parse.parse_qs(parsed.query)
                forzar = (qs.get("forzar", ["0"])[0] == "1")
                res_rc = runt_control_cea.runt_service.obtener_panorama_runt_web(forzar=forzar)
                self._send_json(res_rc)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path.startswith("/api/malla/panorama"):
            try:
                parsed = urllib.parse.urlparse(self.path)
                qs = urllib.parse.parse_qs(parsed.query)
                bid_raw = (qs.get("borrador_id", [""])[0] or "").strip()
                bid = int(bid_raw) if bid_raw.isdigit() else None
                check_gcal = (qs.get("check_gcal", ["0"])[0] == "1")
                res_m = malla_academica.obtener_panorama_malla(borrador_id=bid, verificar_gcal=check_gcal)
                self._send_json(res_m)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path.startswith("/api/malla/calendars"):
            try:
                res_c = malla_academica.calendar_config.listar_calendarios_disponibles()
                self._send_json(res_c)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path.startswith("/api/malla/historial"):
            try:
                parsed = urllib.parse.urlparse(self.path)
                qs = urllib.parse.parse_qs(parsed.query)
                f_ini = (qs.get("desde", [""])[0] or "").strip()
                f_fin = (qs.get("hasta", [""])[0] or "").strip()
                tipo = (qs.get("tipo", ["TODOS"])[0] or "TODOS").strip()
                modulo = (qs.get("modulo", ["TODOS"])[0] or "TODOS").strip()
                lim = int((qs.get("limit", ["250"])[0] or "250"))
                evs = malla_academica.db_models.listar_eventos_historicos(
                    fecha_desde=f_ini,
                    fecha_hasta=f_fin,
                    tipo_evento=tipo,
                    modulo_base=modulo,
                    limit=min(1000, max(10, lim)),
                )
                stats = malla_academica.db_models.obtener_estadisticas_historicas()
                self._send_json({"ok": True, "eventos": evs, "estadisticas": stats})
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path.startswith("/api/malla/borrador"):
            try:
                parsed = urllib.parse.urlparse(self.path)
                qs = urllib.parse.parse_qs(parsed.query)
                bid_raw = (qs.get("id", [""])[0] or "").strip()
                if not bid_raw.isdigit():
                    self._send_json({"ok": False, "message": "ID de borrador inválido."}, 400)
                    return
                b_obj = malla_academica.db_models.obtener_borrador_completo(int(bid_raw))
                if not b_obj:
                    self._send_json({"ok": False, "message": "Borrador no encontrado."}, 404)
                    return
                self._send_json({"ok": True, "borrador": b_obj})
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        self.send_response(404)
        self.end_headers()

    def do_POST(self) -> None:
        try:
            self._handle_post()
        except Exception as exc:
            logger.exception("Error inesperado en do_POST (%s)", self.path)
            try:
                self._send_json({"ok": False, "message": f"Error procesando solicitud: {exc}", "error": str(exc)}, 500)
            except Exception:
                pass

    def _handle_post(self) -> None:
        if self.path == "/api/login":
            length = int(self.headers.get("Content-Length", "0"))
            body_raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                payload = json.loads(body_raw.decode("utf-8"))
            except Exception:
                payload = {}
            user_in = str(payload.get("username", "")).strip()
            pass_in = str(payload.get("password", ""))
            perfil_login = _autenticar_usuario(user_in, pass_in)
            if perfil_login:
                token = _generar_token_sesion(perfil_login["username"])
                cookie_val = f"{COOKIE_NAME}={token}; Path=/; HttpOnly; Max-Age=604800; SameSite=Lax"
                _registrar_bitacora_empleado(
                    usuario=perfil_login["username"],
                    nombre=perfil_login.get("nombre", user_in),
                    rol=perfil_login.get("rol", "RECEPCIONISTA"),
                    accion="INICIO_SESION",
                    detalle=f"Ingresó al sistema web ({', '.join(perfil_login.get('modulos', []))})",
                )
                self._send_json({"ok": True, "rol": perfil_login.get("rol"), "nombre": perfil_login.get("nombre")}, 200, extra_headers={"Set-Cookie": cookie_val})
            else:
                time.sleep(0.6)
                self._send_json({"ok": False, "error": "Usuario o contraseña incorrectos."}, 401)
            return

        if self.path == "/api/public/evaluacion_submit":
            length = int(self.headers.get("Content-Length", "0"))
            body_raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                payload = json.loads(body_raw.decode("utf-8"))
            except Exception:
                payload = {}
            res_sub = evaluacion_pedagogica_cea.evaluacion_service.registrar_evaluacion_web(payload)
            self._send_json(res_sub, 200 if res_sub.get("ok") else 400)
            return

        if not self._is_authenticated():
            self._send_json({"ok": False, "error": "No autorizado. Inicie sesión primero."}, 401)
            return

        if self.path == "/api/observatorio/sync":
            u_curr = self._get_current_user() or {}
            if u_curr.get("rol") != "ADMIN_TOTAL":
                self._send_json({"ok": False, "message": "Acción restringida: Solo Gerencia (ADMIN_TOTAL) puede actualizar datos del Observatorio."}, 403)
                return
            ok_s, msg_s = observatorio_vial_cea.observatorio_service.sincronizar_con_ansv_ahora()
            _registrar_bitacora_empleado(
                u_curr.get("username", "admin"),
                u_curr.get("nombre", "Administrador"),
                u_curr.get("rol", "ADMIN_TOTAL"),
                "SYNC_OBSERVATORIO_ANSV",
                msg_s,
            )
            self._send_json({"ok": ok_s, "message": msg_s})
            return

        if self.path == "/api/observatorio/upload_csv":
            u_curr = self._get_current_user() or {}
            if u_curr.get("rol") != "ADMIN_TOTAL":
                self._send_json({"ok": False, "message": "Acción restringida: Solo Gerencia (ADMIN_TOTAL) puede cargar archivos CSV al Observatorio."}, 403)
                return
            try:
                content_type = self.headers.get("Content-Type", "")
                length = int(self.headers.get("Content-Length", "0"))
                raw_body = self.rfile.read(length) if length > 0 else b""
                parts = _parse_multipart_binary(content_type, raw_body)
                if "file" not in parts:
                    self._send_json({"ok": False, "message": "No se recibió el archivo CSV."}, 400)
                    return
                fn_csv, csv_bytes = parts["file"]
                ok_u, msg_u = observatorio_vial_cea.observatorio_service.guardar_csv_manual(
                    filename=fn_csv or "datos_ansv.csv",
                    file_bytes=csv_bytes,
                )
                _registrar_bitacora_empleado(
                    u_curr.get("username", "admin"),
                    u_curr.get("nombre", "Administrador"),
                    u_curr.get("rol", "ADMIN_TOTAL"),
                    "UPLOAD_CSV_ANSV",
                    msg_u,
                )
                self._send_json({"ok": ok_u, "message": msg_u})
            except Exception as exc:
                self._send_json({"ok": False, "message": f"Error al guardar CSV: {exc}"}, 500)
            return

        if self.path == "/api/upload":
            try:
                content_type = self.headers.get("Content-Type", "")
                length = int(self.headers.get("Content-Length", "0"))
                raw_body = self.rfile.read(length) if length > 0 else b""
                parts = _parse_multipart_binary(content_type, raw_body)

                file_bytes = None
                filename = "matriculas.xlsx"
                ingresos_bytes = None
                ingresos_filename = ""
                periodicidad = "ANUAL"

                if "file" in parts:
                    fn, payload = parts["file"]
                    file_bytes = payload
                    if fn:
                        filename = fn

                if "ingresos_file" in parts:
                    fn_ing, payload_ing = parts["ingresos_file"]
                    # Si el usuario seleccionó por error el mismo archivo de matrículas en ambos campos,
                    # ignorar el segundo para no duplicar ni alterar el cruce.
                    if payload_ing and fn_ing and payload_ing != file_bytes:
                        ingresos_bytes = payload_ing
                        ingresos_filename = fn_ing

                if "periodicidad" in parts:
                    _, val_p = parts["periodicidad"]
                    if val_p:
                        periodicidad = val_p.decode("utf-8", errors="ignore").strip() or "ANUAL"

                modo_bd = "INCORPORAR"
                if "modo_bd" in parts:
                    _, val_m = parts["modo_bd"]
                    if val_m:
                        modo_bd = val_m.decode("utf-8", errors="ignore").strip().upper() or "INCORPORAR"
                modo_incorporar = modo_bd != "REEMPLAZAR"

                if not file_bytes and not ingresos_bytes:
                    self._send_json({"ok": False, "error": "No se recibió ningún archivo (Matrículas ni Ingresos)."}, 400)
                    return

                hallazgos = procesar_y_actualizar_estado(
                    origen=file_bytes,
                    filename=filename if file_bytes else (STATE.get("filename") or "Base_Historica_CEA.json"),
                    periodicidad=periodicidad,
                    origen_ingresos=ingresos_bytes,
                    ingresos_filename=ingresos_filename,
                    modo_incorporar=modo_incorporar,
                )
                meta_h = hallazgos.get("metadata") or {}
                m_stats = meta_h.get("merge_stats") or {}
                ing_stats = meta_h.get("ingresos_stats") or m_stats.get("ingresos_stats") or None
                self._send_json({
                    "ok": True,
                    "filename": STATE.get("filename") or filename,
                    "ingresos_filename": STATE.get("ingresos_filename") or ingresos_filename,
                    "periodicidad": periodicidad,
                    "modo_bd": modo_bd,
                    "merge_stats": m_stats,
                    "ingresos_stats": ing_stats,
                    "updated_at": STATE["updated_at"],
                    "hallazgos": hallazgos,
                })
            except Exception as exc:
                logger.exception("Error procesando archivos subidos")
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path == "/api/tarifas":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
                nuevas_tarifas = body.get("tarifas", {})
                if STATE["raw_matriculas_bytes"]:
                    hallazgos = procesar_y_actualizar_estado(
                        STATE["raw_matriculas_bytes"],
                        filename=STATE["filename"],
                        periodicidad=STATE["periodicidad"],
                        origen_ingresos=STATE["raw_ingresos_bytes"],
                        ingresos_filename=STATE["ingresos_filename"],
                        tarifas_base=nuevas_tarifas,
                    )
                    self._send_json({
                        "ok": True,
                        "filename": STATE["filename"],
                        "ingresos_filename": STATE["ingresos_filename"],
                        "periodicidad": STATE["periodicidad"],
                        "hallazgos": hallazgos,
                    })
                else:
                    self._send_json({"ok": False, "error": "No hay archivo cargado."}, 400)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 500)
            return

        if self.path in ("/api/send/email", "/api/send/telegram"):
            length = int(self.headers.get("Content-Length", "0"))
            body_raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                payload = json.loads(body_raw.decode("utf-8"))
            except Exception:
                payload = {}

            if not STATE["hallazgos"]:
                self._send_json({"ok": False, "message": "Primero carga un archivo de matrículas."}, 400)
                return

            if self.path == "/api/send/email":
                email_extra = [payload.get("email", "").strip()] if payload.get("email") else None
                ok, msg_out = auditor_cea.enviar_correo_auditoria(
                    STATE["hallazgos"],
                    STATE["excel_bytes"],
                    STATE["pdf_bytes"],
                    periodicidad=STATE["periodicidad"],
                    destinatarios_extra=email_extra,
                )
                self._send_json({"ok": ok, "message": msg_out})
                return

            if self.path == "/api/send/telegram":
                chat_id = payload.get("chat_id", "").strip() or None
                ok, msg_out = auditor_cea.enviar_telegram_auditoria_sync(
                    STATE["hallazgos"],
                    STATE["excel_bytes"],
                    STATE["pdf_bytes"],
                    periodicidad=STATE["periodicidad"],
                    chat_id=chat_id,
                )
                self._send_json({"ok": ok, "message": msg_out})
                return

        if self.path == "/api/bot/action":
            length = int(self.headers.get("Content-Length", "0"))
            body_raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                payload = json.loads(body_raw.decode("utf-8"))
            except Exception:
                payload = {}

            action = str(payload.get("action", "")).strip()
            u_sesion = self._get_current_user() or {"username": AUDITOR_USER, "nombre": "Administrador", "rol": "ADMIN_TOTAL"}
            u_tag = f"{u_sesion.get('nombre', 'Usuario')} ({u_sesion.get('username', '')})"

            if action == "cartera_guardar_matricula_manual":
                existentes = STATE.get("registros_historicos") or []
                if not existentes:
                    existentes, _ = auditor_cea.cargar_bd_historica()
                meta_actual = dict(STATE.get("metadata_historica") or (STATE.get("hallazgos") or {}).get("metadata") or {})
                corte_dt = auditor_cea._parse_date(meta_actual.get("fecha_final")) or datetime.datetime.now()
                tarifas_usar = STATE.get("tarifas_base") or dict(auditor_cea.TARIFAS_BASE_DEFAULT)

                nuevos_regs, reg_guardado, msg_acc = auditor_cea.guardar_o_actualizar_matricula_manual(
                    datos=payload,
                    existentes=existentes,
                    fecha_corte=corte_dt,
                    tarifas_base=tarifas_usar,
                )
                hallazgos = _recalcular_estado_desde_bd_historica(
                    registros=nuevos_regs,
                    metadata=meta_actual,
                    filename=STATE.get("filename") or "Base_Historica_CEA.xlsx",
                    periodicidad=STATE.get("periodicidad") or "ANUAL",
                    ingresos_filename=STATE.get("ingresos_filename") or "",
                    tarifas_base=tarifas_usar,
                )
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "ACTUALIZAR_BD_CARTERA",
                    msg_acc,
                )
                self._send_json({
                    "ok": True,
                    "message": msg_acc,
                    "registro": reg_guardado,
                    "filename": STATE["filename"],
                    "ingresos_filename": STATE["ingresos_filename"],
                    "periodicidad": STATE["periodicidad"],
                    "updated_at": STATE["updated_at"],
                    "hallazgos": hallazgos,
                })
                return

            if action == "empleado_guardar":
                if u_sesion.get("rol") != "ADMIN_TOTAL":
                    self._send_json({"ok": False, "message": "Solo el Administrador General puede crear o modificar permisos de empleados."}, 403)
                    return
                u_new = str(payload.get("username", "")).strip()
                p_new = str(payload.get("password", "")).strip()
                nom_new = str(payload.get("nombre", "")).strip()
                rol_new = str(payload.get("rol", "RECEPCIONISTA")).strip().upper()
                mods_new = payload.get("modulos") or ["mod_cartera", "mod_clases", "mod_nomina", "mod_inasistencias", "mod_pesv"]
                if not u_new or not p_new or not nom_new:
                    self._send_json({"ok": False, "message": "Faltan datos del empleado (usuario, contraseña o nombre)."}, 400)
                    return
                usuarios_map = _cargar_usuarios_empleados()
                usuarios_map[u_new.lower()] = {
                    "username": u_new,
                    "password": p_new,
                    "nombre": nom_new,
                    "rol": rol_new,
                    "cargo": f"{rol_new} ({len(mods_new)} módulos)",
                    "modulos": list(mods_new),
                    "activo": True,
                }
                _guardar_usuarios_empleados(usuarios_map)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "PERMISOS_EMPLEADO",
                    f"Configuró usuario '{u_new}' ({nom_new} - {rol_new}) con acceso a: {', '.join(mods_new)}"
                )
                self._send_json({
                    "ok": True,
                    "message": f"Usuario '{u_new}' ({nom_new}) guardado con acceso a {len(mods_new)} módulo(s).",
                })
                return

            if action == "empleado_eliminar":
                if u_sesion.get("rol") != "ADMIN_TOTAL":
                    self._send_json({"ok": False, "message": "Solo el Administrador General puede eliminar cuentas."}, 403)
                    return
                u_del = str(payload.get("username", "")).strip().lower()
                if u_del == AUDITOR_USER.lower():
                    self._send_json({"ok": False, "message": "No puedes eliminar la cuenta principal de Gerencia."}, 400)
                    return
                usuarios_map = _cargar_usuarios_empleados()
                if u_del in usuarios_map:
                    eliminado = usuarios_map.pop(u_del)
                    _guardar_usuarios_empleados(usuarios_map)
                    _registrar_bitacora_empleado(
                        u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                        "ELIMINAR_EMPLEADO",
                        f"Eliminó cuenta '{u_del}' ({eliminado.get('nombre', '')})"
                    )
                self._send_json({"ok": True, "message": f"Cuenta '{u_del}' eliminada."})
                return

            if action == "conectar_sheets":
                raw_json = str(payload.get("credentials_json", "")).strip()
                try:
                    parsed_cred = json.loads(raw_json)
                    if "refresh_token" in parsed_cred and "client_id" in parsed_cred:
                        bot_agenda_cea.TOKEN_CALENDAR_PATH.write_text(raw_json, encoding="utf-8")
                        self._send_json({
                            "ok": True,
                            "message": "Token OAuth de Google Calendar guardado y conectado exitosamente.",
                        })
                        return
                except Exception:
                    pass
                res = clases_core.sheets_service.configurar_credenciales_en_vivo(raw_json)
                if isinstance(res, tuple):
                    res = {"ok": bool(res[0]), "message": str(res[1])}
                self._send_json(res)
                return

            if action == "registrar_alumno":
                cedula = str(payload.get("cedula", "")).strip()
                nombre = str(payload.get("nombre", "")).strip().upper()
                categoria = str(payload.get("categoria", "A2")).strip().upper()
                estado = str(payload.get("estado", "")).strip()
                telefono = str(payload.get("telefono", "")).strip()
                estado_runt = str(payload.get("estado_runt", "")).strip() or None
                fecha_runt = str(payload.get("fecha_runt", "")).strip()
                fecha_primera_clase = str(payload.get("fecha_primera_clase", "")).strip()
                orig_cedula = str(payload.get("orig_cedula", "")).strip()
                orig_nombre = str(payload.get("orig_nombre", "")).strip()
                orig_categoria = str(payload.get("orig_categoria", "")).strip()
                res_ed = clases_core.sheets_service.editar_alumno_completo(
                    cedula=cedula,
                    nombre=nombre,
                    categoria=categoria,
                    estado=estado,
                    estado_runt=estado_runt,
                    fecha_runt=fecha_runt,
                    fecha_primera_clase=fecha_primera_clase,
                    telefono=telefono,
                    orig_cedula=orig_cedula,
                    orig_nombre=orig_nombre,
                    orig_categoria=orig_categoria,
                )
                extra_cl = f" • {res_ed.get('clases_actualizadas', 0)} clase(s) sincronizadas" if res_ed.get("clases_actualizadas") else ""
                _registrar_bitacora_empleado(u_sesion["username"], u_sesion["nombre"], u_sesion["rol"], "EDITAR_ALUMNO", f"Actualizó alumno {nombre} ({categoria} - CC {cedula} - {estado or 'En curso'} - {estado_runt or 'No Registrado RUNT'})")
                self._send_json({
                    "ok": bool(res_ed.get("ok")),
                    "message": f"Alumno {nombre} ({categoria} - C.C. {cedula} - {res_ed.get('Estado', 'En curso')}) guardado ({res_ed.get('Estado_RUNT', 'No Registrado RUNT')}){extra_cl}.",
                })
                return

            if action == "estado_runt_alumno":
                cedula = str(payload.get("cedula", "")).strip()
                nombre = str(payload.get("nombre", "")).strip().upper()
                categoria = str(payload.get("categoria", "A2")).strip().upper()
                estado_runt = str(payload.get("estado_runt", "Cargue RUNT")).strip()
                res_r = clases_core.sheets_service.actualizar_estado_runt_alumno(
                    documento_o_nombre=cedula or nombre,
                    categoria=categoria,
                    estado_runt=estado_runt,
                    nombre_alumno=nombre,
                )
                est_final = res_r.get("Estado_RUNT", estado_runt)
                # Sincronizar también hacia la hoja de Control Digital RUNT (1XHbqfDa7dK5CWcgWKNgJZiXN_OSrjJCEJJu8F4z-u2M)
                try:
                    es_carg = est_final == "Cargue RUNT"
                    metas_c = {"A1": (25, 3, 8), "A2": (25, 3, 15), "B1": (25, 5, 20), "C1": (30, 5, 30), "RECAT_C1": (8, 0, 8)}.get(categoria, (25, 3, 15))
                    runt_control_cea.runt_service.guardar_o_actualizar_practica_runt({
                        "cedula": cedula,
                        "nombre": nombre or res_r.get("Nombre_Completo", ""),
                        "categoria": categoria,
                        "prioridad": "Termino" if es_carg else "EN PRACTICA",
                        "teoria": metas_c[0],
                        "taller": metas_c[1],
                        "practica": metas_c[2] if es_carg else 0,
                        "estado_runt": "CARGADO RUNT" if es_carg else "PENDIENTE RUNT",
                        "cargue_diario": "PRACTICA" if es_carg else "",
                    })
                except Exception:
                    pass
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "CONTROL_RUNT",
                    f"Marcó '{est_final}' para {nombre or cedula} (Categoría {categoria})"
                )
                self._send_json({
                    "ok": True,
                    "message": (
                        f"✅ {nombre or cedula} ({categoria}) marcado como 'Cargue RUNT' y ocultado del listado pendiente."
                        if est_final == "Cargue RUNT"
                        else f"⏳ {nombre or cedula} ({categoria}) devuelto a 'No Registrado RUNT' (visible en pendientes)."
                    ),
                    "alumno": res_r,
                })
                return

            if action == "registrar_clase":
                cedula = str(payload.get("cedula", "")).strip()
                alumno = str(payload.get("alumno", "")).strip().upper()
                categoria = str(payload.get("categoria", "A2")).strip().upper()
                instructor = str(payload.get("instructor", "")).strip().upper()
                clases_str = str(payload.get("clases_str", "1, 2")).strip()
                nums = [int(x) for x in re.findall(r"\d+", clases_str)] or [1]
                clases_core.sheets_service.asegurar_alumno(cedula, alumno, categoria, "")
                ahora_col = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-5)))
                ts_str = ahora_col.strftime("%Y-%m-%d %H:%M:%S")
                f_str = ahora_col.strftime("%Y-%m-%d")
                h_str = ahora_col.strftime("%H:%M:%S")
                clases_fmt = clases_core.formatear_clases(nums)
                tema_auto = clases_core.obtener_temas_para_clases(categoria, nums)
                fila_idx = clases_core.sheets_service.registrar_clase(
                    timestamp=ts_str,
                    fecha_reporte=f_str,
                    hora_reporte=h_str,
                    instructor=instructor,
                    id_alumno=cedula,
                    nombre_alumno=alumno,
                    categoria=categoria,
                    clases_reportadas=clases_fmt,
                    tema_registrado=tema_auto,
                    url_foto_drive="Registrado en Web",
                    validacion_horario="EN TIEMPO (WEB)",
                    observacion_instructor=f"Registrado por {u_tag} desde Dashboard Web",
                )
                self._send_json({
                    "ok": bool(fila_idx),
                    "message": f"Clase(s) {clases_fmt} registrada(s) para {alumno} ({categoria}) con {instructor}.",
                })
                return

            if action == "registrar_inasistencia":
                res_in = clases_core.sheets_service.registrar_inasistencia(
                    documento_alumno=str(payload.get("cedula", "")).strip(),
                    nombre_alumno=str(payload.get("alumno", "")).strip().upper(),
                    categoria=str(payload.get("categoria", "B1")).strip().upper(),
                    clases_faltadas="No especificada",
                    nombre_instructor=str(payload.get("instructor", "")).strip().upper(),
                    no_horas=2,
                    valor_hora=25000,
                    estado=str(payload.get("estado_pago", "Pendiente Pago")).strip(),
                    fecha=str(payload.get("fecha_clase", "")).strip(),
                    hora=str(payload.get("hora_programada", "")).strip(),
                )
                self._send_json({
                    "ok": bool(res_in),
                    "message": f"Inasistencia #{res_in.get('Consecutivo', '')} registrada y sincronizada con el Bot.",
                })
                return

            if action == "estado_inasistencia":
                fila = str(payload.get("fila", "")).strip()
                nuevo_estado = str(payload.get("estado_pago", "Cancelo Efectivo")).strip()
                res_up = clases_core.sheets_service.actualizar_estado_inasistencia(fila, nuevo_estado)
                _registrar_bitacora_empleado(u_sesion["username"], u_sesion["nombre"], u_sesion["rol"], "COBRO_INASISTENCIA", f"Actualizó inasistencia #{fila} a {nuevo_estado}")
                self._send_json({
                    "ok": res_up is not None,
                    "message": f"Inasistencia #{fila} actualizada a {nuevo_estado}.",
                })
                return

            if action == "registrar_mantenimiento":
                res_mt = clases_core.sheets_service.registrar_mantenimiento(
                    placa=str(payload.get("placa", "")).strip().upper(),
                    tipo_mantenimiento=str(payload.get("tipo_mantenimiento", "PREVENTIVO")).strip(),
                    establecimiento=str(payload.get("taller", "TALLER AUTORIZADO")).strip().upper(),
                    nit_cc="0",
                    actividad_realizada=str(payload.get("actividad", "")).strip().upper(),
                    nombre_tecnico=str(payload.get("mecanico", "")).strip().upper(),
                    rol="MECANICO",
                    observaciones=f"Registrado desde Web por {u_tag}",
                    kilometraje_actual=str(payload.get("kilometraje", "0")).strip(),
                )
                self._send_json({
                    "ok": bool(res_mt),
                    "message": f"Mantenimiento registrado en SISI-F2-08 para placa {res_mt.get('Placa', '')}.",
                })
                return

            if action == "vehiculo_agregar":
                res_vh = clases_core.sheets_service.agregar_vehiculo_pesv(
                    placa=str(payload.get("placa", "")).strip().upper(),
                    tipo=str(payload.get("tipo", "CARRO")).strip().upper(),
                    categoria=str(payload.get("categoria", "B1")).strip().upper(),
                    marca=str(payload.get("marca", "")).strip().upper(),
                )
                self._send_json({
                    "ok": bool(res_vh.get("ok")),
                    "message": f"Vehículo {res_vh.get('placa', '')} activo en flota PESV.",
                })
                return

            if action == "vehiculo_retirar":
                res_ret = clases_core.sheets_service.retirar_vehiculo_pesv(
                    placa=str(payload.get("placa", "")).strip().upper(),
                )
                self._send_json({
                    "ok": bool(res_ret.get("ok")),
                    "message": f"Vehículo {res_ret.get('placa', '')} retirado de flota activa.",
                })
                return

            if action == "robot_guardar_config":
                cfg_saved = _guardar_robot_config(payload)
                self._send_json({
                    "ok": True,
                    "message": f"Configuración guardada (Telegram Chat: {cfg_saved.get('tg_chat') or 'Predeterminado'}, WhatsApp: +{cfg_saved.get('wa_phone')}).",
                })
                return

            if action == "robot_despachar_reporte":
                reporte_tipo = str(payload.get("reporte", "CARTERA_PDF")).strip().upper()
                canal = str(payload.get("canal", "TELEGRAM")).strip().upper()
                chat_id = str(payload.get("chat_id", "")).strip()
                wa_phone = str(payload.get("wa_phone", "")).strip()
                alumno_q = str(payload.get("alumno_q", "")).strip()
                cat_val = str(payload.get("categoria", "A2")).strip().upper()
                fecha_str = datetime.date.today().strftime("%Y%m%d")

                file_bytes = b""
                fname = f"Reporte_CEA_{fecha_str}.pdf"
                download_path = "/api/download/pdf"
                caption_extra = "Reporte Oficial CEA Auto Oriente"

                if reporte_tipo == "CARTERA_PDF":
                    file_bytes = STATE.get("pdf_bytes") or b""
                    fname = f"Resumen_Ejecutivo_Cartera_CEA_{fecha_str}.pdf"
                    download_path = "/api/download/pdf"
                    caption_extra = "📊 Dictamen Ejecutivo de Cartera y Auditoría Multi-Curso"
                elif reporte_tipo == "CARTERA_EXCEL":
                    file_bytes = STATE.get("excel_bytes") or b""
                    fname = f"Auditoria_Cartera_MultiPestana_CEA_{fecha_str}.xlsx"
                    download_path = "/api/download/excel"
                    caption_extra = "📗 Libro Excel Multi-Pestaña de Auditoría y Cartera CEA"
                elif reporte_tipo in ("FICHA_ALUMNO", "ALUMNO_F59"):
                    q_usar = alumno_q or "SEGUNDO MURILLO"
                    res_al = clases_core.sheets_service.obtener_historial_alumno(q_usar)
                    alumno = res_al.get("alumno") or {"cedula": q_usar, "nombre": q_usar, "categoria": cat_val, "telefono": ""}
                    if cat_val and cat_val in clases_core.FORMATOS_OFICIALES:
                        alumno["categoria"] = cat_val
                    registros = [
                        r for r in (res_al.get("registros") or [])
                        if not cat_val or str(r.get("categoria", "")).strip().upper() == cat_val
                    ] or (res_al.get("registros") or [])
                    pdf_buf = clases_core.generar_pdf_seguimiento(alumno, registros)
                    file_bytes = pdf_buf.getvalue()
                    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", str(alumno.get("nombre", "Alumno")))
                    fname = f"Ficha_Seguimiento_{alumno.get('categoria', 'A2')}_{safe_name}.pdf"
                    download_path = f"/api/bot/pdf/alumno?q={urllib.parse.quote(q_usar)}&cat={urllib.parse.quote(cat_val)}"
                    caption_extra = f"🎓 Ficha Oficial de Clases Prácticas — {alumno.get('nombre')} ({alumno.get('categoria')})"
                elif reporte_tipo == "NOMINA_PDF":
                    rep_nom = clases_core.sheets_service.obtener_clases_por_instructor_periodo("TODOS", "mes")
                    file_bytes = clases_core.generar_pdf_liquidacion_instructor(rep_nom).getvalue()
                    fname = f"Nomina_Liquidacion_Instructores_{fecha_str}.pdf"
                    download_path = "/api/bot/pdf/nomina?instructor=TODOS&periodo=mes"
                    caption_extra = "👨‍🏫 Liquidación Mensual de Instructores y Auditoría de Horarios"
                elif reporte_tipo == "INASISTENCIAS_PDF":
                    rep_in = clases_core.sheets_service.obtener_inasistencias_periodo("todo", "TODOS")
                    file_bytes = clases_core.generar_pdf_inasistencias_periodo(rep_in).getvalue()
                    fname = f"Reporte_Inasistencias_CEA_{fecha_str}.pdf"
                    download_path = "/api/bot/pdf/inasistencias?periodo=todo&estado=TODOS"
                    caption_extra = "🚫 Reporte Consolidado de Inasistencias y Recaudo"
                elif reporte_tipo == "PESV_PDF":
                    rep_mt = clases_core.sheets_service.obtener_mantenimientos_periodo("todo", "TODAS")
                    file_bytes = clases_core.generar_pdf_mantenimientos_pesv(rep_mt).getvalue()
                    fname = f"PESV_SISI_F2_08_Flota_{fecha_str}.pdf"
                    download_path = "/api/bot/pdf/mantenimientos?periodo=todo&placa=TODAS"
                    caption_extra = "🔧 Historial Oficial PESV SISI-F2-08 — Mantenimiento de Flota CEA"

                if not file_bytes:
                    self._send_json({"ok": False, "message": "No se pudo generar el archivo solicitado."}, 400)
                    return

                res_arch = _clasificar_y_respaldar_archivo(
                    filename=fname,
                    file_bytes=file_bytes,
                    canal=canal,
                    chat_id=chat_id,
                    wa_phone=wa_phone,
                )
                res_arch["download_url"] = download_path
                if canal in ("WHATSAPP", "AMBOS") and not res_arch.get("wa_url"):
                    _, _, wa_link = _despachar_whatsapp_api_o_link(
                        file_bytes, fname, caption_extra, phone=wa_phone, download_path=download_path
                    )
                    res_arch["wa_url"] = wa_link
                self._send_json(res_arch)
                return

            if action == "agenda_conectar_config":
                res_cfg = bot_agenda_cea.configurar_credenciales_agenda_en_vivo(
                    tg_token=str(payload.get("tg_token", "")).strip(),
                    chat_id=str(payload.get("chat_id", "")).strip(),
                    calendar_token_json=str(payload.get("calendar_token_json", "")).strip(),
                )
                self._send_json(res_cfg)
                return

            if action == "agenda_crear_evento":
                ok_ev, msg_ev = bot_agenda_cea.crear_evento_agenda(
                    titulo=str(payload.get("titulo") or payload.get("summary") or "").strip(),
                    fecha=str(payload.get("fecha", "")).strip(),
                    hora=str(payload.get("hora", "09:00")).strip(),
                    duracion_min=int(payload.get("duracion_min") or 60),
                    es_diario=bool(payload.get("es_diario") or payload.get("recurrente_diario")),
                    responsable=str(payload.get("responsable") or payload.get("descripcion") or "Gerencia CEA").strip(),
                    chat_id_override=str(payload.get("chat_id", "")).strip(),
                )
                self._send_json({"ok": ok_ev, "message": msg_ev})
                return

            if action == "agenda_eliminar_evento":
                ok_del, msg_del = bot_agenda_cea.eliminar_evento_agenda(
                    ev_id=str(payload.get("id") or payload.get("event_id") or "").strip()
                )
                self._send_json({"ok": ok_del, "message": msg_del})
                return

            if action == "agenda_recordar_telegram":
                ok_tg, msg_tg = bot_agenda_cea.enviar_recordatorio_telegram_agenda(
                    titulo=str(payload.get("titulo", "Recordatorio Agenda CEA")).strip(),
                    fecha=str(payload.get("fecha", "")).strip(),
                    hora=str(payload.get("hora", "")).strip(),
                    responsable=str(payload.get("responsable", "CEA Auto Oriente")).strip(),
                    chat_id=str(payload.get("chat_id", "")).strip(),
                )
                self._send_json({"ok": ok_tg, "message": msg_tg})
                return

            if action == "baul_guardar_item":
                ok_b, msg_b = bot_agenda_cea.guardar_item_baul(
                    titulo=str(payload.get("titulo", "")).strip(),
                    contenido=str(payload.get("contenido", "")).strip(),
                    categoria=str(payload.get("categoria", "NOTA")).strip(),
                    origen="Dashboard Web",
                    notificar_tg=True,
                    chat_id=str(payload.get("chat_id", "")).strip(),
                )
                self._send_json({"ok": ok_b, "message": msg_b})
                return

            if action == "baul_eliminar_item":
                ok_bd, msg_bd = bot_agenda_cea.eliminar_item_baul(
                    item_id=str(payload.get("id", "")).strip()
                )
                self._send_json({"ok": ok_bd, "message": msg_bd})
                return

            if action == "baul_enviar_telegram":
                ok_bt, msg_bt = bot_agenda_cea.enviar_item_baul_telegram(
                    item_id=str(payload.get("id", "")).strip(),
                    chat_id=str(payload.get("chat_id", "")).strip(),
                )
                self._send_json({"ok": ok_bt, "message": msg_bt})
                return

            if action == "wa_registrar_lead":
                ok_wl, msg_wl = crm_whatsapp_cea.registrar_o_actualizar_lead(payload)
                self._send_json({"ok": ok_wl, "message": msg_wl})
                return

            if action == "wa_cambiar_estado":
                ok_st, msg_st = crm_whatsapp_cea.cambiar_estado_lead(
                    lead_id=str(payload.get("id", "")).strip(),
                    nuevo_estado=str(payload.get("estado_ia") or payload.get("estado") or "REMARKETING_ENVIADO").strip(),
                    incrementar_remarketing=bool(payload.get("incrementar_remarketing", False)),
                )
                self._send_json({"ok": ok_st, "message": msg_st})
                return

            if action == "wa_importar_lote":
                cnt_imp, msg_imp = crm_whatsapp_cea.importar_lote_whatsapp_texto(
                    texto_bruto=str(payload.get("texto") or payload.get("raw_text") or ""),
                    categoria_default=str(payload.get("categoria_default", "A2")).strip(),
                )
                self._send_json({"ok": cnt_imp > 0, "count": cnt_imp, "message": msg_imp})
                return

            if action == "wa_guardar_plantilla":
                cod = str(payload.get("codigo", "IA_RECUPERACION_50")).strip()
                txt = str(payload.get("texto", "")).strip()
                nom = str(payload.get("nombre") or crm_whatsapp_cea.PLANTILLAS_DEFAULT.get(cod, {}).get("nombre") or cod)
                crm_whatsapp_cea.guardar_plantilla(codigo=cod, nombre=nom, texto=txt)
                self._send_json({"ok": True, "message": f"Plantilla '{nom}' actualizada y lista para remarketing."})
                return

            if action == "runt_guardar_practica":
                res_rp = runt_control_cea.runt_service.guardar_o_actualizar_practica_runt(payload)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "REPORTE_RUNT_DIGITAL",
                    res_rp.get("message", "Actualizó conteo RUNT")
                )
                self._send_json(res_rp)
                return

            if action == "runt_cambiar_no_runt":
                fila_nr = int(payload.get("fila") or 0)
                est_nr = str(payload.get("estado_registro", "REGISTRADO")).strip()
                nov_nr = str(payload.get("novedad", "")).strip()
                res_nr = runt_control_cea.runt_service.cambiar_estado_no_runt(fila_nr, est_nr, nov_nr)
                self._send_json(res_nr)
                return

            if action == "runt_limpiar_no_runt":
                res_lnr = runt_control_cea.runt_service.limpiar_no_runt_ya_en_practica()
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "LIMPIAR_NO_RUNT",
                    res_lnr.get("message", "Limpió filas ya pasadas en pestaña No runt")
                )
                self._send_json(res_lnr)
                return

            if action == "runt_sincronizar_bot":
                res_sb = runt_control_cea.runt_service.sincronizar_clases_bot_a_runt()
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "SINCRONIZAR_BOT_A_RUNT",
                    res_sb.get("message", "Sincronizó horas prácticas del Bot hacia hoja RUNT")
                )
                self._send_json(res_sb)
                return

            if action == "runt_configurar_sheet":
                nuevo_id = str(payload.get("sheet_id", "")).strip()
                res_cs = runt_control_cea.runt_service.cambiar_sheet_id(nuevo_id)
                self._send_json(res_cs)
                return

            if action == "runt_cargue_masivo":
                res_cm = runt_control_cea.runt_service.cargue_masivo_teoria_o_taller(payload)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "CARGUE_MASIVO_RUNT",
                    res_cm.get("message", "Cargue masivo Teoría/Taller RUNT")
                )
                self._send_json(res_cm)
                return

            if action == "runt_deshacer_masivo":
                res_dm = runt_control_cea.runt_service.deshacer_o_restaurar_cargue_masivo(payload)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "DESHACER_MASIVO_RUNT",
                    res_dm.get("message", "Revirtió cargue masivo RUNT")
                )
                self._send_json(res_dm)
                return

            if action == "runt_sumar_practica_individual":
                res_sp = runt_control_cea.runt_service.sumar_lote_practica_individual(payload)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "REPORTE_PRACTICA_RUNT",
                    res_sp.get("message", "Sumó horas prácticas individuales RUNT")
                )
                self._send_json(res_sp)
                return

            if action == "runt_reiniciar_vencido":
                res_rv = runt_control_cea.runt_service.reiniciar_curso_vencido_con_sancion(payload)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "REINICIO_RUNT_SANCION",
                    res_rv.get("message", "Reinició curso vencido con sanción económica")
                )
                self._send_json(res_rv)
                return

            if action == "runt_fijar_fecha_registro_masivo":
                res_fr = runt_control_cea.runt_service.actualizar_fecha_registro_runt_masivo(payload)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "FECHA_REGISTRO_RUNT_MASIVO",
                    res_fr.get("message", "Actualizó Fecha Registro RUNT (Columna G)")
                )
                self._send_json(res_fr)
                return

            if action == "guardar_observacion_pedagogica":
                res_obs = evaluacion_pedagogica_cea.evaluacion_service.guardar_observacion(payload)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "OBSERVACION_PEDAGOGICA",
                    res_obs.get("message", "Registró observación pedagógica de alumno")
                )
                self._send_json(res_obs)
                return

            if action == "marcar_refuerzo_superado":
                res_sup = evaluacion_pedagogica_cea.evaluacion_service.marcar_refuerzo_superado(
                    id_obs=str(payload.get("id_obs", "")),
                    documento=str(payload.get("documento", "")),
                    nombre_alumno=str(payload.get("nombre_alumno", "")),
                    categoria=str(payload.get("categoria", "")),
                )
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "REFUERZO_SUPERADO",
                    res_sup.get("message", "Marcó refuerzo pedagógico como superado")
                )
                self._send_json(res_sup)
                return

            if action == "gestionar_instructor_evaluacion":
                res_gi = evaluacion_pedagogica_cea.evaluacion_service.guardar_o_cambiar_estado_instructor(
                    nombre=str(payload.get("nombre", "")),
                    estado=str(payload.get("estado", "ACTIVO")),
                    tipo=str(payload.get("tipo", "PRÁCTICO / TEÓRICO")),
                )
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "GESTION_INSTRUCTOR_EVAL",
                    res_gi.get("message", "Actualizó estado de instructor")
                )
                self._send_json(res_gi)
                return

            self._send_json({"ok": False, "message": f"Acción desconocida: {action}"}, 400)
            return

        if self.path == "/api/malla/action":
            u_sesion = self._get_current_user() or {"username": "admin", "nombre": "Administrador", "rol": "ADMIN_TOTAL", "modulos": []}
            if u_sesion.get("rol") != "ADMIN_TOTAL" and "mod_malla_teorica" not in (u_sesion.get("modulos") or []):
                self._send_json({"ok": False, "message": "No tienes permisos para gestionar la Malla Teórica."}, 403)
                return
            length = int(self.headers.get("Content-Length", "0"))
            body_raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                payload = json.loads(body_raw.decode("utf-8"))
            except Exception:
                payload = {}
            action = str(payload.get("action", "")).strip()

            if action == "guardar_config_calendario":
                updates = {}
                for k in (
                    "primary_calendar_id",
                    "secondary_calendar_ids",
                    "auth_mode",
                    "dias_historico_sync",
                    "dias_futuro_sync",
                    "incluir_sabado",
                    "incluir_receso",
                    "festivos",
                    "instructores",
                    "aulas",
                    "max_dias_ciclo",
                ):
                    if k in payload:
                        updates[k] = payload[k]
                cfg_new = malla_academica.calendar_config.guardar_config_calendario(updates)
                verif = None
                if cfg_new.get("primary_calendar_id") and payload.get("verificar_ahora", True):
                    verif = malla_academica.calendar_config.registrar_calendario_compartido(cfg_new["primary_calendar_id"])
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "MALLA_CONFIG_CALENDAR",
                    f"Actualizó configuración de Google Calendar Académico ({cfg_new.get('primary_calendar_id', '')})"
                )
                self._send_json({
                    "ok": True,
                    "config": cfg_new,
                    "verificacion": verif,
                    "message": (verif.get("message") if isinstance(verif, dict) and verif.get("message") else "Configuración de calendario guardada."),
                })
                return

            if action == "sincronizar_historico":
                cids = payload.get("calendar_ids")
                dias_atras = int(payload.get("dias_atras") or 90)
                dias_adelante = int(payload.get("dias_adelante") or 21)
                res_sync = malla_academica.calendar_parser.sincronizar_historico_desde_google(
                    calendar_ids=cids,
                    dias_atras=dias_atras,
                    dias_adelante=dias_adelante,
                )
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "MALLA_SYNC_HISTORICO",
                    res_sync.get("message", "Sincronizó histórico de Google Calendar")
                )
                self._send_json(res_sync)
                return

            if action == "cargar_plantilla_real":
                res_pl = malla_academica.calendar_parser.cargar_plantilla_historica_cea()
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "MALLA_PLANTILLA_CEA",
                    res_pl.get("message", "Cargó plantilla histórica real CEA")
                )
                self._send_json(res_pl)
                return

            if action == "guardar_materia":
                mat_saved = malla_academica.db_models.upsert_materia(payload)
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "MALLA_GUARDAR_MATERIA",
                    f"Guardó materia {mat_saved['codigo']} ({mat_saved['titulo_canonico']})"
                )
                self._send_json({
                    "ok": True,
                    "materia": mat_saved,
                    "materias": malla_academica.db_models.listar_materias(),
                    "message": f"Materia '{mat_saved['codigo']}' guardada en el catálogo.",
                })
                return

            if action == "eliminar_materia":
                cod = str(payload.get("codigo", "")).strip()
                deleted = malla_academica.db_models.eliminar_materia(cod)
                self._send_json({
                    "ok": deleted,
                    "materias": malla_academica.db_models.listar_materias(),
                    "message": f"Materia '{cod}' eliminada." if deleted else f"No se encontró '{cod}'.",
                })
                return

            if action == "generar_borrador":
                res_gen = malla_academica.scheduler_engine.generar_malla_csp(
                    fecha_inicio=str(payload.get("fecha_inicio") or ""),
                    dias_habiles=int(payload.get("dias_habiles") or 8),
                    incluir_sabado=bool(payload.get("incluir_sabado", True)),
                    incluir_receso=bool(payload.get("incluir_receso", True)),
                    festivos=payload.get("festivos"),
                    instructores=payload.get("instructores"),
                    aulas=payload.get("aulas"),
                    categorias_objetivo=payload.get("categorias_objetivo"),
                    respetar_bloqueos_hist=bool(payload.get("respetar_bloqueos_hist", True)),
                    llenar_todas_las_franjas=bool(payload.get("llenar_todas_las_franjas", True)),
                    semilla=payload.get("semilla"),
                    nombre_borrador=str(payload.get("nombre") or ""),
                    calendar_id=str(payload.get("calendar_id") or ""),
                    guardar_en_bd=True,
                )
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "MALLA_GENERAR_CSP",
                    res_gen.get("message", "Generó borrador de malla 8 días")
                )
                self._send_json(res_gen)
                return

            if action == "actualizar_sesion_borrador":
                sid = int(payload.get("sesion_id") or 0)
                updates = dict(payload)
                # Si eligió un materia_codigo del catálogo, autocompletar metadatos
                cod_nuevo = str(payload.get("materia_codigo") or "").strip().upper()
                if cod_nuevo and not payload.get("eliminar"):
                    cat_map = {m["codigo"]: m for m in malla_academica.db_models.listar_materias()}
                    if cod_nuevo in cat_map:
                        mc = cat_map[cod_nuevo]
                        updates["modulo_base"] = mc["modulo_base"]
                        updates["sesion_num"] = mc["sesion_num"]
                        updates["titulo_evento"] = payload.get("titulo_evento") or mc["titulo_canonico"]
                        updates["modalidades"] = mc["modalidades"]
                        updates["categorias"] = mc["categorias"]
                        updates["color_id"] = mc["color_id"]
                        updates["tipo_evento"] = "CLASE_TEORICA"
                bid = malla_academica.db_models.actualizar_sesion_borrador(sid, updates)
                if not bid:
                    self._send_json({"ok": False, "message": "Sesión no encontrada."}, 404)
                    return
                borrador_reval = malla_academica.scheduler_engine.revalidar_borrador_en_bd(bid)
                self._send_json({
                    "ok": True,
                    "borrador": borrador_reval,
                    "message": "Sesión actualizada y validada en tiempo real.",
                })
                return

            if action == "validar_borrador":
                bid = int(payload.get("borrador_id") or 0)
                borrador_reval = malla_academica.scheduler_engine.revalidar_borrador_en_bd(bid)
                if not borrador_reval:
                    self._send_json({"ok": False, "message": "Borrador no encontrado."}, 404)
                    return
                self._send_json({
                    "ok": True,
                    "borrador": borrador_reval,
                    "message": f"Validación actualizada — Semáforo {borrador_reval['semaforo']} ({borrador_reval['score_optimizacion']}/100).",
                })
                return

            if action == "publicar_google_calendar":
                bid = int(payload.get("borrador_id") or 0)
                cid = str(payload.get("calendar_id") or "").strip()
                limpiar = bool(payload.get("limpiar_previos_malla", True))
                forzar = bool(payload.get("forzar_con_alertas", False))
                res_pub = malla_academica.publicar_borrador_en_google(
                    borrador_id=bid,
                    calendar_id=cid,
                    limpiar_previos_malla=limpiar,
                    forzar_con_alertas=forzar,
                )
                _registrar_bitacora_empleado(
                    u_sesion["username"], u_sesion["nombre"], u_sesion["rol"],
                    "MALLA_PUBLICAR_GCAL",
                    res_pub.get("message", f"Publicó borrador #{bid} en Google Calendar")
                )
                self._send_json(res_pub)
                return

            if action == "eliminar_borrador":
                bid = int(payload.get("borrador_id") or 0)
                ok_del = malla_academica.db_models.eliminar_borrador(bid)
                self._send_json({
                    "ok": ok_del,
                    "borradores": malla_academica.db_models.listar_borradores(limit=15),
                    "message": f"Borrador #{bid} eliminado." if ok_del else "Borrador no encontrado.",
                })
                return

            self._send_json({"ok": False, "message": f"Acción de malla desconocida: {action}"}, 400)
            return

        if self.path == "/api/bot/robot_upload":
            try:
                content_type = self.headers.get("Content-Type", "")
                length = int(self.headers.get("Content-Length", "0"))
                raw_body = self.rfile.read(length) if length > 0 else b""
                parts = _parse_multipart_binary(content_type, raw_body)
                if "file" not in parts:
                    self._send_json({"ok": False, "message": "No se recibió ningún archivo."}, 400)
                    return
                fn, fbytes = parts["file"]
                filename = fn or "documento.pdf"
                canal = "SOLO_CLASIFICAR"
                if "canal" in parts and parts["canal"][1]:
                    canal = parts["canal"][1].decode("utf-8", errors="ignore").strip() or "SOLO_CLASIFICAR"
                chat_id = ""
                if "chat_id" in parts and parts["chat_id"][1]:
                    chat_id = parts["chat_id"][1].decode("utf-8", errors="ignore").strip()
                wa_phone = ""
                if "wa_phone" in parts and parts["wa_phone"][1]:
                    wa_phone = parts["wa_phone"][1].decode("utf-8", errors="ignore").strip()

                res_up = _clasificar_y_respaldar_archivo(
                    filename=filename,
                    file_bytes=fbytes,
                    canal=canal,
                    chat_id=chat_id,
                    wa_phone=wa_phone,
                )
                self._send_json(res_up)
            except Exception as exc:
                self._send_json({"ok": False, "message": f"Error clasificando archivo: {exc}"}, 500)
            return

        self.send_response(404)
        self.end_headers()

    def log_message(self, format: str, *args: Any) -> None:
        return


def _loop_keep_alive() -> None:
    while True:
        time.sleep(600)
        if RENDER_EXTERNAL_URL:
            try:
                urllib.request.urlopen(f"{RENDER_EXTERNAL_URL.rstrip('/')}/health", timeout=15).read()
            except Exception:
                pass


def main() -> None:
    server = ThreadingHTTPServer(("0.0.0.0", PORT), AuditorWebHandler)
    threading.Thread(target=_loop_keep_alive, daemon=True).start()
    logger.info("🌐 Dashboard Web Multi-Curso de Auditoría CEA activo en http://0.0.0.0:%s", PORT)
    server.serve_forever()


if __name__ == "__main__":
    main()
