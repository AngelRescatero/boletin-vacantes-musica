#!/usr/bin/env python3
"""
Boletín Diario — Vacantes y Oposiciones de Música Secundaria (590-016)
Automatización 100 % en la nube (GitHub Actions + Python + Gmail SMTP/IMAP + Gemini/GitHub Models).

Cada día a las 12:00h (hora de Madrid):
  1. Revisa avisos personales recientes en Gmail (IMAP solo lectura, sin marcar como leídos).
  2. Comprueba en vivo los portales oficiales del Grupo 1 (Andalucía SIPRI, Madrid PADI,
     Ceuta bolsa en tiempo real + Ministerio, Castilla y León lista dinámica, La Rioja y Asturias).
  3. Comprueba en vivo los portales oficiales del Grupo 2 (Castilla-La Mancha oferta telemática,
     Murcia listas abiertas 141, Melilla, Aragón oferta extraordinaria PDF y Extremadura Profex).
  4. Rastrea nuevas bolsas extraordinarias y plazos de inscripción/convocatorias de oposiciones
     de Música Secundaria (590-016) en toda España.
  5. Redacta un parte claro, verificado y escaneable con enlaces directos y lo envía por correo.
"""

from __future__ import annotations

import argparse
import calendar
import email
import email.header
import email.utils
import html
import http.cookiejar
import imaplib
import io
import json
import os
import re
import smtplib
import socket
import ssl
import subprocess
import sys
import unicodedata
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
from typing import Any
from urllib.parse import urljoin
from zoneinfo import ZoneInfo

import feedparser

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None  # type: ignore[assignment]

# GitHub Actions (ubuntu-latest) no tiene salida IPv6; priorizamos IPv4 para
# evitar errores "Errno 101: Network is unreachable" en portales con DNS IPv6.
_orig_getaddrinfo = socket.getaddrinfo


def _ipv4_first_getaddrinfo(host, port, family=0, type=0, proto=0, flags=0):
    res = _orig_getaddrinfo(host, port, family, type, proto, flags)
    ipv4 = [r for r in res if r[0] == socket.AF_INET]
    return ipv4 if ipv4 else res


socket.getaddrinfo = _ipv4_first_getaddrinfo

ROOT_DIR = Path(__file__).resolve().parent
SOURCES_FILE = ROOT_DIR / "sources.json"
STATE_FILE = ROOT_DIR / "state" / "seen_items.json"
MADRID_TZ = ZoneInfo("Europe/Madrid")

DIAS_SEMANA = [
    "Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"
]
MESES = [
    "", "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
]

BROWSER_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)

HTTP_HEADERS = {
    "User-Agent": BROWSER_UA,
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "es-ES,es;q=0.9",
}

MUSIC_RE = re.compile(
    r"(?:\bm[uú]sica\b|\b0?590[\s./-]*016\b|\b00590016\b|\b1[01]590016\b)",
    re.IGNORECASE,
)


def make_ssl_context() -> ssl.SSLContext:
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    return ctx


def normalize_text(text: str) -> str:
    text = unicodedata.normalize("NFD", text or "")
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return text.lower()


def strip_html(raw: str) -> str:
    if not raw:
        return ""
    clean = re.sub(r"<(script|style|svg|noscript)[^>]*>.*?</\1>", " ", raw, flags=re.S | re.I)
    clean = re.sub(r"<[^>]+>", " ", clean)
    clean = html.unescape(clean)
    return re.sub(r"\s+", " ", clean).strip()


def html_to_lines(raw: str) -> list[str]:
    if not raw:
        return []
    body = re.sub(r"<(script|style|svg|noscript)[^>]*>.*?</\1>", " ", raw, flags=re.S | re.I)
    txt = html.unescape(re.sub(r"<[^>]+>", "\n", body))
    return [re.sub(r"\s+", " ", ln).strip() for ln in txt.splitlines() if ln.strip()]


def format_spanish_date(dt: datetime) -> str:
    return f"{DIAS_SEMANA[dt.weekday()]}, {dt.day} de {MESES[dt.month]} de {dt.year}"


def load_json(path: Path, default: Any) -> Any:
    if not path.exists():
        return default
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def save_state(state: dict[str, Any]) -> None:
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    state["seen_urls"] = state.get("seen_urls", [])[-600:]
    with STATE_FILE.open("w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def should_run_now(
    madrid_now: datetime, target_hour: int, state: dict[str, Any], force: bool
) -> tuple[bool, str]:
    """
    GitHub Actions ejecuta cron en UTC, así que programamos 10:00 UTC (verano CEST)
    y 11:00 UTC (invierno CET) y dejamos que este filtro garantice un único envío
    diario a las 12:00h de Madrid en cualquier época del año.
    """
    if force:
        return True, "Ejecución forzada (--force / --dry-run o disparo manual)."

    today_str = madrid_now.strftime("%Y-%m-%d")
    if state.get("last_sent_date") == today_str:
        return False, f"Ya se envió el boletín hoy ({today_str})."

    event_name = os.getenv("GITHUB_EVENT_NAME", "")
    if event_name == "schedule":
        if madrid_now.hour != target_hour:
            return (
                False,
                f"Hora actual en Madrid: {madrid_now.strftime('%H:%M')} "
                f"(esperando las {target_hour:02d}:00). Se omite esta franja UTC.",
            )

    return True, f"Hora válida en Madrid: {madrid_now.strftime('%Y-%m-%d %H:%M')}."


def fetch_bytes(
    url: str,
    timeout: int = 18,
    max_bytes: int = 4_000_000,
    prefer_curl: bool = False,
    data: bytes | None = None,
    extra_headers: dict[str, str] | None = None,
    opener: urllib.request.OpenerDirector | None = None,
) -> bytes:
    """Descarga una URL con urllib y respaldo automático con curl (útil para WAF/TLS como larioja.org)."""
    headers = dict(HTTP_HEADERS)
    if extra_headers:
        headers.update(extra_headers)

    if not prefer_curl:
        try:
            req = urllib.request.Request(url, data=data, headers=headers)
            if opener is not None:
                with opener.open(req, timeout=timeout) as resp:
                    return resp.read(max_bytes)
            with urllib.request.urlopen(req, context=make_ssl_context(), timeout=timeout) as resp:
                return resp.read(max_bytes)
        except Exception as exc:
            if data is not None:
                raise exc
            # Caemos a curl si urllib falla (p. ej. 403 por huella TLS en larioja.org)
            prefer_curl = True

    if prefer_curl:
        cmd = [
            "curl",
            "-4",
            "-sL",
            "--max-time",
            str(timeout),
            "-A",
            BROWSER_UA,
            url,
        ]
        res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False)
        if res.returncode == 0 and res.stdout:
            return res.stdout[:max_bytes]
        raise RuntimeError(f"curl falló ({res.returncode}) para {url}: {res.stderr.decode('utf-8', 'ignore')[:160]}")

    raise RuntimeError(f"No se pudo descargar {url}")


def fetch_text(
    url: str,
    timeout: int = 18,
    max_bytes: int = 4_000_000,
    prefer_curl: bool = False,
    opener: urllib.request.OpenerDirector | None = None,
) -> str:
    raw = fetch_bytes(url, timeout=timeout, max_bytes=max_bytes, prefer_curl=prefer_curl, opener=opener)
    for enc in ("utf-8", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "ignore")


def extract_pdf_text(url: str, prefer_curl: bool = False, max_pages: int = 30) -> str:
    """Descarga un PDF oficial y extrae su texto con pypdf si está disponible."""
    if PdfReader is None or not url:
        return ""
    try:
        raw = fetch_bytes(url, timeout=20, max_bytes=8_000_000, prefer_curl=prefer_curl)
        if not raw.startswith(b"%PDF"):
            return ""
        reader = PdfReader(io.BytesIO(raw))
        chunks: list[str] = []
        for page in reader.pages[:max_pages]:
            txt = page.extract_text() or ""
            if txt:
                chunks.append(txt)
        return "\n".join(chunks)
    except Exception as exc:
        print(f"[WARN] No se pudo leer PDF {url}: {exc}", file=sys.stderr)
        return ""


def find_music_lines_in_text(text: str, context_after: int = 2, max_hits: int = 12) -> list[str]:
    """Busca menciones a Música Secundaria (590-016) en texto/PDF evitando falsos positivos de conservatorio."""
    if not text:
        return []
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines() if ln.strip()]
    hits: list[str] = []
    seen: set[str] = set()
    for idx, ln in enumerate(lines):
        if not MUSIC_RE.search(ln):
            continue
        low = normalize_text(ln)
        # Filtramos si claramente es Conservatorio (593/594) o Primaria (597) y no 590
        if any(code in low for code in ("594", "593", "597", "conservatorio", "lenguaje musical", "canto", "piano", "violin", "guitarra")) and "590" not in low:
            continue
        block = " | ".join(lines[idx : idx + 1 + context_after])[:360]
        if block not in seen:
            seen.add(block)
            hits.append(block)
        if len(hits) >= max_hits:
            break
    return hits


def extract_links(raw_html: str, base_url: str) -> list[tuple[str, str]]:
    out: list[tuple[str, str]] = []
    for href, label in re.findall(r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>(.*?)</a>', raw_html, re.S | re.I):
        clean_href = html.unescape(href).strip()
        if not clean_href or clean_href.startswith(("javascript:", "mailto:", "#")):
            continue
        lbl = strip_html(label)
        out.append((lbl, urljoin(base_url, clean_href)))
    return out


# =============================================================================
# 1. REVISIÓN DE BANDEJA GMAIL (IMAP SOLO LECTURA)
# =============================================================================

def decode_mime_header(value: str | None) -> str:
    if not value:
        return ""
    parts = email.header.decode_header(value)
    decoded: list[str] = []
    for chunk, enc in parts:
        if isinstance(chunk, bytes):
            decoded.append(chunk.decode(enc or "utf-8", "ignore"))
        else:
            decoded.append(chunk)
    return re.sub(r"\s+", " ", "".join(decoded)).strip()


def extract_email_plain_body(msg: email.message.Message, max_chars: int = 800) -> str:
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            disp = str(part.get("Content-Disposition") or "").lower()
            if "attachment" in disp:
                continue
            if ctype == "text/plain":
                payload = part.get_payload(decode=True)
                if payload:
                    charset = part.get_content_charset() or "utf-8"
                    return re.sub(r"\s+", " ", payload.decode(charset, "ignore")).strip()[:max_chars]
        for part in msg.walk():
            if part.get_content_type() == "text/html":
                payload = part.get_payload(decode=True)
                if payload:
                    charset = part.get_content_charset() or "utf-8"
                    return strip_html(payload.decode(charset, "ignore"))[:max_chars]
    else:
        payload = msg.get_payload(decode=True)
        if payload:
            charset = msg.get_content_charset() or "utf-8"
            raw = payload.decode(charset, "ignore")
            if msg.get_content_type() == "text/html":
                return strip_html(raw)[:max_chars]
            return re.sub(r"\s+", " ", raw).strip()[:max_chars]
    return ""


def check_gmail_inbox(sources: dict[str, Any], madrid_now: datetime) -> dict[str, Any]:
    """Revisa por IMAP solo lectura correos educativos recientes sin marcarlos como leídos."""
    gmail_user = os.getenv("GMAIL_USER", "").strip()
    gmail_pass = os.getenv("GMAIL_APP_PASSWORD", "").replace(" ", "").strip()
    if not gmail_user or not gmail_pass:
        return {
            "revisado": False,
            "estado": "No revisado (faltan credenciales Gmail en entorno local)",
            "mensajes": [],
        }

    cfg = sources.get("imap_remitentes_y_claves", {})
    edu_domains = [d.lower() for d in cfg.get("dominios_educativos", [])]
    subj_keywords = [normalize_text(k) for k in cfg.get("palabras_clave_asunto", [])]

    since_date = (madrid_now - timedelta(days=2)).strftime("%d-%b-%Y")
    matches: list[dict[str, Any]] = []

    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com", 993, timeout=15)
        mail.login(gmail_user, gmail_pass)
        mail.select("INBOX", readonly=True)
        typ, data = mail.search(None, f'(SINCE "{since_date}")')
        if typ != "OK" or not data or not data[0]:
            mail.logout()
            return {"revisado": True, "estado": "Revisado sin avisos personales nuevos", "mensajes": []}

        msg_ids = data[0].split()[-80:]  # últimos 80 correos en los últimos 2 días
        for mid in reversed(msg_ids):
            typ_f, msg_data = mail.fetch(mid, "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE MESSAGE-ID)])")
            if typ_f != "OK" or not msg_data or not isinstance(msg_data[0], tuple):
                continue
            hdr_msg = email.message_from_bytes(msg_data[0][1])
            sender = decode_mime_header(hdr_msg.get("From"))
            subject = decode_mime_header(hdr_msg.get("Subject"))
            date_str = decode_mime_header(hdr_msg.get("Date"))

            # Ignoramos los propios boletines enviados por nuestras automatizaciones
            subj_norm = normalize_text(subject)
            sender_low = sender.lower()
            if "boletin" in subj_norm and ("vacantes" in subj_norm or "cofrade" in subj_norm or "semana santa" in subj_norm):
                continue

            domain_hit = any(dom in sender_low for dom in edu_domains)
            kw_hit = any(kw in subj_norm for kw in subj_keywords)
            if not (domain_hit or kw_hit):
                continue

            # Descargamos cuerpo con BODY.PEEK[] para no tocar el estado de leído
            typ_b, full_data = mail.fetch(mid, "(BODY.PEEK[])")
            snippet = ""
            if typ_b == "OK" and full_data and isinstance(full_data[0], tuple):
                full_msg = email.message_from_bytes(full_data[0][1])
                snippet = extract_email_plain_body(full_msg, max_chars=500)

            matches.append(
                {
                    "remitente": sender[:120],
                    "asunto": subject[:160],
                    "fecha": date_str[:50],
                    "resumen": snippet,
                }
            )
            if len(matches) >= 8:
                break

        mail.logout()
        estado = (
            f"Detectados {len(matches)} correo(s) educativo(s) reciente(s)"
            if matches
            else "Revisado sin avisos personales nuevos en las últimas 48h"
        )
        return {"revisado": True, "estado": estado, "mensajes": matches}
    except Exception as exc:
        print(f"[WARN] Error revisando Gmail IMAP: {exc}", file=sys.stderr)
        return {
            "revisado": False,
            "estado": f"No se pudo revisar el buzón IMAP ({str(exc)[:80]})",
            "mensajes": [],
        }


# =============================================================================
# 2. CHECKERS EN VIVO — GRUPO 1 (TUS BOLSAS)
# =============================================================================

def check_andalucia_sipri() -> dict[str, Any]:
    url_inicio = "https://sipri.juntadeandalucia.es/sipri/inicio/"
    url_plazas = "https://sipri.juntadeandalucia.es/sipri/plazas/plaza"
    result: dict[str, Any] = {
        "id": "andalucia",
        "grupo": 1,
        "territorio": "Andalucía (SIPRI)",
        "url_info": url_inicio,
        "url_solicitud": url_plazas,
        "alerta": "ok",  # ok | info | urgente
        "estado_corto": "Revisado sin convocatoria activa",
        "detalles": [],
        "plazas_musica": [],
        "avisos_portada": [],
    }
    try:
        cj = http.cookiejar.CookieJar()
        opener = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(cj),
            urllib.request.HTTPSHandler(context=make_ssl_context()),
        )
        # 1) Novedades en portada de SIPRI
        raw_ini = fetch_text(url_inicio, opener=opener)
        lines_ini = html_to_lines(raw_ini)
        try:
            idx_nov = next(i for i, l in enumerate(lines_ini) if l.lower() == "novedades")
            nov_lines = [
                l for l in lines_ini[idx_nov + 1 : idx_nov + 35]
                if l not in ("Consejería de Educación", "Accesibilidad", "Web de la Junta de", "Andalucía", "-->")
            ]
            # Saltamos el aviso fijo de "ÚNICA WEB OFICIAL DE SIPRI" si hay novedades reales después
            filtered_nov: list[str] = []
            skip_web_notice = False
            for ln in nov_lines:
                low_ln = normalize_text(ln)
                if "unica web oficial de sipri" in low_ln:
                    skip_web_notice = True
                    continue
                if skip_web_notice:
                    if any(k in low_ln for k in ("plazo", "convocatoria", "adjudicacion", "resolucion", "bolsa", "activo")):
                        skip_web_notice = False
                    else:
                        continue
                filtered_nov.append(ln)
            chosen_nov = filtered_nov if filtered_nov else nov_lines
            if chosen_nov:
                result["avisos_portada"] = chosen_nov[:10]
                joined_nov = " ".join(chosen_nov)
                if any(k in normalize_text(joined_nov) for k in ("activo", "proxima convocatoria", "plazo", "convocatoria")):
                    result["detalles"].append(f"Portada SIPRI: {' '.join(chosen_nov[:8])[:360]}")
                    result["alerta"] = "info"
        except StopIteration:
            pass

        # 2) Página de plazas convocadas
        raw_pl = fetch_text(url_plazas, opener=opener)
        if "no hay convocatorias publicadas" in normalize_text(raw_pl):
            result["estado_corto"] = "Sin convocatoria abierta ahora"
            return result

        # Si hay convocatoria publicada, buscamos convocatorias y códigos de Música
        conv_positions = re.findall(r'data-convocatoria=["\'](\d+)["\']', raw_pl) or ["0"]
        puesto_opts = re.findall(r'<option[^>]*value=["\']([^"\']+)["\'][^>]*>(.*?)</option>', raw_pl, re.S | re.I)
        musica_puestos: list[tuple[str, str]] = []
        for val, lbl in puesto_opts:
            lbl_c = strip_html(lbl)
            if MUSIC_RE.search(f"{val} {lbl_c}") and "conservatorio" not in normalize_text(lbl_c) and not val.startswith(("00594", "00593", "00597")):
                if (val, lbl_c) not in musica_puestos:
                    musica_puestos.append((val, lbl_c))

        found_plazas: list[dict[str, Any]] = []
        for pos in sorted(set(conv_positions)):
            targets = musica_puestos if musica_puestos else [("00590016", "Música (00590016)")]
            for puesto_val, puesto_lbl in targets:
                form_data = urllib.parse.urlencode(
                    {
                        "pos": pos,
                        "puesto": puesto_val,
                        "cuerpo": "",
                        "provincia": "",
                        "municipio": "",
                        "localidad": "",
                        "participacion": "",
                        "tipo": "",
                        "offset": "0",
                        "limit": "100",
                        "sort": "",
                        "order": "asc",
                    }
                ).encode("utf-8")
                try:
                    raw_json = fetch_bytes(
                        "https://sipri.juntadeandalucia.es/sipri/plazas/buscar",
                        data=form_data,
                        extra_headers={
                            "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
                            "X-Requested-With": "XMLHttpRequest",
                            "Referer": url_plazas,
                        },
                        opener=opener,
                    ).decode("utf-8", "ignore")
                    parsed = json.loads(raw_json)
                    rows = parsed.get("rows", []) if isinstance(parsed, dict) else []
                    for r in rows:
                        row_str = json.dumps(r, ensure_ascii=False)
                        if not MUSIC_RE.search(row_str) and puesto_val != "00590016":
                            continue
                        found_plazas.append(
                            {
                                "puesto": puesto_lbl,
                                "centro": r.get("centro") or r.get("nomCentro") or r.get("denominacion") or "",
                                "localidad": r.get("localidad") or r.get("municipio") or "",
                                "provincia": r.get("provincia") or "",
                                "tipo": r.get("tipo") or r.get("tipoPlaza") or "",
                                "jornada": r.get("jornada") or r.get("tipoJornada") or "",
                                "cese": r.get("fechaCese") or r.get("fechaPrevistaCese") or r.get("cese") or "Sin determinar / consultar",
                                "participacion": r.get("participacion") or r.get("obligatoria") or "",
                                "raw": {k: v for k, v in r.items() if v not in (None, "")},
                            }
                        )
                except Exception as exc:
                    print(f"[WARN] SIPRI POST buscar ({puesto_val}): {exc}", file=sys.stderr)

        if found_plazas:
            result["plazas_musica"] = found_plazas[:25]
            result["alerta"] = "urgente"
            result["estado_corto"] = f"CONVOCATORIA ABIERTA — {len(found_plazas)} plaza(s) de Música"
            result["detalles"].append(
                f"SIPRI tiene convocatoria abierta con {len(found_plazas)} plaza(s) de Música detectadas."
            )
        else:
            result["alerta"] = "info"
            result["estado_corto"] = "Convocatoria abierta (0 plazas de Música 590-016 detectadas)"
            result["detalles"].append(
                "Hay convocatoria SIPRI publicada, pero no se detectaron plazas de Música 00590016 (verifica en la web por si se actualizó)."
            )
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar enlace)"
        result["detalles"].append(f"No se pudo consultar SIPRI: {str(exc)[:120]}")
    return result


def check_madrid() -> dict[str, Any]:
    url_info = "https://www.comunidad.madrid/educacion/profesorado-interino-2026-2027"
    url_extra = "https://www.comunidad.madrid/servicios/educacion/listas-extraordinarias-permanentemente-abiertas-profesores-interinos"
    url_padi = "https://gestiona.comunidad.madrid/padi/"
    result: dict[str, Any] = {
        "id": "madrid",
        "grupo": 1,
        "territorio": "Madrid (PADI / Interinos)",
        "url_info": url_info,
        "url_solicitud": url_padi,
        "alerta": "ok",
        "estado_corto": "PADI operativo (requiere acceso privado)",
        "detalles": [],
    }
    try:
        raw_int = fetch_text(url_info)
        links = extract_links(raw_int, url_info)
        recent_links = [
            f"{lbl} ({u})"
            for lbl, u in links
            if any(k in normalize_text(lbl) for k in ("musica", "0590016", "extraordinar", "urgente", "padi", "convocatoria 2026"))
        ]
        raw_ex = fetch_text(url_extra)
        mus_ex = find_music_lines_in_text("\n".join(html_to_lines(raw_ex)), context_after=1, max_hits=3)

        padi_ok = False
        try:
            padi_txt = fetch_text(url_padi, timeout=10)
            padi_ok = "padi" in padi_txt.lower()
        except Exception:
            padi_ok = False

        result["estado_corto"] = (
            "PADI accesible (detalle requiere sesión) · sin novedad pública de Música"
            if padi_ok
            else "Portal de interinos revisado (PADI requiere acceso directo)"
        )
        result["detalles"].append(
            "El detalle de vacantes ordinarias de PADI solo es visible tras iniciar sesión personal. "
            "Recuerda que renunciar voluntariamente al 2/3 en Madrid conlleva baja en las listas madrileñas (confirmar por escrito con DAT antes de cualquier cambio)."
        )
        if mus_ex:
            result["detalles"].append(f"Referencia en listas permanentemente abiertas: {mus_ex[0][:220]}")
        if recent_links:
            result["detalles"].append(f"Enlaces destacados en portal 26-27: {recent_links[0][:200]}")
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar PADI)"
        result["detalles"].append(f"Error consultando Comunidad de Madrid: {str(exc)[:120]}")
    return result


def parse_ceuta_musica_rows(html_page: str) -> list[dict[str, str]]:
    """Extrae las filas de Especialidad 016 MUSICA del listado HTML en tiempo real de Ceuta."""
    m_start = re.search(r"Especialidad:\s*016(?:&nbsp;|\s)+M[UÚ]SICA", html_page, re.I)
    if not m_start:
        return []
    tail = html_page[m_start.start() :]
    m_next = re.search(r"Especialidad:\s*(?!016\b)\d{3}", tail[30:], re.I)
    block = tail[: 30 + m_next.start()] if m_next else tail[:160000]

    rows_out: list[dict[str, str]] = []
    headers: list[str] = []
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", block, re.S | re.I):
        ths = [strip_html(c) for c in re.findall(r"<th[^>]*>(.*?)</th>", tr, re.S | re.I)]
        if ths:
            headers = [normalize_text(h) for h in ths]
            continue
        tds = [strip_html(c) for c in re.findall(r"<td[^>]*>(.*?)</td>", tr, re.S | re.I)]
        if len(tds) < 6:
            continue
        row_dict: dict[str, str] = {}
        if headers and len(headers) == len(tds):
            for h, v in zip(headers, tds):
                row_dict[h] = v
        else:
            # Posicional estándar observado en Ceuta:
            # 0: D/N | 1: Identificación | 2: Nombre | 3: Convocatoria | 4: Centro | 5: Función | 6: Orden | 7: Puntuación | 8: Reserva | 9: T.Interino
            offset = 1 if len(tds) >= 10 and tds[0] in ("D", "N", "") else 0
            def get_col(i: int) -> str:
                return tds[i + offset] if (i + offset) < len(tds) else ""
            row_dict = {
                "convocatoria": get_col(2),
                "centro": get_col(3),
                "orden": get_col(5),
                "puntuacion": get_col(6),
                "reserva": get_col(7),
                "t.interino": get_col(8),
            }
        # Normalizamos claves clave buscando por subcadena si vinieron de <th>
        def pick(keys: tuple[str, ...]) -> str:
            for k, v in row_dict.items():
                if any(pk in k for pk in keys):
                    return v.strip()
            return ""

        conv = pick(("convocatoria",))
        orden_str = pick(("orden",))
        reserva = pick(("reserva",))
        centro = pick(("centro",))
        t_int = pick(("t.interino", "interino"))

        # Fallback por patrón si el offset cambió (cuando hay columna D/N sin <th> propio)
        if not re.fullmatch(r"\d{4}", conv) or not re.fullmatch(r"\d+", orden_str):
            for idx, val in enumerate(tds):
                if re.fullmatch(r"\d{4}", val) and idx + 5 < len(tds):
                    conv = val
                    centro = tds[idx + 1]
                    orden_str = tds[idx + 3]
                    reserva = tds[idx + 5]
                    t_int = tds[idx + 6] if idx + 6 < len(tds) else ""
                    break

        if orden_str.isdigit():
            rows_out.append(
                {
                    "convocatoria": conv,
                    "centro": centro,
                    "orden": orden_str,
                    "reserva": reserva.upper(),
                    "t_interino": t_int,
                }
            )
    return rows_out


def check_ceuta(sources: dict[str, Any], state: dict[str, Any]) -> dict[str, Any]:
    perfil = sources.get("perfil_usuario", {})
    mi_orden = int(perfil.get("ceuta_orden_extraordinaria", 17))
    mi_conv = str(perfil.get("ceuta_convocatoria_extraordinaria", "2605"))

    base_rt = "https://www.educacion.gob.es/interinosmel/ceuta/"
    url_min = "https://www.educacionfpydeportes.gob.es/contenidos/ba/ceuta-melilla/ceuta/recursos-humanos/interinos/interinos-2026-2027.html"
    url_vig = "https://www.educacionfpydeportes.gob.es/contenidos/ba/ceuta-melilla/ceuta/recursos-humanos/interinos/convocatorias-vigentes.html"

    result: dict[str, Any] = {
        "id": "ceuta",
        "grupo": 1,
        "territorio": "Ceuta (Tiempo real + Ministerio)",
        "url_info": url_min,
        "url_solicitud": base_rt,
        "alerta": "ok",
        "estado_corto": "Revisado",
        "detalles": [],
        "ceuta_metrics": {},
    }

    try:
        cj = http.cookiejar.CookieJar()
        opener = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(cj),
            urllib.request.HTTPSHandler(context=make_ssl_context()),
        )
        raw_index = fetch_text(base_rt, opener=opener)
        sec_links = [
            urljoin(base_rt, html.unescape(h))
            for h, lbl in re.findall(r'<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>', raw_index, re.S | re.I)
            if "secundaria" in normalize_text(strip_html(lbl))
        ]

        ord_libres = None
        ext_libres_delante = None
        mi_reserva = "?"
        fecha_rt = ""

        for idx, u_sec in enumerate(sec_links[:2]):
            raw_list = fetch_text(u_sec, max_bytes=6_000_000, opener=opener)
            m_dt = re.search(r"Fecha y Hora:\s*([0-9/: ]+)", raw_list)
            if m_dt and not fecha_rt:
                fecha_rt = m_dt.group(1).strip()

            rows = parse_ceuta_musica_rows(raw_list)
            is_extra = "extraordinaria" in normalize_text(raw_list[:1500]) or idx == 1
            if not is_extra:
                ord_libres = sum(1 for r in rows if r["reserva"] == "L")
            else:
                conv_rows = [r for r in rows if r["convocatoria"] == mi_conv] or rows
                ext_libres_delante = sum(
                    1 for r in conv_rows if int(r["orden"]) < mi_orden and r["reserva"] == "L"
                )
                for r in conv_rows:
                    if int(r["orden"]) == mi_orden:
                        mi_reserva = r["reserva"] or "?"
                        break

        if ord_libres is not None and ext_libres_delante is not None:
            total_delante = ord_libres + ext_libres_delante
            prev_delante = state.get("ceuta_last_ahead")
            delta_txt = ""
            if isinstance(prev_delante, int) and prev_delante != total_delante:
                diff = prev_delante - total_delante
                if diff > 0:
                    delta_txt = f" (has avanzado {diff} puesto(s) desde la última revisión)"
                    result["alerta"] = "urgente" if total_delante <= 5 else "info"
                else:
                    delta_txt = f" (+{abs(diff)} persona(s) libre(s) respecto a la última revisión)"
                    result["alerta"] = "info"
            elif total_delante <= 5:
                result["alerta"] = "info"

            result["ceuta_metrics"] = {
                "libres_ordinaria": ord_libres,
                "libres_extra_delante": ext_libres_delante,
                "total_libres_delante": total_delante,
                "mi_orden": mi_orden,
                "mi_convocatoria": mi_conv,
                "mi_reserva": mi_reserva,
                "timestamp_portal": fecha_rt,
            }
            result["estado_corto"] = (
                f"{total_delante} libres delante ({ord_libres} ord. + {ext_libres_delante} extr.){delta_txt}"
            )
            result["detalles"].append(
                f"Bolsa en tiempo real ({fecha_rt or 'hoy'}): figuras en puesto {mi_orden} de extraordinaria {mi_conv} "
                f"(Reserva: {mi_reserva}). Tienes {ord_libres} libre(s) en lista ordinaria y {ext_libres_delante} libre(s) "
                f"por delante en tu extraordinaria -> posición efectiva estimada: {total_delante + 1}.º{delta_txt}."
            )
        else:
            result["estado_corto"] = "No se pudo leer la tabla de Música en tiempo real"
            result["detalles"].append("Revisa manualmente la consulta en tiempo real de Ceuta.")

        # Comprobación de convocatorias vigentes (por si salen extraordinarias/urgentes nuevas)
        try:
            raw_vig = fetch_text(url_vig)
            mus_vig = [
                f"{lbl} ({u})"
                for lbl, u in extract_links(raw_vig, url_vig)
                if MUSIC_RE.search(lbl) and "se extingue el 31-08-2026" not in normalize_text(lbl)
            ]
            if mus_vig:
                result["detalles"].append(f"Convocatoria vigente en Ceuta: {mus_vig[0][:220]}")
        except Exception:
            pass
    except Exception as exc:
        result["estado_corto"] = "Error consultando Ceuta"
        result["detalles"].append(f"Error consultando bolsa de Ceuta: {str(exc)[:120]}")
    return result


def check_cyl() -> dict[str, Any]:
    url_din = "https://www.educa.jcyl.es/profesorado/es/interinos/interinos-listas-dinamicas/interinos-listas-dinamicas-curso-26-27"
    url_res = "https://www.educa.jcyl.es/profesorado/es/interinos/interinos-listas-dinamicas/interinos-listas-dinamicas-curso-26-27/interinos-pes-cuerpos-listas-extraordinarias-dinamica-e2937"
    result: dict[str, Any] = {
        "id": "cyl",
        "grupo": 1,
        "territorio": "Castilla y León (Lista Dinámica)",
        "url_info": url_din,
        "url_solicitud": url_din,
        "alerta": "ok",
        "estado_corto": "Revisado sin resoluciones nuevas de Música",
        "detalles": [],
    }
    try:
        raw_din = fetch_text(url_din)
        raw_res = ""
        try:
            raw_res = fetch_text(url_res)
        except Exception:
            pass
        combined = raw_din + "\n" + raw_res
        links = extract_links(combined, url_din)
        mus_links: list[str] = []
        recent_dates: list[str] = []
        for lbl, u in links:
            norm = normalize_text(lbl)
            if MUSIC_RE.search(lbl) or ("listado" in norm and ("dinamic" in norm or "admitid" in norm)):
                entry = f"{lbl[:100]} -> {u}"
                if entry not in mus_links:
                    mus_links.append(entry)
        for m in re.findall(r"\b\d{1,2}\s+de\s+(?:diciembre|enero|febrero|marzo|abril|mayo|junio)\s+de\s+202[67]\b", strip_html(combined), re.I):
            if m not in recent_dates:
                recent_dates.append(m)

        if recent_dates:
            result["estado_corto"] = f"Revisado · última fecha en portal: {recent_dates[0]}"
        if mus_links:
            result["detalles"].append(f"Publicación relacionada en listas dinámicas: {mus_links[0][:230]}")
        result["detalles"].append(
            "Recuerda que las sustituciones de lista extraordinaria dinámica se ofrecen por teléfono/correo "
            "(consulta de orden y datos de contacto: 983 327 850 — Personal Docente de Secundaria)."
        )
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar Educacyl)"
        result["detalles"].append(f"No se pudo consultar Educacyl: {str(exc)[:120]}")
    return result


def check_larioja(madrid_now: datetime) -> dict[str, Any]:
    url_llam = "https://www.larioja.org/edu-recursos-humanos/es/llamamientos-sustituciones-142d12/llamamiento"
    url_ext = "https://www.larioja.org/edu-recursos-humanos/es/bolsas-trabajo-interinos/convocatorias-extraordinarias-curso-2026-2027"
    result: dict[str, Any] = {
        "id": "larioja",
        "grupo": 1,
        "territorio": "La Rioja (Llamamientos)",
        "url_info": url_llam,
        "url_solicitud": url_llam,
        "alerta": "ok",
        "estado_corto": "Revisado",
        "detalles": [],
    }
    try:
        raw = fetch_text(url_llam, prefer_curl=True)
        lines = html_to_lines(raw)
        texto = " ".join(lines)

        # Buscamos aviso de próximo llamamiento o ventana horaria activa
        aviso_prox = ""
        ventana = ""
        for ln in lines:
            low = normalize_text(ln)
            if "proximo llamamiento" in low or "finalizados los llamamientos" in low:
                aviso_prox = ln
            if "12:00" in ln or "presentarse via telematica" in low or "presentarse vía telemática" in ln.lower():
                ventana = ln

        today_es = f"{madrid_now.day:02d} de {MESES[madrid_now.month]} de {madrid_now.year}"
        today_es_short = f"{madrid_now.day} de {MESES[madrid_now.month]} de {madrid_now.year}"
        llamamiento_hoy = (today_es in texto.lower()) or (today_es_short in texto.lower())

        # Localizamos enlace a Destinos ofertados por sustitución
        destinos_url = ""
        for lbl, u in extract_links(raw, url_llam):
            if "destinos ofertados" in normalize_text(lbl):
                destinos_url = u
                break

        musica_en_destinos: list[str] = []
        if destinos_url and (llamamiento_hoy or ".pdf" in destinos_url.lower()):
            pdf_txt = extract_pdf_text(destinos_url, prefer_curl=True, max_pages=15)
            musica_en_destinos = find_music_lines_in_text(pdf_txt, context_after=1, max_hits=5)

        if llamamiento_hoy and musica_en_destinos:
            result["alerta"] = "urgente"
            result["estado_corto"] = "LLAMAMIENTO HOY (12:00-13:59) con Música detectada"
            result["detalles"].append(f"Destinos de Música detectados en el PDF de hoy: {' || '.join(musica_en_destinos[:3])}")
        elif llamamiento_hoy:
            result["alerta"] = "info"
            result["estado_corto"] = "Llamamiento hoy (12:00-13:59) · sin Música en el PDF"
            result["detalles"].append("Hoy hay llamamiento en La Rioja; no se detectó Música 0590-016 en el PDF de destinos.")
        elif aviso_prox:
            result["estado_corto"] = aviso_prox[:180]
            result["detalles"].append(aviso_prox)
        else:
            result["estado_corto"] = "Sin llamamiento hoy"

        if ventana and ventana != aviso_prox:
            result["detalles"].append(f"Última ventana registrada: {ventana[:180]}")

        # Comprobamos si ya salió baremo definitivo de la extraordinaria de Música
        try:
            raw_ex = fetch_text(url_ext, prefer_curl=True)
            ex_lines = [ln for ln in html_to_lines(raw_ex) if MUSIC_RE.search(ln) or "barem" in normalize_text(ln) or "merit" in normalize_text(ln)]
            if ex_lines:
                for el in ex_lines[:2]:
                    if MUSIC_RE.search(el):
                        result["detalles"].append(f"Extraordinaria 26/27: {el[:200]}")
        except Exception:
            pass
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar La Rioja)"
        result["detalles"].append(f"No se pudo consultar La Rioja: {str(exc)[:120]}")
    return result


def check_asturias(madrid_now: datetime) -> dict[str, Any]:
    url_conv = "https://www.educastur.es/profesorado/funcion-publica-interina/convocatoria-adjudicacion"
    url_vac = "https://www.educastur.es/relacion-de-vacantes-de-secundaria"
    url_sol = "https://www38.asturias.es/SEeducacionInterinos"
    result: dict[str, Any] = {
        "id": "asturias",
        "grupo": 1,
        "territorio": "Asturias (Educastur)",
        "url_info": url_conv,
        "url_solicitud": url_sol,
        "alerta": "ok",
        "estado_corto": "Revisado",
        "detalles": [],
    }
    try:
        raw_c = fetch_text(url_conv, timeout=25)
        links = extract_links(raw_c, url_conv)
        oferta_pdf = ""
        oferta_date = ""
        adj_date = ""
        for lbl, u in links:
            low = normalize_text(lbl)
            if "oferta de plazas" in low and ".pdf" in u.lower():
                m_d = re.search(r"(202\d-\d{2}-\d{2})", u)
                if m_d and m_d.group(1) >= "2026-08-01":
                    oferta_pdf = u
                    oferta_date = m_d.group(1)
            if "listado de adjudicacion" in low and ".pdf" in u.lower():
                m_d = re.search(r"(202\d-\d{2}-\d{2})", u)
                if m_d and m_d.group(1) >= "2026-08-01":
                    adj_date = m_d.group(1)

        raw_v = fetch_text(url_vac, timeout=25)
        has_musica_opt = bool(re.search(r'value=["\']0590\s+016["\']|0590-MUSICA', raw_v, re.I))
        m_vdate = re.search(r"\b(\d{2}/\d{2}/202\d)\b", strip_html(raw_v))
        vac_date_str = m_vdate.group(1) if m_vdate else ""

        # Determinamos si la convocatoria semanal sigue abierta (oferta más reciente que adjudicación)
        is_open = bool(oferta_date and (not adj_date or oferta_date > adj_date))

        pdf_hits: list[str] = []
        if oferta_pdf and has_musica_opt:
            pdf_txt = extract_pdf_text(oferta_pdf, max_pages=35)
            pdf_hits = find_music_lines_in_text(pdf_txt, context_after=2, max_hits=6)

        if is_open and has_musica_opt:
            result["alerta"] = "urgente"
            result["estado_corto"] = f"CONVOCATORIA ABIERTA ({oferta_date}) con plazas 0590-MÚSICA"
        elif is_open:
            result["alerta"] = "info"
            result["estado_corto"] = f"Convocatoria abierta ({oferta_date}) · sin 0590-MÚSICA"
        else:
            result["estado_corto"] = (
                f"Última convocatoria ({vac_date_str or oferta_date or 'reciente'}) ya adjudicada ({adj_date or 'cerrada'})"
            )

        if has_musica_opt:
            result["detalles"].append(
                f"En la relación de vacantes de Secundaria ({vac_date_str or oferta_date}) figuraba la especialidad 0590-MÚSICA."
            )
            if pdf_hits:
                result["detalles"].append(f"Extracto PDF oferta ({oferta_pdf}): {' || '.join(pdf_hits[:3])[:380]}")
        else:
            result["detalles"].append(
                f"No figuraba 0590-MÚSICA en la relación de vacantes de Secundaria ({vac_date_str or oferta_date or 'actual'})."
            )
        result["detalles"].append("Tu referencia en Asturias: orden 208 en bolsa (41/145 en extraordinaria). Peticiones con PIN.")
    except Exception as exc:
        result["estado_corto"] = "Sin respuesta desde la nube (revisar enlace directo)"
        result["detalles"].append(f"Educastur no respondió al servidor en la nube: {str(exc)[:100]}")
    return result


# =============================================================================
# 3. CHECKERS EN VIVO — GRUPO 2 (LLAMAMIENTOS URGENTES / EXTERNOS)
# =============================================================================

def check_clm(madrid_now: datetime) -> dict[str, Any]:
    url_base = "https://educacion.castillalamancha.es/profesorado/bolsas-de-trabajo/oferta-telematica"
    result: dict[str, Any] = {
        "id": "clm",
        "grupo": 2,
        "territorio": "Castilla-La Mancha (Oferta telemática)",
        "url_info": url_base,
        "url_solicitud": url_base,
        "alerta": "ok",
        "estado_corto": "Sin llamamiento abierto con Música",
        "detalles": [],
    }
    try:
        raw = fetch_text(url_base)
        links = extract_links(raw, url_base)
        llamamientos: list[tuple[str, str, datetime | None]] = []
        for lbl, u in links:
            low = normalize_text(lbl)
            if "llamamiento publico telematico" not in low:
                continue
            if "conservatorio" in low:
                continue  # excluimos plazas exclusivas de Conservatorio Superior
            m_d = re.search(r"(\d{2})/(\d{2})/(202\d)", lbl)
            dt = None
            if m_d:
                try:
                    dt = datetime(int(m_d.group(3)), int(m_d.group(2)), int(m_d.group(1)), tzinfo=MADRID_TZ)
                except ValueError:
                    dt = None
            llamamientos.append((lbl, u, dt))

        if not llamamientos:
            result["estado_corto"] = "Revisado sin llamamientos públicos recientes"
            return result

        latest_lbl, latest_url, latest_dt = llamamientos[0]
        is_recent = bool(latest_dt and (madrid_now - latest_dt).days <= 3)

        # Inspeccionamos el llamamiento más reciente
        raw_det = fetch_text(latest_url)
        det_txt = "\n".join(html_to_lines(raw_det))
        mus_hits = find_music_lines_in_text(det_txt, context_after=1, max_hits=4)

        form_url = ""
        for lbl2, u2 in extract_links(raw_det, latest_url):
            if "encuestas-gen" in u2.lower() or "formulario" in normalize_text(lbl2):
                form_url = u2
                break
            if ".pdf" in u2.lower() and is_recent and not mus_hits:
                pdf_txt = extract_pdf_text(u2, max_pages=12)
                mus_hits = find_music_lines_in_text(pdf_txt, context_after=1, max_hits=4)

        if form_url and is_recent:
            result["url_solicitud"] = form_url

        if is_recent and mus_hits:
            result["alerta"] = "urgente"
            result["estado_corto"] = f"LLAMAMIENTO RECIENTE ({latest_lbl[:48]}) CON MÚSICA"
            result["detalles"].append(f"Coincidencia de Música detectada en {latest_url}: {' || '.join(mus_hits[:2])[:300]}")
        elif is_recent:
            result["alerta"] = "info"
            result["estado_corto"] = f"Llamamiento reciente ({latest_lbl[:45]}) · sin Música 590-016"
            result["detalles"].append(f"Último llamamiento revisado: {latest_lbl} ({latest_url}) — sin coincidencia directa de Música Secundaria.")
        else:
            result["estado_corto"] = f"Último llamamiento: {latest_lbl[:52]} (cerrado)"
            result["detalles"].append(f"Último llamamiento general publicado: {latest_lbl} ({latest_url}).")
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar CLM)"
        result["detalles"].append(f"No se pudo consultar Castilla-La Mancha: {str(exc)[:120]}")
    return result


def check_murcia(state: dict[str, Any]) -> dict[str, Any]:
    url_141 = "https://sede.carm.es/web/pagina?IDCONTENIDO=141&IDTIPO=240&RASTRO=c$m40288"
    result: dict[str, Any] = {
        "id": "murcia",
        "grupo": 2,
        "territorio": "Región de Murcia (Listas abiertas 141)",
        "url_info": url_141,
        "url_solicitud": url_141,
        "alerta": "ok",
        "estado_corto": "Revisado sin nuevas aperturas de Música",
        "detalles": [],
        "murcia_latest_res": "",
    }
    try:
        raw = fetch_text(url_141)
        lines = html_to_lines(raw)
        resoluciones = [
            ln for ln in lines
            if ln.startswith("Resolución de ") and ("2026" in ln or "2027" in ln)
        ]
        mus_lines = [
            ln for ln in lines
            if MUSIC_RE.search(ln) and "catedráticos" not in ln.lower() and "artes escénicas" not in ln.lower()
        ]
        latest_res = resoluciones[0] if resoluciones else ""
        result["murcia_latest_res"] = latest_res[:160]

        prev_res = state.get("murcia_latest_res", "")
        if latest_res and prev_res and latest_res[:160] != prev_res:
            result["alerta"] = "info"
            result["estado_corto"] = f"NUEVA RESOLUCIÓN en listas abiertas 141"
            result["detalles"].append(f"Nueva resolución detectada en Sede CARM 141: {latest_res[:240]}")
        elif latest_res:
            m_d = re.search(r"Resolución de (\d{1,2} de [a-záéíóú]+ de 202\d)", latest_res, re.I)
            fecha_res = m_d.group(1) if m_d else "reciente"
            result["estado_corto"] = f"Sin novedades · última resolución: {fecha_res}"
            result["detalles"].append(f"Última resolución publicada en Procedimiento 141: {latest_res[:220]}")

        if mus_lines:
            result["detalles"].append(
                f"Mención vigente en la ficha 141: {', '.join(dict.fromkeys(mus_lines))[:180]} (plazo continuo si cumples requisitos)."
            )
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar Sede CARM)"
        result["detalles"].append(f"No se pudo consultar Murcia (Proc. 141): {str(exc)[:120]}")
    return result


def check_melilla() -> dict[str, Any]:
    url_int = "https://www.educacionfpydeportes.gob.es/contenidos/ba/ceuta-melilla/melilla/portada/recursos-humanos/interinos.html"
    url_vac = "https://www.educacionfpydeportes.gob.es/contenidos/ba/ceuta-melilla/melilla/portada/recursos-humanos/interinos/adjudicacion-vacantes-26-27.html"
    result: dict[str, Any] = {
        "id": "melilla",
        "grupo": 2,
        "territorio": "Melilla (Ministerio)",
        "url_info": url_int,
        "url_solicitud": url_int,
        "alerta": "ok",
        "estado_corto": "Revisado sin bolsas extraordinarias nuevas de Música",
        "detalles": [],
    }
    try:
        raw_i = fetch_text(url_int)
        raw_v = ""
        try:
            raw_v = fetch_text(url_vac, timeout=25)
        except Exception:
            pass
        links = extract_links(raw_i + "\n" + raw_v, url_int)
        hits = [
            f"{lbl} ({u})"
            for lbl, u in links
            if (MUSIC_RE.search(lbl) or ("extraordinar" in normalize_text(lbl) and "202" in lbl) or "urgente" in normalize_text(lbl))
        ]
        if hits:
            result["alerta"] = "info"
            result["estado_corto"] = "Publicación extraordinaria/urgente detectada (revisar)"
            result["detalles"].append(f"Enlace en portal de Melilla: {hits[0][:230]}")
        else:
            result["detalles"].append("Sin convocatorias extraordinarias ni llamamientos urgentes de Música 590-016 publicados en Melilla.")
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar Melilla)"
        result["detalles"].append(f"No se pudo consultar Melilla: {str(exc)[:120]}")
    return result


def check_aragon() -> dict[str, Any]:
    url_of = "https://educa.aragon.es/-/oferta-semanal-sec"
    url_sol = "https://paddoc.aragon.es/"
    result: dict[str, Any] = {
        "id": "aragon",
        "grupo": 2,
        "territorio": "Aragón (Oferta extraordinaria / PADDOC)",
        "url_info": url_of,
        "url_solicitud": url_sol,
        "alerta": "ok",
        "estado_corto": "Sin Música en oferta extraordinaria",
        "detalles": [],
    }
    try:
        raw = fetch_text(url_of)
        links = extract_links(raw, url_of)
        extra_pdfs: list[tuple[str, str]] = []
        singular_pdf = ("", "")
        for lbl, u in links:
            low = normalize_text(lbl)
            if ".pdf" not in u.lower():
                continue
            if "extraordinaria" in low:
                extra_pdfs.append((lbl, u))
            elif "singular" in low and not singular_pdf[1]:
                singular_pdf = (lbl, u)

        found_extra_music: list[str] = []
        latest_dates: list[str] = []
        for lbl, pdf_url in extra_pdfs[:3]:
            m_d = re.search(r"(\d{2}-\d{2}-202\d)", pdf_url)
            if m_d and m_d.group(1) not in latest_dates:
                latest_dates.append(m_d.group(1))
            pdf_txt = extract_pdf_text(pdf_url, max_pages=15)
            hits = find_music_lines_in_text(pdf_txt, context_after=2, max_hits=4)
            if hits:
                found_extra_music.append(f"{lbl} ({pdf_url}): {' || '.join(hits[:2])}")

        fecha_ref = latest_dates[0] if latest_dates else "último anexo"
        if found_extra_music:
            result["alerta"] = "urgente"
            result["estado_corto"] = f"MÚSICA EN OFERTA EXTRAORDINARIA ({fecha_ref}) — abierta a externos"
            for item in found_extra_music:
                result["detalles"].append(item[:360])
        else:
            result["estado_corto"] = f"Anexo extraordinario ({fecha_ref}) sin Música 590-016"
            result["detalles"].append(
                f"Revisados los anexos de oferta extraordinaria de Aragón ({fecha_ref}): no aparece Música Secundaria (590-016)."
            )
            if singular_pdf[1]:
                sing_txt = extract_pdf_text(singular_pdf[1], max_pages=10)
                sing_hits = find_music_lines_in_text(sing_txt, context_after=1, max_hits=2)
                if sing_hits:
                    result["detalles"].append(
                        f"Nota (oferta singular, habitualmente solo listas de espera): {sing_hits[0][:220]}"
                    )
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar Aragón)"
        result["detalles"].append(f"No se pudo consultar Aragón: {str(exc)[:120]}")
    return result


def parse_spanish_short_dt(date_str: str, time_str: str) -> datetime | None:
    """Convierte '30/11/26' + '09:00' en datetime Europe/Madrid."""
    try:
        d, m, y = [int(x) for x in date_str.split("/")]
        if y < 100:
            y += 2000
        hh, mm = [int(x) for x in time_str.split(":")]
        return datetime(y, m, d, hh, mm, tzinfo=MADRID_TZ)
    except Exception:
        return None


def check_extremadura(madrid_now: datetime) -> dict[str, Any]:
    url_urg = "https://profex.educarex.es/personal-interino/llamamientos-urgentes"
    url_sol = "https://pdocente.educarex.es/convocatoria/llamamientos/index.php#tabs-4"
    result: dict[str, Any] = {
        "id": "extremadura",
        "grupo": 2,
        "territorio": "Extremadura (Profex — Urgentes)",
        "url_info": url_urg,
        "url_solicitud": url_sol,
        "alerta": "ok",
        "estado_corto": "Sin llamamiento urgente abierto de Música 590-016",
        "detalles": [],
    }
    try:
        raw = fetch_text(url_urg)
        # Dividimos por cada tarjeta de "Llamamientos urgentes:"
        blocks = re.split(r"(?=Llamamientos urgentes\s*:)", raw, flags=re.I)
        active_calls: list[dict[str, Any]] = []
        recent_closed: list[dict[str, Any]] = []

        for blk in blocks[1:15]:
            blk_clean = strip_html(blk[:12000])
            if not re.search(r"590[\s-]*016|m[uú]sica\s+590", blk_clean, re.I):
                continue

            # Plazo: Desde el DD/MM/YY a las HH:MM hasta el DD/MM/YY a las HH:MM
            m_plazo = re.search(
                r"Desde el\s*(\d{2}/\d{2}/\d{2,4})\s*a las\s*(\d{2}:\d{2})\s*hasta el\s*(\d{2}/\d{2}/\d{2,4})\s*a las\s*(\d{2}:\d{2})",
                blk_clean,
                re.I,
            )
            start_dt = parse_spanish_short_dt(m_plazo.group(1), m_plazo.group(2)) if m_plazo else None
            end_dt = parse_spanish_short_dt(m_plazo.group(3), m_plazo.group(4)) if m_plazo else None
            plazo_txt = (
                f"Del {m_plazo.group(1)} {m_plazo.group(2)} al {m_plazo.group(3)} {m_plazo.group(4)}"
                if m_plazo
                else "Plazo por verificar en la web"
            )

            # Enlace específico del PDF de MÚSICA 590 016
            mus_pdf = ""
            for lbl, u in extract_links(blk[:12000], url_urg):
                if re.search(r"590[\s-]*016|m[uú]sica", lbl, re.I):
                    mus_pdf = u
                    break

            is_open = bool(end_dt and madrid_now <= end_dt)
            info = {
                "plazo": plazo_txt,
                "end_dt": end_dt.strftime("%Y-%m-%d %H:%M") if end_dt else "",
                "pdf_url": mus_pdf,
                "open": is_open,
            }
            if is_open:
                if mus_pdf:
                    pdf_txt = extract_pdf_text(mus_pdf, max_pages=5)
                    if pdf_txt:
                        info["pdf_resumen"] = re.sub(r"\s+", " ", pdf_txt).strip()[:360]
                active_calls.append(info)
            else:
                recent_closed.append(info)

        if active_calls:
            c = active_calls[0]
            result["alerta"] = "urgente"
            result["estado_corto"] = f"LLAMAMIENTO URGENTE ABIERTO (590 016) — {c['plazo']}"
            detail = f"Llamamiento urgente con Música 590-016 EN PLAZO ({c['plazo']})."
            if c.get("pdf_url"):
                detail += f" Ficha de plaza: {c['pdf_url']}"
            if c.get("pdf_resumen"):
                detail += f" | Detalle: {c['pdf_resumen']}"
            result["detalles"].append(detail)
        elif recent_closed:
            c = recent_closed[0]
            result["estado_corto"] = f"Sin urgente abierto ahora · último con 590-016: {c['plazo']}"
            result["detalles"].append(
                f"No hay llamamiento urgente abierto hoy para Música 590-016. El último registrado cerró ({c['plazo']})."
            )
        else:
            result["detalles"].append("Revisados los llamamientos urgentes recientes en Profex: sin Música 590-016.")
    except Exception as exc:
        result["estado_corto"] = "Error de conexión (revisar Profex)"
        result["detalles"].append(f"No se pudo consultar Extremadura (Profex): {str(exc)[:120]}")
    return result


# =============================================================================
# 4. RASTREO DE BOLSAS EXTRAORDINARIAS Y OPOSICIONES (TODA ESPAÑA)
# =============================================================================

def parse_entry_date(entry: Any) -> datetime | None:
    for attr in ("published_parsed", "updated_parsed"):
        ts = getattr(entry, attr, None)
        if ts:
            try:
                return datetime.fromtimestamp(calendar.timegm(ts), tz=timezone.utc)
            except Exception:
                pass
    for attr in ("published", "updated"):
        raw = getattr(entry, attr, None)
        if raw:
            try:
                dt = email.utils.parsedate_to_datetime(raw)
                if dt.tzinfo is None:
                    dt = dt.replace(tzinfo=timezone.utc)
                return dt.astimezone(timezone.utc)
            except Exception:
                pass
    return None


def is_relevant_education_item(title: str, summary: str, category: str) -> bool:
    blob = normalize_text(f"{title} {summary}")
    title_norm = normalize_text(title)
    # Descartamos ruido no educativo, fuera de España o trámites que no son vacantes ni oposiciones
    noise = (
        "mexico", "colombia", "argentina", "peru", "chile", "venezuela",
        "policia nacional", "guardia civil", "auxiliar administrativo", "enfermeria",
        "justicia", "correos", "hacienda", "bomberos", "concierto", "festival",
        "privados concertados", "carrera profesional", "asesores tecnicos",
        "docentes en el exterior", "trienios", "sexenios", "concurso de traslados",
        "que son y como apuntarte", "requisitos, fases y como prepararlas",
    )
    if any(n in blob for n in noise):
        return False

    edu_markers = (
        "oposicion", "interin", "bolsa", "vacante", "sustituc", "llamamiento",
        "secundaria", "profesorado", "docente", "ensenanza", "educacion",
        "590", "0590", "sipri", "padi", "profex", "paddoc", "convocatoria",
        "inscripcion", "plazas docentes", "cuerpo de profesores", "eemm",
    )
    if not any(m in blob for m in edu_markers):
        return False

    if category == "bolsas_extraordinarias":
        return any(k in blob for k in ("bolsa", "extraordinar", "urgente", "listas abiertas", "interin", "llamamiento", "vacante"))

    # Para categoría oposiciones: exigimos señales reales de oposición/convocatoria/OEP/inscripción
    opos_markers = (
        "oposicion", "convocatoria 2027", "plazo abierto", "plazo de inscripcion",
        "orden de bases", "borrador", "oep", "oferta de empleo", "plazas eemm",
        "plazas de secundaria", "inscripcion", "selectivo",
    )
    return any(k in blob for k in opos_markers) or ("musica" in title_norm and ("bolsa" in title_norm or "plaza" in title_norm))


def fetch_rss_oportunidades(
    sources: dict[str, Any],
    seen_urls: set[str],
    lookback_days: int = 10,
) -> list[dict[str, Any]]:
    now_utc = datetime.now(timezone.utc)
    cutoff = now_utc - timedelta(days=lookback_days)

    collected: list[dict[str, Any]] = []
    dedup_urls: set[str] = set()
    dedup_titles: set[str] = set()

    for feed_cfg in sources.get("rss_bolsas_y_oposiciones", []):
        name = feed_cfg["name"]
        url = feed_cfg["url"]
        category = feed_cfg.get("category", "oposiciones")
        req_edu = bool(feed_cfg.get("require_education", True))

        try:
            raw_bytes = fetch_bytes(url, timeout=14, max_bytes=1_500_000)
            parsed = feedparser.parse(raw_bytes)
        except Exception as exc:
            print(f"[WARN] Error leyendo RSS '{name}': {exc}", file=sys.stderr)
            continue

        for entry in parsed.entries[:25]:
            link = (getattr(entry, "link", "") or "").strip()
            title = strip_html(getattr(entry, "title", "") or "")
            summary = strip_html(
                getattr(entry, "summary", "") or getattr(entry, "description", "") or ""
            )[:450]
            if not link or not title:
                continue

            if req_edu and not is_relevant_education_item(title, summary, category):
                continue

            pub_dt = parse_entry_date(entry)
            if pub_dt and pub_dt < cutoff:
                continue

            canonical = link.split("#")[0].rstrip("/")
            title_norm = normalize_text(title)
            if canonical in dedup_urls or title_norm in dedup_titles:
                continue
            dedup_urls.add(canonical)
            dedup_titles.add(title_norm)

            pub_madrid = pub_dt.astimezone(MADRID_TZ) if pub_dt else None
            # Puntuación de relevancia para priorizar Música + plazos abiertos + 2027
            blob = normalize_text(f"{title} {summary}")
            score = 0
            if MUSIC_RE.search(f"{title} {summary}"):
                score += 5
            if any(k in blob for k in ("plazo", "inscripcion", "abiert", "convocatoria", "orden ")):
                score += 3
            if "2027" in blob or "secundaria" in blob:
                score += 2
            if any(k in blob for k in ("bolsa extraordinaria", "listas abiertas", "llamamiento urgente")):
                score += 3

            collected.append(
                {
                    "title": title,
                    "summary": summary,
                    "url": link,
                    "source": name,
                    "category": category,
                    "score": score,
                    "published_iso": pub_madrid.strftime("%Y-%m-%d %H:%M") if pub_madrid else "Reciente",
                    "already_sent": canonical in seen_urls,
                }
            )

    collected.sort(key=lambda x: (not x["already_sent"], x["score"], x["published_iso"]), reverse=True)
    return collected[:35]


def fetch_article_excerpt(url: str, max_chars: int = 1200) -> str:
    if not url or "news.google.com" in url or "youtube.com" in url:
        return ""
    try:
        page = fetch_text(url, timeout=8, max_bytes=200_000)
        page = re.sub(r"<(script|style|nav|footer|header|aside)[^>]*>.*?</\1>", " ", page, flags=re.S | re.I)
        paras = re.findall(r"<p[^>]*>(.*?)</p>", page, flags=re.S | re.I)
        good: list[str] = []
        total = 0
        for p in paras:
            txt = strip_html(p)
            if len(txt) < 40:
                continue
            if any(j in txt.lower() for j in ("cookies", "política de privacidad", "suscríbete")):
                continue
            good.append(txt)
            total += len(txt)
            if total >= max_chars:
                break
        return " ".join(good)[:max_chars]
    except Exception:
        return ""


def enrich_rss_items(items: list[dict[str, Any]], limit: int = 10) -> None:
    done = 0
    for item in items:
        if done >= limit:
            break
        ex = fetch_article_excerpt(item.get("url", ""))
        if ex and len(ex) > len(item.get("summary", "")):
            item["article_text"] = ex
            done += 1


# =============================================================================
# 5. CAPA DE REDACCIÓN IA (GEMINI GROUNDING -> GEMINI -> GITHUB MODELS -> FALLBACK)
# =============================================================================

def extract_json_block(text: str) -> dict[str, Any] | None:
    if not text:
        return None
    m = re.search(r"```json\s*(\{.*?\})\s*```", text, re.S)
    candidate = m.group(1) if m else text.strip()
    if not candidate.startswith("{"):
        start = candidate.find("{")
        end = candidate.rfind("}")
        if start != -1 and end != -1 and end > start:
            candidate = candidate[start : end + 1]
    try:
        return json.loads(candidate)
    except Exception:
        return None


def validate_ai_payload(parsed: dict[str, Any] | None) -> dict[str, Any] | None:
    if not parsed or not isinstance(parsed, dict):
        return None
    if not isinstance(parsed.get("asunto"), str) or not isinstance(parsed.get("resumen_ejecutivo"), str):
        return None
    for key in ("novedades_vacantes", "bolsas_extraordinarias", "oposiciones"):
        val = parsed.get(key)
        if val is None:
            parsed[key] = []
        elif not isinstance(val, list):
            return None
        else:
            clean_list = []
            for item in val:
                if not isinstance(item, dict):
                    continue
                u = (item.get("enlace") or "").strip()
                if u and not u.startswith(("http://", "https://")):
                    item["enlace"] = ""
                clean_list.append(item)
            parsed[key] = clean_list
    return parsed


def build_ai_prompt(
    sources: dict[str, Any],
    portal_results: list[dict[str, Any]],
    gmail_result: dict[str, Any],
    rss_items: list[dict[str, Any]],
    madrid_now: datetime,
    with_web_search: bool,
) -> str:
    fecha_hoy = format_spanish_date(madrid_now)
    perfil = json.dumps(sources.get("perfil_usuario", {}), ensure_ascii=False, indent=2)
    # Compactamos los datos para mantenernos muy por debajo del límite de tokens de GitHub Models / Gemini
    compact_portales = [
        {
            "territorio": p.get("territorio"),
            "grupo": p.get("grupo"),
            "alerta": p.get("alerta"),
            "estado": p.get("estado_corto"),
            "detalles": p.get("detalles", [])[:3],
            "plazas_musica": p.get("plazas_musica", [])[:10],
            "url": p.get("url_solicitud") or p.get("url_info"),
        }
        for p in portal_results
    ]
    compact_rss = [
        {
            "title": it.get("title", "")[:160],
            "category": it.get("category"),
            "source": it.get("source"),
            "published": it.get("published_iso"),
            "summary": (it.get("article_text") or it.get("summary") or "")[:420],
            "url": it.get("url"),
        }
        for it in rss_items[:14]
    ]
    portales_json = json.dumps(compact_portales, ensure_ascii=False, indent=2)
    gmail_json = json.dumps(gmail_result, ensure_ascii=False, indent=2)
    rss_json = json.dumps(compact_rss, ensure_ascii=False, indent=2)

    instruccion_busqueda = (
        "2. Usa la herramienta de **Búsqueda de Google (Google Search)** para verificar HOY si en alguna comunidad "
        "autónoma de España hay **plazo de inscripción ABIERTO o de apertura inminente** para **Oposiciones de Secundaria "
        "de Música (590-016) 2027**, o si se ha abierto alguna **nueva bolsa extraordinaria de Música Secundaria** "
        "que no aparezca todavía en los feeds RSS.\n"
        if with_web_search
        else "2. Trabaja exclusivamente con los datos verificados en vivo de los 11 portales, los correos IMAP y los feeds RSS adjuntos.\n"
    )

    return f"""Eres el asistente diario de seguimiento docente de Ángel (especialidad **Música de Secundaria, cuerpo 0590-016**).
Hoy es **{fecha_hoy}** (edición diaria de las 12:00h, hora de Madrid).

PERFIL Y CRITERIO DEL CANDIDATO:
{perfil}

TU MISIÓN:
1. Analiza los resultados en vivo de los 11 portales oficiales (Grupo 1: Andalucía, Madrid, Ceuta, CyL, La Rioja, Asturias; Grupo 2 urgentes: CLM, Murcia, Melilla, Aragón, Extremadura), la bandeja Gmail y las noticias de bolsas extraordinarias y oposiciones.
{instruccion_busqueda}3. **REGLAS ESTRICTAS DE VERACIDAD (CERO INVENCIONES)**:
   - **NO INVENTES NINGUNA PLAZA, FECHA, PLAZO, TELÉFONO NI ENLACE.**
   - Si un portal está cerrado (p. ej. SIPRI sin convocatoria, Extremadura sin urgente en plazo, Aragón sin Música en anexo extraordinario), dilo con claridad; no recicles plazas antiguas ya cerradas como si estuvieran abiertas.
   - Para las plazas que SÍ estén abiertas, recuerda el filtro de Ángel: **jornada completa hasta fin de curso** o **jornada completa con cese «sin determinar»** (indicando "duración por confirmar telefónicamente"), además de llamamientos urgentes y listas abiertas.
   - En **Oposiciones de Música Secundaria (590-016)** distingue claramente:
     - `PLAZO ABIERTO`: convocatoria oficial con fechas exactas de inscripción abiertas hoy (avisa siempre si exige idioma cooficial como C1 de valenciano, catalán, gallego o euskera).
     - `PRÓXIMA APERTURA / BORRADOR`: comunidades con OEP/borrador 2027 o convocatoria inminente.
   - Sé conciso, práctico y directo: Ángel quiere leer este parte en 60 segundos a las 12:00h y saber al instante si tiene que pedir algo hoy.

DATOS VERIFICADOS DE LOS 11 PORTALES OFICIALES:
{portales_json}

AVISOS PERSONALES EN GMAIL (IMAP):
{gmail_json}

NOTICIAS / FEEDS DE BOLSAS EXTRAORDINARIAS Y OPOSICIONES:
{rss_json}

Devuelve EXCLUSIVAMENTE un bloque JSON válido delimitado por ```json y ``` con esta estructura exacta:
```json
{{
  "nivel_alerta": "urgente | info | tranquilo",
  "asunto": "Vacantes Música 590-016 ({madrid_now.strftime('%d/%m')}) — [resumen clave de 4-8 palabras]",
  "resumen_ejecutivo": "Resumen directo en 2-3 frases de la situación de hoy: si hay algo urgente que solicitar, estado de Ceuta/SIPRI/urgentes y si hay alguna inscripción de oposiciones abierta hoy.",
  "novedades_vacantes": [
    {{
      "territorio": "Ej. Andalucía (SIPRI) o Extremadura (Profex)",
      "grupo": "Grupo 1 | Grupo 2",
      "etiqueta": "PLAZO ABIERTO | MOVIMIENTO EN BOLSA | PRÓXIMA CITA",
      "titulo": "Titular corto y claro",
      "detalle": "Explicación práctica con jornada, cese/duración, plazo límite y teléfono si consta.",
      "enlace": "https://...",
      "enlace_texto": "Ver convocatoria / Solicitar"
    }}
  ],
  "bolsas_extraordinarias": [
    {{
      "territorio": "Comunidad o España",
      "estado": "ABIERTA | PRÓXIMA | CERRADA / SEGUIMIENTO",
      "titulo": "Título de la bolsa extraordinaria",
      "detalle": "Requisitos, especialidad 590-016, fechas de plazo.",
      "enlace": "https://..."
    }}
  ],
  "oposiciones": [
    {{
      "territorio": "Ej. Comunitat Valenciana, Región de Murcia, Madrid...",
      "estado": "PLAZO ABIERTO | PRÓXIMA APERTURA | PREVISIÓN 2027",
      "titulo": "Ej. Oposiciones Secundaria Música (46 plazas) — Orden 30/2026",
      "plazo": "Ej. Del 15 al 29 de diciembre de 2026 (o Pendiente de publicación)",
      "detalle": "Plazas de Música 590-016, requisitos clave (p. ej. C1 lengua cooficial si aplica) y cómo solicitar.",
      "enlace": "https://..."
    }}
  ],
  "cierre": "Nota breve final de 1 frase con la próxima cita relevante (ej. próximo llamamiento o recordatorio)."
}}
```"""


def call_github_models(prompt: str) -> dict[str, Any] | None:
    gh_token = os.getenv("GITHUB_TOKEN", "").strip()
    if not gh_token:
        return None
    endpoint = "https://models.github.ai/inference/chat/completions"
    ctx = ssl.create_default_context()
    for model_id in ("openai/gpt-4.1-mini", "openai/gpt-4o-mini"):
        try:
            print(f"[INFO] Redactando parte diario con GitHub Models ({model_id})...")
            payload = json.dumps(
                {
                    "model": model_id,
                    "temperature": 0.2,
                    "messages": [
                        {
                            "role": "system",
                            "content": "Eres un asesor técnico de interinos y oposiciones docentes de Música (590-016) en España. Responde exclusivamente con JSON válido dentro de ```json ... ``` sin inventar datos.",
                        },
                        {"role": "user", "content": prompt},
                    ],
                }
            ).encode("utf-8")
            req = urllib.request.Request(
                endpoint,
                data=payload,
                headers={
                    "Authorization": f"Bearer {gh_token}",
                    "Content-Type": "application/json",
                    "Accept": "application/vnd.github+json",
                },
                method="POST",
            )
            with urllib.request.urlopen(req, context=ctx, timeout=60) as resp:
                raw_resp = resp.read().decode("utf-8", "ignore")
            if not raw_resp.strip():
                print(f"[WARN] GitHub Models ({model_id}) devolvió respuesta vacía.", file=sys.stderr)
                continue
            data = json.loads(raw_resp)
            content = data["choices"][0]["message"]["content"]
            cleaned = validate_ai_payload(extract_json_block(content))
            if cleaned:
                print(f"[OK] Parte redactado con GitHub Models ({model_id}).")
                return cleaned
        except urllib.error.HTTPError as exc:
            body_err = exc.read().decode("utf-8", "ignore")[:220]
            print(f"[WARN] HTTP {exc.code} con GitHub Models ({model_id}): {body_err}", file=sys.stderr)
        except Exception as exc:
            print(f"[WARN] Fallo con GitHub Models ({model_id}): {exc}", file=sys.stderr)
    return None


def generate_briefing_with_ai(
    sources: dict[str, Any],
    portal_results: list[dict[str, Any]],
    gmail_result: dict[str, Any],
    rss_items: list[dict[str, Any]],
    madrid_now: datetime,
) -> dict[str, Any] | None:
    enrich_rss_items(rss_items, limit=8)
    prompt_search = build_ai_prompt(sources, portal_results, gmail_result, rss_items, madrid_now, with_web_search=True)
    prompt_plain = build_ai_prompt(sources, portal_results, gmail_result, rss_items, madrid_now, with_web_search=False)

    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if api_key:
        try:
            from google import genai
            from google.genai import types

            client = genai.Client(api_key=api_key)
            # 1) Intento con Google Search Grounding (ideal para confirmar oposiciones 2027 abiertas hoy)
            for model_name in ("gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-3.5-flash-lite"):
                try:
                    print(f"[INFO] Probando {model_name} + Google Search Grounding...")
                    resp = client.models.generate_content(
                        model=model_name,
                        contents=prompt_search,
                        config=types.GenerateContentConfig(
                            tools=[types.Tool(google_search=types.GoogleSearch())],
                            temperature=0.2,
                        ),
                    )
                    cleaned = validate_ai_payload(extract_json_block(resp.text or ""))
                    if cleaned:
                        print(f"[OK] Parte redactado con {model_name} + Grounding.")
                        return cleaned
                except Exception as exc:
                    print(f"[WARN] {model_name} con grounding no disponible: {exc}", file=sys.stderr)

            # 2) Intento sin grounding sobre nuestros datos en vivo
            for model_name in ("gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-3.5-flash-lite", "gemma-3-27b-it"):
                try:
                    print(f"[INFO] Probando {model_name} sin grounding...")
                    resp = client.models.generate_content(
                        model=model_name,
                        contents=prompt_plain,
                        config=types.GenerateContentConfig(temperature=0.2),
                    )
                    cleaned = validate_ai_payload(extract_json_block(resp.text or ""))
                    if cleaned:
                        print(f"[OK] Parte redactado con {model_name}.")
                        return cleaned
                except Exception as exc:
                    print(f"[WARN] {model_name} sin grounding no disponible: {exc}", file=sys.stderr)
        except Exception as exc:
            print(f"[WARN] Error inicializando Gemini SDK: {exc}", file=sys.stderr)
    else:
        print("[INFO] GEMINI_API_KEY no configurada.", file=sys.stderr)

    # 3) Respaldo gratuito integrado en GitHub Actions
    gh_res = call_github_models(prompt_plain)
    if gh_res:
        return gh_res
    return None


def build_fallback_briefing(
    portal_results: list[dict[str, Any]],
    gmail_result: dict[str, Any],
    rss_items: list[dict[str, Any]],
    madrid_now: datetime,
) -> dict[str, Any]:
    """Genera un parte 100 % determinista y verificado si ninguna API de IA estuviera disponible."""
    novedades: list[dict[str, Any]] = []
    has_urgent = bool(gmail_result.get("mensajes"))

    for p in portal_results:
        if p.get("alerta") in ("urgente", "info") or p.get("id") == "ceuta":
            if p.get("alerta") == "urgente":
                has_urgent = True
            etiqueta = (
                "PLAZO ABIERTO / ATENCIÓN"
                if p.get("alerta") == "urgente"
                else ("BOLSA EN TIEMPO REAL" if p.get("id") == "ceuta" else "AVISO / SEGUIMIENTO")
            )
            novedades.append(
                {
                    "territorio": p["territorio"],
                    "grupo": f"Grupo {p['grupo']}",
                    "etiqueta": etiqueta,
                    "titulo": p["estado_corto"],
                    "detalle": " ".join(p.get("detalles", []))[:380] or "Consulta el enlace oficial para más información.",
                    "enlace": p.get("url_solicitud") or p.get("url_info") or "",
                    "enlace_texto": "Abrir portal oficial",
                }
            )

    bolsas_ext: list[dict[str, Any]] = []
    oposiciones: list[dict[str, Any]] = []
    for item in rss_items:
        target = bolsas_ext if item.get("category") == "bolsas_extraordinarias" else oposiciones
        if len(target) >= 6:
            continue
        blob = normalize_text(f"{item['title']} {item['summary']}")
        estado = "PLAZO ABIERTO" if any(k in blob for k in ("abierto el plazo", "plazo abierto", "del 15 al", "hasta el ")) else "SEGUIMIENTO / CONVOCATORIAS"
        entry: dict[str, Any] = {
            "territorio": item.get("source", "España"),
            "estado": estado if item.get("category") == "oposiciones" else ("ABIERTA / REVISAR" if "abiert" in blob else "SEGUIMIENTO"),
            "titulo": item["title"],
            "detalle": item.get("summary") or "Consulta el enlace original para ver fechas y requisitos.",
            "enlace": item["url"],
        }
        if item.get("category") == "oposiciones":
            entry["plazo"] = item.get("published_iso", "")[:10]
        target.append(entry)

    nivel = "urgente" if has_urgent else ("info" if (novedades or oposiciones) else "tranquilo")
    if has_urgent:
        resumen = (
            f"Revisión diaria completada ({format_spanish_date(madrid_now)}). "
            "Se han detectado avisos o plazos relevantes que conviene revisar hoy mismo en los enlaces oficiales."
        )
        asunto_tail = "Avisos destacados hoy"
    else:
        resumen = (
            f"Revisión diaria completada ({format_spanish_date(madrid_now)}). "
            "No se han detectado nuevas plazas urgentes abiertas de Música 590-016 en tus portales; "
            "abajo tienes el estado actualizado de cada comunidad (incluida Ceuta en tiempo real) y el seguimiento de oposiciones 2027."
        )
        asunto_tail = "Sin urgentes hoy · estado de bolsas y oposiciones"

    return {
        "nivel_alerta": nivel,
        "asunto": f"Vacantes Música 590-016 ({madrid_now.strftime('%d/%m')}) — {asunto_tail}",
        "resumen_ejecutivo": resumen,
        "novedades_vacantes": novedades,
        "bolsas_extraordinarias": bolsas_ext,
        "oposiciones": oposiciones,
        "cierre": "Mañana a las 12:00h (hora de Madrid) volveremos a revisar automáticamente todos los portales y convocatorias.",
    }


# =============================================================================
# 6. RENDER HTML + TEXTO PLANO Y ENVÍO SMTP GMAIL
# =============================================================================

def badge_style(label: str) -> tuple[str, str]:
    low = normalize_text(label)
    if any(k in low for k in ("abiert", "urgente", "atencion", "hoy")):
        return ("#FEE2E2", "#991B1B")  # rojo suave / texto granate
    if any(k in low for k in ("proxima", "movimiento", "tiempo real", "aviso", "cita")):
        return ("#FEF3C7", "#92400E")  # ámbar
    return ("#E0F2FE", "#075985")      # azul pizarra


def portal_status_pill(alerta: str) -> tuple[str, str, str]:
    if alerta == "urgente":
        return ("#FEE2E2", "#991B1B", "ATENCIÓN")
    if alerta == "info":
        return ("#FEF3C7", "#92400E", "AVISO")
    return ("#DCFCE7", "#166534", "OK")


def render_html_email(
    briefing: dict[str, Any],
    portal_results: list[dict[str, Any]],
    gmail_result: dict[str, Any],
    sources: dict[str, Any],
    madrid_now: datetime,
) -> str:
    fecha_larga = format_spanish_date(madrid_now)
    nivel = briefing.get("nivel_alerta", "tranquilo")

    if nivel == "urgente":
        banner_bg, banner_border, banner_txt, banner_label = (
            "#FEF2F2", "#DC2626", "#991B1B", "🔴 ACCIÓN / PLAZO ABIERTO DETECTADO HOY"
        )
    elif nivel == "info":
        banner_bg, banner_border, banner_txt, banner_label = (
            "#FFFBEB", "#D97706", "#92400E", "🟡 AVISOS / NOVEDADES EN SEGUIMIENTO"
        )
    else:
        banner_bg, banner_border, banner_txt, banner_label = (
            "#F0FDF4", "#16A34A", "#166534", "🟢 REVISIÓN COMPLETADA · SIN URGENTES HOY"
        )

    # 1) Sección Gmail personal
    gmail_msgs = gmail_result.get("mensajes", [])
    if gmail_msgs:
        g_cards = []
        for m in gmail_msgs:
            g_cards.append(
                f"""
                <div style="background:#FFF7ED;border:1px solid #FDBA74;border-left:4px solid #EA580C;border-radius:8px;padding:12px 14px;margin-bottom:10px;">
                  <div style="font-size:14px;font-weight:700;color:#7C2D12;margin-bottom:4px;">{html.escape(m.get('asunto', ''))}</div>
                  <div style="font-size:12px;color:#9A3412;margin-bottom:6px;">De: {html.escape(m.get('remitente', ''))} · {html.escape(m.get('fecha', ''))}</div>
                  <div style="font-size:13.5px;line-height:1.5;color:#431407;">{html.escape(m.get('resumen', '')[:320])}</div>
                </div>
                """
            )
        gmail_section = f"""
        <div style="margin:22px 0;">
          <h2 style="margin:0 0 12px 0;padding-bottom:6px;border-bottom:2px solid #EA580C;font-size:17px;color:#9A3412;">
            📬 Avisos personales detectados en tu Gmail
          </h2>
          {''.join(g_cards)}
        </div>
        """
    else:
        gmail_section = f"""
        <div style="background:#F8FAFC;border:1px solid #E2E8F0;border-radius:8px;padding:10px 14px;margin:14px 0;font-size:13px;color:#475569;">
          <strong>📬 Buzón Gmail:</strong> {html.escape(gmail_result.get('estado', 'Sin avisos personales nuevos'))}
        </div>
        """

    # 2) Sección Novedades y Vacantes destacadas (Grupo 1 y Grupo 2)
    novs = briefing.get("novedades_vacantes", [])
    if novs:
        nov_cards = []
        for n in novs:
            bg, fg = badge_style(n.get("etiqueta", ""))
            link_html = ""
            if n.get("enlace"):
                link_html = (
                    f'<div style="margin-top:8px;"><a href="{html.escape(n["enlace"], quote=True)}" '
                    f'style="color:#1D4ED8;font-weight:600;text-decoration:underline;font-size:13px;">'
                    f'{html.escape(n.get("enlace_texto") or "Abrir convocatoria / solicitar")} &rarr;</a></div>'
                )
            nov_cards.append(
                f"""
                <div style="background:#FFFFFF;border:1px solid #E2E8F0;border-left:4px solid #1E3A8A;border-radius:8px;padding:14px 16px;margin-bottom:12px;">
                  <div style="margin-bottom:6px;">
                    <span style="display:inline-block;background:{bg};color:{fg};font-size:11px;font-weight:700;padding:2px 8px;border-radius:999px;text-transform:uppercase;">
                      {html.escape(n.get('etiqueta', 'AVISO'))}
                    </span>
                    <span style="font-size:12px;color:#64748B;margin-left:6px;">
                      {html.escape(n.get('grupo', ''))} · <strong>{html.escape(n.get('territorio', ''))}</strong>
                    </span>
                  </div>
                  <div style="font-size:15.5px;font-weight:700;color:#0F172A;margin-bottom:6px;">{html.escape(n.get('titulo', ''))}</div>
                  <div style="font-size:14px;line-height:1.55;color:#334155;">{html.escape(n.get('detalle', ''))}</div>
                  {link_html}
                </div>
                """
            )
        vacantes_section = f"""
        <div style="margin:22px 0;">
          <h2 style="margin:0 0 12px 0;padding-bottom:6px;border-bottom:2px solid #1E3A8A;font-size:17px;color:#1E3A8A;">
            🎯 Vacantes, llamamientos urgentes y movimientos en tus bolsas
          </h2>
          {''.join(nov_cards)}
        </div>
        """
    else:
        vacantes_section = """
        <div style="margin:22px 0;">
          <h2 style="margin:0 0 12px 0;padding-bottom:6px;border-bottom:2px solid #1E3A8A;font-size:17px;color:#1E3A8A;">
            🎯 Vacantes, llamamientos urgentes y movimientos en tus bolsas
          </h2>
          <div style="background:#F8FAFC;border:1px solid #E2E8F0;border-radius:8px;padding:14px;font-size:14px;color:#475569;">
            Hoy no se han detectado plazas abiertas de Música Secundaria (590-016) que encajen con tus criterios ni llamamientos urgentes activos.
          </div>
        </div>
        """

    # 3) Sección Oposiciones 590-016 (toda España)
    opos = briefing.get("oposiciones", [])
    if opos:
        opos_cards = []
        for o in opos:
            bg, fg = badge_style(o.get("estado", ""))
            plazo_html = (
                f'<div style="font-size:12.5px;color:#0F172A;margin-bottom:5px;"><strong>Plazo / Fecha:</strong> {html.escape(o["plazo"])}</div>'
                if o.get("plazo")
                else ""
            )
            link_html = (
                f'<div style="margin-top:8px;"><a href="{html.escape(o["enlace"], quote=True)}" style="color:#0F766E;font-weight:600;text-decoration:underline;font-size:13px;">Consultar convocatoria / fuente &rarr;</a></div>'
                if o.get("enlace")
                else ""
            )
            opos_cards.append(
                f"""
                <div style="background:#FFFFFF;border:1px solid #E2E8F0;border-left:4px solid #0F766E;border-radius:8px;padding:14px 16px;margin-bottom:12px;">
                  <div style="margin-bottom:6px;">
                    <span style="display:inline-block;background:{bg};color:{fg};font-size:11px;font-weight:700;padding:2px 8px;border-radius:999px;text-transform:uppercase;">
                      {html.escape(o.get('estado', 'SEGUIMIENTO'))}
                    </span>
                    <span style="font-size:12.5px;color:#475569;margin-left:6px;"><strong>{html.escape(o.get('territorio', 'España'))}</strong></span>
                  </div>
                  <div style="font-size:15px;font-weight:700;color:#0F172A;margin-bottom:5px;">{html.escape(o.get('titulo', ''))}</div>
                  {plazo_html}
                  <div style="font-size:13.5px;line-height:1.55;color:#334155;">{html.escape(o.get('detalle', ''))}</div>
                  {link_html}
                </div>
                """
            )
        opos_section = f"""
        <div style="margin:22px 0;">
          <h2 style="margin:0 0 12px 0;padding-bottom:6px;border-bottom:2px solid #0F766E;font-size:17px;color:#0F766E;">
            📝 Oposiciones de Música Secundaria (590-016) — Toda España
          </h2>
          {''.join(opos_cards)}
        </div>
        """
    else:
        opos_section = """
        <div style="margin:22px 0;">
          <h2 style="margin:0 0 12px 0;padding-bottom:6px;border-bottom:2px solid #0F766E;font-size:17px;color:#0F766E;">
            📝 Oposiciones de Música Secundaria (590-016) — Toda España
          </h2>
          <div style="background:#F8FAFC;border:1px solid #E2E8F0;border-radius:8px;padding:14px;font-size:14px;color:#475569;">
            Sin cambios recientes de inscripción de oposiciones 590-016 detectados hoy.
          </div>
        </div>
        """

    # 4) Sección Nuevas Bolsas Extraordinarias (toda España)
    bolsas = briefing.get("bolsas_extraordinarias", [])
    if bolsas:
        b_cards = []
        for b in bolsas:
            bg, fg = badge_style(b.get("estado", ""))
            link_html = (
                f'<div style="margin-top:6px;"><a href="{html.escape(b["enlace"], quote=True)}" style="color:#6D28D9;font-weight:600;text-decoration:underline;font-size:13px;">Ver información &rarr;</a></div>'
                if b.get("enlace")
                else ""
            )
            b_cards.append(
                f"""
                <div style="background:#FFFFFF;border:1px solid #E2E8F0;border-left:4px solid #6D28D9;border-radius:8px;padding:12px 15px;margin-bottom:10px;">
                  <div style="margin-bottom:5px;">
                    <span style="display:inline-block;background:{bg};color:{fg};font-size:11px;font-weight:700;padding:2px 8px;border-radius:999px;text-transform:uppercase;">
                      {html.escape(b.get('estado', 'SEGUIMIENTO'))}
                    </span>
                    <span style="font-size:12px;color:#475569;margin-left:6px;"><strong>{html.escape(b.get('territorio', 'España'))}</strong></span>
                  </div>
                  <div style="font-size:14.5px;font-weight:700;color:#0F172A;margin-bottom:4px;">{html.escape(b.get('titulo', ''))}</div>
                  <div style="font-size:13.5px;line-height:1.5;color:#334155;">{html.escape(b.get('detalle', ''))}</div>
                  {link_html}
                </div>
                """
            )
        bolsas_section = f"""
        <div style="margin:22px 0;">
          <h2 style="margin:0 0 12px 0;padding-bottom:6px;border-bottom:2px solid #6D28D9;font-size:17px;color:#6D28D9;">
            📂 Nuevas bolsas extraordinarias (toda España)
          </h2>
          {''.join(b_cards)}
        </div>
        """
    else:
        bolsas_section = ""

    # 5) Tabla compacta de los 11 portales revisados en vivo
    def build_rows(grupo_num: int) -> str:
        rows = []
        for p in portal_results:
            if p.get("grupo") != grupo_num:
                continue
            pbg, pfg, plbl = portal_status_pill(p.get("alerta", "ok"))
            u_sol = html.escape(p.get("url_solicitud") or p.get("url_info") or "#", quote=True)
            rows.append(
                f"""
                <tr>
                  <td style="padding:9px 10px;border-bottom:1px solid #E2E8F0;font-size:13px;font-weight:600;color:#0F172A;white-space:nowrap;">
                    {html.escape(p['territorio'])}
                  </td>
                  <td style="padding:9px 8px;border-bottom:1px solid #E2E8F0;font-size:12.5px;color:#334155;">
                    <span style="display:inline-block;background:{pbg};color:{pfg};font-size:10.5px;font-weight:700;padding:1px 6px;border-radius:4px;margin-right:6px;">{plbl}</span>
                    {html.escape(p.get('estado_corto', ''))}
                  </td>
                  <td style="padding:9px 8px;border-bottom:1px solid #E2E8F0;font-size:12.5px;text-align:right;white-space:nowrap;">
                    <a href="{u_sol}" style="color:#1D4ED8;font-weight:600;text-decoration:underline;">Abrir &rarr;</a>
                  </td>
                </tr>
                """
            )
        return "".join(rows)

    tabla_portales = f"""
    <div style="margin:24px 0 12px 0;">
      <h2 style="margin:0 0 10px 0;padding-bottom:6px;border-bottom:2px solid #334155;font-size:16.5px;color:#1E293B;">
        📋 Panel en vivo de los 11 portales revisados hoy
      </h2>
      <p style="margin:0 0 8px 0;font-size:12px;font-weight:700;color:#475569;text-transform:uppercase;letter-spacing:0.5px;">
        Grupo 1 · Tus bolsas (Andalucía, Madrid, Ceuta, CyL, La Rioja y Asturias)
      </p>
      <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse;background:#FFFFFF;border:1px solid #E2E8F0;border-radius:8px;margin-bottom:14px;">
        {build_rows(1)}
      </table>
      <p style="margin:0 0 8px 0;font-size:12px;font-weight:700;color:#475569;text-transform:uppercase;letter-spacing:0.5px;">
        Grupo 2 · Llamamientos urgentes y listas abiertas (CLM, Murcia, Melilla, Aragón y Extremadura)
      </p>
      <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse;background:#FFFFFF;border:1px solid #E2E8F0;border-radius:8px;">
        {build_rows(2)}
      </table>
    </div>
    """

    perfil = sources.get("perfil_usuario", {})
    criterio_corto = perfil.get("situacion_actual", "2/3 en Madrid")

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{html.escape(briefing.get('asunto', 'Vacantes Música 590-016'))}</title>
</head>
<body style="margin:0;padding:0;background-color:#F1F5F9;color:#0F172A;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">
  <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background-color:#F1F5F9;padding:18px 10px;">
    <tr>
      <td align="center">
        <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:700px;background-color:#FFFFFF;border-radius:12px;overflow:hidden;border:1px solid #CBD5E1;">
          <!-- Cabecera -->
          <tr>
            <td style="background:linear-gradient(135deg,#0F172A 0%,#1E3A8A 100%);background-color:#1E3A8A;padding:24px 26px;border-bottom:4px solid #D97706;">
              <p style="margin:0 0 5px 0;font-size:11px;letter-spacing:1.6px;text-transform:uppercase;color:#FDE68A;">
                Seguimiento Docente Diario · Especialidad 590-016
              </p>
              <h1 style="margin:0 0 6px 0;font-size:23px;line-height:1.25;color:#FFFFFF;">
                🎵 Vacantes y Oposiciones — Música Secundaria
              </h1>
              <p style="margin:0;font-size:13.5px;color:#DBEAFE;">
                {html.escape(fecha_larga)} · Edición de las 12:00h (hora de Madrid)
              </p>
            </td>
          </tr>

          <!-- Cuerpo -->
          <tr>
            <td style="padding:22px 24px 12px 24px;">
              <!-- Banner de estado -->
              <div style="background:{banner_bg};border:1px solid {banner_border};border-radius:8px;padding:12px 15px;margin-bottom:16px;">
                <div style="font-size:12px;font-weight:800;color:{banner_txt};letter-spacing:0.4px;margin-bottom:5px;">
                  {banner_label}
                </div>
                <p style="margin:0;font-size:14.5px;line-height:1.55;color:#1E293B;">
                  {html.escape(briefing.get('resumen_ejecutivo', ''))}
                </p>
              </div>

              <!-- Filtro recordatorio -->
              <div style="font-size:12px;color:#64748B;margin-bottom:14px;">
                <strong>Referencia activa:</strong> {html.escape(criterio_corto)} · Objetivo: jornada completa hasta fin de curso o larga duración («sin determinar» por confirmar) + urgentes + oposiciones 590-016.
              </div>

              {gmail_section}
              {vacantes_section}
              {opos_section}
              {bolsas_section}
              {tabla_portales}

              <div style="margin:20px 0 8px 0;padding-top:14px;border-top:1px solid #E2E8F0;">
                <p style="margin:0;font-size:13.5px;line-height:1.55;color:#475569;font-style:italic;">
                  {html.escape(briefing.get('cierre', 'Mañana a las 12:00h volveremos con una nueva revisión automática.'))}
                </p>
              </div>
            </td>
          </tr>

          <!-- Pie -->
          <tr>
            <td style="background-color:#F8FAFC;padding:14px 24px;border-top:1px solid #E2E8F0;font-size:11.5px;color:#64748B;">
              Enviado automáticamente desde la nube (GitHub Actions) todos los días a las 12:00h de Madrid.<br>
              Verifica siempre los plazos y condiciones finales en el portal oficial antes de aceptar o renunciar a un destino.
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>
"""


def render_plain_text(
    briefing: dict[str, Any],
    portal_results: list[dict[str, Any]],
    gmail_result: dict[str, Any],
    madrid_now: datetime,
) -> str:
    lines = [
        "SEGUIMIENTO DIARIO — VACANTES Y OPOSICIONES DE MÚSICA SECUNDARIA (590-016)",
        f"{format_spanish_date(madrid_now)} · 12:00h Madrid",
        "=" * 68,
        "",
        briefing.get("resumen_ejecutivo", ""),
        "",
        f"BUZÓN GMAIL: {gmail_result.get('estado', '')}",
    ]
    for m in gmail_result.get("mensajes", []):
        lines.append(f"  * {m.get('asunto', '')} ({m.get('remitente', '')})")
    lines.append("")

    if briefing.get("novedades_vacantes"):
        lines.append("VACANTES, URGENTES Y MOVIMIENTOS EN BOLSAS")
        lines.append("-" * 50)
        for n in briefing["novedades_vacantes"]:
            lines.append(f"[{n.get('etiqueta', '')}] {n.get('territorio', '')} — {n.get('titulo', '')}")
            lines.append(f"  {n.get('detalle', '')}")
            if n.get("enlace"):
                lines.append(f"  Enlace: {n['enlace']}")
            lines.append("")

    if briefing.get("oposiciones"):
        lines.append("OPOSICIONES MÚSICA SECUNDARIA (590-016) — TODA ESPAÑA")
        lines.append("-" * 50)
        for o in briefing["oposiciones"]:
            lines.append(f"[{o.get('estado', '')}] {o.get('territorio', '')} — {o.get('titulo', '')}")
            if o.get("plazo"):
                lines.append(f"  Plazo: {o['plazo']}")
            lines.append(f"  {o.get('detalle', '')}")
            if o.get("enlace"):
                lines.append(f"  Enlace: {o['enlace']}")
            lines.append("")

    if briefing.get("bolsas_extraordinarias"):
        lines.append("NUEVAS BOLSAS EXTRAORDINARIAS (TODA ESPAÑA)")
        lines.append("-" * 50)
        for b in briefing["bolsas_extraordinarias"]:
            lines.append(f"[{b.get('estado', '')}] {b.get('territorio', '')} — {b.get('titulo', '')}")
            lines.append(f"  {b.get('detalle', '')}")
            if b.get("enlace"):
                lines.append(f"  Enlace: {b['enlace']}")
            lines.append("")

    lines.append("ESTADO DE LOS 11 PORTALES REVISADOS HOY")
    lines.append("-" * 50)
    for p in portal_results:
        lines.append(f"- {p['territorio']}: {p.get('estado_corto', '')} -> {p.get('url_solicitud') or p.get('url_info')}")
    lines.append("")
    lines.append(briefing.get("cierre", ""))
    return "\n".join(lines)


def send_email_gmail(subject: str, html_body: str, text_body: str) -> None:
    gmail_user = os.getenv("GMAIL_USER", "").strip()
    gmail_app_password = os.getenv("GMAIL_APP_PASSWORD", "").replace(" ", "").strip()
    email_to = os.getenv("EMAIL_TO", "angel.avd15@gmail.com").strip()

    if not gmail_user or not gmail_app_password:
        raise RuntimeError(
            "Faltan las variables de entorno GMAIL_USER y/o GMAIL_APP_PASSWORD."
        )

    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = f"Alertas Música Secundaria <{gmail_user}>"
    msg["To"] = email_to

    msg.attach(MIMEText(text_body, "plain", "utf-8"))
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    context = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as server:
        server.login(gmail_user, gmail_app_password)
        server.sendmail(gmail_user, [email_to], msg.as_string())

    print(f"[OK] Boletín de vacantes y oposiciones enviado correctamente a {email_to}")


# =============================================================================
# 7. ORQUESTACIÓN PRINCIPAL
# =============================================================================

def main() -> int:
    parser = argparse.ArgumentParser(description="Boletín Diario — Vacantes y Oposiciones Música 590-016")
    parser.add_argument("--dry-run", action="store_true", help="Genera preview.html sin enviar correo ni guardar estado.")
    parser.add_argument("--force", action="store_true", help="Ignora el filtro horario de las 12:00h de Madrid.")
    parser.add_argument(
        "--days",
        type=int,
        default=int(os.getenv("LOOKBACK_DAYS", "10") or "10"),
        help="Ventana en días para noticias de bolsas extraordinarias y oposiciones (por defecto 10).",
    )
    args = parser.parse_args()

    sources = load_json(SOURCES_FILE, {})
    state = load_json(STATE_FILE, {"last_sent_date": "", "seen_urls": [], "ceuta_last_ahead": None, "murcia_latest_res": ""})
    madrid_now = datetime.now(MADRID_TZ)
    target_hour = int(sources.get("target_hour_madrid", 12))

    force = args.force or args.dry_run or os.getenv("FORCE_SEND", "").lower() in ("1", "true", "yes")
    run_ok, reason = should_run_now(madrid_now, target_hour, state, force=force)
    print(f"[HORARIO] {reason}")
    if not run_ok:
        return 0

    print("[INFO] 1/4 Revisando bandeja de entrada Gmail (IMAP solo lectura)...")
    gmail_result = check_gmail_inbox(sources, madrid_now)
    print(f"       -> {gmail_result['estado']}")

    print("[INFO] 2/4 Comprobando los 11 portales oficiales en vivo...")
    portal_results = [
        check_andalucia_sipri(),
        check_madrid(),
        check_ceuta(sources, state),
        check_cyl(),
        check_larioja(madrid_now),
        check_asturias(madrid_now),
        check_clm(madrid_now),
        check_murcia(state),
        check_melilla(),
        check_aragon(),
        check_extremadura(madrid_now),
    ]
    for p in portal_results:
        print(f"       -> [{p['alerta'].upper():7s}] {p['territorio']}: {p['estado_corto']}")

    print(f"[INFO] 3/4 Rastreando bolsas extraordinarias y oposiciones 590-016 (últimos {args.days} días)...")
    seen_set = set() if force else set(state.get("seen_urls", []))
    rss_items = fetch_rss_oportunidades(sources, seen_set, lookback_days=args.days)
    print(f"       -> {len(rss_items)} noticias/avisos relevantes recopilados.")

    print("[INFO] 4/4 Generando parte diario estructurado...")
    briefing = generate_briefing_with_ai(sources, portal_results, gmail_result, rss_items, madrid_now)
    if briefing is None:
        print("[INFO] Usando plantilla verificada sin IA (fallback determinista).")
        briefing = build_fallback_briefing(portal_results, gmail_result, rss_items, madrid_now)

    subject = briefing.get("asunto") or f"Vacantes Música 590-016 — {madrid_now.strftime('%d/%m/%Y')}"
    html_body = render_html_email(briefing, portal_results, gmail_result, sources, madrid_now)
    text_body = render_plain_text(briefing, portal_results, gmail_result, madrid_now)

    if args.dry_run:
        preview_path = ROOT_DIR / "preview.html"
        preview_path.write_text(html_body, encoding="utf-8")
        print(f"[DRY-RUN] Vista previa guardada en: {preview_path}")
        print(f"[DRY-RUN] Asunto: {subject}")
        print(f"[DRY-RUN] Nivel alerta: {briefing.get('nivel_alerta')}")
        return 0

    send_email_gmail(subject, html_body, text_body)

    # Actualizamos estado persistente
    new_seen = list(state.get("seen_urls", []))
    for item in rss_items:
        u = item["url"].split("#")[0].rstrip("/")
        if u and u not in seen_set:
            new_seen.append(u)
            seen_set.add(u)

    for p in portal_results:
        if p.get("id") == "ceuta" and isinstance(p.get("ceuta_metrics", {}).get("total_libres_delante"), int):
            state["ceuta_last_ahead"] = p["ceuta_metrics"]["total_libres_delante"]
        if p.get("id") == "murcia" and p.get("murcia_latest_res"):
            state["murcia_latest_res"] = p["murcia_latest_res"]

    state["last_sent_date"] = madrid_now.strftime("%Y-%m-%d")
    state["seen_urls"] = new_seen
    save_state(state)
    print(f"[OK] Estado guardado en {STATE_FILE}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
