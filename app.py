print("APP.PY CARGADO DESDE:", __file__)

from flask import Flask, render_template, request, send_file, abort, jsonify
import pandas as pd
from pathlib import Path
import tempfile
import zipfile
import re
import uuid
import time

# Playwright (para captura PNG)
try:
    from playwright.sync_api import sync_playwright
except Exception:
    sync_playwright = None

app = Flask(__name__)

# =========================
# Config
# =========================

DEFAULT_HERO_IMG = "https://image.info.bci.cl/lib/fe3d157075640678761576/m/1/img_prueba_app_operacional.png"

# Si en Excel te viene solo el nombre/archivo/ruta relativa, define una base:
HERO_BASE_URL = "https://image.info.bci.cl/"  # AJUSTA si tu base es otra

# ===== MDS session store (ejemplo) =====
MDS_STORE = {}  # token -> {"rows": [...], "layouts": { idx:int -> layout:list }}

MDS_LAYOUTS = {}  # key: (token, idx) -> dict layout

MDS_SHEET_NAME = "Plantillas MDS 2026"
MDS_TEMPLATE_NAME = "mds_base.html"  # debe existir en mail_templates/

TEMPLATES_DIR = Path("mail_templates")
DEFAULT_TEMPLATE = "template.html"

EXCEL_TEMPLATE_PATH = Path("excel_template_actualizado.xlsx")
EJEMPLO_EXCEL_PATH = Path("ejemplo.xlsx")
GUIA_PATH = Path("GUIA.pdf")  # o GUIA.txt

MATA_STYLE = "pointer-events:none; touch-action:none; cursor:default; text-decoration:none;color:#232323;"

# Tokens
TOKENS = {}       # token -> {path, created, default_template, row_templates{idx: template}}
MDS_TOKENS = {}   # token -> {path, created}
HTML_TOKENS = {}  # token -> {path, created}
TOKEN_TTL_SECONDS = 2 * 60 * 60  # 2h



DEFAULT_MDS_LAYOUT = [
    {"id": "title", "label": "title", "enabled": True},
    {"id": "hero",  "label": "hero",  "enabled": True},
    {"id": "md1",   "label": "md1",   "enabled": True},
    {"id": "md2",   "label": "md2",   "enabled": True, "mode": "auto"},
]

from flask import request, jsonify, render_template, Response
import json
import os

# === Helpers ===

# =========================
# MDS: Blocks wrappers (para respetar estilos y orden del Builder)
# =========================

TITLE_BLOCK = """
<tr>
  <td align="center" style="padding:0 20px;">
    <span style="color:#232323;">
      <span style="font-size:30px;line-height:35px;font-family:Overpass,Arial,sans-serif;">
        <b>{{TITULO_MAIL}}</b>
      </span>
    </span>
  </td>
</tr>
"""

HERO_BLOCK = """
<tr>
  <td align="center" style="padding:0 20px;">
    {{HERO_IMG}}
  </td>
</tr>
"""

MD1_BLOCK = """
<tr>
  <td align="center" style="padding:0 20px;">
    {{MODULO_1_HTML}}
  </td>
</tr>
"""

MD2_BLOCK = """
<tr>
  <td align="center" style="padding:0 20px;">
    {{MODULO_2_HTML}}
  </td>
</tr>
"""


def _mds_token_dir(token: str) -> str:
    # Ajusta a tu carpeta real donde guardas data temporal del token
    # Ej: /tmp/mds/<token> o instance/mds/<token>
    return os.path.join("tmp_mds", token)

def _mds_layout_path(token: str, idx: int) -> str:
    return os.path.join(_mds_token_dir(token), f"layout_{idx}.json")

def _mds_rowdata_path(token: str, idx: int) -> str:
    return os.path.join(_mds_token_dir(token), f"row_{idx}.json")

def _read_json(path: str, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default

def _write_json(path: str, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)

def _get_mds_base_html() -> str:
    # Ajusta si tu base está en /templates o /static
    # Si está en templates: render_template("mds_base.html") NO, porque renderiza jinja.
    # OJO: acá queremos el archivo tal cual para reemplazar placeholders manualmente.
    base_path = os.path.join("templates", "mds_base.html")
    with open(base_path, "r", encoding="utf-8") as f:
        return f.read()

def _default_layout():
    # Orden default
    return [
        {"id": "title", "label": "title", "enabled": True},
        {"id": "hero",  "label": "hero",  "enabled": True},
        {"id": "md1",   "label": "md1",   "enabled": True},
        {"id": "md2",   "label": "md2",   "enabled": True, "mode": "auto"},
    ]

def _build_block_html(block_id: str, row: dict, block: dict) -> str:
    """
    row trae los campos leídos del excel MDS (según como tú lo guardaste).
    Ajusta estas keys a tu estructura real.
    """
    if block_id == "title":
        # Ej: row["TITULO_MAIL"] o row["title"]
        titulo = row.get("TITULO_MAIL") or row.get("title") or ""
        if not titulo.strip():
            return ""
        # IMPORTANTE: tu base ya trae estilos, acá solo contenido (si quieres)
        return f"""
        <table border="0" cellpadding="0" cellspacing="0" width="100%" role="presentation">
          <tr>
            <td align="center" style="padding: 0px 20px;">
              <span style="color:#232323;">
                <span style="font-size:30px; line-height:35px; font-family: Overpass, Arial, sans-serif;">
                  <b>{titulo}</b>
                </span>
              </span>
            </td>
          </tr>
        </table>
        """

    if block_id == "hero":
        hero = row.get("HERO_IMG") or row.get("hero") or ""
        return hero or ""

    if block_id == "md1":
        md1 = row.get("MODULO_1_HTML") or row.get("md1") or ""
        return md1 or ""

    if block_id == "md2":
        md2 = row.get("MODULO_2_HTML") or row.get("md2") or ""
        return md2 or ""

    return ""

def _build_mds_body(token: str, idx: int) -> str:
    row = _read_json(_mds_rowdata_path(token, idx), default={}) or {}
    layout = _read_json(_mds_layout_path(token, idx), default=None)
    if not layout:
        layout = _default_layout()

    parts = []
    for b in layout:
        if not b.get("enabled", True):
            continue
        html = _build_block_html(b.get("id"), row, b)
        if html and str(html).strip():
            parts.append(str(html))

    return "\n".join(parts)

def _render_mds_built_html(token: str, idx: int) -> str:
    # 1) cargar base (tu mds_base.html)
    base_html = load_mds_base_html_somehow()  # <- tu método actual

    # 2) construir el body desde layout + data excel
    body_html = build_mds_body_html(token, idx)  # <- tu método actual

    # 3) reemplazo CLAVE
    if "{{MDS_BODY}}" in base_html:
        base_html = base_html.replace("{{MDS_BODY}}", body_html)
    else:
        # por si acaso, no revienta: lo agrega al final del body
        base_html = base_html.replace("</body>", body_html + "\n</body>")

    return base_html


# === ENDPOINTS ===



@app.post("/mds/save-layout")
def mds_save_layout():
    data = request.get_json(silent=True) or {}
    token = (data.get("token") or "").strip()
    idx = data.get("idx")
    layout = data.get("layout")

    if not token or idx is None or not isinstance(layout, list):
        return jsonify({"error": "Payload inválido (token/idx/layout)"}), 400

    # Unified token check
    if token in TOKENS:
        info = TOKENS[token]
    elif token in MDS_TOKENS:
        info = MDS_TOKENS[token]
    else:
        return jsonify({"error": "Token inválido"}), 400

    info.setdefault("layouts", {})[int(idx)] = layout

    return jsonify({"ok": True})


# =========================
# Helpers generales
# =========================
def sanitize_filename(name: str) -> str:
    name = (name or "").strip()
    name = re.sub(r"[^\w\-\.]+", "_", name)
    return name.strip("._")


def aplicar_mata_link(html_text: str) -> str:
    if not html_text:
        return html_text

    # URLs
    url_regex = re.compile(r"(https?://[^\s<]+|www\.[^\s<]+)", re.IGNORECASE)

    def url_repl(m):
        url = m.group(0)
        return f'<a href="" style="{MATA_STYLE}">{url}</a>'

    html_text = url_regex.sub(url_repl, html_text)

    # Emails (evita envolver cosas dentro de tags HTML)
    email_regex = re.compile(
        r'(?<![="\w])([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,})(?![^<]*>)',
        re.IGNORECASE,
    )

    def email_repl(m):
        email = m.group(1)
        return f'<a href="" style="{MATA_STYLE}">{email}</a>'

    html_text = email_regex.sub(email_repl, html_text)
    return html_text


def _normalize_lines(text: str):
    text = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = [ln.strip() for ln in text.split("\n")]
    return [ln for ln in lines if ln]


def list_templates():
    if not TEMPLATES_DIR.exists():
        return []
    return sorted([p.name for p in TEMPLATES_DIR.glob("*.html") if p.is_file()])


def get_template_path(template_name: str) -> Path:
    if not template_name:
        template_name = DEFAULT_TEMPLATE
    template_name = Path(template_name).name  # anti traversal
    path = TEMPLATES_DIR / template_name
    if not path.exists() or not path.is_file():
        abort(400, f"Template no válido: {template_name}")
    return path


def read_template_html(template_name: str) -> str:
    path = get_template_path(template_name)
    return path.read_text(encoding="utf-8", errors="replace")


def prune_tokens():
    now = time.time()

    # TOKENS (MAILS)
    for t in list(TOKENS.keys()):
        if now - TOKENS[t]["created"] > TOKEN_TTL_SECONDS:
            try:
                p = TOKENS[t]["path"]
                if p.exists():
                    p.unlink(missing_ok=True)
            except Exception:
                pass
            TOKENS.pop(t, None)

    # MDS_TOKENS
    for t in list(MDS_TOKENS.keys()):
        if now - MDS_TOKENS[t]["created"] > TOKEN_TTL_SECONDS:
            try:
                p = MDS_TOKENS[t]["path"]
                if p.exists():
                    p.unlink(missing_ok=True)
            except Exception:
                pass
            MDS_TOKENS.pop(t, None)

    # HTML_TOKENS
    for t in list(HTML_TOKENS.keys()):
        if now - HTML_TOKENS[t]["created"] > TOKEN_TTL_SECONDS:
            try:
                p = HTML_TOKENS[t]["path"]
                if p.exists():
                    p.unlink(missing_ok=True)
            except Exception:
                pass
            HTML_TOKENS.pop(t, None)


def require_token(token: str):
    prune_tokens()
    if token not in TOKENS:
        abort(400, "Token inválido o expirado.")
    return TOKENS[token]


def prune_html_tokens():
    now = time.time()
    for t in list(HTML_TOKENS.keys()):
        if now - HTML_TOKENS[t]["created"] > TOKEN_TTL_SECONDS:
            try:
                HTML_TOKENS[t]["path"].unlink(missing_ok=True)
            except Exception:
                pass
            HTML_TOKENS.pop(t, None)



def require_mds_token(token: str):
    prune_tokens()
    if token in TOKENS:
        return TOKENS[token]
    if token not in MDS_TOKENS:
        abort(400, "Token MDS inválido o expirado. Vuelve a cargar el Excel MDS.")
    return MDS_TOKENS[token]


def require_html_token(token: str):
    prune_tokens()
    if token not in HTML_TOKENS:
        abort(400, "Token HTML inválido o expirado.")
    return HTML_TOKENS[token]


# =========================
# MAILS (Excel hoja MAILS)
# =========================
def load_excel(token_info):
    excel_path = token_info["path"]
    if not excel_path.exists():
        abort(400, "No se encontró el archivo asociado al token.")
    return pd.ExcelFile(excel_path)


def get_df_and_cols(xls: pd.ExcelFile):
    if "MAILS" not in xls.sheet_names:
        abort(400, "Tu Excel debe tener la hoja 'MAILS'.")

    df = pd.read_excel(xls, sheet_name="MAILS")

    # 🔥 FIX CLAVE: rellenar celdas combinadas
    df = df.ffill()

    df_cols = {c.strip().upper(): c for c in df.columns}
    return df, df_cols



def cell(row, df_cols, key_upper: str) -> str:
    if key_upper not in df_cols:
        return ""
    v = row[df_cols[key_upper]]
    return "" if pd.isna(v) else str(v)


def compute_base_nombre(xls: pd.ExcelFile) -> str:
    base_nombre = "mail"
    if "CONFIG" in xls.sheet_names:
        cfg = pd.read_excel(xls, sheet_name="CONFIG", header=None)
        for i in range(len(cfg)):
            if str(cfg.iloc[i, 0]).strip().upper() == "BASE_NOMBRE":
                v = cfg.iloc[i, 1]
                if pd.notna(v) and str(v).strip():
                    base_nombre = str(v).strip()
                break
    return base_nombre


def effective_template_for_row(token_info, idx: int) -> str:
    rt = token_info.get("row_templates", {})
    return rt.get(idx) or token_info.get("default_template") or DEFAULT_TEMPLATE


def validate_excel_per_row(df, df_cols, token_info):
    errors = []
    rows = []

    if "LLAMADO" not in df_cols:
        errors.append("Falta columna obligatoria: LLAMADO")
    if "CUERPO" not in df_cols:
        errors.append("Falta columna obligatoria: CUERPO")

    if errors:
        return {"ok": False, "errors": errors, "rows": rows}

    has_any = False

    for idx, row in df.iterrows():
        idx = int(idx)

        llamado = cell(row, df_cols, "LLAMADO").strip()
        bajada = cell(row, df_cols, "BAJADA").strip()
        cuerpo = cell(row, df_cols, "CUERPO").strip()
        hero = cell(row, df_cols, "HERO_IMG").strip()
        archivo = cell(row, df_cols, "ARCHIVO").strip()

        if llamado or bajada or cuerpo or hero:
            has_any = True

        template_name = effective_template_for_row(token_info, idx)
        template_html = read_template_html(template_name)

        needs_bajada = "{{BAJADA}}" in template_html
        needs_hero = "{{HERO_IMG}}" in template_html

        notes = []
        status = "ok"

        if not llamado and not cuerpo and not bajada and not hero:
            status = "skip"
            notes.append("Fila vacía (se omitirá).")
        else:
            if needs_bajada and not bajada:
                status = "warning"
                notes.append("Template de esta fila usa BAJADA pero la fila viene sin BAJADA.")
            if needs_hero and not hero:
                status = "warning"
                notes.append("Template de esta fila usa HERO_IMG pero la fila viene sin HERO_IMG (se usará default).")
            if archivo and sanitize_filename(archivo) != archivo:
                status = "warning" if status != "skip" else status
                notes.append("ARCHIVO contiene caracteres que se sanitizarán.")

        label = archivo.strip() or f"Fila {idx + 2}"  # +2 por header excel + base 1
        rows.append(
            {
                "idx": idx,
                "label": label,
                "llamado": llamado,
                "status": status,
                "notes": notes,
                "template": template_name,
                "override": bool(token_info.get("row_templates", {}).get(idx)),
            }
        )

    if not has_any:
        errors.append("No hay filas con contenido (LLAMADO/BAJADA/CUERPO/HERO_IMG).")

    return {"ok": len(errors) == 0, "errors": errors, "rows": rows}


def render_mail_html(token_info, df, df_cols, idx: int) -> str:
    template_name = effective_template_for_row(token_info, idx)
    template_html = read_template_html(template_name)

    row = df.iloc[idx]
    llamado = cell(row, df_cols, "LLAMADO").strip()
    bajada = cell(row, df_cols, "BAJADA").strip()
    cuerpo = cell(row, df_cols, "CUERPO").strip()
    hero_img = cell(row, df_cols, "HERO_IMG").strip() or DEFAULT_HERO_IMG

    cuerpo = aplicar_mata_link(cuerpo)

    html = template_html
    html = html.replace("{{LLAMADO}}", llamado)
    html = html.replace("{{BAJADA}}", bajada)
    html = html.replace("{{CUERPO}}", cuerpo)
    html = html.replace("{{HERO_IMG}}", hero_img)

    return html


# =========================
# MDS: MD2 (cards dinámicas)
# =========================
def parse_md2_text_to_cards(md2_text: str):
    lines = _normalize_lines(md2_text)

    PREF_KEYS = ["ejecutivo/a preferencial:"]
    INV_KEYS = [
        "ejecutivo/a de inversiones:",
        "ejecutivo/a de inversion:",
        "asesor/a a inversiones:",
        "asesor/a inversiones:",
        "asesor/a inversiones :", 
        "asesor/a inversiones:"
    ]
    BANQ_KEYS = [
        "banquero/a preferencial más:",
        "banquero/a preferencial mas:",
        "banquero/a preferencial:"
    ]
    SUC_KEYS = [
        "tu nueva sucursal se encuentra en:",
        "tu nueva sucursal está en:",
        "tu nueva sucursal esta en:",
        "sus datos de contacto son:",
        "sus datos de contacto son :",
    ]

    def is_key(line: str, keys):
        l = line.lower()
        return any(k in l for k in keys)

    sections = []
    current = None
    saw_any_section_header = False  # <- NUEVO

    for ln in lines:
        if is_key(ln, PREF_KEYS):
            current = {"kind": "pref", "title": "Ejecutivo/a Preferencial", "body": []}
            sections.append(current)
            saw_any_section_header = True
            continue

        if is_key(ln, INV_KEYS):
            current = {"kind": "inv", "title": "Ejecutivo/a de inversiones", "body": []}
            sections.append(current)
            saw_any_section_header = True
            continue

        if is_key(ln, BANQ_KEYS):
            current = {"kind": "banq", "title": "Banquero/a Preferencial Más", "body": []}
            sections.append(current)
            saw_any_section_header = True
            continue

        if is_key(ln, SUC_KEYS):
            current = {"kind": "suc", "title": "Nueva sucursal", "body": []}
            sections.append(current)
            saw_any_section_header = True
            continue

        if current is not None:
            current["body"].append(ln)

    # Construir cards con body no vacío
    cards = []
    for s in sections:
        body = "\n".join(s["body"]).strip()
        if body:
            cards.append({**s, "body": body})

    # ✅ FALLBACK: si NO hubo headers (ejecutivo/banquero/sucursal), tratamos TODO como bloque libre
    if not saw_any_section_header:
        raw = "\n".join(lines).strip()
        if not raw:
            return {"ok": True, "cards": [], "free_text": ""}  # vacío
        return {"ok": True, "cards": [], "free_text": raw}

    # 👇 CAMBIO IMPORTANTE:
    # Si NO detectó secciones (no venía con "Ejecutivo/a...:"), pero sí hay texto,
    # lo mostramos como un bloque "info" en vez de abortar.
    has_exec = any(c["kind"] in ("pref", "inv") for c in cards)
    if not has_exec:
        raw = "\n".join(lines).strip()
        if raw:
            return {
                "ok": True,
                "cards": [{
                    "kind": "info",
                    "title": "Información",
                    "body": raw
                }]
            }
        return {"ok": True, "cards": []}  # vacío real

    return {"ok": True, "cards": cards}




def render_md2_cards_from_text_safe(md2_text: str) -> str:
    """
    Render de cards si el texto trae secciones detectables.
    Si no hay secciones válidas, devuelve "" (vacío) en vez de abortar.
    """
    parsed = parse_md2_text_to_cards(md2_text)
    if not parsed["ok"]:
        return ""  # <-- clave: no matamos el mail

    wrapper_path = Path("modules") / "mds_md2_wrapper.html"
    card_path = Path("modules") / "mds_card.html"

    if not wrapper_path.exists() or not card_path.exists():
        return ""

    wrapper = wrapper_path.read_text(encoding="utf-8", errors="replace")
    card_tpl = card_path.read_text(encoding="utf-8", errors="replace")

    cards_html = []
    for c in parsed["cards"]:
        body_html = aplicar_mata_link(c["body"]).replace("\n", "<br>")
        cards_html.append(
            card_tpl
            .replace("{{TITLE}}", c["title"])
            .replace("{{BODY_HTML}}", body_html)
        )

    if not cards_html:
        return ""  # nada que mostrar

    return wrapper.replace("{{CARDS_HTML}}", "\n".join(cards_html))
# Alias para compatibilidad
render_md2_cards_from_text = render_md2_cards_from_text_safe


def render_md2_text_block(md2_text: str) -> str:
    text = (md2_text or "").strip()
    if not text:
        return ""

    wrapper_path = Path("modules") / "mds_text_wrapper.html"
    if not wrapper_path.exists():
        return ""

    wrapper = wrapper_path.read_text(encoding="utf-8", errors="replace")

    body_html = aplicar_mata_link(text).replace("\n", "<br>")
    return wrapper.replace("{{BODY_HTML}}", body_html)


def render_md2_block(md2_text: str, mode: str = "auto") -> str:
    """
    mode:
      - auto: intenta cards; si no, cae a texto simple
      - cards: fuerza cards
      - text: fuerza texto simple
      - off: vacío
    """
    mode = (mode or "auto").lower().strip()

    if mode == "off":
        return ""

    if mode == "text":
        return render_md2_text_block(md2_text)

    if mode == "cards":
        html_cards = render_md2_cards_from_text_safe(md2_text)
        return html_cards or ""  # si no hay cards, queda vacío

    # auto
    html_cards = render_md2_cards_from_text_safe(md2_text)
    if html_cards:
        return html_cards

    return render_md2_text_block(md2_text)




# =========================
# MDS: Excel hoja Plantillas MDS 2026
# =========================
def load_mds_df(excel_path: Path) -> pd.DataFrame:
    xls = pd.ExcelFile(excel_path)
    if MDS_SHEET_NAME not in xls.sheet_names:
        abort(400, f"Tu Excel debe tener la hoja '{MDS_SHEET_NAME}'.")

    df = pd.read_excel(xls, sheet_name=MDS_SHEET_NAME)

    # 1) Normaliza nombres de columnas
    df.columns = [str(c).strip() for c in df.columns]

    # 2) 🔥 CRÍTICO: en celdas combinadas Excel deja NaN en filas "tapadas"
    #    y a veces deja strings vacíos. Convertimos vacíos a NA para que ffill funcione.
    df = df.replace(r'^\s*$', pd.NA, regex=True)

    # 3) 🔥 Rellena hacia abajo (hereda el valor de la celda combinada)
    df = df.ffill()

    return df




def _get_col(row: pd.Series, *candidates: str) -> str:
    for c in candidates:
        if c in row and pd.notna(row[c]) and str(row[c]).strip():
            return str(row[c]).strip()
    return ""


def render_mds_mail_from_row(row: pd.Series, layout: dict | None = None) -> str:
    base_html = read_template_html(MDS_TEMPLATE_NAME)

    titulo = _get_col(row, "TÍTULO MAIL", "TITULO MAIL","LLAMADO")
    intro  = _get_col(row, "Introducción del Mail", "INTRODUCCIÓN DEL MAIL","Bajada")
    datos  = _get_col(row, "Datos (variables)", "DATOS (VARIABLES)", "Variables")
    hero_val = _get_col(row, "Hero", "HERO", "HERO_IMG")

    # Hero fallback
    hero_img = hero_val if (hero_val or "").strip() else DEFAULT_HERO_IMG

    intro_html = aplicar_mata_link(intro).replace("\n", "<br>")
    modulo_1_html = f"""
    <div style="font-family:Overpass,Arial,sans-serif;font-size:16px;line-height:22px;color:#232323;text-align:center;">
      {intro_html}
    </div>
    """

    # ✅ MD2: si no calza para cards, mostrar texto simple
    modulo_2_html = render_md2_block(datos, mode=md2_mode)

    html = base_html
    html = html.replace("{{TITULO_MAIL}}", titulo)
    html = html.replace("{{HERO_IMG}}", hero_img)

    # default: todo prendido en orden típico
    blocks_default = [
        {"id":"titulo", "enabled":True},
        {"id":"hero", "enabled":True},
        {"id":"m1", "enabled":True},
        {"id":"m2", "enabled":True, "mode":"auto"},
    ]

    blocks = (layout or {}).get("blocks") if layout else None
    if not isinstance(blocks, list) or not blocks:
        blocks = blocks_default

    # construir body según layout
    # (acá solo decidimos si insertamos o no cada placeholder)
    # si disabled -> reemplazamos por ""
    rep = {
      "titulo": ("{{TITULO_MAIL}}", titulo),
      "hero": ("{{HERO_IMG}}", hero_img),
      "m1": ("{{MODULO_1_HTML}}", modulo_1_html),
      "m2": ("{{MODULO_2_HTML}}", modulo_2_html),
    }

    # Primero setea todo vacío, después rellena lo enabled
    html = html.replace("{{MODULO_1_HTML}}", "")
    html = html.replace("{{MODULO_2_HTML}}", "")

    # titulo y hero son placeholders directos en template, no conviene vaciarlos si siempre existen
    # pero si querís poder apagarlos desde builder, hay que envolverlos en placeholders también.
    # (recomendado) -> convertir el template a {{TITULO_HTML}} y {{HERO_HTML}}.
    # Por ahora dejamos título y hero siempre.

    # Aplica enabled
    for b in blocks:
        bid = (b.get("id") or "").strip()
        enabled = bool(b.get("enabled", True))
        if bid == "m1":
            html = html.replace("{{MODULO_1_HTML}}", modulo_1_html if enabled else "")
        elif bid == "m2":
            html = html.replace("{{MODULO_2_HTML}}", modulo_2_html if enabled else "")

    return html



def render_md2_cards_from_text_safe(md2_text: str) -> str:
    try:
        if not (md2_text or "").strip():
            return ""  # sin datos -> no muestra nada
        return render_md2_cards_from_text(md2_text)
    except Exception:
        return ""  # si algo falla -> no revienta el preview


# =========================
# Routes
# =========================
@app.post("/generate-mds-from-token")
def generate_mds_from_token():
    token = (request.form.get("token") or "").strip()
    if not token:
        return "Falta token MDS.", 400

    info = require_mds_token(token)
    df = load_mds_df(info["path"])

    tmpdir = Path(tempfile.mkdtemp())
    zip_path = tmpdir / "mds_htmls.zip"

    count = 0
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for idx in range(len(df)):
            row = df.iloc[idx]

            layout = get_mds_layout(info, idx) or DEFAULT_MDS_LAYOUT
            html = render_mds_mail_from_row_with_layout(row, layout)

            archivo = _get_col(row, "ARCHIVO", "Archivo", "archivo")
            if not archivo:
                archivo = _get_col(row, "TÍTULO MAIL", "TITULO MAIL") or f"mds_{idx+2}"

            filename = sanitize_filename(archivo)
            if not filename.lower().endswith(".html"):
                filename += ".html"

            z.writestr(filename, html)
            count += 1

    if count == 0:
        return "No hay filas para generar.", 400

    return send_file(zip_path, as_attachment=True, download_name="mds_htmls.zip")



@app.get("/capture-mds-png")
def capture_mds_png():
    if sync_playwright is None:
        return "Playwright no está instalado. Instala con: pip install playwright && playwright install chromium", 500

    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()

    if not token:
        abort(400, "Falta token.")
    if not idx_str.isdigit():
        abort(400, "idx inválido.")

    idx = int(idx_str)
    info = require_mds_token(token)
    df = load_mds_df(info["path"])

    if idx < 0 or idx >= len(df):
        abort(400, "idx fuera de rango.")

    html = render_mds_mail_from_row(df.iloc[idx])

    tmpdir = Path(tempfile.mkdtemp())
    out_path = tmpdir / f"mds_{idx+1:03d}.png"

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 1200, "height": 800})
        page.set_content(html, wait_until="load")
        page.wait_for_timeout(1500)
        page.screenshot(path=str(out_path), full_page=True)
        browser.close()

    return send_file(out_path, as_attachment=True, download_name=out_path.name)

from flask import Response, jsonify, request

@app.get("/api/get-html")
def api_get_html():
    """
    Devuelve el HTML del mail actual (Excel hoja MAILS), listo para copiar.
    """
    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()

    if not token:
        return jsonify({"error": "Falta token"}), 400
    if not idx_str.isdigit():
        return jsonify({"error": "idx inválido"}), 400

    idx = int(idx_str)
    token_info = require_token(token)
    xls = load_excel(token_info)
    df, df_cols = get_df_and_cols(xls)

    if idx < 0 or idx >= len(df):
        return jsonify({"error": "idx fuera de rango"}), 400

    html = render_mail_html(token_info, df, df_cols, idx)
    return jsonify({"ok": True, "html": html})


@app.get("/api/get-mds-html")
def api_get_mds_html():
    """
    Devuelve el HTML del MDS actual (Plantillas MDS 2026) usando layout (builder).
    """
    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()

    if not token:
        return jsonify({"error": "Falta token"}), 400
    if not idx_str.isdigit():
        return jsonify({"error": "idx inválido"}), 400

    idx = int(idx_str)
    info = require_mds_token(token)
    df = load_mds_df(info["path"])

    if idx < 0 or idx >= len(df):
        return jsonify({"error": "idx fuera de rango"}), 400

    layout = get_mds_layout(info, idx) or DEFAULT_MDS_LAYOUT
    html = render_mds_mail_from_row_with_layout(df.iloc[idx], layout)

    return jsonify({"ok": True, "html": html})


@app.get("/mds/get-layout")
def mds_get_layout():
    token = (request.args.get("token") or "").strip()

    idx_str = (request.args.get("idx") or "").strip()

    if not token:
        return jsonify({"error": "Falta token."}), 400
    if not idx_str.isdigit():
        return jsonify({"error": "idx inválido."}), 400

    idx = int(idx_str)
    info = require_mds_token(token)

    layout = info.setdefault("layouts", {}).get(idx)
    if not layout:
        layout = [dict(x) for x in DEFAULT_MDS_LAYOUT]
        info["layouts"][idx] = layout

    return jsonify({"ok": True, "layout": layout})



from flask import request, jsonify, render_template





@app.get("/mds")
def mds_home():
    token = (request.args.get("token") or "").strip()
    idx = (request.args.get("idx") or "").strip()
    return render_template("mds.html", token=token, idx=idx)

@app.get("/mds/rows")
def mds_rows():
    token = (request.args.get("token") or "").strip()
    if not token:
        return jsonify({"error": "Falta token"}), 400

    info = require_mds_token(token)
    df = load_mds_df(info["path"])

    rows = []
    for idx in range(len(df)):
        r = df.iloc[idx]
        archivo = _get_col(r, "ARCHIVO", "Archivo", "archivo")
        if archivo:
            label = archivo
        else:
            label = _get_col(r, "TÍTULO MAIL", "TITULO MAIL") or f"Fila {idx+2}"
        rows.append({"idx": idx, "label": label})

    return jsonify({"token": token, "rows": rows, "count": len(rows)})



@app.get("/")
def home():
    templates = list_templates()
    return render_template("index.html", templates=templates, default_template=DEFAULT_TEMPLATE)


# --- Descargas ---
@app.get("/download-excel-template")
def download_excel_template():
    if not EXCEL_TEMPLATE_PATH.exists():
        return f"No se encontró '{EXCEL_TEMPLATE_PATH.name}' junto a app.py.", 500
    return send_file(EXCEL_TEMPLATE_PATH, as_attachment=True, download_name=EXCEL_TEMPLATE_PATH.name)


@app.get("/download-ejemplo")
def download_ejemplo():
    if not EJEMPLO_EXCEL_PATH.exists():
        return f"No se encontró '{EJEMPLO_EXCEL_PATH.name}' junto a app.py.", 500
    return send_file(EJEMPLO_EXCEL_PATH, as_attachment=True, download_name=EJEMPLO_EXCEL_PATH.name)


@app.get("/download-guia")
def download_guia():
    if not GUIA_PATH.exists():
        return f"No se encontró '{GUIA_PATH.name}' junto a app.py.", 500
    return send_file(GUIA_PATH, as_attachment=True, download_name=GUIA_PATH.name)


# --- HTML suelto ---
@app.post("/upload-html")
def upload_html():
    if "html" not in request.files:
        return jsonify({"error": "No se recibió archivo HTML."}), 400

    f = request.files["html"]
    if not f.filename.lower().endswith((".html", ".htm")):
        return jsonify({"error": "Archivo no válido. Sube un .html/.htm"}), 400

    token = uuid.uuid4().hex
    tmpdir = Path(tempfile.mkdtemp())
    html_path = tmpdir / "input.html"
    f.save(html_path)

    HTML_TOKENS[token] = {"path": html_path, "created": time.time()}
    return jsonify({"token_html": token, "filename": f.filename})


@app.get("/-html")
def preview_html():
    token = (request.args.get("token") or "").strip()
    info = require_html_token(token)
    html = info["path"].read_text(encoding="utf-8", errors="replace")
    return html, 200, {"Content-Type": "text/html; charset=utf-8"}


@app.get("/capture-html-png")
def capture_html_png():
    if sync_playwright is None:
        return "Playwright no está instalado.", 500

    token = (request.args.get("token") or "").strip()
    info = require_html_token(token)
    html = info["path"].read_text(encoding="utf-8", errors="replace")

    tmpdir = Path(tempfile.mkdtemp())
    out_path = tmpdir / "preview_html.png"

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 1200, "height": 800})
        page.set_content(html, wait_until="load")
        page.wait_for_timeout(1500)
        page.screenshot(path=str(out_path), full_page=True)
        browser.close()

    return send_file(out_path, as_attachment=True, download_name="preview_html.png")


# --- MAILS (hoja MAILS) ---
@app.post("/upload-excel")
def upload_excel():
    if "excel" not in request.files:
        return jsonify({"error": "No se recibió archivo Excel."}), 400

    f = request.files["excel"]
    if not f.filename.lower().endswith((".xlsx", ".xls")):
        return jsonify({"error": "Archivo no válido. Sube un .xlsx"}), 400

    default_template = request.form.get("template", "") or DEFAULT_TEMPLATE
    _ = get_template_path(default_template)  # valida

    token = uuid.uuid4().hex
    tmpdir = Path(tempfile.mkdtemp())
    excel_path = tmpdir / "input.xlsx"
    f.save(excel_path)

    # Detect modes
    try:
        xls = pd.ExcelFile(excel_path)
    except Exception as e:
        return jsonify({"error": f"Error leyendo Excel: {str(e)}"}), 400

    sheets = xls.sheet_names
    modes = []
    if "MAILS" in sheets:
        modes.append("mails")
    if MDS_SHEET_NAME in sheets:
        modes.append("mds")

    if not modes:
        return jsonify({"error": f"El Excel debe tener la hoja 'MAILS' o '{MDS_SHEET_NAME}'."}), 400

    # Init token
    TOKENS[token] = {
        "path": excel_path,
        "created": time.time(),
        "default_template": Path(default_template).name,
        "row_templates": {},
        "layouts": {},  # MDS layouts
        "modes": modes
    }

    # Initial load (default to first detected mode)
    initial_mode = modes[0]
    rows = get_rows_for_mode(token, initial_mode)

    return jsonify({
        "token": token,
        "modes": modes,
        "initial_mode": initial_mode,
        "rows": rows,
        "ok": True # generic ok
    })


@app.get("/api/get-rows")
def api_get_rows():
    token = (request.args.get("token") or "").strip()
    mode = (request.args.get("mode") or "").strip()

    if not token or token not in TOKENS:
        return jsonify({"error": "Token inválido"}), 400
    if mode not in TOKENS[token]["modes"]:
        return jsonify({"error": f"Modo '{mode}' no disponible en este archivo"}), 400

    rows = get_rows_for_mode(token, mode)
    return jsonify({"rows": rows})


def get_rows_for_mode(token, mode):
    token_info = TOKENS[token]
    xls = pd.ExcelFile(token_info["path"])

    if mode == "mails":
        df, df_cols = get_df_and_cols(xls)
        report = validate_excel_per_row(df, df_cols, token_info)
        return report["rows"] # returns list of dicts

    if mode == "mds":
        df = load_mds_df(token_info["path"])
        rows = []
        for idx in range(len(df)):
            r = df.iloc[idx]
            archivo = _get_col(r, "ARCHIVO", "Archivo", "archivo")
            label = archivo if archivo else (_get_col(r, "TÍTULO MAIL", "TITULO MAIL") or f"Fila {idx+2}")
            rows.append({"idx": idx, "label": label, "status": "ok"}) # simplified for MDS
        return rows
    
    return []


@app.post("/set-default-template")
def set_default_template():
    data = request.get_json(silent=True) or {}
    token = (data.get("token") or "").strip()
    template = (data.get("template") or "").strip() or DEFAULT_TEMPLATE

    if not token:
        return jsonify({"error": "Falta token."}), 400

    token_info = require_token(token)
    _ = get_template_path(template)  # valida
    token_info["default_template"] = Path(template).name

    xls = load_excel(token_info)
    df, df_cols = get_df_and_cols(xls)
    report = validate_excel_per_row(df, df_cols, token_info)

    return jsonify(
        {
            "ok": report["ok"],
            "errors": report["errors"],
            "rows": report["rows"],
            "default_template": token_info["default_template"],
        }
    )


@app.post("/set-row-template")
def set_row_template():
    data = request.get_json(silent=True) or {}
    token = (data.get("token") or "").strip()
    idx = data.get("idx", None)
    template = (data.get("template") or "").strip()

    if not token:
        return jsonify({"error": "Falta token."}), 400
    if idx is None or not str(idx).isdigit():
        return jsonify({"error": "idx inválido."}), 400

    idx = int(idx)
    token_info = require_token(token)

    if (not template) or template.upper() == "DEFAULT":
        token_info["row_templates"].pop(idx, None)
    else:
        _ = get_template_path(template)
        token_info["row_templates"][idx] = Path(template).name

    xls = load_excel(token_info)
    df, df_cols = get_df_and_cols(xls)
    report = validate_excel_per_row(df, df_cols, token_info)

    return jsonify(
        {
            "ok": report["ok"],
            "errors": report["errors"],
            "rows": report["rows"],
            "default_template": token_info["default_template"],
        }
    )


@app.get("/validate")
def validate():
    token = (request.args.get("token") or "").strip()
    if not token:
        return jsonify({"error": "Falta token."}), 400

    token_info = require_token(token)
    xls = load_excel(token_info)
    df, df_cols = get_df_and_cols(xls)
    report = validate_excel_per_row(df, df_cols, token_info)

    return jsonify(
        {
            "ok": report["ok"],
            "errors": report["errors"],
            "rows": report["rows"],
            "default_template": token_info["default_template"],
        }
    )


@app.get("/preview-row")
def preview_row():
    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()

    if not token:
        abort(400, "Falta token.")
    if not idx_str.isdigit():
        abort(400, "idx inválido.")

    idx = int(idx_str)
    token_info = require_token(token)

    xls = load_excel(token_info)
    df, df_cols = get_df_and_cols(xls)
    if idx < 0 or idx >= len(df):
        abort(400, "idx fuera de rango.")

    html = render_mail_html(token_info, df, df_cols, idx)
    return html, 200, {"Content-Type": "text/html; charset=utf-8"}


@app.post("/generate-from-token")
def generate_from_token():
    token = (request.form.get("token") or "").strip()
    if not token:
        return "Falta token. Vuelve a cargar el Excel.", 400

    token_info = require_token(token)
    xls = load_excel(token_info)
    df, df_cols = get_df_and_cols(xls)

    if "LLAMADO" not in df_cols or "CUERPO" not in df_cols:
        return "En la hoja MAILS faltan columnas LLAMADO y/o CUERPO.", 400

    base_nombre = compute_base_nombre(xls)

    tmpdir = Path(tempfile.mkdtemp())
    zip_path = tmpdir / "htmls_generados.zip"

    count = 0
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for idx, row in df.iterrows():
            idx = int(idx)

            llamado = cell(row, df_cols, "LLAMADO").strip()
            bajada = cell(row, df_cols, "BAJADA").strip()
            cuerpo = cell(row, df_cols, "CUERPO").strip()
            hero_img = cell(row, df_cols, "HERO_IMG").strip()

            if not llamado and not bajada and not cuerpo and not hero_img:
                continue

            if not hero_img:
                hero_img = DEFAULT_HERO_IMG

            cuerpo = aplicar_mata_link(cuerpo)

            template_name = effective_template_for_row(token_info, idx)
            template_html = read_template_html(template_name)

            count += 1
            html = template_html
            html = html.replace("{{LLAMADO}}", llamado)
            html = html.replace("{{BAJADA}}", bajada)
            html = html.replace("{{CUERPO}}", cuerpo)
            html = html.replace("{{HERO_IMG}}", hero_img)

            filename = ""
            if "ARCHIVO" in df_cols:
                filename = cell(row, df_cols, "ARCHIVO").strip()

            if not filename:
                filename = f"{base_nombre}_{count:03d}.html"

            filename = sanitize_filename(filename)
            if not filename.lower().endswith(".html"):
                filename += ".html"

            z.writestr(filename, html)

    if count == 0:
        return "No hay filas con contenido para generar.", 400

    zip_name = f"htmls_{Path(token_info.get('default_template') or DEFAULT_TEMPLATE).stem}.zip"
    return send_file(zip_path, as_attachment=True, download_name=zip_name)


@app.get("/capture-png")
def capture_png():
    if sync_playwright is None:
        return "Playwright no está instalado. Instala con: pip install playwright && playwright install chromium", 500

    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()
    mode = (request.args.get("mode") or "mails").strip().lower()

    if not token:
        abort(400, "Falta token.")
    if not idx_str.isdigit():
        abort(400, "idx inválido.")

    idx = int(idx_str)
    
    # Unified token resolution
    info = None
    if token in TOKENS:
        info = TOKENS[token]
    elif token in MDS_TOKENS:
        info = MDS_TOKENS[token]
    else:
        abort(400, "Token inválido.")

    html = ""
    out_name = f"capture_{idx+1}.png"

    if mode == "mds":
         try:
            df = load_mds_df(info["path"])
         except Exception:
            abort(400, "Error cargando MDS data.")
            
         if idx < 0 or idx >= len(df):
             abort(400, "idx fuera de rango.")
             
         layout = get_mds_layout(info, idx) or DEFAULT_MDS_LAYOUT
         try:
             html = render_mds_mail_from_row_with_layout(df.iloc[idx], layout)
         except Exception as e:
             return f"Error render MDS: {e}", 500
         out_name = f"mds_{idx+1}.png"
    else:
         # Default/mails
         try:
            xls = pd.ExcelFile(info["path"])
            df, df_cols = get_df_and_cols(xls)
         except Exception:
            abort(400, "Error cargando Excel Mails.")

         if idx < 0 or idx >= len(df):
             abort(400, "idx fuera de rango.")
         html = render_mail_html(info, df, df_cols, idx)
         out_name = f"mail_{idx+1}.png"

    tmpdir = Path(tempfile.mkdtemp())
    out_path = tmpdir / out_name

    with sync_playwright() as p:
        browser = p.chromium.launch()
        # Viewport customizable? Fixed for now
        page = browser.new_page(viewport={"width": 1200, "height": 800})
        page.set_content(html, wait_until="load")
        page.wait_for_timeout(1500)
        page.screenshot(path=str(out_path), full_page=True)
        browser.close()

    return send_file(out_path, as_attachment=True, download_name=out_path.name)


# --- MDS (hoja Plantillas MDS 2026) ---
@app.post("/upload-mds-excel")
def upload_mds_excel():
    print(">>> LLEGO /upload-mds-excel")
    print("FILES:", request.files)
    if "excel" not in request.files:
        return jsonify({"error": "No se recibió archivo Excel (key excel)"}), 400


    f = request.files["excel"]
    if not f.filename.lower().endswith((".xlsx", ".xls")):
        return jsonify({"error": "Archivo no válido. Sube un .xlsx"}), 400

    token = uuid.uuid4().hex
    tmpdir = Path(tempfile.mkdtemp())
    excel_path = tmpdir / "mds_input.xlsx"
    f.save(excel_path)

    MDS_TOKENS[token] = {
    "path": excel_path,
    "created": time.time(),
    "layouts": {}   # <- clave
}

    df = load_mds_df(excel_path)
    rows = []
    for idx in range(len(df)):
        r = df.iloc[idx]
        archivo = _get_col(r, "ARCHIVO", "Archivo", "archivo")
        if archivo:
            label = archivo
        else:
            label = _get_col(r, "TÍTULO MAIL", "TITULO MAIL") or f"Fila {idx+2}"

        rows.append({"idx": idx, "label": label})


    return jsonify({
        "token": token,
        "rows": rows,
        "count": len(rows)
    })

from flask import redirect, url_for, request, abort

@app.get("/builder")
def builder_open():
    mode = (request.args.get("mode") or "excel").strip().lower()
    token = (request.args.get("token") or "").strip()
    idx   = (request.args.get("idx") or "").strip()

    if not token:
        abort(400, "Falta token.")

    # Para MDS: abrir la UI del builder
    if mode == "mds":
        # /mds debería renderizar el front del builder MDS
        # le pasamos idx para que seleccione esa fila al cargar
        return redirect(url_for("mds_home", token=token, idx=idx))

    # Para Excel normal: si no tenís builder separado, abre el preview en nueva pestaña
    if not idx.isdigit():
        abort(400, "idx inválido.")
    return redirect(url_for("preview_row", token=token, idx=int(idx)))


@app.get("/preview-mds-row")
def preview_mds_row():
    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()

    if not token:
        abort(400, "Falta token.")
    if not idx_str.isdigit():
        abort(400, "idx inválido.")

    idx = int(idx_str)
    info = require_mds_token(token)
    df = load_mds_df(info["path"])

    if idx < 0 or idx >= len(df):
        abort(400, "idx fuera de rango.")

    # DEBUG
    row = df.iloc[idx]
    datos = _get_col(
        row,
        "Datos (variables)",
        "DATOS (VARIABLES)",
        "Datos variables",
        "DATOS VARIABLES"
    )
    print("=== DEBUG MDS ===")
    print("IDX:", idx)
    print("DATOS LEN:", len(datos))
    print("DATOS RAW:", repr(datos[:300]))

    layout = get_mds_layout(info, idx) or DEFAULT_MDS_LAYOUT  # <-- clave
    html = render_mds_mail_from_row_with_layout(df.iloc[idx], layout)
    return html, 200, {"Content-Type": "text/html; charset=utf-8"}


def get_mds_layout(info: dict, idx: int):
    layouts = info.setdefault("layouts", {})
    if idx not in layouts:
        layouts[idx] = DEFAULT_MDS_LAYOUT.copy()
    # clonar profundo simple
    return [dict(x) for x in layouts[idx]]


def set_mds_layout(info: dict, idx: int, layout: list):
    info.setdefault("layouts", {})
    info["layouts"][idx] = layout


def render_mds_mail_from_row_with_layout(row: pd.Series, layout: list) -> str:
    base_html = read_template_html(MDS_TEMPLATE_NAME)

    # ---------- data ----------
    titulo = _get_col(
        row,
        "TÍTULO MAIL", "TITULO MAIL", "Titulo Mail", "Título Mail", "LLAMADO"
    )

    intro = _get_col(
        row,
        "Bajada",
        "Introdución del Mail",
        "Introducción del Mail",
        "INTRODUCCIÓN DEL MAIL"
    )

    datos = _get_col(
        row,
        "Datos (variables)",
        "DATOS (VARIABLES)",
        "Variables"
    )

    hero_val = _get_col(
        row,
        "HERO_IMG", "Hero", "HERO"
    )

    # ---------- hero html ----------
    if hero_val:
        if hero_val.lower().startswith("http"):
            hero_html = f'''
            <img src="{hero_val}"
                 width="600"
                 style="display:block;width:100%;height:auto;border:0;border-radius:24px;"
                 alt="">
            '''
        else:
            hero_html = hero_val
    else:
        hero_html = f'''
        <img src="{DEFAULT_HERO_IMG}"
             width="600"
             style="display:block;width:100%;height:auto;border:0;border-radius:24px;"
             alt="">
        '''

    # ---------- md1 ----------
    intro_html = aplicar_mata_link(intro).replace("\n", "<br>")
    md1_html = f"""
    <div style="font-family:Overpass,Arial,sans-serif;
                font-size:16px;
                line-height:22px;
                color:#232323;
                text-align:center;">
      {intro_html}
    </div>
    """

    # ---------- md2 ----------
    md2_mode = "auto"
    for b in layout:
        if b.get("id") == "md2":
            if not b.get("enabled", True):
                md2_mode = "off"
            else:
                md2_mode = b.get("mode", "auto")
            break

    md2_html = render_md2_block(datos, mode=md2_mode)

    # ---------- block map ----------
    BLOCKS = {
        "title": TITLE_BLOCK.replace("{{TITULO_MAIL}}", titulo),
        "hero":  HERO_BLOCK.replace("{{HERO_IMG}}", hero_html),
        "md1":   MD1_BLOCK.replace("{{MODULO_1_HTML}}", md1_html),
        "md2":   MD2_BLOCK.replace("{{MODULO_2_HTML}}", md2_html),
    }

    # ---------- construir body SEGÚN EL ORDEN DEL BUILDER ----------
    body_parts = []
    for b in layout:
        if not b.get("enabled", True):
            continue

        bid = (b.get("id") or "").lower()
        if bid in BLOCKS and BLOCKS[bid].strip():
            body_parts.append(BLOCKS[bid])

    body_html = "\n".join(body_parts)

    # ---------- reemplazo FINAL ----------
    if "{{MDS_BODY}}" not in base_html:
        raise RuntimeError("mds_base.html NO contiene {{MDS_BODY}}")

    return base_html.replace("{{MDS_BODY}}", body_html)






@app.get("/mds-builder")
def mds_builder():
    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()

    if not token:
        abort(400, "Falta token.")
    if not idx_str.isdigit():
        abort(400, "idx inválido.")

    idx = int(idx_str)
    info = require_mds_token(token)
    df = load_mds_df(info["path"])
    if idx < 0 or idx >= len(df):
        abort(400, "idx fuera de rango.")

    layout = get_mds_layout(info, idx)
    label = _get_col(df.iloc[idx], "TÍTULO MAIL", "TITULO MAIL", "Titulo Mail", "Título Mail") or f"Fila {idx+2}"

    return render_template(
        "mds_builder.html",
        token=token,
        idx=idx,
        label=label,
        layout=layout
    )







@app.get("/preview-mds-built")
def preview_mds_built():
    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()

    if not token:
        abort(400, "Falta token.")
    if not idx_str.isdigit():
        abort(400, "idx inválido.")
    idx = int(idx_str)

    info = require_mds_token(token)
    df = load_mds_df(info["path"])
    if idx < 0 or idx >= len(df):
        abort(400, "idx fuera de rango.")

    layout = get_mds_layout(info, idx)
    html = render_mds_mail_from_row_with_layout(df.iloc[idx], layout)
    return html, 200, {"Content-Type": "text/html; charset=utf-8"}





# --- Debugs ---
@app.get("/debug-md2")
def debug_md2():
    sample = """Te recuerdo sus datos de contactos:

Ejecutivo/a Preferencial:
%%Nombre_ejecutivo%%
%%Mail_ejecutivo%%

Ejecutivo/a de inversiones:
%%Nombre_eje_inversiones%%
%%Mail_eje_inversiones%%

Banquero/a Preferencial Más:
%%Nombre_eje_banquero%%
%%Mail_eje_banquero%%
%%Cel_eje_banquero%%

Asesor/a Inversiones:
%%Nombre_eje_inversiones%%
%%Mail_eje_inversiones%%
%%Cel_eje_inversiones%%


Sus datos de contacto son:
%%direccion_sucursal%%
%%nombre_ejecutivo%%
%%mail_ejecutivo%%


Pronto te enviaremos novedades sobre tu sucursal actual. Recuerda que podrás seguir
resolviendo todas tus dudas y consultas de productos y servicios a través del mail %%mail_casilla_comercial%%
"""

    # muestra el texto "tal cual llega" (repr) y abajo el resultado del parser
    raw_repr = repr(sample)

    try:
        html_cards = render_md2_cards_from_text(sample)
    except Exception as e:
        html_cards = f"<div style='color:red'><b>ERROR:</b> {str(e)}</div>"

    return f"""
    <div style="font-family:Arial;padding:16px">
      <h2>RAW (repr)</h2>
      <pre style="background:#f5f5f5;padding:12px;border-radius:8px;white-space:pre-wrap;">{raw_repr}</pre>

      <h2>Resultado parser</h2>
      {html_cards}
    </div>
    """, 200, {"Content-Type": "text/html; charset=utf-8"}

def render_mds_from_row(token: str, row: dict, layout: list) -> str:
    base_html = load_mds_base_html_somehow()  # tu método real

    # Construye cada bloque (usa tus extractores reales)
    titulo = build_title_html(row)   # devuelve HTML del título
    hero   = build_hero_html(row)
    md1    = build_md1_html(row)
    md2    = build_md2_html(row, mode=find_md2_mode(layout))

    block_map = {
        "title": titulo,
        "hero": hero,
        "md1": md1,
        "md2": md2,
    }

    parts = []
    for b in layout:
        if not b.get("enabled", True):
            continue
        bid = b.get("id")
        if bid in block_map and block_map[bid]:
            parts.append(block_map[bid])

    body_html = "\n".join(parts)

    if "{{MDS_BODY}}" in base_html:
        return base_html.replace("{{MDS_BODY}}", body_html)

    # fallback si no cambiaste base
    html = base_html
    html = html.replace("{{TITULO_MAIL}}", titulo or "")
    html = html.replace("{{HERO_IMG}}", hero or "")
    html = html.replace("{{MODULO_1_HTML}}", md1 or "")
    html = html.replace("{{MODULO_2_HTML}}", md2 or "")
    return html

def find_md2_mode(layout: list) -> str:
    for b in layout:
        if b.get("id") == "md2":
            return b.get("mode") or "auto"
    return "auto"


@app.get("/debug-mds")
def debug_mds():
    # Simula 1 fila de MDS para validar el template completo
    row = pd.Series(
        {
            "TITULO MAIL": "Cambio de ejecutivo/a",
            "Introducción del Mail": "Tu asesoría financiera es nuestra prioridad, por lo que te informamos que ahora tendrás un nuevo equipo...",
            "Datos (variables)": """Te recuerdo sus datos de contactos:

Ejecutivo/a Preferencial:
%%Nombre_ejecutivo%%
%%Mail_ejecutivo%%

Ejecutivo/a de inversiones:
%%Nombre_eje_inversiones%%
%%Mail_eje_inversiones%%

Tu nueva sucursal se encuentra en:
%%direccion_sucursal%%
""",
            "HERO_IMG": "",
        }
    )
    return render_mds_mail_from_row(row), 200, {"Content-Type": "text/html; charset=utf-8"}

from flask import redirect, url_for




# ---- Blueprints (opcional) ----
try:
    from operacionales.routes import operacional_bp
    app.register_blueprint(operacional_bp)
except Exception as e:
    print("[WARN] No se pudo cargar blueprint operacionales:", repr(e))




@app.get("/preview-unified")
def preview_unified():
    token = request.args.get("token")
    idx_str = request.args.get("idx")
    mode = request.args.get("mode")

    if not token or not idx_str or not mode:
        return "Falta parámetros.", 400
    
    if not idx_str.isdigit():
        return "idx inválido", 400
    
    idx = int(idx_str)
    
    # Resolve token info
    info = None
    if token in TOKENS:
        info = TOKENS[token]
    elif token in MDS_TOKENS and mode == "mds":
         info = MDS_TOKENS[token]
    else:
         return "Token inválido", 400

    if mode == "mails":
        # Load from path (it is ExcelFile in cache? No, path)
        # In upload_excel, TOKENS[token]["path"] is the path.
        # But render_mail_html expects 'token_info' which IS 'info'.
        # And it expects 'df', 'df_cols'.
        xls = pd.ExcelFile(info["path"])
        df, df_cols = get_df_and_cols(xls)
        if idx < 0 or idx >= len(df):
            return "idx fuera de rango", 400
        html = render_mail_html(info, df, df_cols, idx)
        return html, 200, {"Content-Type": "text/html; charset=utf-8"}
        
    elif mode == "mds":
        try:
            df = load_mds_df(info["path"])
        except Exception as e:
            return f"Error loading MDS df: {e}", 500

        if idx < 0 or idx >= len(df):
             return "idx fuera de rango", 400
        
        layout = get_mds_layout(info, idx) or DEFAULT_MDS_LAYOUT
        try:
             html = render_mds_mail_from_row_with_layout(df.iloc[idx], layout)
        except Exception as e:
             return f"Error render MDS: {e}", 500
        return html, 200, {"Content-Type": "text/html; charset=utf-8"}
    
    return f"Modo desconocido: {mode}", 400


if __name__ == "__main__":
    # use_reloader=False evita doble arranque y comportamientos raros
    import os
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True, use_reloader=False)
