import os
import io
import uuid
import hashlib
import sqlite3
import unicodedata
from datetime import datetime, timedelta
from typing import Optional
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill
from fastapi import FastAPI, UploadFile, File, HTTPException, Header, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

# ─── App & Config ──────────────────────────────────────────────────────────────

app = FastAPI(title="Inventario CSMC Renacer", docs_url=None, redoc_url=None)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

DB_PATH = os.getenv("DB_PATH", "data/inventario.db")
DEFAULT_PIN = os.getenv("DEFAULT_PIN", "1234")
SESSION_DAYS = int(os.getenv("SESSION_DAYS", "30"))

os.makedirs(os.path.dirname(os.path.abspath(DB_PATH)), exist_ok=True)

# ─── Database ──────────────────────────────────────────────────────────────────

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn


def init_db():
    conn = get_db()
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS config (
            key   TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS sessions (
            token      TEXT PRIMARY KEY,
            created_at TEXT NOT NULL,
            expires_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS items (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            space       TEXT NOT NULL,
            codigo      TEXT,
            descripcion TEXT,
            responsable TEXT,
            valor       TEXT,
            ubicacion   TEXT,
            modelo      TEXT,
            medidas     TEXT,
            estado_orig TEXT,
            serie       TEXT
        );
        CREATE TABLE IF NOT EXISTS verifications (
            item_id         INTEGER PRIMARY KEY,
            status          TEXT NOT NULL,
            nueva_ubicacion TEXT,
            observacion     TEXT,
            verified_at     TEXT NOT NULL,
            FOREIGN KEY(item_id) REFERENCES items(id) ON DELETE CASCADE
        );
    """)
    pin_hash = hashlib.sha256(DEFAULT_PIN.encode()).hexdigest()
    conn.execute("INSERT OR IGNORE INTO config VALUES ('pin_hash', ?)", (pin_hash,))
    conn.execute("INSERT OR IGNORE INTO config VALUES ('excel_loaded', 'false')")
    conn.execute("INSERT OR IGNORE INTO config VALUES ('excel_filename', '')")
    conn.execute("INSERT OR IGNORE INTO config VALUES ('excel_loaded_at', '')")
    conn.commit()
    conn.close()


init_db()

# ─── Auth ─────────────────────────────────────────────────────────────────────

def verify_session(x_session_token: Optional[str] = Header(None)) -> str:
    if not x_session_token:
        raise HTTPException(401, "No autenticado")
    conn = get_db()
    row = conn.execute(
        "SELECT expires_at FROM sessions WHERE token=?", (x_session_token,)
    ).fetchone()
    conn.close()
    if not row or datetime.fromisoformat(row["expires_at"]) < datetime.now():
        raise HTTPException(401, "Sesión inválida o expirada")
    return x_session_token

# ─── Excel Parser ─────────────────────────────────────────────────────────────

COLUMN_ALIASES = {
    "codigo":      ["codigo", "código", "cod", "cod.", "nro", "n°", "item", "numero", "número", "nro."],
    "descripcion": ["descripcion", "descripción", "descripcion del bien", "descripción del bien",
                    "bien", "detalle", "nombre", "articulo", "artículo", "denominacion", "denominación"],
    "responsable": ["responsable", "usuario", "custodio", "encargado"],
    "valor":       ["valor", "precio", "costo", "valor unitario", "monto", "importe"],
    "ubicacion":   ["ubicacion", "ubicación", "location", "lugar", "ambiente", "area", "área", "servicio"],
    "modelo":      ["modelo", "model", "marca", "marca/modelo", "marca / modelo"],
    "medidas":     ["medidas", "dimensiones", "dimension", "dimensión", "talla", "tamaño"],
    "estado":      ["estado", "condicion", "condición", "estado del bien", "condicion del bien",
                    "condición del bien", "estado de conservacion", "conservacion"],
    "serie":       ["serie", "serial", "n° serie", "nro serie", "numero de serie",
                    "número de serie", "n.serie", "ns", "n° de serie"],
}


def _norm(s) -> str:
    s = str(s).lower().strip()
    s = unicodedata.normalize("NFD", s)
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def _find_header_row(rows):
    for i, row in enumerate(rows[:10]):
        non_null = [c for c in row if c is not None and str(c).strip()]
        if len(non_null) < 2:
            continue
        score = sum(
            1 for cell in non_null
            if any(_norm(a) == _norm(cell) for aliases in COLUMN_ALIASES.values() for a in aliases)
        )
        if score >= 2:
            return i
    return 0


def _map_cols(headers):
    mapping = {}
    used_fields = set()
    for idx, h in enumerate(headers):
        if h is None or not str(h).strip():
            continue
        n = _norm(h)
        for field, aliases in COLUMN_ALIASES.items():
            if field not in used_fields and any(_norm(a) == n for a in aliases):
                mapping[idx] = field
                used_fields.add(field)
                break
    return mapping


def parse_excel(data: bytes) -> dict:
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    result = {}
    for sname in wb.sheetnames:
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        hi = _find_header_row(rows)
        col_map = _map_cols(rows[hi])
        if not col_map:
            continue
        items = []
        for row in rows[hi + 1:]:
            if all(c is None or str(c).strip() == "" for c in row):
                continue
            item = {field: "" for field in COLUMN_ALIASES}
            for idx, field in col_map.items():
                if idx < len(row) and row[idx] is not None:
                    item[field] = str(row[idx]).strip()
            if not item["descripcion"] and not item["codigo"]:
                continue
            items.append(item)
        if items:
            result[sname] = items
    return result

# ─── Pydantic Models ──────────────────────────────────────────────────────────

class LoginReq(BaseModel):
    pin: str

class ChangePinReq(BaseModel):
    current_pin: str
    new_pin: str

class VerifyReq(BaseModel):
    status: str
    nueva_ubicacion: Optional[str] = None
    observacion: Optional[str] = None

# ─── Auth Endpoints ───────────────────────────────────────────────────────────

@app.post("/api/auth/login")
async def login(req: LoginReq):
    conn = get_db()
    stored = conn.execute("SELECT value FROM config WHERE key='pin_hash'").fetchone()["value"]
    conn.close()
    if hashlib.sha256(req.pin.encode()).hexdigest() != stored:
        raise HTTPException(401, "PIN incorrecto")
    token = str(uuid.uuid4())
    exp = (datetime.now() + timedelta(days=SESSION_DAYS)).isoformat()
    conn = get_db()
    conn.execute("INSERT INTO sessions VALUES (?,?,?)", (token, datetime.now().isoformat(), exp))
    conn.commit()
    conn.close()
    return {"token": token}


@app.post("/api/auth/change-pin")
async def change_pin(req: ChangePinReq, _=Depends(verify_session)):
    if len(req.new_pin) < 4:
        raise HTTPException(400, "El PIN debe tener al menos 4 caracteres")
    conn = get_db()
    stored = conn.execute("SELECT value FROM config WHERE key='pin_hash'").fetchone()["value"]
    if hashlib.sha256(req.current_pin.encode()).hexdigest() != stored:
        conn.close()
        raise HTTPException(401, "PIN actual incorrecto")
    new_hash = hashlib.sha256(req.new_pin.encode()).hexdigest()
    conn.execute("UPDATE config SET value=? WHERE key='pin_hash'", (new_hash,))
    conn.commit()
    conn.close()
    return {"ok": True}

# ─── Inventory Endpoints ──────────────────────────────────────────────────────

@app.post("/api/inventory/upload")
async def upload_inventory(file: UploadFile = File(...), _=Depends(verify_session)):
    if not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(400, "Solo archivos .xlsx")
    content = await file.read()
    try:
        data = parse_excel(content)
    except Exception as e:
        raise HTTPException(400, f"Error al leer Excel: {e}")
    if not data:
        raise HTTPException(400, "No se encontraron datos válidos en el Excel")

    conn = get_db()
    conn.execute("DELETE FROM verifications")
    conn.execute("DELETE FROM items")
    for space, items in data.items():
        for item in items:
            conn.execute(
                """INSERT INTO items
                   (space,codigo,descripcion,responsable,valor,ubicacion,modelo,medidas,estado_orig,serie)
                   VALUES (?,?,?,?,?,?,?,?,?,?)""",
                (space, item["codigo"], item["descripcion"], item["responsable"],
                 item["valor"], item["ubicacion"], item["modelo"], item["medidas"],
                 item["estado"], item["serie"])
            )
    conn.execute("UPDATE config SET value='true' WHERE key='excel_loaded'")
    conn.execute("UPDATE config SET value=? WHERE key='excel_filename'", (file.filename,))
    conn.execute("UPDATE config SET value=? WHERE key='excel_loaded_at'", (datetime.now().isoformat(),))
    conn.commit()
    total = conn.execute("SELECT COUNT(*) as n FROM items").fetchone()["n"]
    conn.close()
    return {"ok": True, "spaces": len(data), "total_items": total, "filename": file.filename}


@app.get("/api/inventory/status")
async def inventory_status(_=Depends(verify_session)):
    conn = get_db()
    cfg = {r["key"]: r["value"] for r in conn.execute("SELECT * FROM config").fetchall()}
    total = conn.execute("SELECT COUNT(*) as n FROM items").fetchone()["n"]
    verified = conn.execute("SELECT COUNT(*) as n FROM verifications").fetchone()["n"]
    conn.close()
    return {
        "loaded": cfg.get("excel_loaded") == "true",
        "filename": cfg.get("excel_filename", ""),
        "loaded_at": cfg.get("excel_loaded_at", ""),
        "total_items": total,
        "verified_items": verified,
    }


@app.get("/api/spaces")
async def list_spaces(_=Depends(verify_session)):
    conn = get_db()
    rows = conn.execute("""
        SELECT i.space,
            COUNT(i.id)                                              AS total,
            COUNT(v.item_id)                                         AS verified,
            SUM(CASE WHEN v.status='conforme'      THEN 1 ELSE 0 END) AS conforme,
            SUM(CASE WHEN v.status='no_encontrado' THEN 1 ELSE 0 END) AS no_encontrado,
            SUM(CASE WHEN v.status='cambiado'      THEN 1 ELSE 0 END) AS cambiado,
            SUM(CASE WHEN v.status='danado'        THEN 1 ELSE 0 END) AS danado
        FROM items i
        LEFT JOIN verifications v ON i.id=v.item_id
        GROUP BY i.space ORDER BY i.space
    """).fetchall()
    conn.close()
    return [dict(r) for r in rows]


@app.get("/api/spaces/{space}")
async def get_space(space: str, _=Depends(verify_session)):
    conn = get_db()
    rows = conn.execute("""
        SELECT i.*, v.status AS ver_status, v.nueva_ubicacion, v.observacion, v.verified_at
        FROM items i
        LEFT JOIN verifications v ON i.id=v.item_id
        WHERE i.space=? ORDER BY i.id
    """, (space,)).fetchall()
    conn.close()
    return [dict(r) for r in rows]


@app.get("/api/search")
async def search(q: str, _=Depends(verify_session)):
    conn = get_db()
    like = f"%{q}%"
    rows = conn.execute("""
        SELECT i.*, v.status AS ver_status, v.nueva_ubicacion, v.observacion, v.verified_at
        FROM items i
        LEFT JOIN verifications v ON i.id=v.item_id
        WHERE i.codigo LIKE ? OR i.descripcion LIKE ? OR i.serie LIKE ?
        ORDER BY i.space, i.id LIMIT 200
    """, (like, like, like)).fetchall()
    conn.close()
    return [dict(r) for r in rows]

# ─── Verification Endpoints ───────────────────────────────────────────────────

@app.post("/api/verify/{item_id}")
async def verify_item(item_id: int, req: VerifyReq, _=Depends(verify_session)):
    if req.status not in {"conforme", "no_encontrado", "cambiado", "danado"}:
        raise HTTPException(400, "Estado inválido")
    if req.status == "cambiado" and not (req.nueva_ubicacion or "").strip():
        raise HTTPException(400, "Indique la nueva ubicación")
    conn = get_db()
    if not conn.execute("SELECT 1 FROM items WHERE id=?", (item_id,)).fetchone():
        conn.close()
        raise HTTPException(404, "Implemento no encontrado")
    conn.execute("""
        INSERT INTO verifications (item_id,status,nueva_ubicacion,observacion,verified_at)
        VALUES (?,?,?,?,?)
        ON CONFLICT(item_id) DO UPDATE SET
            status=excluded.status,
            nueva_ubicacion=excluded.nueva_ubicacion,
            observacion=excluded.observacion,
            verified_at=excluded.verified_at
    """, (item_id, req.status, req.nueva_ubicacion, req.observacion, datetime.now().isoformat()))
    conn.commit()
    conn.close()
    return {"ok": True}


@app.delete("/api/verify/{item_id}")
async def reset_verification(item_id: int, _=Depends(verify_session)):
    conn = get_db()
    conn.execute("DELETE FROM verifications WHERE item_id=?", (item_id,))
    conn.commit()
    conn.close()
    return {"ok": True}

# ─── Report Endpoints ─────────────────────────────────────────────────────────

@app.get("/api/report")
async def get_report(_=Depends(verify_session)):
    conn = get_db()
    totals = dict(conn.execute("""
        SELECT COUNT(i.id) AS total, COUNT(v.item_id) AS verified,
            SUM(CASE WHEN v.status='conforme'      THEN 1 ELSE 0 END) AS conforme,
            SUM(CASE WHEN v.status='no_encontrado' THEN 1 ELSE 0 END) AS no_encontrado,
            SUM(CASE WHEN v.status='cambiado'      THEN 1 ELSE 0 END) AS cambiado,
            SUM(CASE WHEN v.status='danado'        THEN 1 ELSE 0 END) AS danado
        FROM items i LEFT JOIN verifications v ON i.id=v.item_id
    """).fetchone())
    spaces = [dict(r) for r in conn.execute("""
        SELECT i.space, COUNT(i.id) AS total, COUNT(v.item_id) AS verified,
            SUM(CASE WHEN v.status='conforme'      THEN 1 ELSE 0 END) AS conforme,
            SUM(CASE WHEN v.status='no_encontrado' THEN 1 ELSE 0 END) AS no_encontrado,
            SUM(CASE WHEN v.status='cambiado'      THEN 1 ELSE 0 END) AS cambiado,
            SUM(CASE WHEN v.status='danado'        THEN 1 ELSE 0 END) AS danado
        FROM items i LEFT JOIN verifications v ON i.id=v.item_id
        GROUP BY i.space ORDER BY i.space
    """).fetchall()]
    issues = [dict(r) for r in conn.execute("""
        SELECT i.space, i.codigo, i.descripcion, i.ubicacion,
               v.status AS ver_status, v.nueva_ubicacion, v.observacion
        FROM items i JOIN verifications v ON i.id=v.item_id
        WHERE v.status != 'conforme'
        ORDER BY i.space, v.status
    """).fetchall()]
    cfg = {r["key"]: r["value"] for r in conn.execute("SELECT * FROM config").fetchall()}
    conn.close()
    return {
        "generated_at": datetime.now().isoformat(),
        "excel_filename": cfg.get("excel_filename", ""),
        "totals": totals,
        "spaces": spaces,
        "issues": issues,
    }


@app.get("/api/export/excel")
async def export_excel(_=Depends(verify_session)):
    conn = get_db()
    rows = conn.execute("""
        SELECT i.space, i.codigo, i.descripcion, i.responsable, i.valor,
               i.ubicacion, i.modelo, i.medidas, i.estado_orig, i.serie,
               v.status AS ver_status, v.nueva_ubicacion, v.observacion, v.verified_at
        FROM items i LEFT JOIN verifications v ON i.id=v.item_id
        ORDER BY i.space, i.id
    """).fetchall()
    cfg = {r["key"]: r["value"] for r in conn.execute("SELECT * FROM config").fetchall()}
    conn.close()

    wb = openpyxl.Workbook()
    BLUE   = PatternFill("solid", fgColor="1E40AF")
    WHITE  = Font(bold=True, color="FFFFFF", size=11)
    FILLS  = {
        "conforme":      PatternFill("solid", fgColor="D1FAE5"),
        "no_encontrado": PatternFill("solid", fgColor="FEE2E2"),
        "cambiado":      PatternFill("solid", fgColor="FEF3C7"),
        "danado":        PatternFill("solid", fgColor="FEF9C3"),
        None:            PatternFill("solid", fgColor="F8FAFC"),
    }
    LABELS = {
        "conforme": "✓ Conforme",
        "no_encontrado": "✗ No encontrado",
        "cambiado": "→ Cambiado de ubicación",
        "danado": "⚠ Dañado",
        None: "— Pendiente",
    }

    # ── Resumen ──
    ws = wb.active
    ws.title = "Resumen"
    ws["A1"] = "REPORTE DE VERIFICACIÓN DE INVENTARIO — CSMC RENACER"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}   |   Fuente: {cfg.get('excel_filename','')}"
    ws.append([])
    ws.append(["Espacio","Total","Verificados","Conformes","No encontrados","Cambiados","Dañados","Pendientes"])
    for cell in ws[ws.max_row]:
        cell.font = WHITE; cell.fill = BLUE

    by_space = defaultdict(list)
    for r in rows:
        by_space[r["space"]].append(dict(r))

    for sp, sitems in by_space.items():
        total = len(sitems)
        verf  = sum(1 for i in sitems if i["ver_status"])
        conf  = sum(1 for i in sitems if i["ver_status"] == "conforme")
        noe   = sum(1 for i in sitems if i["ver_status"] == "no_encontrado")
        camb  = sum(1 for i in sitems if i["ver_status"] == "cambiado")
        dan   = sum(1 for i in sitems if i["ver_status"] == "danado")
        ws.append([sp, total, verf, conf, noe, camb, dan, total - verf])

    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(
            max(len(str(c.value or "")) for c in col) + 2, 45)

    # ── Detalle ──
    wd = wb.create_sheet("Detalle completo")
    wd.append(["Espacio","Código","Descripción","Responsable","Valor",
               "Ubicación Original","Modelo","Medidas","Estado Original","Serie",
               "Verificación","Nueva Ubicación","Observación","Fecha Verificación"])
    for cell in wd[1]:
        cell.font = WHITE; cell.fill = BLUE

    for r in rows:
        d = dict(r)
        wd.append([
            d["space"], d["codigo"], d["descripcion"], d["responsable"], d["valor"],
            d["ubicacion"], d["modelo"], d["medidas"], d["estado_orig"], d["serie"],
            LABELS.get(d["ver_status"], "— Pendiente"),
            d["nueva_ubicacion"] or "", d["observacion"] or "", d["verified_at"] or "",
        ])
        fill = FILLS.get(d["ver_status"], FILLS[None])
        for cell in wd[wd.max_row]:
            cell.fill = fill

    for col in wd.columns:
        wd.column_dimensions[col[0].column_letter].width = min(
            max(len(str(c.value or "")) for c in col) + 2, 45)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"verificacion_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={fname}"},
    )

# ─── Static & Health ──────────────────────────────────────────────────────────

@app.get("/health")
async def health():
    return {"status": "ok", "ts": datetime.now().isoformat()}

@app.get("/")
async def root():
    return FileResponse("static/index.html")

app.mount("/static", StaticFiles(directory="static"), name="static")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=int(os.getenv("PORT", "8000")))
