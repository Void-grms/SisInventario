"""
Pruebas locales para la API de Inventario CSMC Renacer.
Cubre: auth, upload de excel, espacios, verificación, reporte y exportación.
"""
import io
import os
import hashlib
import tempfile
import pytest
import openpyxl
from fastapi.testclient import TestClient

# Usar DB temporal para no contaminar datos reales
os.environ["DB_PATH"] = tempfile.mktemp(suffix=".db")
os.environ["DEFAULT_PIN"] = "1234"

from main import app

client = TestClient(app)


# ─── Helpers ──────────────────────────────────────────────────────────────────

def get_token(pin="1234"):
    r = client.post("/api/auth/login", json={"pin": pin})
    assert r.status_code == 200, r.text
    return r.json()["token"]


def make_xlsx(sheets: dict) -> bytes:
    """Crea un .xlsx en memoria con los datos dados. sheets = {nombre: [[fila], ...]]}"""
    wb = openpyxl.Workbook()
    first = True
    for sheet_name, rows in sheets.items():
        ws = wb.active if first else wb.create_sheet()
        ws.title = sheet_name
        for row in rows:
            ws.append(row)
        first = False
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


SAMPLE_XLSX = make_xlsx({
    "Sala A": [
        ["Codigo", "Descripcion", "Responsable", "Valor", "Ubicacion", "Modelo", "Medidas", "Estado", "Serie"],
        ["C001", "Escritorio de madera", "Juan Pérez", "500", "Sala A", "IKEA-100", "120x60", "Bueno", "SN-001"],
        ["C002", "Silla ergonómica", "María López", "300", "Sala A", "Ergo-Pro", "50x50", "Bueno", "SN-002"],
        ["C003", "Monitor 24\"", "Carlos Ruiz", "800", "Sala A", "LG-24", "24in", "Regular", "SN-003"],
    ],
    "Sala B": [
        ["Codigo", "Descripcion", "Responsable", "Valor", "Ubicacion", "Modelo", "Medidas", "Estado", "Serie"],
        ["C004", "Impresora", "Ana Torres", "1200", "Sala B", "HP-LaserJet", "40x35", "Bueno", "SN-004"],
        ["C005", "Proyector", "Luis Mora", "2000", "Sala B", "Epson-X99", "30x20", "Bueno", "SN-005"],
    ],
})


def auth_headers(token=None):
    if token is None:
        token = get_token()
    return {"x-session-token": token}


def upload_sample(token=None):
    hdrs = auth_headers(token)
    r = client.post(
        "/api/inventory/upload",
        files={"file": ("inventario.xlsx", SAMPLE_XLSX,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        headers=hdrs,
    )
    assert r.status_code == 200, r.text
    return r.json()


# ─── Health ───────────────────────────────────────────────────────────────────

def test_health():
    r = client.get("/health")
    assert r.status_code == 200
    assert r.json()["status"] == "ok"


# ─── Auth ─────────────────────────────────────────────────────────────────────

def test_login_ok():
    r = client.post("/api/auth/login", json={"pin": "1234"})
    assert r.status_code == 200
    assert "token" in r.json()


def test_login_wrong_pin():
    r = client.post("/api/auth/login", json={"pin": "9999"})
    assert r.status_code == 401


def test_protected_without_token():
    r = client.get("/api/inventory/status")
    assert r.status_code == 401


def test_protected_invalid_token():
    r = client.get("/api/inventory/status", headers={"x-session-token": "token-falso"})
    assert r.status_code == 401


def test_change_pin():
    token = get_token()
    hdrs = auth_headers(token)
    r = client.post("/api/auth/change-pin",
                    json={"current_pin": "1234", "new_pin": "5678"}, headers=hdrs)
    assert r.status_code == 200

    # Viejo PIN ya no funciona
    r2 = client.post("/api/auth/login", json={"pin": "1234"})
    assert r2.status_code == 401

    # Nuevo PIN funciona
    r3 = client.post("/api/auth/login", json={"pin": "5678"})
    assert r3.status_code == 200

    # Restaurar PIN para las demás pruebas
    new_token = r3.json()["token"]
    client.post("/api/auth/change-pin",
                json={"current_pin": "5678", "new_pin": "1234"},
                headers={"x-session-token": new_token})


def test_change_pin_too_short():
    token = get_token()
    r = client.post("/api/auth/change-pin",
                    json={"current_pin": "1234", "new_pin": "12"}, headers=auth_headers(token))
    assert r.status_code == 400


# ─── Inventory Upload ─────────────────────────────────────────────────────────

def test_upload_xlsx():
    info = upload_sample()
    assert info["spaces"] == 2
    assert info["total_items"] == 5


def test_upload_wrong_extension():
    token = get_token()
    r = client.post(
        "/api/inventory/upload",
        files={"file": ("data.csv", b"a,b,c", "text/csv")},
        headers=auth_headers(token),
    )
    assert r.status_code == 400


def test_inventory_status_after_upload():
    token = get_token()
    upload_sample(token)
    r = client.get("/api/inventory/status", headers=auth_headers(token))
    assert r.status_code == 200
    data = r.json()
    assert data["loaded"] is True
    assert data["total_items"] == 5
    assert data["verified_items"] == 0


# ─── Spaces ───────────────────────────────────────────────────────────────────

def test_list_spaces():
    token = get_token()
    upload_sample(token)
    r = client.get("/api/spaces", headers=auth_headers(token))
    assert r.status_code == 200
    spaces = r.json()
    names = [s["space"] for s in spaces]
    assert "Sala A" in names
    assert "Sala B" in names


def test_get_space_items():
    token = get_token()
    upload_sample(token)
    r = client.get("/api/spaces/Sala A", headers=auth_headers(token))
    assert r.status_code == 200
    items = r.json()
    assert len(items) == 3
    codigos = [i["codigo"] for i in items]
    assert "C001" in codigos


# ─── Search ───────────────────────────────────────────────────────────────────

def test_search_by_codigo():
    token = get_token()
    upload_sample(token)
    r = client.get("/api/search?q=C002", headers=auth_headers(token))
    assert r.status_code == 200
    results = r.json()
    assert len(results) == 1
    assert results[0]["descripcion"] == "Silla ergonómica"


def test_search_by_descripcion():
    token = get_token()
    upload_sample(token)
    r = client.get("/api/search?q=monitor", headers=auth_headers(token))
    assert r.status_code == 200
    assert len(r.json()) >= 1


def test_search_no_results():
    token = get_token()
    upload_sample(token)
    r = client.get("/api/search?q=xxxxxx_no_existe", headers=auth_headers(token))
    assert r.status_code == 200
    assert r.json() == []


# ─── Verification ─────────────────────────────────────────────────────────────

def _get_first_item_id(token):
    items = client.get("/api/spaces/Sala A", headers=auth_headers(token)).json()
    return items[0]["id"]


def test_verify_conforme():
    token = get_token()
    upload_sample(token)
    item_id = _get_first_item_id(token)

    r = client.post(f"/api/verify/{item_id}",
                    json={"status": "conforme"},
                    headers=auth_headers(token))
    assert r.status_code == 200

    items = client.get("/api/spaces/Sala A", headers=auth_headers(token)).json()
    found = next(i for i in items if i["id"] == item_id)
    assert found["ver_status"] == "conforme"


def test_verify_cambiado_requires_ubicacion():
    token = get_token()
    upload_sample(token)
    item_id = _get_first_item_id(token)

    r = client.post(f"/api/verify/{item_id}",
                    json={"status": "cambiado"},
                    headers=auth_headers(token))
    assert r.status_code == 400


def test_verify_cambiado_with_ubicacion():
    token = get_token()
    upload_sample(token)
    item_id = _get_first_item_id(token)

    r = client.post(f"/api/verify/{item_id}",
                    json={"status": "cambiado", "nueva_ubicacion": "Sala C"},
                    headers=auth_headers(token))
    assert r.status_code == 200

    items = client.get("/api/spaces/Sala A", headers=auth_headers(token)).json()
    found = next(i for i in items if i["id"] == item_id)
    assert found["ver_status"] == "cambiado"
    assert found["nueva_ubicacion"] == "Sala C"


def test_verify_invalid_status():
    token = get_token()
    upload_sample(token)
    item_id = _get_first_item_id(token)

    r = client.post(f"/api/verify/{item_id}",
                    json={"status": "perdido"},
                    headers=auth_headers(token))
    assert r.status_code == 400


def test_verify_nonexistent_item():
    token = get_token()
    upload_sample(token)
    r = client.post("/api/verify/99999",
                    json={"status": "conforme"},
                    headers=auth_headers(token))
    assert r.status_code == 404


def test_verify_update_overrides():
    token = get_token()
    upload_sample(token)
    item_id = _get_first_item_id(token)

    client.post(f"/api/verify/{item_id}", json={"status": "conforme"}, headers=auth_headers(token))
    client.post(f"/api/verify/{item_id}", json={"status": "danado", "observacion": "Golpe visible"}, headers=auth_headers(token))

    items = client.get("/api/spaces/Sala A", headers=auth_headers(token)).json()
    found = next(i for i in items if i["id"] == item_id)
    assert found["ver_status"] == "danado"
    assert found["observacion"] == "Golpe visible"


def test_reset_verification():
    token = get_token()
    upload_sample(token)
    item_id = _get_first_item_id(token)

    client.post(f"/api/verify/{item_id}", json={"status": "conforme"}, headers=auth_headers(token))
    r = client.delete(f"/api/verify/{item_id}", headers=auth_headers(token))
    assert r.status_code == 200

    items = client.get("/api/spaces/Sala A", headers=auth_headers(token)).json()
    found = next(i for i in items if i["id"] == item_id)
    assert found["ver_status"] is None


# ─── Report ───────────────────────────────────────────────────────────────────

def test_report_structure():
    token = get_token()
    upload_sample(token)

    # Verificar algunos ítems
    items_a = client.get("/api/spaces/Sala A", headers=auth_headers(token)).json()
    client.post(f"/api/verify/{items_a[0]['id']}", json={"status": "conforme"}, headers=auth_headers(token))
    client.post(f"/api/verify/{items_a[1]['id']}", json={"status": "danado", "observacion": "Roto"}, headers=auth_headers(token))

    r = client.get("/api/report", headers=auth_headers(token))
    assert r.status_code == 200
    data = r.json()

    assert "totals" in data
    assert "spaces" in data
    assert "issues" in data
    assert data["totals"]["total"] == 5
    assert data["totals"]["verified"] == 2
    assert data["totals"]["conforme"] == 1
    assert data["totals"]["danado"] == 1
    assert len(data["issues"]) == 1  # solo los no-conformes


def test_export_excel():
    token = get_token()
    upload_sample(token)

    r = client.get("/api/export/excel", headers=auth_headers(token))
    assert r.status_code == 200
    assert "spreadsheetml" in r.headers["content-type"]

    wb = openpyxl.load_workbook(io.BytesIO(r.content))
    assert "Resumen" in wb.sheetnames
    assert "Detalle completo" in wb.sheetnames
