"""Conciliador CLÍNICA · API sin estado.
Los archivos se procesan en memoria y se descartan; nada se guarda en disco ni en base de datos."""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import secrets
import time
from collections import defaultdict
from pathlib import Path

import pandas as pd
from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles

from . import motor as q

MAX_MB = 25
BASE = Path(__file__).resolve().parent
STATIC = BASE.parent / "static"
PLANTILLA = BASE / "plantillas" / "plantilla_sap_clinica.xlsx"

APP_USER = os.environ.get("APP_USER", "").strip()
APP_PASSWORD = os.environ.get("APP_PASSWORD", "")
SECRET = (os.environ.get("SESSION_SECRET") or secrets.token_hex(32)).encode()
SESION_HORAS = 12
COOKIE = "qc_sesion"

app = FastAPI(title="Conciliador CLÍNICA", version=q.VERSION, docs_url=None, redoc_url=None, openapi_url=None)
app.mount("/static", StaticFiles(directory=STATIC), name="static")


# ───────────────────────── sesión ─────────────────────────
def _firmar(usuario: str, exp: int) -> str:
    msg = f"{usuario}|{exp}"
    sig = hmac.new(SECRET, msg.encode(), hashlib.sha256).hexdigest()
    return f"{msg}|{sig}"


def _sesion_valida(token: str | None) -> bool:
    try:
        usuario, exp, sig = (token or "").rsplit("|", 2)
        ok = hmac.compare_digest(sig, hmac.new(SECRET, f"{usuario}|{exp}".encode(), hashlib.sha256).hexdigest())
        return ok and int(exp) > time.time() and usuario == APP_USER
    except ValueError:
        return False


_intentos: dict[str, list[float]] = defaultdict(list)

ABIERTO = {"/login", "/health", "/static/styles.css", "/static/login.js"}


@app.middleware("http")
async def seguridad(request: Request, call_next):
    path = request.url.path
    if path not in ABIERTO and not _sesion_valida(request.cookies.get(COOKIE)):
        if path.startswith("/api/"):
            return JSONResponse({"error": "Sesión vencida. Vuelva a ingresar."}, status_code=401)
        return RedirectResponse("/login", status_code=303)
    resp = await call_next(request)
    resp.headers["Cache-Control"] = "no-store"
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Referrer-Policy"] = "no-referrer"
    resp.headers["X-Frame-Options"] = "DENY"
    return resp


@app.get("/login")
def login_page():
    return FileResponse(STATIC / "login.html")


@app.post("/login")
async def login(request: Request, usuario: str = Form(""), clave: str = Form("")):
    ip = request.headers.get("x-forwarded-for", request.client.host if request.client else "?").split(",")[0].strip()
    ahora = time.time()
    _intentos[ip] = [t for t in _intentos[ip] if ahora - t < 900]
    if len(_intentos[ip]) >= 8:
        return JSONResponse({"error": "Demasiados intentos. Espere 15 minutos."}, status_code=429)
    if not APP_USER or not APP_PASSWORD:
        return JSONResponse({"error": "Acceso no configurado en el servidor."}, status_code=503)
    ok = hmac.compare_digest(usuario.strip(), APP_USER) & hmac.compare_digest(clave, APP_PASSWORD)
    if not ok:
        _intentos[ip].append(ahora)
        return JSONResponse({"error": "Usuario o contraseña incorrectos."}, status_code=401)
    _intentos.pop(ip, None)
    resp = JSONResponse({"ok": True})
    resp.set_cookie(COOKIE, _firmar(APP_USER, int(ahora + SESION_HORAS * 3600)), max_age=SESION_HORAS * 3600,
                    httponly=True, secure=request.url.scheme == "https" or "x-forwarded-proto" in request.headers,
                    samesite="strict")
    return resp


@app.post("/logout")
def logout():
    resp = RedirectResponse("/login", status_code=303)
    resp.delete_cookie(COOKIE)
    return resp


@app.get("/")
def index():
    return FileResponse(STATIC / "index.html")


@app.get("/health")
def health():
    return {"ok": True, "version": q.VERSION}


# ───────────────────────── utilidades ─────────────────────────
class ErrorUsuario(Exception):
    pass


@app.exception_handler(ErrorUsuario)
async def _err_usuario(_, exc):
    return JSONResponse({"error": str(exc)}, status_code=422)


@app.exception_handler(ValueError)
async def _err_valor(_, exc):
    return JSONResponse({"error": str(exc)}, status_code=422)


async def _leer(ups: list[UploadFile] | None) -> dict[str, bytes]:
    out = {}
    for up in ups or []:
        if not up or not up.filename:
            continue
        data = await up.read()
        if len(data) > MAX_MB * 1024 * 1024:
            raise ErrorUsuario(f"{up.filename}: supera {MAX_MB} MB.")
        if data:
            out[up.filename] = data
    return out


def _cfg(permitir: bool) -> dict:
    c = json.loads(json.dumps(q.CFG))
    c["PERMITIR_DEFINITIVO_CON_DIFERENCIAS"] = bool(permitir)
    return c


def _v(x):
    if isinstance(x, pd.Timestamp):
        return x.strftime("%Y-%m-%d")
    if hasattr(x, "item"):
        return x.item()
    return x


def _item(r: dict) -> dict:
    return {
        "key": r["key"], "fecha": _v(r["fecha"]), "modalidad": r["modalidad"], "esperado": r["esperado"],
        "estado": r["estado"], "banco": r["banco"], "fecha_abono": _v(r["fecha_abono"]) if r["fecha_abono"] is not None else None,
        "asignacion": r["asignacion"], "monto_banco": r["monto_banco"],
        "diferencia": round(r["monto_banco"] - r["esperado"], 2) if r["monto_banco"] is not None else None,
        "glosa": r["glosa"], "obs": r["obs"], "nota": r["nota"],
        "candidatos": [{k: _v(v) for k, v in c.items() if k != "uid"} for c in r["candidatos"]],
        "sugerencia": {k: _v(v) for k, v in r["sugerencia"].items() if k != "uid"} if r["sugerencia"] else None,
    }


def _respuesta(ctx: dict, extra: dict | None = None) -> JSONResponse:
    per, tot = ctx["per"], ctx["tot"]
    nombre = f"CLINICA_{per}_HOJA_TRABAJO.xlsx"
    import io
    buf = io.BytesIO()
    q.exportar_hoja(buf, ctx)
    cierres = ctx["cierres"][ctx["cierres"].index <= tot["hasta"]].reset_index()
    cierres["fecha"] = cierres["fecha"].dt.strftime("%Y-%m-%d")
    est = {r["key"]: r["estado"] for r in ctx["items"] + ctx.get("regul", [])}
    dias = [{**{k: _v(v) for k, v in row.items()},
             "estado_atc": est.get(f"{row['fecha']}|ATC"), "estado_efectivo": est.get(f"{row['fecha']}|EFECTIVO")}
            for row in cierres.to_dict("records")]
    body = {
        "periodo": str(per), "mes": f"{q.MESES[per.month - 1]} {per.year}",
        "corte": _v(ctx["corte"]) if ctx.get("corte") is not None else None,
        "ultimo_dia": _v(ctx["cierres"].index.max()),
        "tot": {k: _v(v) for k, v in tot.items() if k not in ("estados", "corte", "cuadre", "desde", "hasta")},
        "estados": dict(tot["estados"]),
        "alertas": ctx["alertas"],
        "cobertura": {b: [_v(r["min"]), _v(r["max"])] for b, r in ctx["cobertura"].iterrows()},
        "items": [_item(r) for r in sorted(ctx["items"], key=lambda x: (x["fecha"], x["modalidad"]))],
        "cuadre": {"filas": tot["cuadre"]["filas"], "total": tot["cuadre"]["total"], "cuadra": tot["cuadre"]["cuadra"],
                   "problemas": [{**p, "fecha": _v(p["fecha"])} for p in tot["cuadre"]["problemas"]]},
        "desde": _v(tot["desde"]), "hasta": _v(tot["hasta"]),
        "dias": dias,
        "bancos": sorted(set(ctx["bancos"]["banco"]) | set(q.CFG["CUENTAS_BANCO"])),
        "hoja_nombre": nombre,
        "hoja_b64": base64.b64encode(buf.getvalue()).decode(),
    }
    body.update(extra or {})
    return JSONResponse(json.loads(json.dumps(body, default=str)))


# ───────────────────────── API ─────────────────────────
@app.post("/api/procesar")
async def procesar(archivos: list[UploadFile] = File(...), corte: str = Form(""), permitir: str = Form("")):
    arch = await _leer(archivos)
    tipos = {n: q.detectar_tipo(n, d) for n, d in arch.items()}
    desconocidos = [n for n, t in tipos.items() if t is None]
    if desconocidos:
        raise ErrorUsuario(f"No reconozco estos archivos: {', '.join(desconocidos)}")
    usar = {n: d for n, d in arch.items() if tipos[n] != "SAP"}
    ctx = q.etapa1(usar, _cfg(permitir == "1"), corte=corte or None)
    return _respuesta(ctx, {"tipos": tipos, "etiquetas": ctx["etiquetas"]})


@app.post("/api/aplicar")
async def aplicar(
    hoja_b64: str = Form(""),
    hoja: UploadFile | None = File(None),
    extras: list[UploadFile] | None = File(None),
    decisiones: str = Form("{}"),
    corte: str = Form(""),
    permitir: str = Form(""),
):
    if hoja is not None and hoja.filename:
        hoja_bytes = (await _leer([hoja]))[hoja.filename]
    elif hoja_b64:
        hoja_bytes = base64.b64decode(hoja_b64)
    else:
        raise ErrorUsuario("Falta la hoja de trabajo.")
    if q.detectar_tipo("hoja.xlsx", hoja_bytes) != "HOJA":
        raise ErrorUsuario("El archivo no es una hoja de trabajo generada por este sistema.")
    ext = await _leer(extras)
    tipos = {n: q.detectar_tipo(n, d) for n, d in ext.items()}
    bancos = {n: d for n, d in ext.items() if tipos[n] == "BANCO"}
    previos = [d for n, d in ext.items() if tipos[n] == "SAP_PREVIO"]
    blancos = [d for n, d in ext.items() if tipos[n] == "SAP"]
    try:
        decs = {k: {"banco": v.get("banco") or None, "op": str(v.get("op") or "").strip(),
                    "fecha": q._fecha(v.get("fecha")), "importe": q._num(v.get("importe")), "glosa": v.get("glosa") or ""}
                for k, v in json.loads(decisiones or "{}").items()}
    except (ValueError, AttributeError) as exc:
        raise ErrorUsuario(f"Decisiones inválidas: {exc}") from exc
    cfg = _cfg(permitir == "1")
    ctx = q.etapa2(hoja_bytes, bancos, cfg, asientos_previos=previos, corte=corte or None, decisiones_extra=decs)
    plantilla = (blancos or [PLANTILLA.read_bytes()])[0]
    data, nombre, controles, definitivo = q.generar_sap(plantilla, ctx["items"], ctx["per"], ctx["tot"], cfg)
    return _respuesta(ctx, {
        "tipos": tipos, "sap_b64": base64.b64encode(data).decode() if data else None, "sap_nombre": nombre,
        "controles": controles, "definitivo": definitivo,
    })
