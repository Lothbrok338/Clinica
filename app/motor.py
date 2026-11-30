# -*- coding: utf-8 -*-
"""
QUICKCLÍNICA · Conciliador mensual Clínica Univalle + asiento SAP
Capas: lectura/normalización -> reglas -> motor de conciliación -> verificación manual
       -> exportación Excel -> exportación SAP.  Sin VBA.
"""
import io, re, unicodedata, datetime as dt
from collections import Counter
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

VERSION = "2.0"

# ════════════════════════════ CONFIGURACIÓN ════════════════════════════
CFG = {
    "ESTABLECIMIENTO_ATC": "408851",          # UNIVALLE POSTGRADO = Clínica
    "PLAZO_EFECTIVO_DIAS": 3,                 # ventana D..D+3 (calendario)
    "PLAZO_ATC_DIAS": 4,                      # parámetro de la hoja original
    "TOLERANCIA_DIF_PCT": 0.10,               # búsqueda de candidatos con importe distinto
    "UMBRAL_DIF_ROJA": 10.0,                  # Bs: diferencia que se pinta en rojo
    # SAP (tomado de la macro ASIENTO_CLINICA original; NO inventar)
    "SAP_SOCIEDAD": "BO01", "SAP_TIPO_DOC": "DB", "SAP_MONEDA": "BOB",
    "SAP_TEXTO_CAB": "CLINICA", "SAP_REFERENCIA": "CLINICA",
    "SAP_CENTRO_BENEFICIO": 10010101,
    "SAP_CUENTA_CONTRAPARTIDA": 110101004, "SAP_ASIG_CONTRAPARTIDA": "SFC106",
    "SAP_CUENTA_COMISION": 110201008,
    "SAP_ASIG_COMISION": None,                # None -> "CLI-<MES3>" (patrón CLI-OCT del asiento real)
    # Cuenta SAP por banco: tomadas del asiento REAL contabilizado Nº 1400001741 (octubre 2026).
    "CUENTAS_BANCO": {"BNB GENERAL": 110103012, "BNB CLINICA": 110103022},
    "PERMITIR_DEFINITIVO_CON_DIFERENCIAS": False,
}
MESES = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO",
         "SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]

AUTO, MANUAL = "CONCILIADO AUTOMÁTICO", "CONFIRMADO MANUALMENTE"
OBS, PEND, DIFI = "OBSERVADO", "PENDIENTE DE EXTRACTO", "DIFERENCIA DE IMPORTE"
REGUL = "PENDIENTE DE REGULARIZACIÓN"      # cierre posterior a la fecha de corte (normal, no es error)
RESUELTOS = (AUTO, MANUAL)


def _n(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def _num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "")
    if not s:
        return None
    if re.fullmatch(r"-?[\d.]+,\d{1,2}", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def _fecha(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == "":
        return None
    if isinstance(v, (dt.datetime, pd.Timestamp)):
        return pd.Timestamp(v).normalize()
    if isinstance(v, dt.date):
        return pd.Timestamp(v)
    s = str(v).strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}", s):
        return pd.Timestamp(s[:10])
    try:
        return pd.to_datetime(s, dayfirst=True).normalize()
    except Exception:
        return None


# ════════════════════════════ 1. LECTURA ════════════════════════════
def _leer_tabla_cruda(nombre, data):
    """Devuelve lista de DataFrames sin encabezado (una por hoja)."""
    low = nombre.lower()
    if low.endswith(".csv") or low.endswith(".txt"):
        for enc in ("utf-8-sig", "latin-1"):
            try:
                return [pd.read_csv(io.BytesIO(data), header=None, dtype=str, encoding=enc, sep=None, engine="python")]
            except Exception:
                pass
        raise ValueError(f"No pude leer CSV {nombre}")
    head = data[:512].lstrip().lower()
    if head.startswith(b"<"):                        # .xls que en realidad es HTML/XML
        return pd.read_html(io.BytesIO(data), header=None)
    eng = "xlrd" if data[:4] == b"\xd0\xcf\x11\xe0" else "openpyxl"
    xl = pd.read_excel(io.BytesIO(data), header=None, sheet_name=None, engine=eng)
    return list(xl.values())


def _fila_header(df, claves, max_filas=40):
    for i in range(min(max_filas, len(df))):
        fila = {_n(x) for x in df.iloc[i].tolist() if pd.notna(x)}
        if all(any(c in f for f in fila) for c in claves):
            return i
    return None


def _col(df, hrow, *nombres, datos_desde=None):
    """Ubica la columna por nombre de encabezado; si los datos están corridos ±1 elige la más poblada."""
    hdr = [_n(x) if pd.notna(x) else "" for x in df.iloc[hrow].tolist()]
    for nom in nombres:
        nom = _n(nom)
        for j, h in enumerate(hdr):
            if h == nom or (len(nom) > 4 and h.startswith(nom)):
                body = df.iloc[(datos_desde or hrow + 1):]
                best = max([c for c in (j, j + 1, j - 1) if 0 <= c < df.shape[1] and (c == j or hdr[c] == "")],
                           key=lambda c: body.iloc[:, c].notna().sum())
                return best
    return None


def detectar_tipo(nombre, data):
    """NETVALLE | ATC | BANCO | HOJA | SAP | None (por contenido, no por nombre)."""
    low = nombre.lower()
    if low.endswith((".xlsx", ".xlsm")):
        try:
            wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
            if "_META" in wb.sheetnames:
                return "HOJA"
            if "03" in wb.sheetnames and str(wb["03"]["B8"].value).strip() == "BUKRS":
                return "SAP_PREVIO" if wb["03"]["C16"].value not in (None, "") else "SAP"
        except Exception:
            pass
    try:
        for df in _leer_tabla_cruda(nombre, data):
            if _fila_header(df, ["NUMERO FACTURA", "MONTO", "ESTADO"]) is not None:
                return "NETVALLE"
            if _fila_header(df, ["ESTAB", "IMPORTE NETO", "COMISION"]) is not None:
                return "ATC"
            if _fila_header(df, ["FECHA", "CREDITOS", "TRANSACCION"]) is not None:
                return "BANCO"
    except Exception:
        return None
    return None


def leer_netvalle(nombre, data):
    for df in _leer_tabla_cruda(nombre, data):
        h = _fila_header(df, ["NUMERO FACTURA", "MONTO", "ESTADO"])
        if h is None:
            continue
        c = {k: _col(df, h, *v) for k, v in {
            "fecha": ["FECHA"], "factura": ["NUMERO FACTURA"], "nit": ["NIT/C.I.", "NIT"],
            "razon": ["RAZON SOCIAL"], "tipo_pago": ["TIPO PAGO"], "monto": ["MONTO"],
            "cuenta": ["CUENTA"], "estado": ["ESTADO"]}.items()}
        rows = []
        total_pie = None
        for i in range(h + 1, len(df)):
            r = df.iloc[i]
            for j, v in enumerate(r.tolist()):          # total al pie del reporte
                if _n(v) == "TOTAL:":
                    total_pie = next((_num(x) for x in r.tolist()[j + 1:] if _num(x) is not None), None)
            f = _fecha(r.iloc[c["fecha"]]) if c["fecha"] is not None else None
            m = _num(r.iloc[c["monto"]])
            if f is None or m is None:
                continue
            rows.append({"fecha": f, "hora": str(r.iloc[c["fecha"]])[11:19], "factura": str(r.iloc[c["factura"]]).split(".")[0],
                         "razon": r.iloc[c["razon"]] if c["razon"] is not None else "", "monto": round(m, 2),
                         "estado": _n(r.iloc[c["estado"]]) if c["estado"] is not None else "VALIDO",
                         "cuenta": r.iloc[c["cuenta"]] if c["cuenta"] is not None else ""})
        nv = pd.DataFrame(rows)
        if nv.empty:
            raise ValueError("NETVALLE sin filas de datos.")
        return nv, total_pie
    raise ValueError(f"{nombre}: no es reporte NETVALLE.")


def leer_atc(nombre, data):
    df = _leer_tabla_cruda(nombre, data)[0]
    h = _fila_header(df, ["ESTAB", "IMPORTE NETO", "COMISION"])
    df.columns = [_n(x) for x in df.iloc[h]]
    df = df.iloc[h + 1:].copy()
    g = lambda *ks: next(c for c in df.columns if any(c.startswith(_n(k)) for k in ks))
    out = pd.DataFrame({
        "estab": df[g("NRO. ESTAB")].astype(str).str.strip(),
        "nombre": df[g("NOMBRE ESTAB")].astype(str).str.strip(),
        "estado": df[g("ESTADO")].map(_n),
        "canal": df[g("CANAL")].map(_n),
        "fecha": df[g("FECHA")].map(_fecha),
        "hora": df[g("HORA")].astype(str).str.strip(),
        "lote": df[g("LOTE")].astype(str).str.strip(),
        "comprobante": df[g("COMPROBANTE")].astype(str).str.strip(),
        "autorizacion": df[g("NRO. AUTORIZ")].astype(str).str.strip(),
        "bruto": df[g("IMPORTE")].map(_num),
        "comision": df[g("IMPORTE COMISION")].map(_num),
        "neto": df[g("IMPORTE NETO")].map(_num),
    })
    return out[out["fecha"].notna() & out["bruto"].notna()].reset_index(drop=True)


def _depositante(adic):
    s = str(adic or "")
    m = re.search(r"Nombre(?: Originante)?\s*:\s*([^;.]+?)(?:;|\.\s|$)", s)
    return m.group(1).strip().upper() if m else ""


def leer_banco(nombre, data, banco):
    for df in _leer_tabla_cruda(nombre, data):
        h = _fila_header(df, ["FECHA", "CREDITOS", "TRANSACCION"])
        if h is None:
            continue
        c = {k: _col(df, h, *v) for k, v in {
            "fecha": ["FECHA"], "hora": ["HORA"], "desc": ["DESCRIPCION"], "ref": ["REFERENCIA"],
            "cod": ["CODIGO DE TRANSACCION", "CODIGO"], "deb": ["DEBITOS"], "cred": ["CREDITOS"],
            "adic": ["ADICIONALES"]}.items()}
        rows = []
        for i in range(h + 1, len(df)):
            r = df.iloc[i]
            f = _fecha(r.iloc[c["fecha"]])
            if f is None:
                continue
            g = lambda k: (r.iloc[c[k]] if c[k] is not None and pd.notna(r.iloc[c[k]]) else "")
            rows.append({"banco": banco, "fecha": f, "hora": str(g("hora")), "descripcion": str(g("desc")).strip(),
                         "referencia": str(g("ref")).strip(), "codigo": str(g("cod")).strip(),
                         "debito": _num(g("deb")), "credito": _num(g("cred")),
                         "adicionales": str(g("adic")).strip(), "archivo": nombre})
        b = pd.DataFrame(rows)
        b["depositante"] = b["adicionales"].map(_depositante)
        return b
    raise ValueError(f"{nombre}: no es extracto bancario.")


def etiqueta_banco(nombre):
    n = _n(nombre)
    return "BNB CLINICA" if "CLINIC" in n else "BNB GENERAL"


def unificar_bancos(lista):
    """Une extractos y elimina el MISMO movimiento repetido (banco + código de transacción)."""
    b = pd.concat(lista, ignore_index=True)
    b["credito"] = b["credito"].round(2)
    sin_cod = b["codigo"].eq("")
    b.loc[sin_cod, "codigo"] = ("SC-" + b.loc[sin_cod, "fecha"].dt.strftime("%Y%m%d") + "-" + b.loc[sin_cod, "hora"]
                                + "-" + b.loc[sin_cod, "credito"].astype(str))
    n0 = len(b)
    b = b.drop_duplicates(["banco", "codigo"]).reset_index(drop=True)
    b["uid"] = b["banco"] + "|" + b["codigo"]
    return b, n0 - len(b)


# ════════════════════════════ 2. REGLAS DE NEGOCIO ════════════════════════════
def construir_cierres(nv, atc, estab):
    alertas = []
    per = nv["fecha"].dt.to_period("M").mode()[0]
    anul = nv[nv["estado"].str.contains("ANUL")]
    inc = nv[nv["estado"].str.contains("INCOMPLET")]
    v = nv[~nv["estado"].str.contains("ANUL")]
    if len(anul):
        alertas.append(f"NETVALLE: {len(anul)} factura(s) anulada(s) excluida(s) por Bs {anul.monto.sum():,.2f}.")
    for _, r in inc.iterrows():
        alertas.append(f"NETVALLE: factura {r.factura} ({r.fecha:%d/%m}) en estado INCOMPLETO por Bs {r.monto:,.2f}: "
                       f"INCLUIDA en el total; validar suficiencia con el depósito del día.")
    fuera = v[v["fecha"].dt.to_period("M") != per]
    if len(fuera):
        alertas.append(f"NETVALLE: {len(fuera)} fila(s) fuera del período {per} excluidas.")
        v = v[v["fecha"].dt.to_period("M") == per]

    a = atc[atc["estab"] == estab].copy()
    otros = atc[atc["estab"] != estab]
    if len(otros):
        alertas.append(f"ATC: {len(otros)} transacciones de otros establecimientos excluidas.")
    malas = a[a["estado"].str.contains("ANUL|REVERS|RECHAZ")]
    if len(malas):
        alertas.append(f"ATC: {len(malas)} transacciones anuladas/reversadas excluidas.")
        a = a.drop(malas.index)
    fa = a[a["fecha"].dt.to_period("M") != per]
    if len(fa):
        alertas.append(f"ATC: {len(fa)} transacciones fuera del período excluidas.")
        a = a[a["fecha"].dt.to_period("M") == per]
    a["qr"] = a["canal"].str.contains("QR")

    g = v.groupby("fecha").agg(netvalle=("monto", "sum"), facturas=("monto", "size"))
    gi = inc.groupby("fecha")["monto"].sum().rename("incompletas")
    ga = a.groupby("fecha").agg(atc_bruto=("bruto", "sum"), comision=("comision", "sum"), atc_neto=("neto", "sum"),
                                n_atc=("bruto", "size"))
    gq = a[a.qr].groupby("fecha")["bruto"].sum().rename("atc_qr")
    gp = a[~a.qr].groupby("fecha")["bruto"].sum().rename("atc_pos")
    c = pd.concat([g, gi, ga, gq, gp], axis=1).fillna(0).sort_index()
    c.index.name = "fecha"
    for k in ["netvalle", "incompletas", "atc_bruto", "comision", "atc_neto", "atc_qr", "atc_pos"]:
        c[k] = c[k].round(2)
    c["efectivo"] = (c["netvalle"] - c["atc_bruto"]).round(2)       # REGLA C: con BRUTO, nunca neto
    return c, per, alertas


def alertas_dia(c, per, corte=None):
    alertas = []
    for f, r in c.iterrows():
        if abs(r.atc_bruto - r.comision - r.atc_neto) > 0.01:
            alertas.append(f"ATC {f:%d/%m}: bruto − comisión ≠ neto.")
        if r.efectivo < 0:
            alertas.append(f"{f:%d/%m}: ATC bruto ({r.atc_bruto:,.2f}) MAYOR que NETVALLE ({r.netvalle:,.2f}) → "
                           f"efectivo negativo {r.efectivo:,.2f}. Inconsistencia: no se compensa.")
        if r.netvalle == 0 and r.atc_bruto > 0:
            alertas.append(f"{f:%d/%m}: hay ATC sin facturación NETVALLE.")
    ultimo = c.index.max()
    fin_mes = per.to_timestamp(how="end").normalize()
    if corte is None and ultimo < fin_mes:
        alertas.append(f"NETVALLE llega hasta {ultimo:%d/%m/%Y}; el mes termina {fin_mes:%d/%m/%Y}. "
                       f"Confirmar que no hubo cierres posteriores.")
    return alertas


def construir_items(c):
    items = []
    for f, r in c.iterrows():
        if r.atc_neto > 0:
            items.append({"key": f"{f:%Y-%m-%d}|ATC", "fecha": f, "modalidad": "ATC (QR+POS)",
                          "esperado": round(r.atc_neto, 2), "bruto": r.atc_bruto, "comision": r.comision,
                          "nota": f"Bruto {r.atc_bruto:,.2f} (QR {r.atc_qr:,.2f} / POS {r.atc_pos:,.2f}) − comisión {r.comision:,.2f}"})
        if abs(r.efectivo) > 0.004:
            items.append({"key": f"{f:%Y-%m-%d}|EFECTIVO", "fecha": f, "modalidad": "EFECTIVO",
                          "esperado": round(r.efectivo, 2), "bruto": r.efectivo, "comision": 0.0,
                          "nota": f"NETVALLE {r.netvalle:,.2f} − ATC bruto {r.atc_bruto:,.2f}"})
    return items


# ════════════════════════════ 3. MOTOR DE CONCILIACIÓN ════════════════════════════
def _es_efectivo(row):
    d = _n(row["descripcion"])
    return "DEPOSITO" in d or ("EFECTIVO" in d and "DEBITO" not in d)


def _es_atc(row):
    return "A.T.C" in str(row["adicionales"]).upper() or _n(row["descripcion"]) == "ABONO CTA POR WEB"


def asignaciones_previas(data):
    """Asignaciones (nº de operación) ya contabilizadas en un asiento SAP anterior (hoja '03', col R desde fila 16)."""
    ws = openpyxl.load_workbook(io.BytesIO(data), data_only=True)["03"]
    out = {}
    for r in range(16, ws.max_row + 1):
        a, imp, gl = ws[f"R{r}"].value, ws[f"E{r}"].value, ws[f"D{r}"].value
        if a and imp:                                   # solo líneas DEBE (la contrapartida va en HABER)
            out[str(a).strip().upper()] = f"{gl} · {imp:,.2f}"
    return out


def conciliar(items, bancos, decisiones, cfg=CFG, excluir=None):
    alertas = []
    cr = bancos[bancos["credito"].notna() & (bancos["credito"] > 0)].copy()
    if excluir:
        ya = cr[cr["codigo"].str.upper().isin(excluir)]
        for _, x in ya.iterrows():
            alertas.append(f"Excluido (ya contabilizado en asiento anterior): {x['banco']} {x['fecha']:%d/%m} op {x['codigo']} "
                           f"Bs {x['credito']:,.2f} → {excluir[x['codigo'].upper()]}")
        cr = cr.drop(ya.index)
    cobertura = bancos.groupby("banco")["fecha"].agg(["min", "max"])
    cob_fin = cobertura["max"].min()
    used = {}                         # uid -> key
    res = {it["key"]: dict(it, estado=None, banco="", fecha_abono=None, asignacion="", monto_banco=None, referencia="",
                           glosa="", obs="", candidatos=[], sugerencia=None, uid=None) for it in items}

    def asignar(r, row, estado, obs=""):
        r.update(estado=estado, banco=row["banco"], fecha_abono=row["fecha"], asignacion=row["codigo"],
                 referencia=str(row["referencia"] or ""),
                 monto_banco=float(row["credito"]), glosa=(row["descripcion"] + " | " + row["adicionales"])[:250],
                 uid=row["uid"], obs=obs)
        used[row["uid"]] = r["key"]

    # 3.1 Decisiones manuales (prioridad absoluta, nunca se sobrescriben)
    for key, d in decisiones.items():
        if key not in res:
            alertas.append(f"Decisión manual para {key} no corresponde a ningún cierre del período: ignorada.")
            continue
        r = res[key]
        op = str(d.get("op") or "").strip()
        if not op:
            alertas.append(f"{key}: Confirmar=SI sin Nº de operación/asignación. No aplicada.")
            continue
        m = cr[cr["codigo"].str.upper() == op.upper()]
        if d.get("banco"):
            m2 = m[m["banco"].map(_n) == _n(d["banco"])]
            m = m2 if len(m2) else m
        if len(m) > 1:
            alertas.append(f"{key}: la operación {op} existe en más de un banco; indique el Banco. No aplicada.")
            continue
        if len(m) == 1:
            row = m.iloc[0]
            imp = d.get("importe")
            if imp is not None and abs(imp - row["credito"]) > 0.005:
                alertas.append(f"CONFLICTO {key}: importe confirmado {imp:,.2f} ≠ extracto {row['credito']:,.2f} "
                               f"para op {op}. No aplicada (corrija la hoja).")
                continue
            if row["uid"] in used:
                alertas.append(f"CONFLICTO {key}: la op {op} ya fue confirmada para {used[row['uid']]}. No aplicada.")
                continue
            asignar(r, row, MANUAL, d.get("glosa") or "")
        else:
            if d.get("importe") is None or d.get("fecha") is None or not d.get("banco"):
                alertas.append(f"{key}: op {op} no está en los extractos; para confirmarla complete Banco, Fecha e Importe.")
                continue
            r.update(estado=MANUAL, banco=_n(d["banco"]), fecha_abono=d["fecha"], asignacion=op,
                     monto_banco=float(d["importe"]), glosa="FUERA DE EXTRACTO", uid=f"EXT|{op}",
                     obs="Confirmado con respaldo fuera de los extractos. " + (d.get("glosa") or ""))
            if r["uid"] in used:
                alertas.append(f"CONFLICTO {key}: op externa {op} ya usada por {used[r['uid']]}. No aplicada.")
                r.update(estado=None, banco="", fecha_abono=None, asignacion="", monto_banco=None, uid=None)
                continue
            used[r["uid"]] = key

    # 3.2 Coincidencia exacta en ventana
    def plazo(r):
        return cfg["PLAZO_ATC_DIAS"] if r["modalidad"].startswith("ATC") else cfg["PLAZO_EFECTIVO_DIAS"]

    pend = [r for r in res.values() if r["estado"] is None and r["esperado"] > 0]
    cands = {}
    for r in pend:
        fin = r["fecha"] + pd.Timedelta(days=plazo(r))
        m = cr[(cr["credito"] == r["esperado"]) & (cr["fecha"] >= r["fecha"]) & (cr["fecha"] <= fin)
               & ~cr["uid"].isin(used)]
        cands[r["key"]] = m
    cuenta_uid = Counter(u for m in cands.values() for u in m["uid"])
    for r in pend:
        m = cands[r["key"]]
        if len(m) == 1 and cuenta_uid[m.iloc[0]["uid"]] == 1:
            asignar(r, m.iloc[0], AUTO)

    # depositantes habituales aprendidos de los depósitos de efectivo conciliados (no fijados en código)
    dep_auto = Counter(map(tuple, cr.set_index("uid").loc[[r["uid"] for r in res.values() if r["estado"] == AUTO
                                                           and r["modalidad"] == "EFECTIVO"], ["banco", "depositante"]].values))
    habituales = {k for k, n in dep_auto.items() if k[1] and n >= 3}       # (banco, depositante)
    es_hab = lambda df: pd.Series([(b, d) in habituales for b, d in zip(df["banco"], df["depositante"])], index=df.index, dtype=bool)

    def fila_cand(row, nota=""):
        return {"banco": row["banco"], "fecha": row["fecha"], "op": row["codigo"], "importe": float(row["credito"]),
                "depositante": row["depositante"], "glosa": (row["descripcion"] + " | " + row["adicionales"])[:160],
                "nota": nota, "uid": row["uid"]}

    # 3.3 Resto: múltiples / pendiente de extracto / diferencia / observado
    for r in res.values():
        if r["estado"] is not None:
            continue
        fin = r["fecha"] + pd.Timedelta(days=plazo(r))
        libres = cr[~cr["uid"].isin(used)]
        tipo = libres.apply(_es_atc if r["modalidad"].startswith("ATC") else _es_efectivo, axis=1) if len(libres) else []
        if r["esperado"] <= 0:
            r["estado"] = OBS
            r["obs"] = "EFECTIVO NEGATIVO (ATC bruto > NETVALLE). Investigar: no se compensa automáticamente."
            ven = libres[tipo & (libres["fecha"] >= r["fecha"]) & (libres["fecha"] <= fin)]
            if habituales and len(ven):
                ven = ven[es_hab(ven)]
            r["candidatos"] = [fila_cand(x, "depósito sin asignar en ventana") for _, x in ven.iterrows()]
            continue
        m = cands.get(r["key"], pd.DataFrame())
        m = m[~m["uid"].isin(used)] if len(m) else m
        if len(m) >= 1:
            r["estado"] = OBS
            r["candidatos"] = [fila_cand(x, "importe exacto") for _, x in m.iterrows()]
            compartido = any(cuenta_uid[u] > 1 for u in m["uid"])
            r["obs"] = (f"{len(m)} movimiento(s) con importe exacto" + (" (alguno compite con otro cierre)" if compartido else "")
                        + ": confirmar manualmente.")
            pref = [c for c in r["candidatos"] if ((c["banco"], c["depositante"]) in habituales if r["modalidad"] == "EFECTIVO"
                                                   else "A.T.C" in c["glosa"].upper() or "WEB" in c["glosa"].upper())]
            if r["modalidad"] == "EFECTIVO":
                pref = [c for c in pref if "DEPOSITO" in _n(c["glosa"])] or pref
            if len(pref) == 1 and len(m) > 1:
                r["sugerencia"] = pref[0]
                r["obs"] += f" Sugerido: {pref[0]['op']} ({pref[0]['banco']} {pref[0]['fecha']:%d/%m}, {pref[0]['depositante'] or 's/d'}) – confianza alta."
            continue
        if fin > cob_fin:
            r["estado"] = PEND
            r["obs"] = (f"Ventana hasta {fin:%d/%m/%Y}; los extractos cubren hasta {cob_fin:%d/%m/%Y}. "
                        f"Cargar extracto posterior o confirmar manualmente.")
            continue
        fuera = cr[(cr["credito"] == r["esperado"]) & (cr["fecha"] > fin) & ~cr["uid"].isin(used)]
        if len(fuera):
            r["estado"] = OBS
            r["candidatos"] = [fila_cand(x, "importe exacto FUERA de ventana") for _, x in fuera.iterrows()]
            r["obs"] = "Importe exacto solo fuera de la ventana de días: confirmar manualmente."
            continue
        tol = r["esperado"] * cfg["TOLERANCIA_DIF_PCT"]
        ap = libres[tipo & (libres["fecha"] >= r["fecha"]) & (libres["fecha"] <= fin)
                    & ((libres["credito"] - r["esperado"]).abs() <= tol)].copy()
        if r["modalidad"] == "EFECTIVO" and habituales and len(ap) and es_hab(ap).any():
            ap = ap[es_hab(ap)]
        if len(ap):
            ap["d"] = (ap["credito"] - r["esperado"]).abs()
            ap = ap.sort_values("d").head(3)
            r["estado"] = DIFI
            r["candidatos"] = [fila_cand(x, f"dif {x['credito'] - r['esperado']:+,.2f}") for _, x in ap.iterrows()]
            r["sugerencia"] = r["candidatos"][0] if len(ap) == 1 else None
            r["obs"] = (f"Sin importe exacto. Movimiento cercano: {ap.iloc[0]['codigo']} por {ap.iloc[0]['credito']:,.2f} "
                        f"(dif {ap.iloc[0]['credito'] - r['esperado']:+,.2f}). Confirmar o justificar.")
            continue
        r["estado"] = OBS
        r["obs"] = "Sin depósito identificado en los extractos dentro de la ventana."

    # depósitos de efectivo de depositantes habituales que quedaron sin asignar (referencia)
    libres = cr[~cr["uid"].isin(used)]
    sin_asig = libres[libres.apply(_es_efectivo, axis=1) & es_hab(libres)] if habituales and len(libres) else libres.iloc[0:0]
    return list(res.values()), alertas, cobertura, sin_asig, habituales


# ════════════════════════════ 4. RESUMEN / CONTROLES ════════════════════════════
def resumen(cierres, items, per, alertas_total, nv_total_pie):
    tot = {
        "netvalle": round(cierres["netvalle"].sum(), 2), "atc_bruto": round(cierres["atc_bruto"].sum(), 2),
        "comision": round(cierres["comision"].sum(), 2), "atc_neto": round(cierres["atc_neto"].sum(), 2),
        "efectivo": round(cierres["efectivo"].sum(), 2), "incompletas": round(cierres["incompletas"].sum(), 2),
    }
    conc = sum((r["bruto"] if r["modalidad"].startswith("ATC") else r["esperado"]) for r in items if r["estado"] in RESUELTOS)
    dif = sum((r["monto_banco"] - r["esperado"]) for r in items if r["estado"] in RESUELTOS)
    nores = [(r["bruto"] if r["modalidad"].startswith("ATC") else r["esperado"]) for r in items if r["estado"] not in RESUELTOS]
    tot["conciliado"] = round(conc, 2)
    tot["pendiente"] = round(sum(x for x in nores if x > 0), 2)
    tot["inconsistencia"] = round(sum(x for x in nores if x < 0), 2)       # efectivo negativo sin resolver
    tot["diferencias"] = round(dif, 2)
    tot["observadas"] = sum(r["estado"] not in RESUELTOS for r in items)
    tot["estados"] = Counter(r["estado"] for r in items)
    tot["pie_netvalle"] = nv_total_pie
    if nv_total_pie is not None and abs(nv_total_pie - tot["netvalle"]) > 0.01:
        alertas_total.append(f"CONTROL: total pie NETVALLE {nv_total_pie:,.2f} ≠ suma no anulada {tot['netvalle']:,.2f}.")
    tot["estado_general"] = ("CONCILIADO – LISTO PARA SAP" if tot["observadas"] == 0 and abs(dif) < 0.01
                             else "CON PENDIENTES – REVISAR" if tot["observadas"] else "CONCILIADO CON DIFERENCIAS")
    return tot


def _bs(x):
    return f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _bs_signo(x):
    return ("+" if x >= 0 else "-") + _bs(abs(x))


def cuadre(items, netvalle):
    """Cuadre explicado: NETVALLE = ATC neto + comisión ATC + efectivo, contra lo encontrado en banco."""
    ok = lambda r: r["estado"] in RESUELTOS
    atc = [r for r in items if r["modalidad"].startswith("ATC")]
    ef = [r for r in items if r["modalidad"] == "EFECTIVO"]
    def fila(concepto, esp, ban):
        return {"concepto": concepto, "esperado": round(esp, 2), "banco": round(ban, 2), "diferencia": round(ban - esp, 2)}
    filas = [
        fila("ATC neto (lo que ATC abona al banco)", sum(r["esperado"] for r in atc), sum(r["monto_banco"] for r in atc if ok(r))),
        fila("Comisión ATC (la descuenta ATC)", sum(r["comision"] for r in atc), sum(r["comision"] for r in atc if ok(r))),
        fila("Efectivo (NETVALLE − ATC bruto)", sum(r["esperado"] for r in ef), sum(r["monto_banco"] for r in ef if ok(r))),
    ]
    total = fila("TOTAL NETVALLE", netvalle, sum(f["banco"] for f in filas))
    problemas = []
    for r in sorted(items, key=lambda x: (x["fecha"], x["modalidad"])):
        if not ok(r):
            if r["esperado"] < 0:
                motivo = "ATC cobró más que lo facturado en NETVALLE ese día."
            elif r["estado"] == PEND:
                motivo = "El extracto todavía no llega a la fecha del depósito."
            elif r["estado"] == DIFI and r["candidatos"]:
                c = r["candidatos"][0]
                motivo = (f"No hay depósito por ese importe. El más cercano: {c['banco']} {c['fecha']:%d/%m} "
                          f"op {c['op']} por {_bs(c['importe'])} (dif {_bs_signo(c['importe'] - r['esperado'])}).")
            elif r["candidatos"]:
                motivo = f"Hay {len(r['candidatos'])} depósitos posibles por el mismo importe: elija uno."
            else:
                motivo = "No se encontró el depósito en los extractos."
            problemas.append({"fecha": r["fecha"], "modalidad": r["modalidad"], "esperado": r["esperado"],
                              "banco": None, "diferencia": round(-r["esperado"], 2), "motivo": motivo, "accion": True})
        elif abs(r["monto_banco"] - r["esperado"]) >= 0.01:
            problemas.append({"fecha": r["fecha"], "modalidad": r["modalidad"], "esperado": r["esperado"],
                              "banco": r["monto_banco"], "diferencia": round(r["monto_banco"] - r["esperado"], 2),
                              "motivo": f"Confirmado manualmente con diferencia (op {r['asignacion']}).", "accion": False})
    cuadra = not problemas and abs(total["diferencia"]) < 0.01
    return {"filas": filas, "total": total, "problemas": problemas, "cuadra": cuadra}


# ════════════════════════════ 5. EXCEL ════════════════════════════
AZUL, BLANCO = "1F4E78", "FFFFFF"
F_OK, F_PEND, F_ROJO, F_EDIT, F_GRIS = "C6EFCE", "FFEB9C", "FFC7CE", "DDEBF7", "F2F2F2"
NUM = '#,##0.00;[Red]-#,##0.00'
_thin = Side(style="thin", color="BFBFBF")
BORDE = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def _fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def _hdr(ws, row, cols, start=1):
    for j, t in enumerate(cols, start):
        c = ws.cell(row, j, t)
        c.font, c.fill = Font(bold=True, color=BLANCO), _fill(AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDE
    ws.row_dimensions[row].height = 30


def _anchos(ws, d):
    for k, w in d.items():
        ws.column_dimensions[k].width = w


def _color_estado(estado, dif=0.0, umbral=10.0):
    if estado == REGUL:
        return F_GRIS
    if estado == AUTO or (estado == MANUAL and abs(dif or 0) < 0.01):
        return F_OK
    if estado == MANUAL:
        return F_ROJO if abs(dif) >= umbral else F_PEND
    if estado == DIFI:
        return F_ROJO
    return F_PEND


def exportar_hoja(path, ctx):
    per, cierres, items, tot = ctx["per"], ctx["cierres"], ctx["items"], ctx["tot"]
    wb = openpyxl.Workbook()
    # ── RESUMEN
    ws = wb.active
    ws.title = "RESUMEN"
    ws.sheet_view.showGridLines = False
    corte = ctx.get("corte")
    ws["A1"] = (f"CLÍNICA UNIVALLE · CONCILIACIÓN {MESES[per.month - 1]} {per.year}"
                + (f" · CORTE AL {corte:%d/%m/%Y}" if corte is not None else ""))
    ws["A1"].font = Font(bold=True, size=14, color=AZUL)
    ws["A2"] = f"Generado {dt.datetime.now():%d/%m/%Y %H:%M} · QuickClínica v{VERSION}"
    ws["A2"].font = Font(italic=True, color="7F7F7F")
    cq = tot["cuadre"]
    ws["A3"] = f"Cruce del {tot['desde']:%d/%m/%Y} al {tot['hasta']:%d/%m/%Y}"
    ws["A3"].font = Font(bold=True)
    _hdr(ws, 4, ["Concepto", "Esperado Bs", "En banco Bs", "Diferencia Bs"])
    i = 4
    for f in cq["filas"] + [cq["total"]]:
        i += 1
        for j, v in enumerate([f["concepto"], f["esperado"], f["banco"], f["diferencia"]], 1):
            c = ws.cell(i, j, v)
            c.border = BORDE
            if j > 1:
                c.number_format = NUM
            if f is cq["total"]:
                c.font = Font(bold=True)
        ws.cell(i, 4).fill = _fill(F_OK if abs(f["diferencia"]) < 0.01 else F_ROJO)
    i += 2
    c = ws.cell(i, 1, "✔ CUADRA" if cq["cuadra"] else f"✘ NO CUADRA · diferencia Bs {cq['total']['diferencia']:,.2f}")
    c.font = Font(bold=True, size=13, color="2E7D4F" if cq["cuadra"] else "C00000")
    if cq["problemas"]:
        i += 1
        _hdr(ws, i, ["Qué no cuadra", "Esperado Bs", "En banco Bs", "Diferencia Bs"])
        for pbl in cq["problemas"]:
            i += 1
            vals = [f"{pbl['fecha']:%d/%m} {pbl['modalidad']}: {pbl['motivo']}", pbl["esperado"], pbl["banco"], pbl["diferencia"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, v)
                c.border = BORDE
                if j > 1:
                    c.number_format = NUM
            ws.cell(i, 4).fill = _fill(F_ROJO)
    i += 2
    ws.cell(i, 1, "Partidas por estado").font = Font(bold=True, color=AZUL)
    for e in (AUTO, MANUAL, DIFI, OBS, PEND):
        i += 1
        ws.cell(i, 1, e)
        ws.cell(i, 2, tot["estados"].get(e, 0)).fill = _fill(_color_estado(e))
    i += 2
    ws.cell(i, 1, "Cobertura de extractos").font = Font(bold=True, color=AZUL)
    for b, r in ctx["cobertura"].iterrows():
        i += 1
        ws.cell(i, 1, b)
        ws.cell(i, 2, f"{r['min']:%d/%m/%Y} – {r['max']:%d/%m/%Y}")
    i += 2
    ws.cell(i, 1, "Alertas y controles").font = Font(bold=True, color=AZUL)
    for a in ctx["alertas"]:
        i += 1
        c = ws.cell(i, 1, "• " + a)
        c.alignment = Alignment(wrap_text=False)
        if "CONFLICTO" in a or "negativo" in a:
            c.font = Font(color="C00000", bold=True)
    # tabla diaria a la derecha
    cols = ["Fecha", "NETVALLE", "ATC bruto", "Comisión", "ATC neto", "Efectivo", "Estado ATC", "Estado efectivo"]
    _hdr(ws, 4, cols, start=6)
    est = {r["key"]: r["estado"] for r in items + ctx.get("regul", [])}
    cierres = cierres[cierres.index <= tot["hasta"]]
    for k, (f, r) in enumerate(cierres.iterrows(), 5):
        vals = [f.to_pydatetime(), r.netvalle, r.atc_bruto, r.comision, r.atc_neto, r.efectivo,
                est.get(f"{f:%Y-%m-%d}|ATC", "—"), est.get(f"{f:%Y-%m-%d}|EFECTIVO", "—")]
        for j, v in enumerate(vals, 6):
            c = ws.cell(k, j, v)
            c.border = BORDE
            c.number_format = "dd/mm/yyyy" if j == 6 else NUM
            if j >= 12 and v != "—":
                c.fill = _fill(_color_estado(v))
            if j == 11 and v < 0:
                c.fill = _fill(F_ROJO)
    k += 1
    ws.cell(k, 6, "TOTAL").font = Font(bold=True)
    for j, col in enumerate(["netvalle", "atc_bruto", "comision", "atc_neto", "efectivo"], 7):
        c = ws.cell(k, j, round(cierres[col].sum(), 2))
        c.font, c.number_format, c.border = Font(bold=True), NUM, BORDE
    _anchos(ws, {"A": 70, "B": 15, "C": 15, "D": 15, "E": 3, "F": 12, "G": 13, "H": 13, "I": 11, "J": 13, "K": 13, "L": 24, "M": 24})
    ws.freeze_panes = "A5"

    # ── CONCILIACIÓN
    ws = wb.create_sheet("CONCILIACIÓN")
    cols = ["Fecha cierre", "Modalidad", "Monto esperado", "Banco", "Fecha abono", "Asignación", "Monto banco",
            "Diferencia", "Estado", "Glosa", "Observación"]
    _hdr(ws, 1, cols)
    for i, r in enumerate(sorted(items, key=lambda x: (x["fecha"], x["modalidad"])), 2):
        dif = round(r["monto_banco"] - r["esperado"], 2) if r["monto_banco"] is not None else None
        vals = [r["fecha"].to_pydatetime(), r["modalidad"], r["esperado"], r["banco"],
                r["fecha_abono"].to_pydatetime() if r["fecha_abono"] is not None else None, r["asignacion"],
                r["monto_banco"], dif, r["estado"], r["glosa"], (r["obs"] + " · " if r["obs"] else "") + r["nota"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = BORDE
            if j in (1, 5):
                c.number_format = "dd/mm/yyyy"
            if j in (3, 7, 8):
                c.number_format = NUM
        ws.cell(i, 9).fill = _fill(_color_estado(r["estado"], dif or 0, ctx["cfg"]["UMBRAL_DIF_ROJA"]))
        if dif is not None and abs(dif) >= ctx["cfg"]["UMBRAL_DIF_ROJA"]:
            ws.cell(i, 8).fill = _fill(F_ROJO)
        if r["esperado"] < 0:
            ws.cell(i, 3).fill = _fill(F_ROJO)
    ws.auto_filter.ref = f"A1:K{max(2, len(items) + 1)}"
    ws.freeze_panes = "C2"
    _anchos(ws, {"A": 12, "B": 14, "C": 14, "D": 13, "E": 12, "F": 14, "G": 13, "H": 12, "I": 26, "J": 55, "K": 80})

    # ── REVISIÓN MANUAL
    ws = wb.create_sheet("REVISIÓN MANUAL")
    ws["B1"] = ("Complete las celdas AZULES y escriba SI en 'Confirmar'. Puede confirmar aunque no haya candidato, "
                "sea de otro mes o con importe distinto (la diferencia queda visible).")
    ws["B1"].font = Font(italic=True, color=AZUL)
    cols = ["Clave", "Fecha cierre", "Modalidad", "Monto esperado", "Estado", "Motivo / acción",
            "Cand. banco", "Cand. fecha", "Cand. Nº op", "Cand. importe", "Cand. depositante", "Cand. glosa",
            "▶ Banco", "▶ Nº operación / asignación", "▶ Fecha bancaria", "▶ Importe confirmado",
            "▶ Glosa / observación", "▶ Confirmar (SI/NO)", "Diferencia"]
    _hdr(ws, 3, cols)
    for j in range(13, 19):
        ws.cell(3, j).fill = _fill("2E75B6")
    dv = DataValidation(type="list", formula1='"SI,NO"', allow_blank=True)
    bancos_lista = sorted(set(ctx["bancos"]["banco"]) | set(ctx["cfg"]["CUENTAS_BANCO"]))
    dvb = DataValidation(type="list", formula1='"' + ",".join(bancos_lista) + '"', allow_blank=True, showErrorMessage=False)
    ws.add_data_validation(dv)
    ws.add_data_validation(dvb)
    fila = 4
    revisar = [r for r in items if r["estado"] not in RESUELTOS]
    manuales = [r for r in items if r["estado"] == MANUAL]

    def escribir_item(r, confirmado=False):
        nonlocal fila
        cands = r["candidatos"] or [None]
        base = fila
        for n, cnd in enumerate(cands):
            if n == 0:
                vals = [r["key"], r["fecha"].to_pydatetime(), r["modalidad"], r["esperado"], r["estado"], r["obs"]]
                for j, v in enumerate(vals, 1):
                    c = ws.cell(fila, j, v)
                    c.border = BORDE
                ws.cell(fila, 2).number_format = "dd/mm/yyyy"
                ws.cell(fila, 4).number_format = NUM
                ws.cell(fila, 5).fill = _fill(_color_estado(r["estado"]))
                sug = r["sugerencia"]
                if confirmado:
                    pre = [r["banco"], r["asignacion"], r["fecha_abono"].to_pydatetime() if r["fecha_abono"] is not None else None,
                           r["monto_banco"], r["obs"], "SI"]
                elif r["key"] in ctx["decisiones"]:          # decisión del usuario NO aplicada: se conserva tal cual
                    d = ctx["decisiones"][r["key"]]
                    pre = [d.get("banco"), d.get("op"), d["fecha"].to_pydatetime() if d.get("fecha") is not None else None,
                           d.get("importe"), d.get("glosa"), "SI"]
                    ws.cell(fila, 6, "⚠ DECISIÓN NO APLICADA (ver alertas en RESUMEN). " + (r["obs"] or "")).font = Font(color="C00000", bold=True)
                elif sug:
                    pre = [sug["banco"], sug["op"], sug["fecha"].to_pydatetime(), sug["importe"], "", None]
                else:
                    pre = [None] * 6
                for j, v in enumerate(pre, 13):
                    c = ws.cell(fila, j, v)
                    c.fill, c.border = _fill(F_EDIT), BORDE
                ws.cell(fila, 15).number_format = "dd/mm/yyyy"
                ws.cell(fila, 16).number_format = NUM
                dv.add(ws.cell(fila, 18))
                dvb.add(ws.cell(fila, 13))
                c = ws.cell(fila, 19, f'=IF(P{fila}="","",ROUND(P{fila}-D{fila},2))')
                c.number_format, c.border = NUM, BORDE
            else:
                ws.cell(fila, 6, "   ↳ otro candidato").font = Font(italic=True, color="7F7F7F")
            if cnd:
                for j, v in enumerate([cnd["banco"], cnd["fecha"].to_pydatetime(), cnd["op"], cnd["importe"],
                                       cnd["depositante"], (cnd["nota"] + " · " if cnd["nota"] else "") + cnd["glosa"]], 7):
                    c = ws.cell(fila, j, v)
                    c.fill, c.border = _fill(F_GRIS), BORDE
                ws.cell(fila, 8).number_format = "dd/mm/yyyy"
                ws.cell(fila, 10).number_format = NUM
            fila += 1
        return base

    for r in sorted(revisar, key=lambda x: (x["fecha"], x["modalidad"])):
        escribir_item(r)
    if manuales:
        fila += 1
        ws.cell(fila, 2, "YA CONFIRMADOS MANUALMENTE (cambie a NO para revocar)").font = Font(bold=True, color=AZUL)
        fila += 1
        for r in sorted(manuales, key=lambda x: (x["fecha"], x["modalidad"])):
            escribir_item(r, confirmado=True)
    if len(ctx["sin_asignar"]):
        fila += 1
        ws.cell(fila, 2, "REFERENCIA · depósitos de efectivo de depositantes habituales SIN asignar a ningún cierre").font = Font(bold=True, color=AZUL)
        fila += 1
        for _, x in ctx["sin_asignar"].iterrows():
            for j, v in enumerate([x["banco"], x["fecha"].to_pydatetime(), x["codigo"], x["credito"], x["depositante"],
                                   x["descripcion"]], 7):
                c = ws.cell(fila, j, v)
                c.fill, c.border = _fill(F_GRIS), BORDE
            ws.cell(fila, 8).number_format = "dd/mm/yyyy"
            ws.cell(fila, 10).number_format = NUM
            fila += 1
    if not revisar:
        ws.cell(4, 2, "Sin partidas pendientes de revisión.").font = Font(bold=True, color="00B050")
    ws.column_dimensions["A"].hidden = True
    ws.auto_filter.ref = f"A3:S{max(4, fila - 1)}"
    ws.freeze_panes = "D4"
    _anchos(ws, {"B": 12, "C": 13, "D": 13, "E": 24, "F": 60, "G": 13, "H": 11, "I": 13, "J": 12, "K": 24, "L": 45,
                 "M": 14, "N": 18, "O": 13, "P": 14, "Q": 30, "R": 12, "S": 12})

    # ── Hojas ocultas: datos para reprocesar en ETAPA 2 sin volver a subir fuentes
    def oculta(nombre, df):
        w = wb.create_sheet(nombre)
        w.append(list(df.columns))
        for row in df.itertuples(index=False):
            w.append([(v.to_pydatetime() if isinstance(v, pd.Timestamp) else v) for v in row])
        w.sheet_state = "hidden"
    oculta("_CIERRES", ctx["cierres"].reset_index())
    oculta("_BANCO", ctx["bancos"].drop(columns=["uid"]))
    meta = pd.DataFrame([("PERIODO", str(per)), ("VERSION", VERSION),
                         ("CORTE", f"{ctx['corte']:%Y-%m-%d}" if ctx.get("corte") is not None else ""), ("NETVALLE_PIE", ctx.get("pie")),
                         ("ALERTAS_LECTURA", " ¦ ".join(ctx["alertas_lectura"])),
                         ("EXCLUIR", " ¦ ".join(f"{k}=>{v}" for k, v in ctx["excluir"].items()))], columns=["clave", "valor"])
    oculta("_META", meta)
    wb.save(path)


# ════════════════════════════ 6. ETAPA 2: lectura de la hoja revisada ════════════════════════════
def leer_hoja_trabajo(data):
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    def df(n):
        rows = list(wb[n].values)
        return pd.DataFrame(rows[1:], columns=rows[0])
    cierres = df("_CIERRES")
    cierres["fecha"] = cierres["fecha"].map(_fecha)
    cierres = cierres.set_index("fecha")
    for c in cierres.columns:
        cierres[c] = pd.to_numeric(cierres[c])
    b = df("_BANCO")
    b["fecha"] = b["fecha"].map(_fecha)
    for c in ("credito", "debito"):
        b[c] = pd.to_numeric(b[c], errors="coerce")
    for c in ("hora", "descripcion", "referencia", "codigo", "adicionales", "archivo", "depositante", "banco"):
        b[c] = b[c].fillna("").astype(str)
    meta = dict(df("_META").values)
    decisiones = leer_decisiones(wb)
    return cierres, b, meta, decisiones


def leer_decisiones(wb):
    ws = wb["REVISIÓN MANUAL"]
    dec = {}
    for row in ws.iter_rows(min_row=4, values_only=True):
        key = row[0]
        if not key or "|" not in str(key):
            continue
        conf = _n(row[17] or "")
        if conf != "SI":
            continue
        dec[str(key)] = {"banco": row[12], "op": str(row[13] or "").strip(), "fecha": _fecha(row[14]),
                         "importe": _num(row[15]), "glosa": row[16]}
    return dec


# ════════════════════════════ 7. SAP ════════════════════════════
def lineas_sap(items, per, cfg=CFG):
    asig_com = cfg["SAP_ASIG_COMISION"] or f"CLI-{MESES[per.month - 1][:3]}"
    lin, errores = [], []
    for r in sorted(items, key=lambda x: (x["fecha"], x["modalidad"] != "EFECTIVO")):
        if r["estado"] not in RESUELTOS:
            continue
        cta = cfg["CUENTAS_BANCO"].get(_n(r["banco"]))
        if not cta:
            errores.append(f"Sin cuenta SAP para el banco '{r['banco']}' ({r['key']}). Complete CUENTAS_BANCO.")
        f, fb, ref = r["fecha"], r["fecha_abono"], r.get("referencia") or ""
        # formato idéntico al asiento real: "<TIPO> CLINICA dd/mm/aaaa <Referencia banco>" · VALUT = fecha bancaria
        if r["modalidad"] == "EFECTIVO":
            lin.append((fb, cta, f"EFECTIVO CLINICA {f:%d/%m/%Y} {ref}", r["monto_banco"], r["asignacion"], r["key"]))
        else:
            lin.append((fb, cta, f"ATC NETO CLINICA {f:%d/%m/%Y} {ref}", r["monto_banco"], r["asignacion"], r["key"]))
            if r["comision"] > 0:
                lin.append((fb, cfg["SAP_CUENTA_COMISION"], f"COMISION ATC CLINICA {f:%d/%m/%Y}", r["comision"], asig_com, r["key"]))
    for l in lin:
        if len(str(l[4])) > 18:
            errores.append(f"Asignación > 18 caracteres: {l[4]}")
        if len(l[2]) > 50:
            errores.append(f"Glosa > 50 caracteres: {l[2]}")
        if not l[4]:
            errores.append(f"Asignación vacía en {l[5]}")
    return lin, errores


def generar_sap(master_bytes, items, per, tot, cfg=CFG):
    """Devuelve (bytes|None, nombre, controles:list[str], definitivo:bool)."""
    lin, errores = lineas_sap(items, per, cfg)
    ctrl = []
    total_items = len(items)
    resueltos = sum(r["estado"] in RESUELTOS for r in items)
    debe = round(sum(l[3] for l in lin), 2)
    haber = debe
    dif_nv = round(debe - tot["netvalle"], 2)
    ok1 = resueltos == total_items
    ctrl.append(f"CONTROL 1 · Completitud: {resueltos}/{total_items} partidas resueltas; "
                f"DEBE {debe:,.2f} vs NETVALLE {tot['netvalle']:,.2f} → dif {dif_nv:+,.2f}  {'OK' if ok1 and abs(dif_nv) < 0.01 else 'NO OK'}")
    wb = openpyxl.load_workbook(io.BytesIO(master_bytes))
    if "03" not in wb.sheetnames:
        return None, "", ctrl + ["Plantilla SAP sin hoja '03'."], False
    ws = wb["03"]
    esperado = {"B8": "BUKRS", "C14": "HKONT", "D14": "SGTXT", "E14": "WRSOL", "F14": "WRHAB",
                "L14": "PRCTR", "O14": "VALUT", "R14": "ZUONR"}
    malos = [k for k, v in esperado.items() if str(ws[k].value or "").strip() != v]
    if malos:
        return None, "", ctrl + [f"Plantilla SAP no reconocida (celdas {malos})."], False
    if errores:
        return None, "", ctrl + ["BLOQUEADO: " + e for e in dict.fromkeys(errores)], False
    if not lin:
        return None, "", ctrl + ["Sin partidas resueltas: no hay asiento."], False
    fin = per.to_timestamp(how="end").normalize().to_pydatetime()
    ws["A7"], ws["B7"] = 1, "Línea cabecera"
    if not ws["L5"].value:
        ws["L5"] = "=LEN(L10)"
    for col in "BCDEFGHIJKLMN":
        ws[f"{col}10"].value = None
    ws["B10"], ws["C10"], ws["D10"], ws["E10"] = cfg["SAP_SOCIEDAD"], cfg["SAP_TIPO_DOC"], fin, fin
    ws["D10"].number_format = ws["E10"].number_format = "dd/mm/yyyy"
    ws["F10"].number_format = "@"
    ws["F10"] = str(per.month)
    ws["G10"], ws["H10"], ws["L10"] = cfg["SAP_TEXTO_CAB"], cfg["SAP_MONEDA"], cfg["SAP_REFERENCIA"]
    from copy import copy
    estilo = {c: copy(ws[f"{c}16"]._style) for c in "BCDEFGHIJKLMNOPQRSTUVW"}
    for row in ws.iter_rows(min_row=16, max_row=max(ws.max_row, 16 + len(lin) + 1)):
        for c in row:
            if c.column >= 2:
                c.value = None
    fila = 16
    for f, cta, glosa, imp, asig, _ in lin:
        for c in estilo:
            ws[f"{c}{fila}"]._style = copy(estilo[c])
        ws[f"B{fila}"], ws[f"C{fila}"], ws[f"D{fila}"] = cfg["SAP_SOCIEDAD"], int(cta), glosa
        ws[f"E{fila}"], ws[f"L{fila}"] = round(imp, 2), cfg["SAP_CENTRO_BENEFICIO"]
        ws[f"O{fila}"] = f.to_pydatetime()
        ws[f"O{fila}"].number_format = "dd/mm/yyyy"
        ws[f"R{fila}"] = str(asig)
        fila += 1
    for c in estilo:
        ws[f"{c}{fila}"]._style = copy(estilo[c])
    ws[f"B{fila}"], ws[f"C{fila}"] = cfg["SAP_SOCIEDAD"], cfg["SAP_CUENTA_CONTRAPARTIDA"]
    ws[f"D{fila}"] = f"RECAUDACION CLINICA {per.year}-{per.month:02d}"
    ws[f"F{fila}"], ws[f"L{fila}"] = haber, cfg["SAP_CENTRO_BENEFICIO"]
    ws[f"O{fila}"] = fin
    ws[f"O{fila}"].number_format = "dd/mm/yyyy"
    ws[f"R{fila}"] = cfg["SAP_ASIG_CONTRAPARTIDA"]
    for r in range(16, fila + 1):
        ws[f"E{r}"].number_format = ws[f"F{r}"].number_format = "#,##0.00"
    # CONTROL 2: relectura real del archivo
    debe_r = round(sum(ws[f"E{r}"].value or 0 for r in range(16, fila + 1)), 2)
    haber_r = round(sum(ws[f"F{r}"].value or 0 for r in range(16, fila + 1)), 2)
    ok2 = abs(debe_r - haber_r) < 0.005
    ctrl.append(f"CONTROL 2 · DEBE {debe_r:,.2f} = HABER {haber_r:,.2f}  {'OK' if ok2 else 'NO OK'} "
                f"({len(lin)} líneas debe + 1 contrapartida)")
    definitivo = ok1 and ok2 and (abs(dif_nv) < 0.01 or cfg["PERMITIR_DEFINITIVO_CON_DIFERENCIAS"])
    if not ok2:
        return None, "", ctrl + ["DEBE ≠ HABER: no se genera."], False
    out = io.BytesIO()
    wb.save(out)
    nombre = (f"CLINICA {per.year}-{per.month:02d}.xlsx" if definitivo
              else f"BORRADOR_NO_CARGAR_CLINICA {per.year}-{per.month:02d}.xlsx")
    if not definitivo:
        ctrl.append("RESULTADO: BORRADOR (hay partidas sin resolver o diferencia contra NETVALLE). No cargar a SAP.")
    else:
        ctrl.append("RESULTADO: ASIENTO DEFINITIVO.")
    return out.getvalue(), nombre, ctrl, definitivo


# ════════════════════════════ 8. ORQUESTACIÓN ════════════════════════════
def etapa1(archivos, cfg=CFG, mapa_bancos=None, hoja_previa=None, corte=None):
    """archivos: dict nombre->bytes. Devuelve ctx."""
    tipos = {n: detectar_tipo(n, d) for n, d in archivos.items()}
    nvs = [n for n, t in tipos.items() if t == "NETVALLE"]
    ats = [n for n, t in tipos.items() if t == "ATC"]
    bks = [n for n, t in tipos.items() if t == "BANCO"]
    hojas = [n for n, t in tipos.items() if t == "HOJA"]
    previos = [n for n, t in tipos.items() if t == "SAP_PREVIO"]
    faltan = [k for k, v in {"NETVALLE": nvs, "ATC": ats, "EXTRACTO BANCARIO": bks}.items() if not v]
    if faltan:
        raise ValueError(f"Faltan fuentes: {faltan}. Detectado: {tipos}")
    if len(nvs) > 1 or len(ats) > 1:
        raise ValueError(f"Más de un NETVALLE/ATC: {nvs} {ats}")
    mapa_bancos = mapa_bancos or {}
    etiquetas = {n: mapa_bancos.get(n) or etiqueta_banco(n) for n in bks}
    nv, pie = leer_netvalle(nvs[0], archivos[nvs[0]])
    atc = leer_atc(ats[0], archivos[ats[0]])
    bancos, dups = unificar_bancos([leer_banco(n, archivos[n], etiquetas[n]) for n in bks])
    decisiones = {}
    if hoja_previa or hojas:
        data = hoja_previa or archivos[hojas[0]]
        decisiones = leer_decisiones(openpyxl.load_workbook(io.BytesIO(data), data_only=True))
    cierres, per, al = construir_cierres(nv, atc, cfg["ESTABLECIMIENTO_ATC"])
    excluir = {}
    for n in previos:
        excluir.update(asignaciones_previas(archivos[n]))
    if dups:
        al.append(f"Bancos: {dups} movimiento(s) repetido(s) entre archivos eliminados (mismo banco + código).")
    ctx = _procesar(cierres, per, bancos, decisiones, al, pie, cfg, excluir, corte)
    ctx["tipos"], ctx["etiquetas"], ctx["nv"], ctx["atc"] = tipos, etiquetas, nv, atc
    return ctx


def _procesar(cierres, per, bancos, decisiones, alertas_lectura, pie, cfg, excluir=None, corte=None):
    corte = _fecha(corte) if corte is not None else None
    cc = cierres[cierres.index <= corte] if corte is not None else cierres
    post = cierres[cierres.index > corte] if corte is not None else cierres.iloc[0:0]
    items = construir_items(cc)
    items, al2, cobertura, sin_asig, hab = conciliar(items, bancos, decisiones, cfg, excluir)
    alertas = list(alertas_lectura) + alertas_dia(cc, per, corte) + al2

    regul = construir_items(post)
    for r in regul:
        r.update(estado=REGUL, banco="", fecha_abono=None, asignacion="", monto_banco=None, referencia="", glosa="",
                 obs="Posterior a la fecha de corte.", candidatos=[], sugerencia=None, uid=None)
    tot = resumen(cc, items, per, alertas, None if corte is not None and len(post) else pie)
    tot["post_corte"] = round(post["netvalle"].sum(), 2)
    tot["cuadre"] = cuadre(items, tot["netvalle"])
    tot["desde"], tot["hasta"] = cc.index.min(), cc.index.max()
    tot["netvalle_mes"] = round(cierres["netvalle"].sum(), 2)
    tot["corte"] = corte
    return {"per": per, "cierres": cierres, "items": items, "regul": regul, "tot": tot, "alertas": alertas, "corte": corte, "pie": pie,
            "alertas_lectura": list(alertas_lectura), "cobertura": cobertura, "sin_asignar": sin_asig,
            "habituales": hab, "bancos": bancos, "decisiones": decisiones, "cfg": cfg,
            "excluir": excluir or {}}


def etapa2(hoja_bytes, extractos_extra=None, cfg=CFG, mapa_bancos=None, asientos_previos=None, corte=None,
           decisiones_extra=None):
    cierres, bancos, meta, decisiones = leer_hoja_trabajo(hoja_bytes)
    decisiones.update(decisiones_extra or {})          # decisiones tomadas en pantalla prevalecen
    if corte is None and meta.get("CORTE"):
        corte = meta["CORTE"]
    excluir = dict(x.split("=>", 1) for x in str(meta.get("EXCLUIR") or "").split(" ¦ ") if "=>" in x)
    for d in (asientos_previos or []):
        excluir.update(asignaciones_previas(d))
    per = pd.Period(meta["PERIODO"], "M")
    al = [a for a in str(meta.get("ALERTAS_LECTURA") or "").split(" ¦ ") if a]
    if extractos_extra:
        mapa_bancos = mapa_bancos or {}
        nuevos = [leer_banco(n, d, mapa_bancos.get(n) or etiqueta_banco(n)) for n, d in extractos_extra.items()]
        bancos, dups = unificar_bancos([bancos.drop(columns=["uid"], errors="ignore")] + nuevos)
        al.append(f"ETAPA 2: {len(extractos_extra)} extracto(s) adicional(es) incorporado(s); {dups} duplicado(s) eliminados.")
    else:
        bancos, _ = unificar_bancos([bancos])
    pie = _num(meta.get("NETVALLE_PIE"))
    return _procesar(cierres, per, bancos, decisiones, al, pie, cfg, excluir, corte)


def imprimir_resumen(ctx):
    t = ctx["tot"]
    print(f"PERÍODO {ctx['per']} · {t['estado_general']}")
    for k in ("netvalle", "atc_bruto", "comision", "atc_neto", "efectivo", "conciliado", "pendiente", "inconsistencia", "diferencias"):
        print(f"  {k:<12} {t[k]:>14,.2f}")
    print("  Estados:", dict(t["estados"]))
    print("ALERTAS:")
    for a in ctx["alertas"]:
        print("  •", a)
