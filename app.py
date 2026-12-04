"""
Conciliação Stone ↔ Conta Azul — Mix Shop Limpeza Bem Estar
CNPJ 51.103.649/0001-79 | Stone conta 19688616-2

Versão com templates embutidos (render_template_string) para deploy confiável.
"""

import base64
import io
import json
import logging
import os
import secrets
import tempfile
import threading
import time
import unicodedata
from datetime import date, timedelta
from functools import wraps

import pandas as pd
import requests
from flask import (Flask, flash, get_flashed_messages, jsonify, redirect,
                   render_template_string, request, send_file, session, url_for)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ─── App ──────────────────────────────────────────────────────────────────────
app = Flask(__name__)
# SECRET_KEY fixo e forte — garante que cookies sobrevivem a reinicializações do Render
app.secret_key = os.environ.get("SECRET_KEY", "mixshop-stone-ca-2024-fixo-k9x7mQ3pLv")
app.config["SESSION_COOKIE_SECURE"]   = False   # Render já usa HTTPS no proxy
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["PERMANENT_SESSION_LIFETIME"] = 86400 * 30  # 30 dias

logging.basicConfig(level=logging.INFO, format="%(levelname)s %(name)s: %(message)s")
log = logging.getLogger(__name__)

# ─── Persistência de tokens CA em arquivo (sobrevive reinicializações do Render) ──
_TOKENS_FILE = os.path.join(tempfile.gettempdir(), "ca_tokens.json")

def _salvar_tokens(access_token: str, refresh_token: str):
    try:
        with open(_TOKENS_FILE, "w") as f:
            json.dump({"access_token": access_token, "refresh_token": refresh_token}, f)
    except Exception as e:
        log.error("Erro ao salvar tokens: %s", e)

def _carregar_tokens():
    try:
        if os.path.exists(_TOKENS_FILE):
            with open(_TOKENS_FILE) as f:
                d = json.load(f)
            return d.get("access_token", ""), d.get("refresh_token", "")
    except Exception as e:
        log.error("Erro ao carregar tokens: %s", e)
    return "", ""

def _limpar_tokens():
    try:
        if os.path.exists(_TOKENS_FILE):
            os.unlink(_TOKENS_FILE)
    except Exception: pass

# ─── Jobs em background (evita timeout do Render de 30s) ──────────────────────
_jobs = {}          # job_id -> {"status": "pendente"|"ok"|"erro", "data": ..., "ts": float}
_jobs_lock = threading.Lock()

def _limpar_jobs_antigos():
    """Remove jobs com mais de 10 minutos."""
    agora = time.time()
    with _jobs_lock:
        expirados = [k for k, v in _jobs.items() if agora - v["ts"] > 600]
        for k in expirados:
            del _jobs[k]

# ─── Conta Azul OAuth2 ────────────────────────────────────────────────────────
CA_CLIENT_ID     = os.environ.get("CA_CLIENT_ID",     "76ign1707cn1v2qb6lgutfk7m9")
CA_CLIENT_SECRET = os.environ.get("CA_CLIENT_SECRET", "cvu7ahkg3mukmmndaimg21enede6sn6sgq51e2l11mte2hbp56l")
CA_REDIRECT_URI  = os.environ.get("CA_REDIRECT_URI",  "https://stone-conciliacao.onrender.com/callback")

CA_TOKEN_URL = "https://api-v2.contaazul.com/oauth/token"
CA_API_BASE  = "https://api-v2.contaazul.com"

# ─── Feriados nacionais 2025-2027 ─────────────────────────────────────────────
FERIADOS = {
    date(2025, 1, 1), date(2025, 4, 18), date(2025, 4, 21), date(2025, 5, 1),
    date(2025, 6, 19), date(2025, 9, 7), date(2025, 10, 12), date(2025, 11, 2),
    date(2025, 11, 15), date(2025, 11, 20), date(2025, 12, 25),
    date(2026, 1, 1), date(2026, 4, 3), date(2026, 4, 21), date(2026, 5, 1),
    date(2026, 6, 4), date(2026, 9, 7), date(2026, 10, 12), date(2026, 11, 2),
    date(2026, 11, 15), date(2026, 11, 20), date(2026, 12, 25),
    date(2027, 1, 1), date(2027, 3, 26), date(2027, 4, 21), date(2027, 5, 1),
    date(2027, 5, 27), date(2027, 9, 7), date(2027, 10, 12), date(2027, 11, 2),
    date(2027, 11, 15), date(2027, 11, 20), date(2027, 12, 25),
}


def eh_util(d: date) -> bool:
    return d.weekday() < 5 and d not in FERIADOS


def prox_util(d: date) -> date:
    d = d + timedelta(days=1)
    while not eh_util(d):
        d += timedelta(days=1)
    return d


def data_recebimento(data_venda: date, tipo: str) -> date:
    if "pix" in tipo.lower():
        return data_venda
    return prox_util(data_venda)


# ─── Helpers ──────────────────────────────────────────────────────────────────
def norm(s: str) -> str:
    return unicodedata.normalize("NFD", str(s)).encode("ascii", "ignore").decode().lower().strip()


def parse_br(v) -> float:
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("R$", "").strip()
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0


# ─── Leitura do relatório Stone ───────────────────────────────────────────────
COL_ALIASES = {
    "data_venda": ["data da venda", "data venda", "data"],
    "bandeira":   ["bandeira"],
    "produto":    ["produto", "tipo"],
    "bruto":      ["valor bruto", "bruto", "valor brut"],
    "liquido":    ["valor liquido", "valor líquido", "liquido", "líquido"],
    "mdr":        ["desconto de mdr", "desconto mdr", "mdr"],
    "unificado":  ["desconto unificado", "unificado"],
    "status":     ["ultimo status", "último status", "status"],
    "nsu":        ["nsu", "numero autorizacao", "número autorização", "autorizacao", "cod autorizacao"],
}


def _find_col(cols_norm: dict, key: str):
    for alias in COL_ALIASES[key]:
        if alias in cols_norm:
            return cols_norm[alias]
    return None


def ler_stone(caminho: str) -> pd.DataFrame:
    ext = caminho.lower().rsplit(".", 1)[-1]
    if ext == "csv":
        try:
            df = pd.read_csv(caminho, encoding="utf-8-sig", sep=";")
        except Exception:
            df = pd.read_csv(caminho, encoding="latin-1", sep=";")
    else:
        df = pd.read_excel(caminho, engine="openpyxl")

    df.columns = [str(c).strip().lstrip("﻿") for c in df.columns]
    cols_norm  = {norm(c): c for c in df.columns}
    mapa       = {k: _find_col(cols_norm, k) for k in COL_ALIASES}

    col_status = mapa["status"]
    if col_status:
        df = df[df[col_status].astype(str).str.strip().str.upper() == "APROVADA"].copy()

    vendas = []
    for _, row in df.iterrows():
        def g(key, default=None):
            col = mapa.get(key)
            if col and col in row.index:
                v = row[col]
                return default if pd.isna(v) else v
            return default

        try:
            dv = pd.to_datetime(g("data_venda"), dayfirst=True).date()
        except Exception:
            continue

        produto  = str(g("produto", "")).strip()
        bandeira = str(g("bandeira", "")).strip()
        nsu_raw  = g("nsu", "")
        nsu      = str(nsu_raw).strip() if nsu_raw else ""

        tipo = ("PIX" if "pix" in norm(produto)
                else "Débito" if "debito" in norm(produto) or "débito" in norm(produto)
                else "Crédito")

        bruto   = parse_br(g("bruto",    0))
        liquido = parse_br(g("liquido",  0))
        mdr     = parse_br(g("mdr",      0))
        unif    = parse_br(g("unificado", 0))
        taxa    = mdr + unif if (mdr + unif) > 0 else round(bruto - liquido, 2)
        dr      = data_recebimento(dv, tipo)

        if tipo == "PIX":
            metodo_ca = "PIX_PAGAMENTO_INSTANTANEO"
        elif tipo == "Débito":
            metodo_ca = "CARTAO_DEBITO"
        else:
            metodo_ca = "CARTAO_CREDITO"

        vendas.append({
            "data_venda":       dv,
            "data_recebimento": dr,
            "tipo":             tipo,
            "bandeira":         bandeira,
            "produto":          produto,
            "bruto":            bruto,
            "liquido":          liquido,
            "taxa":             taxa,
            "nsu":              nsu,
            "metodo_ca":        metodo_ca,
        })

    return pd.DataFrame(vendas)


# ─── Conta Azul API ───────────────────────────────────────────────────────────
def _ca_basic_auth() -> str:
    cred = f"{CA_CLIENT_ID}:{CA_CLIENT_SECRET}"
    return "Basic " + base64.b64encode(cred.encode()).decode()


def _ca_bearer() -> dict:
    token = _get_ca_access_token()
    return {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}


def _refresh_token_se_necessario():
    refresh = session.get("ca_refresh_token", "")
    if not refresh:
        _, refresh = _carregar_tokens()
    if not refresh:
        return False
    try:
        r = requests.post(
            CA_TOKEN_URL,
            headers={
                "Authorization": _ca_basic_auth(),
                "Content-Type": "application/x-www-form-urlencoded",
            },
            data={"grant_type": "refresh_token", "refresh_token": refresh},
            timeout=30,
        )
        if r.ok:
            d = r.json()
            new_at = d["access_token"]
            new_rt = d.get("refresh_token", refresh)
            session.permanent = True
            session["ca_access_token"]  = new_at
            session["ca_refresh_token"] = new_rt
            _salvar_tokens(new_at, new_rt)
            return True
    except Exception as e:
        log.error("Erro ao renovar token: %s", e)
    return False


def ca_get(path: str, params: dict = None):
    r = requests.get(f"{CA_API_BASE}{path}", headers=_ca_bearer(),
                     params=params, timeout=15)
    if r.status_code == 401:
        if _refresh_token_se_necessario():
            r = requests.get(f"{CA_API_BASE}{path}", headers=_ca_bearer(),
                             params=params, timeout=15)
    r.raise_for_status()
    return r.json()


def ca_patch(path: str, payload: dict):
    r = requests.patch(f"{CA_API_BASE}{path}", headers=_ca_bearer(),
                       json=payload, timeout=30)
    if r.status_code == 401:
        if _refresh_token_se_necessario():
            r = requests.patch(f"{CA_API_BASE}{path}", headers=_ca_bearer(),
                               json=payload, timeout=30)
    return r


def buscar_parcelas_ca(data_de: date, data_ate: date) -> list:
    parcelas = []
    pagina   = 1
    tamanho  = 100   # menor para cada request ser mais rápida
    max_pag  = 30    # limite de segurança para não timeout
    data_ate_ext = data_ate + timedelta(days=7)

    while pagina <= max_pag:
        params = {
            "pagina":             pagina,
            "tamanho_pagina":     tamanho,
            "data_vencimento_de": str(data_de),
            "data_vencimento_ate": str(data_ate_ext),
            "status":             ["EM_ABERTO", "ATRASADO"],
        }
        try:
            data = ca_get(
                "/v1/financeiro/eventos-financeiros/contas-a-receber/buscar",
                params=params,
            )
        except Exception as e:
            log.error("Erro buscar parcelas CA pag %d: %s", pagina, e)
            break

        items = data if isinstance(data, list) else data.get("items", data.get("content", []))
        if not items:
            break
        parcelas.extend(items)
        total_paginas = data.get("total_paginas") or data.get("totalPages")
        if total_paginas and pagina >= total_paginas:
            break
        if len(items) < tamanho:
            break
        pagina += 1

    log.info("buscar_parcelas_ca: %d parcelas em %d páginas", len(parcelas), pagina)
    return parcelas


def atualizar_parcela_ca(parcela_id: str, versao: int, payload_extra: dict) -> dict:
    payload = {"versao": versao, **payload_extra}
    try:
        r = ca_patch(
            f"/v1/financeiro/eventos-financeiros/parcelas/{parcela_id}",
            payload,
        )
        return {"ok": r.ok, "status": r.status_code, "body": r.text[:300]}
    except Exception as e:
        return {"ok": False, "status": 0, "body": str(e)}


# ─── Cruzamento Stone ↔ CA ────────────────────────────────────────────────────
def _nsu_parcela(p: dict) -> str:
    return str(p.get("nsu") or "").strip()


def _valor_bruto_parcela(p: dict) -> float:
    comp = p.get("valor_composicao") or {}
    return round(float(comp.get("valor_bruto") or p.get("valor_total_liquido") or 0), 2)


def _vencimento_parcela(p: dict):
    raw = p.get("data_vencimento") or p.get("data_pagamento_previsto")
    if not raw:
        return None
    try:
        return pd.to_datetime(raw).date()
    except Exception:
        return None


def cruzar(vendas_df: pd.DataFrame, parcelas_ca: list) -> list:
    ca_por_nsu: dict = {}
    for p in parcelas_ca:
        nsu = _nsu_parcela(p)
        if nsu:
            ca_por_nsu.setdefault(nsu, []).append(p)

    ca_por_valor: dict = {}
    for p in parcelas_ca:
        v = _valor_bruto_parcela(p)
        d = _vencimento_parcela(p)
        if v:
            ca_por_valor.setdefault((v, d), []).append(p)

    usados: set = set()

    def pegar(pool: list):
        for p in pool:
            pid = p.get("id", "")
            if pid not in usados:
                usados.add(pid)
                return p
        return None

    resultados = []
    for _, venda in vendas_df.iterrows():
        bruto  = round(venda["bruto"],   2)
        liq    = round(venda["liquido"], 2)
        taxa   = round(venda["taxa"],    2)
        nsu    = venda["nsu"]
        dr     = venda["data_recebimento"]

        match = None
        metodo_match = "NSU"

        if nsu and nsu in ca_por_nsu:
            match = pegar(ca_por_nsu[nsu])

        if match is None:
            match = pegar(ca_por_valor.get((bruto, dr), []))
            if match:
                metodo_match = "VALOR+DATA"

        if match is None:
            for d_offset in range(-2, 6):
                d_try = dr + timedelta(days=d_offset)
                match = pegar(ca_por_valor.get((bruto, d_try), []))
                if match:
                    metodo_match = f"VALOR+DATA±{d_offset}d"
                    break

        status = "CONCILIADO" if match else "NÃO ENCONTRADO"

        resultados.append({
            "data_venda":        str(venda["data_venda"]),
            "data_recebimento":  str(dr),
            "tipo":              venda["tipo"],
            "bandeira":          venda["bandeira"],
            "bruto":             bruto,
            "liquido":           liq,
            "taxa":              taxa,
            "nsu_stone":         nsu,
            "metodo_match":      metodo_match if match else "—",
            "ca_id":             match.get("id", "") if match else "",
            "ca_versao":         match.get("versao", 0) if match else 0,
            "ca_descricao":      match.get("descricao", "") if match else "",
            "ca_vencimento":     str(_vencimento_parcela(match)) if match else "",
            "metodo_ca":         venda["metodo_ca"],
            "status":            status,
            "atualizado":        False,
            "erro_patch":        "",
        })

    return resultados


# ─── Planilha de conciliação (download) ───────────────────────────────────────
def _borda():
    s = Side(style="thin", color="BBBBBB")
    return Border(left=s, right=s, top=s, bottom=s)


def exportar_xlsx_conciliacao(resultados: list) -> io.BytesIO:
    wb = Workbook()
    ws = wb.active
    ws.title = "Conciliação"
    ws.freeze_panes = "A2"

    hdrs = ["Data Venda","Data Receb.","Tipo","Bandeira",
            "Bruto","Taxa Stone","Líquido",
            "NSU Stone","Match","CA ID","CA Vencimento","Status","Atualizado","Erro"]
    hfont = Font(bold=True, color="FFFFFF", size=10)
    hfill = PatternFill("solid", fgColor="1F4E79")
    borda = _borda()

    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(1, ci, h)
        c.font  = hfont
        c.fill  = hfill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = borda
    ws.row_dimensions[1].height = 28

    for ri, r in enumerate(resultados, 2):
        ok  = r["status"] == "CONCILIADO"
        atl = r.get("atualizado", False)
        cor = ("C6EFCE" if (ok and atl) else
               "DDEBF7" if ok else
               "FFC7CE")
        fill = PatternFill("solid", fgColor=cor)
        vals = [
            r["data_venda"], r["data_recebimento"], r["tipo"], r["bandeira"],
            r["bruto"], r["taxa"], r["liquido"],
            r["nsu_stone"], r["metodo_match"], r["ca_id"],
            r["ca_vencimento"], r["status"],
            "Sim" if atl else "Não", r.get("erro_patch",""),
        ]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(ri, ci, v)
            c.fill   = fill
            c.border = borda
            c.alignment = Alignment(horizontal="center" if ci <= 4 else "right",
                                    vertical="center")
            if ci in (5, 6, 7):
                c.number_format = 'R$ #,##0.00'

    ws.auto_filter.ref = ws.dimensions
    for ci, w in enumerate([13,13,10,14,13,13,13,16,14,36,13,16,10,20], 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws2 = wb.create_sheet("Resumo")
    hf2 = Font(bold=True, color="FFFFFF")
    hf2fill = PatternFill("solid", fgColor="1F4E79")
    for ci, h in enumerate(["Tipo","Qtde","Bruto","Taxa","Líquido","Conciliados","Atualizados"], 1):
        c = ws2.cell(1, ci, h)
        c.font = hf2; c.fill = hf2fill
        c.alignment = Alignment(horizontal="center")
    tipos: dict = {}
    for r in resultados:
        t = r["tipo"]
        if t not in tipos:
            tipos[t] = {"qtde":0,"bruto":0,"taxa":0,"liq":0,"conc":0,"atl":0}
        tipos[t]["qtde"]  += 1
        tipos[t]["bruto"] += r["bruto"]
        tipos[t]["taxa"]  += r["taxa"]
        tipos[t]["liq"]   += r["liquido"]
        tipos[t]["conc"]  += 1 if r["status"]=="CONCILIADO" else 0
        tipos[t]["atl"]   += 1 if r.get("atualizado") else 0
    ri2 = 2
    for tipo, v in sorted(tipos.items()):
        for ci, val in enumerate([tipo,v["qtde"],round(v["bruto"],2),
                                   round(v["taxa"],2),round(v["liq"],2),
                                   v["conc"],v["atl"]], 1):
            c = ws2.cell(ri2, ci, val)
            if ci in (3,4,5): c.number_format = 'R$ #,##0.00'
        ri2 += 1
    for ci, w in enumerate([12,8,14,13,14,12,12], 1):
        ws2.column_dimensions[get_column_letter(ci)].width = w

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def gerar_planilha_stone(df: pd.DataFrame) -> io.BytesIO:
    wb  = Workbook()
    brd = _borda()
    hf  = Font(bold=True, color="FFFFFF", size=11)
    hfl = PatternFill("solid", fgColor="1F4E79")

    def hdr(ws, cols):
        for ci, h in enumerate(cols, 1):
            c = ws.cell(1, ci, h)
            c.font = hf; c.fill = hfl
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = brd
        ws.row_dimensions[1].height = 30

    ws1 = wb.active; ws1.title = "Detalhe"; ws1.freeze_panes = "A2"
    hdr(ws1, ["Data Venda","Data Recebimento","Tipo","Bandeira / Produto",
               "Valor Bruto","Taxa Stone","Valor Líquido"])
    for ri, (_, row) in enumerate(df.iterrows(), 2):
        is_pix = row["tipo"] == "PIX"
        fill   = PatternFill("solid", fgColor="E2EFDA" if is_pix else "DDEBF7")
        vals   = [row["data_venda"], row["data_recebimento"],
                  row["tipo"], row["bandeira"] or row["produto"],
                  row["bruto"], row["taxa"], row["liquido"]]
        for ci, v in enumerate(vals, 1):
            c = ws1.cell(ri, ci, v)
            c.fill = fill; c.border = brd
            c.alignment = Alignment(horizontal="center" if ci<=4 else "right", vertical="center")
            if ci in (5,6,7): c.number_format = 'R$ #,##0.00'
    ws1.auto_filter.ref = ws1.dimensions
    for ci, w in enumerate([13,16,10,22,14,13,14], 1):
        ws1.column_dimensions[get_column_letter(ci)].width = w

    ws2 = wb.create_sheet("Por Recebimento"); ws2.freeze_panes = "A2"
    hdr(ws2, ["Data Recebimento","Tipo","Qtde","Valor Bruto",
               "Taxa Stone","Valor Líquido","OFX Valor Líquido"])
    ri = 2
    for dr, grp in df.sort_values(["data_recebimento","tipo"]).groupby("data_recebimento"):
        cartao = grp[grp["tipo"] != "PIX"]
        if not cartao.empty:
            for tipo_c, sub in cartao.groupby("tipo"):
                for ci, v in enumerate([dr, tipo_c, len(sub),
                                        sub["bruto"].sum(), sub["taxa"].sum(),
                                        sub["liquido"].sum(), ""], 1):
                    c = ws2.cell(ri, ci, v)
                    c.fill = PatternFill("solid", fgColor="DDEBF7"); c.border = brd
                    c.alignment = Alignment(horizontal="center" if ci<=3 else "right", vertical="center")
                    if ci in (4,5,6): c.number_format = 'R$ #,##0.00'
                ri += 1
            sb, st, sl = cartao["bruto"].sum(), cartao["taxa"].sum(), cartao["liquido"].sum()
            for ci, v in enumerate([dr,"SUBTOTAL CARTÃO",len(cartao),sb,st,sl,round(sl,2)], 1):
                c = ws2.cell(ri, ci, v)
                c.fill = PatternFill("solid", fgColor="C6EFCE")
                c.font = Font(bold=True); c.border = brd
                c.alignment = Alignment(horizontal="center" if ci<=3 else "right", vertical="center")
                if ci in (4,5,6,7): c.number_format = 'R$ #,##0.00'
            ri += 1
        for _, prow in grp[grp["tipo"]=="PIX"].iterrows():
            for ci, v in enumerate([dr,"PIX",1,
                                     prow["bruto"],prow["taxa"],prow["liquido"],
                                     round(prow["liquido"],2)], 1):
                c = ws2.cell(ri, ci, v)
                c.fill = PatternFill("solid", fgColor="FFEB9C"); c.border = brd
                c.alignment = Alignment(horizontal="center" if ci<=3 else "right", vertical="center")
                if ci in (4,5,6,7): c.number_format = 'R$ #,##0.00'
            ri += 1
    for ci, w in enumerate([16,18,8,14,13,14,16], 1):
        ws2.column_dimensions[get_column_letter(ci)].width = w

    ws3 = wb.create_sheet("Resumo")
    hdr(ws3, ["Tipo","Qtde Vendas","Valor Bruto","Total Taxa","Valor Líquido","% Taxa Média"])
    ri3 = 2
    tot_q=tot_b=tot_t=tot_l = 0
    for tipo in [t for t in ["PIX","Crédito","Débito"] if t in df["tipo"].values]:
        sub = df[df["tipo"]==tipo]
        q=len(sub); b=sub["bruto"].sum(); t=sub["taxa"].sum(); l=sub["liquido"].sum()
        tot_q+=q; tot_b+=b; tot_t+=t; tot_l+=l
        for ci, v in enumerate([tipo,q,b,t,l,(t/b if b else 0)], 1):
            c = ws3.cell(ri3, ci, v)
            c.fill = PatternFill("solid", fgColor="D9E1F2"); c.border = brd
            c.alignment = Alignment(horizontal="center" if ci<=2 else "right", vertical="center")
            if ci in (3,4,5): c.number_format = 'R$ #,##0.00'
            if ci==6: c.number_format = '0.00%'
        ri3 += 1
    for ci, v in enumerate(["TOTAL",tot_q,tot_b,tot_t,tot_l,(tot_t/tot_b if tot_b else 0)], 1):
        c = ws3.cell(ri3, ci, v)
        c.fill = PatternFill("solid", fgColor="BDD7EE")
        c.font = Font(bold=True); c.border = brd
        c.alignment = Alignment(horizontal="center" if ci<=2 else "right", vertical="center")
        if ci in (3,4,5): c.number_format = 'R$ #,##0.00'
        if ci==6: c.number_format = '0.00%'
    ws3.cell(ri3+2, 1, "Período:").font = Font(bold=True)
    ws3.cell(ri3+2, 2, f"{df['data_venda'].min()} a {df['data_venda'].max()}")
    ws3.cell(ri3+3, 1, "Gerado em:").font = Font(bold=True)
    ws3.cell(ri3+3, 2, str(date.today()))
    for ci, w in enumerate([14,14,15,13,15,14], 1):
        ws3.column_dimensions[get_column_letter(ci)].width = w

    out = io.BytesIO()
    wb.save(out); out.seek(0)
    return out


# ─── Templates embutidos ──────────────────────────────────────────────────────
TMPL_BASE = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{% block title %}Conciliação Stone{% endblock %}</title>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
<link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">
<style>
  :root {
    --stone-green: #00C851;
    --ca-blue:     #1F4E79;
    --bg-dark:     #0f172a;
    --bg-card:     #1e293b;
    --text-muted:  #94a3b8;
    --bs-body-color: #e2e8f0;
    --bs-body-bg: #0f172a;
    --bs-secondary-color: #94a3b8;
  }
  body {
    background: var(--bg-dark) !important;
    color: #e2e8f0 !important;
    font-family: 'Segoe UI', system-ui, sans-serif;
  }
  p, span, div, li, td, th, label, small, .small { color: #e2e8f0; }
  .text-muted, .text-secondary { color: #94a3b8 !important; }
  .navbar {
    background: linear-gradient(135deg, #0f172a 0%, #1e3a5f 100%);
    border-bottom: 1px solid #334155;
  }
  .navbar-brand {
    font-weight: 700;
    font-size: 1.2rem;
    color: var(--stone-green) !important;
  }
  .card {
    background: var(--bg-card);
    border: 1px solid #334155;
    border-radius: 12px;
  }
  .card-header {
    background: rgba(31,78,121,0.4);
    border-bottom: 1px solid #334155;
    font-weight: 600;
  }
  .btn-stone {
    background: var(--stone-green);
    color: #000;
    font-weight: 600;
    border: none;
  }
  .btn-stone:hover { background: #00a847; color: #000; }
  .badge-conectado { background: #166534; color: #bbf7d0; }
  .badge-desconectado { background: #7f1d1d; color: #fecaca; }
  .stat-card {
    background: rgba(30,41,59,0.8);
    border: 1px solid #334155;
    border-radius: 10px;
    padding: 1rem 1.5rem;
    text-align: center;
  }
  .stat-num {
    font-size: 1.8rem;
    font-weight: 700;
    color: var(--stone-green);
  }
  .stat-label {
    font-size: 0.8rem;
    color: var(--text-muted);
    text-transform: uppercase;
    letter-spacing: 0.05em;
  }
  .table-dark { --bs-table-bg: transparent; }
  .table td, .table th { border-color: #334155; }
  .status-ok  { background: rgba(0,200,81,0.12) !important; }
  .status-atl { background: rgba(0,200,81,0.28) !important; }
  .status-err { background: rgba(239,68,68,0.15) !important; }
  .alert { border-radius: 10px; }
  .upload-area {
    border: 2px dashed #334155;
    border-radius: 12px;
    padding: 2.5rem;
    text-align: center;
    cursor: pointer;
    transition: 0.2s;
  }
  .upload-area:hover, .upload-area.drag { border-color: var(--stone-green); background: rgba(0,200,81,0.05); }
  .spinner-stone { color: var(--stone-green); width: 3rem; height: 3rem; }
  footer { border-top: 1px solid #334155; color: var(--text-muted); font-size: 0.8rem; }
  /* Legibilidade em fundo escuro */
  .text-muted { color: #94a3b8 !important; }
  .text-secondary { color: #94a3b8 !important; }
  p { color: #e2e8f0; }
  small { color: #94a3b8; }
  h1,h2,h3,h4,h5,h6 { color: #f1f5f9; }
  .card-header { color: #f1f5f9; }
  .form-label { color: #cbd5e1 !important; }
  label { color: #cbd5e1; }
  .upload-area p, .upload-area small { color: #94a3b8; }
</style>
</head>
<body>
<nav class="navbar navbar-expand-lg navbar-dark px-4 py-3">
  <a class="navbar-brand" href="{{ url_for('index') }}">
    <i class="bi bi-arrow-left-right me-2"></i>Conciliação Stone
  </a>
  <div class="ms-auto d-flex align-items-center gap-3">
    {% if request.endpoint not in ('pagina_login',) %}
    <a href="{{ url_for('ajustes') }}" class="btn btn-sm btn-outline-secondary">
      <i class="bi bi-gear me-1"></i>Ajustes
    </a>
    <span class="text-muted small">{{ usuario }}</span>
    <a href="{{ url_for('logout') }}" class="btn btn-sm btn-outline-danger">
      <i class="bi bi-box-arrow-right me-1"></i>Sair
    </a>
    {% endif %}
  </div>
</nav>

<div class="container py-4">
  {% with msgs = get_flashed_messages(with_categories=true) %}
    {% for cat, msg in msgs %}
    <div class="alert alert-{{ 'success' if cat == 'success' else 'danger' if cat == 'danger' else 'info' }} alert-dismissible fade show">
      {{ msg }}
      <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
    </div>
    {% endfor %}
  {% endwith %}

  {% block content %}{% endblock %}
</div>

<footer class="text-center py-3 mt-4">
  Mix Shop Limpeza Bem Estar — CNPJ 51.103.649/0001-79 &nbsp;|&nbsp; Conciliação Stone ↔ Conta Azul
</footer>

<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/js/bootstrap.bundle.min.js"></script>
{% block scripts %}{% endblock %}
</body>
</html>"""

TMPL_LOGIN = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Login — Conciliação Stone</title>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
<link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">
<style>
  body { background: #f0f2f5; min-height: 100vh; display: flex; align-items: center; justify-content: center; }
  .login-card { background: #fff; border-radius: 16px; box-shadow: 0 4px 32px rgba(0,0,0,0.12); padding: 2.5rem; width: 100%; max-width: 380px; }
  .btn-stone { background: #00C851; color: #000; font-weight: 700; border: none; padding: .75rem; }
  .btn-stone:hover { background: #00a847; color: #000; }
  .form-control { border-radius: 8px; padding: .65rem 1rem; }
  h4 { color: #1a1a2e; }
  .text-stone { color: #00C851; }
</style>
</head>
<body>
<div class="login-card">
  <div class="text-center mb-4">
    <i class="bi bi-arrow-left-right display-5 text-stone"></i>
    <h4 class="mt-2 fw-bold">Stone → Conta Azul</h4>
    <p class="text-muted small">Conciliação automática de cartões e PIX</p>
  </div>
  {% if erro %}
  <div class="alert alert-danger py-2 small">{{ erro }}</div>
  {% endif %}
  <form method="POST">
    <div class="mb-3">
      <label class="form-label fw-semibold small text-secondary">Usuário</label>
      <input type="text" name="usuario" class="form-control"
             placeholder="admin" autofocus autocomplete="username">
    </div>
    <div class="mb-4">
      <label class="form-label fw-semibold small text-secondary">Senha de acesso</label>
      <input type="password" name="senha" class="form-control"
             autocomplete="current-password" required>
    </div>
    <button type="submit" class="btn btn-stone w-100 rounded-3">
      <i class="bi bi-box-arrow-in-right me-2"></i>Entrar
    </button>
  </form>
</div>
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/js/bootstrap.bundle.min.js"></script>
</body>
</html>"""

TMPL_INDEX = TMPL_BASE.replace(
    "{% block content %}{% endblock %}",
    """{% block content %}
<!-- Status bar -->
<div class="row g-3 mb-4">
  <div class="col-md-6">
    <div class="card h-100">
      <div class="card-body d-flex align-items-center gap-3">
        <i class="bi bi-credit-card-2-front display-6 text-success"></i>
        <div>
          <div class="fw-bold">Stone</div>
          <span class="badge bg-success">Pronto para importar</span>
          <div class="text-muted small mt-1">Mix Shop — Conta 19688616-2</div>
        </div>
      </div>
    </div>
  </div>
  <div class="col-md-6">
    <div class="card h-100">
      <div class="card-body d-flex align-items-center gap-3">
        <i class="bi bi-cloud display-6 {{ 'text-success' if ca_conectado else 'text-danger' }}"></i>
        <div>
          <div class="fw-bold">Conta Azul</div>
          {% if ca_conectado %}
            <span class="badge badge-conectado">Conectado</span>
            <a href="{{ url_for('desconectar_ca') }}" class="btn btn-sm btn-outline-danger ms-2 py-0">Desconectar</a>
            <div class="text-muted small mt-1">API v2 — tokens ativos</div>
          {% else %}
            <span class="badge badge-desconectado">Não conectado</span>
            <a href="{{ url_for('conectar_ca') }}" class="btn btn-sm btn-outline-success ms-2 py-0">
              <i class="bi bi-box-arrow-in-right me-1"></i>Conectar agora
            </a>
          {% endif %}
        </div>
      </div>
    </div>
  </div>
</div>

<div class="row g-4 mb-4">
  <div class="col-lg-7">
    <div class="card h-100" style="border-color: {{ '#00C851' if ca_conectado else '#475569' }};">
      <div class="card-header" style="background: {{ 'rgba(0,200,81,0.1)' if ca_conectado else 'rgba(71,85,105,0.3)' }};">
        <div class="d-flex align-items-center gap-2">
          <i class="bi bi-lightning-charge-fill {{ 'text-success' if ca_conectado else 'text-muted' }}"></i>
          <span class="fw-bold">Conciliação Automática no Conta Azul</span>
          {% if ca_conectado %}
            <span class="badge bg-success ms-auto">Disponível</span>
          {% else %}
            <span class="badge bg-secondary ms-auto">Requer conexão CA</span>
          {% endif %}
        </div>
      </div>
      <div class="card-body">
        <p class="text-muted small mb-3">
          Cruza cada venda do relatório Stone com a conta a receber correspondente no Conta Azul
          e <strong>atualiza automaticamente</strong> a taxa e o valor líquido via API.
        </p>
        <div class="upload-area" id="uploadAreaConc"
             ondragover="event.preventDefault();this.classList.add('drag')"
             ondragleave="this.classList.remove('drag')"
             ondrop="event.preventDefault();this.classList.remove('drag');window._handleFile(event.dataTransfer.files[0])">
          <i class="bi bi-file-earmark-spreadsheet display-5 text-success mb-2"></i>
          <p class="mb-2 fw-semibold">Arraste o relatório Stone aqui</p>
          <label style="cursor:pointer;display:inline-block;padding:.4rem 1rem;border:1px solid #00C851;border-radius:6px;color:#00C851;font-size:.9rem;margin-top:.3rem">
            <i class="bi bi-folder2-open me-1"></i>Selecionar arquivo Excel / CSV
            <input type="file" id="arquivoConc" accept=".xlsx,.xls,.csv"
                   style="position:absolute;width:1px;height:1px;opacity:0"
                   onchange="window._handleFile(this.files[0])">
          </label>
        </div>
        <div id="nomeConc" class="mt-2 fw-semibold" style="display:none;color:#00C851"></div>
        <div class="d-flex gap-2 mt-3">
          <button class="btn btn-stone px-4" id="btnProcessar" disabled>
            <i class="bi bi-search me-1"></i>Buscar e Cruzar
          </button>
          {% if not ca_conectado %}
          <a href="{{ url_for('conectar_ca') }}" class="btn btn-outline-success">
            <i class="bi bi-plug me-1"></i>Conectar CA primeiro
          </a>
          {% endif %}
        </div>
      </div>
    </div>
  </div>

  <div class="col-lg-5">
    <div class="card h-100">
      <div class="card-header">
        <i class="bi bi-file-earmark-excel me-2 text-success"></i>
        <span class="fw-bold">Gerar Planilha com Taxas</span>
      </div>
      <div class="card-body">
        <p class="text-muted small mb-3">
          Gera planilha formatada (3 abas: Detalhe, Por Recebimento, Resumo) sem precisar conectar o CA.
        </p>
        <form action="{{ url_for('gerar_planilha') }}" method="POST" enctype="multipart/form-data">
          <label class="upload-area d-block mb-3" for="arquivoPlilha" style="padding:1.5rem;cursor:pointer">
            <i class="bi bi-table text-success mb-1 fs-3"></i>
            <p class="mb-0 small fw-semibold">Clique aqui para selecionar o arquivo Stone</p>
            <input type="file" id="arquivoPlilha" name="arquivo" accept=".xlsx,.xls,.csv"
                   style="display:none" onchange="this.form.querySelector('button').disabled=false; this.form.querySelector('span').textContent=this.files[0].name">
          </label>
          <span class="text-muted small d-block mb-2" style="min-height:1.2em"></span>
          <button type="submit" class="btn btn-outline-success w-100" disabled>
            <i class="bi bi-download me-1"></i>Baixar Planilha
          </button>
        </form>
      </div>
    </div>
  </div>
</div>

<div id="loading" style="display:none" class="text-center py-4">
  <div class="spinner-border spinner-stone" role="status"></div>
  <p class="mt-3 text-muted">Lendo relatório Stone e buscando parcelas no Conta Azul…</p>
</div>

<div id="resultado" style="display:none">
  <div class="row g-3 mb-3" id="stats"></div>
  <div class="card mb-3">
    <div class="card-body d-flex flex-wrap gap-2 align-items-center">
      <span class="text-muted small me-auto" id="infoResultado"></span>
      {% if ca_conectado %}
      <button class="btn btn-success px-4" id="btnAtualizarTudo">
        <i class="bi bi-cloud-upload-fill me-2"></i>Atualizar TUDO no CA
      </button>
      <button class="btn btn-outline-warning" id="btnAtualizarSel">
        <i class="bi bi-cloud-upload me-1"></i>Atualizar Selecionados
      </button>
      {% endif %}
      <a href="{{ url_for('exportar') }}" class="btn btn-outline-secondary" id="btnExportar">
        <i class="bi bi-download me-1"></i>Exportar xlsx
      </a>
      <input type="text" id="filtro" class="form-control form-control-sm bg-dark text-light border-secondary"
             placeholder="Filtrar…" style="width:160px">
    </div>
  </div>
  <div class="card">
    <div class="card-body p-0" style="overflow-x:auto; max-height:520px; overflow-y:auto;">
      <table class="table table-dark table-sm mb-0" id="tabela">
        <thead style="position:sticky;top:0;background:#1e293b;z-index:1;">
          <tr>
            <th><input type="checkbox" id="selAll"></th>
            <th>Data Venda</th><th>Recebimento</th><th>Tipo</th><th>Bandeira</th>
            <th class="text-end">Bruto</th><th class="text-end">Taxa</th><th class="text-end">Líquido</th>
            <th>NSU Stone</th><th>Match</th><th>CA Vencimento</th><th>Status</th><th>CA atualizado</th>
          </tr>
        </thead>
        <tbody id="tbody"></tbody>
      </table>
    </div>
  </div>
  {% if not ca_conectado %}
  <div class="alert alert-info mt-3">
    <i class="bi bi-info-circle me-2"></i>
    Para aplicar as correções no Conta Azul,
    <a href="{{ url_for('conectar_ca') }}" class="alert-link">conecte sua conta</a> e processe o arquivo novamente.
  </div>
  {% endif %}
</div>

<script>
let dadosGlobais = null;
let _arquivoConc = null;

window._handleFile = function(f) {
  if (!f) return;
  _arquivoConc = f;
  const nomEl = document.getElementById('nomeConc');
  const btn   = document.getElementById('btnProcessar');
  if (nomEl) { nomEl.textContent = f.name + ' (' + (f.size/1024).toFixed(0) + ' KB)'; nomEl.style.display = 'block'; }
  if (btn)   { btn.disabled = false; }
};

async function _enviarEAguardar(arquivo) {
  // Envia arquivo e aguarda resultado via polling — reenvia se job sumir (ex: restart do servidor)
  const ini = Date.now();
  let jobId = null;
  let tentativas = 0;
  const MAX_TENTATIVAS = 2;

  const _enviar = async () => {
    const fd = new FormData();
    fd.append('arquivo', arquivo);
    const r0 = await fetch('/processar', {method:'POST', body:fd});
    const j0 = await r0.json();
    if (j0.erro) throw new Error(j0.erro);
    if (!j0.job_id) throw new Error('Resposta inesperada do servidor.');
    return j0.job_id;
  };

  jobId = await _enviar();

  while (Date.now() - ini < 300000) {
    await new Promise(r => setTimeout(r, 2500));
    const r = await fetch('/status/' + jobId);
    if (r.status === 202) continue; // ainda pendente
    if (r.status === 404 && tentativas < MAX_TENTATIVAS) {
      // Servidor reiniciou — reenviar arquivo automaticamente
      tentativas++;
      jobId = await _enviar();
      continue;
    }
    const d = await r.json();
    if (!r.ok) throw new Error(d.erro || 'Erro no processamento');
    return d;
  }
  throw new Error('Tempo esgotado. Tente novamente.');
}

document.addEventListener('DOMContentLoaded', function() {
  const btn = document.getElementById('btnProcessar');
  if (btn) {
    btn.addEventListener('click', async () => {
      if (!_arquivoConc) { alert('Selecione um arquivo primeiro.'); return; }
      document.getElementById('loading').style.display = 'block';
      document.getElementById('resultado').style.display = 'none';
      btn.disabled = true;
      try {
        const d = await _enviarEAguardar(_arquivoConc);
        dadosGlobais = d;
        renderizar(d);
      } catch(e) {
        alert('Erro de comunicacao: ' + e);
      } finally {
        document.getElementById('loading').style.display = 'none';
        btn.disabled = false;
      }
    });
  }
});

// btn click handled in DOMContentLoaded above

function fmt(v) {
  return 'R$ ' + Number(v).toLocaleString('pt-BR', {minimumFractionDigits:2, maximumFractionDigits:2});
}

function renderizar(d) {
  const pct = d.total ? Math.round(d.conciliados/d.total*100) : 0;
  document.getElementById('infoResultado').textContent =
    d.total + ' vendas processadas — ' + (d.parcelas_ca_total||0) + ' parcelas encontradas no CA';
  document.getElementById('stats').innerHTML =
    '<div class="col-6 col-md-2"><div class="stat-card"><div class="stat-num">' + d.total + '</div><div class="stat-label">Vendas</div></div></div>' +
    '<div class="col-6 col-md-2"><div class="stat-card"><div class="stat-num text-success">' + d.conciliados + '</div><div class="stat-label">Conciliadas (' + pct + '%)</div></div></div>' +
    '<div class="col-6 col-md-2"><div class="stat-card"><div class="stat-num text-danger">' + d.nao_encontrados + '</div><div class="stat-label">Não encontradas</div></div></div>' +
    '<div class="col-6 col-md-2"><div class="stat-card"><div class="stat-num">' + fmt(d.total_bruto) + '</div><div class="stat-label">Total Bruto</div></div></div>' +
    '<div class="col-6 col-md-2"><div class="stat-card"><div class="stat-num text-warning">' + fmt(d.total_taxa) + '</div><div class="stat-label">Total Taxas</div></div></div>' +
    '<div class="col-6 col-md-2"><div class="stat-card"><div class="stat-num text-success">' + fmt(d.total_liquido) + '</div><div class="stat-label">Total Líquido</div></div></div>';

  const tbody = document.getElementById('tbody');
  tbody.innerHTML = '';
  d.resultados.forEach(r => {
    const ok  = r.status === 'CONCILIADO';
    const atl = r.atualizado;
    const tr  = document.createElement('tr');
    tr.className = ok ? (atl ? 'status-atl' : 'status-ok') : 'status-err';
    const tipoCor = r.tipo === 'PIX' ? 'info' : r.tipo === 'Crédito' ? 'primary' : 'secondary';
    tr.innerHTML =
      '<td><input type="checkbox" class="sel-row" value="' + r.ca_id + '" ' + (!ok?'disabled':'') + '></td>' +
      '<td>' + r.data_venda + '</td>' +
      '<td>' + r.data_recebimento + '</td>' +
      '<td><span class="badge bg-' + tipoCor + '">' + r.tipo + '</span></td>' +
      '<td class="text-muted small">' + r.bandeira + '</td>' +
      '<td class="text-end">' + fmt(r.bruto) + '</td>' +
      '<td class="text-end text-warning">' + fmt(r.taxa) + '</td>' +
      '<td class="text-end text-success">' + fmt(r.liquido) + '</td>' +
      '<td class="small text-muted">' + (r.nsu_stone||'—') + '</td>' +
      '<td><span class="badge bg-secondary" style="font-size:.7rem">' + r.metodo_match + '</span></td>' +
      '<td class="small">' + (r.ca_vencimento||'—') + '</td>' +
      '<td><span class="badge ' + (ok?'bg-success':'bg-danger') + '">' + r.status + '</span></td>' +
      '<td class="text-center">' + (atl ? '<i class="bi bi-check-circle-fill text-success"></i>' : (ok ? '<i class="bi bi-clock text-warning"></i>' : '—')) + '</td>';
    tbody.appendChild(tr);
  });
  document.getElementById('resultado').style.display = 'block';
  window.scrollTo({top: document.getElementById('resultado').offsetTop - 80, behavior:'smooth'});
}

document.getElementById('filtro').addEventListener('input', function() {
  const q = this.value.toLowerCase();
  document.querySelectorAll('#tbody tr').forEach(tr => {
    tr.style.display = tr.textContent.toLowerCase().includes(q) ? '' : 'none';
  });
});

document.getElementById('selAll').addEventListener('change', function() {
  document.querySelectorAll('.sel-row:not(:disabled)').forEach(cb => cb.checked = this.checked);
});

const btnTudo = document.getElementById('btnAtualizarTudo');
if (btnTudo) btnTudo.addEventListener('click', () => executarAtualizacao([]));

const btnSel = document.getElementById('btnAtualizarSel');
if (btnSel) {
  btnSel.addEventListener('click', () => {
    const ids = [...document.querySelectorAll('.sel-row:checked')].map(cb => cb.value);
    if (!ids.length) { alert('Selecione ao menos uma linha conciliada.'); return; }
    executarAtualizacao(ids);
  });
}

async function executarAtualizacao(ids) {
  const label = ids.length ? ids.length + ' parcela(s) selecionada(s)' : 'TODAS as parcelas conciliadas';
  if (!confirm('Atualizar ' + label + ' no Conta Azul com taxa e valor liquido da Stone? Essa acao nao pode ser desfeita.')) return;
  if (btnTudo) btnTudo.disabled = true;
  if (btnSel)  btnSel.disabled  = true;
  try {
    const r   = await fetch('/atualizar-ca', {
      method: 'POST',
      headers: {'Content-Type':'application/json'},
      body: JSON.stringify({ids})
    });
    const res = await r.json();
    if (res.erro) { alert('Erro: ' + res.erro); return; }
    let msg = '✅ ' + res.atualizados + ' parcela(s) atualizada(s) no Conta Azul.';
    if (res.erros.length) msg += ' | ' + res.erros.length + ' erro(s) - verifique o log.';
    alert(msg);
    location.reload();
  } catch(e) {
    alert('Erro de comunicação: ' + e);
  } finally {
    if (btnTudo) btnTudo.disabled = false;
    if (btnSel)  btnSel.disabled  = false;
  }
}
</script>
{% endblock %}"""
)

TMPL_AJUSTES = TMPL_BASE.replace(
    "{% block content %}{% endblock %}",
    """{% block content %}
<div class="row g-4">
  <div class="col-lg-8">
    <div class="card">
      <div class="card-header">
        <i class="bi bi-sliders me-2"></i>Configurações de Conciliação
      </div>
      <div class="card-body">
        <form method="POST">
          <h6 class="text-warning mb-3">
            <i class="bi bi-building me-2"></i>Período da Filial na Conta Matriz
          </h6>
          <p class="text-muted small mb-3">
            Durante este período, algumas vendas da filial foram recebidas na conta da matriz.
            O sistema vai <strong>sinalizar</strong> essas transações para revisão manual.
          </p>
          <div class="row g-3 mb-4">
            <div class="col-md-4">
              <label class="form-label text-muted small">CNPJ da Filial</label>
              <input type="text" name="filial_cnpj" class="form-control bg-dark text-light border-secondary"
                     placeholder="XX.XXX.XXX/XXXX-XX"
                     value="{{ config.get('filial_cnpj', '') }}">
            </div>
            <div class="col-md-4">
              <label class="form-label text-muted small">Data Início (filial na matriz)</label>
              <input type="date" name="filial_data_inicio" class="form-control bg-dark text-light border-secondary"
                     value="{{ config.get('filial_data_inicio', '') }}">
            </div>
            <div class="col-md-4">
              <label class="form-label text-muted small">Data Fim (filial separada)</label>
              <input type="date" name="filial_data_fim" class="form-control bg-dark text-light border-secondary"
                     value="{{ config.get('filial_data_fim', '') }}">
            </div>
          </div>
          <hr class="border-secondary mb-4">
          <h6 class="text-warning mb-3">
            <i class="bi bi-person-badge me-2"></i>Período de Transição de Titularidade
          </h6>
          <p class="text-muted small mb-3">
            Durante a transição contratual, algumas vendas podem não aparecer no extrato Stone.
          </p>
          <div class="row g-3 mb-4">
            <div class="col-md-6">
              <label class="form-label text-muted small">Data Início da Transição</label>
              <input type="date" name="transicao_inicio" class="form-control bg-dark text-light border-secondary"
                     value="{{ config.get('transicao_inicio', '') }}">
            </div>
            <div class="col-md-6">
              <label class="form-label text-muted small">Data Fim da Transição</label>
              <input type="date" name="transicao_fim" class="form-control bg-dark text-light border-secondary"
                     value="{{ config.get('transicao_fim', '') }}">
            </div>
          </div>
          <div class="d-flex gap-2">
            <button type="submit" class="btn btn-stone px-4">
              <i class="bi bi-check-lg me-2"></i>Salvar Configurações
            </button>
            <a href="{{ url_for('index') }}" class="btn btn-outline-secondary px-4">
              <i class="bi bi-arrow-left me-2"></i>Voltar
            </a>
          </div>
        </form>
      </div>
    </div>
  </div>
  <div class="col-lg-4">
    <div class="card mb-3">
      <div class="card-header"><i class="bi bi-info-circle me-2"></i>Como funciona</div>
      <div class="card-body">
        <ol class="text-muted small ps-3">
          <li class="mb-2">Exporte o relatório de vendas na <strong>Stone</strong> (Excel ou CSV)</li>
          <li class="mb-2">Importe o arquivo na tela inicial</li>
          <li class="mb-2">O sistema cruza cada venda com as contas a receber do <strong>Conta Azul</strong></li>
          <li class="mb-2">As taxas Stone (MDR + unificado) são calculadas automaticamente</li>
          <li class="mb-2">Você revisa e clica em <strong>"Atualizar CA"</strong></li>
          <li class="mb-0">Ou exporta a planilha para ajustes manuais</li>
        </ol>
      </div>
    </div>
    <div class="card">
      <div class="card-header"><i class="bi bi-exclamation-triangle me-2"></i>Casos especiais</div>
      <div class="card-body">
        <div class="text-muted small">
          <p><strong class="text-warning">Filial na matriz:</strong> vendas da filial recebidas na conta matriz são marcadas em <span class="badge bg-warning text-dark">amarelo</span>.</p>
          <p class="mb-0"><strong class="text-warning">Transição de titular:</strong> vendas do período transitório são marcadas para verificação manual.</p>
        </div>
      </div>
    </div>
  </div>
</div>
{% endblock %}"""
)


# ─── Helpers de render ────────────────────────────────────────────────────────
def render(template_str: str, **ctx):
    from flask import Response
    html = render_template_string(template_str, **ctx)
    return Response(html, content_type="text/html; charset=utf-8")


@app.after_request
def set_utf8(response):
    if response.content_type.startswith("text/html"):
        response.headers["Content-Type"] = "text/html; charset=utf-8"
    return response


# ─── Auth helpers ─────────────────────────────────────────────────────────────
def requer_login(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("usuario"):
            return redirect(url_for("pagina_login"))
        return f(*args, **kwargs)
    return decorated


def _get_ca_access_token() -> str:
    """Obtém token CA da session ou do arquivo persistido."""
    t = session.get("ca_access_token", "")
    if not t:
        t, r = _carregar_tokens()
        if t:
            session.permanent = True
            session["ca_access_token"]  = t
            session["ca_refresh_token"] = r
    return t

def ca_conectado() -> bool:
    return bool(_get_ca_access_token())


# ─── Rotas ────────────────────────────────────────────────────────────────────
@app.route("/login", methods=["GET", "POST"])
def pagina_login():
    if session.get("usuario"):
        return redirect(url_for("index"))
    erro = None
    if request.method == "POST":
        u = request.form.get("usuario", "").strip()
        s = request.form.get("senha", "").strip()
        senha_ok   = os.environ.get("APP_SENHA") or os.environ.get("APP_PASSWORD", "mixshop2024")
        usuario_ok = os.environ.get("APP_USUARIO", "admin")
        if (not u or u == usuario_ok) and s == senha_ok:
            session.permanent = True
            session["usuario"] = u or usuario_ok
            return redirect(url_for("index"))
        erro = "Usuário ou senha incorretos."
    return render(TMPL_LOGIN, erro=erro)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("pagina_login"))


@app.route("/")
@requer_login
def index():
    return render(TMPL_INDEX,
                  ca_conectado=ca_conectado(),
                  usuario=session.get("usuario"))


@app.route("/conectar-ca")
@requer_login
def conectar_ca():
    import urllib.parse
    state = secrets.token_urlsafe(16)
    session["oauth_state"] = state
    params = urllib.parse.urlencode({
        "response_type": "code",
        "client_id":     CA_CLIENT_ID,
        "redirect_uri":  CA_REDIRECT_URI,
        "state":         state,
        "scope":         "openid profile aws.cognito.signin.user.admin",
    })
    target = f"https://login.contaazul.com/#/oauth/authorize?{params}"
    return f"""<!DOCTYPE html>
<html><head><meta charset="UTF-8"><title>Conectando Conta Azul...</title></head>
<body><p style="font-family:sans-serif;text-align:center;margin-top:3rem">
Redirecionando para o Conta Azul...</p>
<script>window.location.href = {repr(target)};</script>
</body></html>"""


@app.route("/callback")
def callback():
    if not session.get("usuario"):
        return redirect(url_for("pagina_login"))

    code  = request.args.get("code")
    state = request.args.get("state")
    error = request.args.get("error")

    log.info("Callback CA: code=%s state=%s error=%s", bool(code), state, error)

    if error:
        flash(f"Autorização cancelada: {error}", "danger")
        return redirect(url_for("index"))

    if not code:
        flash("Código de autorização não recebido.", "danger")
        return redirect(url_for("index"))

    if state != session.get("oauth_state"):
        flash("Estado OAuth inválido. Tente novamente.", "danger")
        return redirect(url_for("index"))

    try:
        r = requests.post(
            CA_TOKEN_URL,
            headers={
                "Authorization":  _ca_basic_auth(),
                "Content-Type":   "application/x-www-form-urlencoded",
            },
            data={
                "grant_type":   "authorization_code",
                "code":         code,
                "redirect_uri": CA_REDIRECT_URI,
            },
            timeout=30,
        )
        r.raise_for_status()
        d = r.json()
        new_at = d["access_token"]
        new_rt = d.get("refresh_token", "")
        session.permanent = True
        session["ca_access_token"]  = new_at
        session["ca_refresh_token"] = new_rt
        _salvar_tokens(new_at, new_rt)
        session.pop("oauth_state", None)
        flash("Conta Azul conectado com sucesso! ✅", "success")
    except Exception as e:
        log.error("Erro token CA: %s", e)
        flash(f"Erro ao obter token do Conta Azul: {e}", "danger")

    return redirect(url_for("index"))

@app.route("/oauth-relay")
def oauth_relay():
    """Relay OAuth code from Conta Azul to local server."""
    code = request.args.get("code", "")
    state = request.args.get("state", "")
    if not code:
        return "Código não recebido.", 400
    local_url = f"http://localhost:7474/oauth-relay?code={code}&state={state}"
    return redirect(local_url)
@app.route("/desconectar-ca")
@requer_login
def desconectar_ca():
    session.pop("ca_access_token",  None)
    session.pop("ca_refresh_token", None)
    _limpar_tokens()
    flash("Conta Azul desconectado.", "info")
    return redirect(url_for("index"))


def _ca_bearer_tokens(access_token: str) -> dict:
    """Versão sem session para uso em background threads."""
    return {"Authorization": f"Bearer {access_token}", "Content-Type": "application/json"}


def _refresh_token_bg(refresh_token: str):
    """Renova token sem depender de session. Retorna (novo_access, novo_refresh) ou (None, None)."""
    try:
        r = requests.post(
            CA_TOKEN_URL,
            headers={"Authorization": _ca_basic_auth(), "Content-Type": "application/x-www-form-urlencoded"},
            data={"grant_type": "refresh_token", "refresh_token": refresh_token},
            timeout=30,
        )
        if r.ok:
            d = r.json()
            return d["access_token"], d.get("refresh_token", refresh_token)
    except Exception as e:
        log.error("Erro ao renovar token (bg): %s", e)
    return None, None


def buscar_parcelas_ca_bg(data_de: date, data_ate: date, access_token: str, refresh_token: str) -> list:
    """Versão de buscar_parcelas_ca sem depender de session Flask."""
    parcelas = []
    pagina   = 1
    tamanho  = 100
    max_pag  = 30
    data_ate_ext = data_ate + timedelta(days=7)

    while pagina <= max_pag:
        params = {
            "pagina":              pagina,
            "tamanho_pagina":      tamanho,
            "data_vencimento_de":  str(data_de),
            "data_vencimento_ate": str(data_ate_ext),
            "status":              ["EM_ABERTO", "ATRASADO"],
        }
        try:
            hdrs = _ca_bearer_tokens(access_token)
            r = requests.get(f"{CA_API_BASE}/v1/financeiro/eventos-financeiros/contas-a-receber/buscar",
                             headers=hdrs, params=params, timeout=15)
            if r.status_code == 401 and refresh_token:
                new_at, new_rt = _refresh_token_bg(refresh_token)
                if new_at:
                    access_token, refresh_token = new_at, new_rt
                    hdrs = _ca_bearer_tokens(access_token)
                    r = requests.get(f"{CA_API_BASE}/v1/financeiro/eventos-financeiros/contas-a-receber/buscar",
                                     headers=hdrs, params=params, timeout=15)
            r.raise_for_status()
            data = r.json()
        except Exception as e:
            log.error("buscar_parcelas_ca_bg pag %d: %s", pagina, e)
            break

        items = data if isinstance(data, list) else data.get("resultado") or data.get("items") or []
        if not items:
            break
        parcelas.extend(items)
        total_paginas = data.get("total_paginas") if isinstance(data, dict) else None
        if total_paginas and pagina >= total_paginas:
            break
        if len(items) < tamanho:
            break
        pagina += 1

    log.info("buscar_parcelas_ca_bg: %d parcelas em %d paginas", len(parcelas), pagina)
    return parcelas


def _processar_em_background(job_id: str, tmp_path: str, ext: str, access_token: str, refresh_token: str):
    """Executa o processamento pesado fora do request para evitar timeout do Render (30s)."""
    try:
        # Ler arquivo Stone
        try:
            df = ler_stone(tmp_path)
        except Exception as e:
            log.error("Job %s: erro ao ler Stone: %s", job_id, e)
            with _jobs_lock:
                _jobs[job_id] = {"status": "erro", "data": {"erro": f"Erro ao ler arquivo: {e}"}, "ts": time.time()}
            return
        finally:
            try: os.unlink(tmp_path)
            except Exception: pass

        if df.empty:
            with _jobs_lock:
                _jobs[job_id] = {"status": "erro", "data": {"erro": "Nenhuma venda APROVADA encontrada."}, "ts": time.time()}
            return

        data_min = df["data_venda"].min()
        data_max = df["data_venda"].max()

        # Buscar parcelas CA usando tokens diretamente (sem session)
        parcelas_ca = []
        if access_token:
            try:
                parcelas_ca = buscar_parcelas_ca_bg(data_min, data_max, access_token, refresh_token)
                log.info("Job %s: %d parcelas CA", job_id, len(parcelas_ca))
            except Exception as e:
                log.error("Job %s: erro buscar CA: %s", job_id, e)

        resultados = cruzar(df, parcelas_ca)

        # Salvar resultados em arquivo temporário
        tmp_res_path = None
        try:
            tmp_res = tempfile.NamedTemporaryFile(suffix=".json", delete=False, mode="w", encoding="utf-8")
            json.dump(resultados, tmp_res, default=str)
            tmp_res.close()
            tmp_res_path = tmp_res.name
        except Exception as e:
            log.error("Job %s: erro salvar resultados: %s", job_id, e)

        total_bruto   = round(sum(r["bruto"]   for r in resultados), 2)
        total_liquido = round(sum(r["liquido"] for r in resultados), 2)
        total_taxa    = round(sum(r["taxa"]    for r in resultados), 2)
        conciliados   = sum(1 for r in resultados if r["status"] == "CONCILIADO")

        resp_data = {
            "total":             len(resultados),
            "conciliados":       conciliados,
            "nao_encontrados":   len(resultados) - conciliados,
            "total_bruto":       total_bruto,
            "total_liquido":     total_liquido,
            "total_taxa":        total_taxa,
            "ca_conectado":      bool(access_token),
            "parcelas_ca_total": len(parcelas_ca),
            "resultados":        resultados,
            "_tmp_path":         tmp_res_path,  # para /status guardar no session
        }
        with _jobs_lock:
            _jobs[job_id] = {"status": "ok", "data": resp_data, "ts": time.time()}
        log.info("Job %s concluido: %d resultados", job_id, len(resultados))

    except Exception as e:
        log.error("Job %s: erro inesperado: %s", job_id, e, exc_info=True)
        with _jobs_lock:
            _jobs[job_id] = {"status": "erro", "data": {"erro": f"Erro interno: {e}"}, "ts": time.time()}


@app.route("/processar", methods=["POST"])
@requer_login
def processar():
    _limpar_jobs_antigos()
    arquivo = request.files.get("arquivo")
    if not arquivo or not arquivo.filename:
        return jsonify({"erro": "Nenhum arquivo enviado."}), 400

    ext = arquivo.filename.lower().rsplit(".", 1)[-1]
    if ext not in ("xlsx", "xls", "csv"):
        return jsonify({"erro": "Envie um arquivo .xlsx ou .csv da Stone."}), 400

    # Salvar arquivo imediatamente (antes de retornar da request)
    try:
        with tempfile.NamedTemporaryFile(suffix=f".{ext}", delete=False) as tmp:
            arquivo.save(tmp.name)
            tmp_path = tmp.name
    except Exception as e:
        return jsonify({"erro": f"Erro ao salvar arquivo: {e}"}), 500

    # Capturar tokens — da session ou do arquivo persistido
    access_token  = session.get("ca_access_token", "")
    refresh_token = session.get("ca_refresh_token", "")
    if not access_token:
        access_token, refresh_token = _carregar_tokens()

    job_id = secrets.token_hex(16)
    with _jobs_lock:
        _jobs[job_id] = {"status": "pendente", "data": None, "ts": time.time()}

    t = threading.Thread(
        target=_processar_em_background,
        args=(job_id, tmp_path, ext, access_token, refresh_token),
        daemon=True,
    )
    t.start()

    # Retorna imediatamente com o job_id — frontend fará polling
    return jsonify({"job_id": job_id}), 202


@app.route("/status/<job_id>")
@requer_login
def status_job(job_id: str):
    with _jobs_lock:
        job = _jobs.get(job_id)
    if job is None:
        return jsonify({"erro": "Job não encontrado."}), 404

    if job["status"] == "pendente":
        return jsonify({"status": "pendente"}), 202

    if job["status"] == "erro":
        return jsonify(job["data"]), 500

    # ok — guardar path no session e retornar dados
    data = dict(job["data"])
    tmp_path = data.pop("_tmp_path", None)
    if tmp_path:
        session["ultimo_resultado_path"] = tmp_path
    # Limpar job da memória após entrega
    with _jobs_lock:
        _jobs.pop(job_id, None)
    resp_json = json.dumps(data, default=str, ensure_ascii=False)
    return app.response_class(resp_json, mimetype="application/json")


@app.route("/atualizar-ca", methods=["POST"])
@requer_login
def atualizar_ca_route():
    if not ca_conectado():
        return jsonify({"erro": "Conta Azul não conectado."}), 403

    dados = request.json or {}
    ids_sel = set(dados.get("ids", []))

    path = session.get("ultimo_resultado_path")
    if not path or not os.path.exists(path):
        return jsonify({"erro": "Processe um arquivo primeiro."}), 400

    with open(path, "r", encoding="utf-8") as f:
        resultados = json.load(f)
    atualizados = 0
    erros = []

    for r in resultados:
        if r["status"] != "CONCILIADO":
            continue
        if ids_sel and r["ca_id"] not in ids_sel:
            continue
        if r.get("atualizado"):
            continue

        payload_extra = {
            "composicao_valor": {
                "valor_bruto":   r["bruto"],
                "taxa":          r["taxa"],
                "valor_liquido": r["liquido"],
            },
            "metodo_pagamento": r["metodo_ca"],
        }

        res = atualizar_parcela_ca(r["ca_id"], r["ca_versao"], payload_extra)
        if res["ok"]:
            r["atualizado"] = True
            r["erro_patch"] = ""
            atualizados += 1
        else:
            r["atualizado"] = False
            r["erro_patch"] = f"HTTP {res['status']}: {res['body']}"
            erros.append({"id": r["ca_id"], "erro": r["erro_patch"]})

    # Atualizar arquivo temporário com resultados atualizados
    path = session.get("ultimo_resultado_path")
    if path and os.path.exists(path):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(resultados, f, default=str)

    return jsonify({
        "atualizados": atualizados,
        "erros":       erros,
        "total":       len([r for r in resultados if r["status"] == "CONCILIADO"]),
    })


@app.route("/exportar")
@requer_login
def exportar():
    path = session.get("ultimo_resultado_path")
    if not path or not os.path.exists(path):
        flash("Processe um arquivo primeiro.", "warning")
        return redirect(url_for("index"))
    with open(path, "r", encoding="utf-8") as f:
        resultados = json.load(f)
    buf = exportar_xlsx_conciliacao(resultados)
    return send_file(buf, as_attachment=True,
                     download_name="conciliacao_stone.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/gerar-planilha", methods=["POST"])
@requer_login
def gerar_planilha():
    arquivo = request.files.get("arquivo")
    if not arquivo or not arquivo.filename:
        flash("Nenhum arquivo enviado.", "danger")
        return redirect(url_for("index"))

    ext = arquivo.filename.lower().rsplit(".", 1)[-1]
    if ext not in ("xlsx", "xls", "csv"):
        flash("Envie .xlsx ou .csv", "danger")
        return redirect(url_for("index"))

    with tempfile.NamedTemporaryFile(suffix=f".{ext}", delete=False) as tmp:
        arquivo.save(tmp.name)
        tmp_path = tmp.name

    try:
        df = ler_stone(tmp_path)
    except Exception as e:
        flash(f"Erro ao ler arquivo: {e}", "danger")
        return redirect(url_for("index"))
    finally:
        os.unlink(tmp_path)

    if df.empty:
        flash("Nenhuma venda APROVADA encontrada.", "warning")
        return redirect(url_for("index"))

    buf  = gerar_planilha_stone(df)
    dmin = df["data_venda"].min()
    dmax = df["data_venda"].max()
    nome = f"stone_{str(dmin).replace('-','')}_{str(dmax).replace('-','')}.xlsx"

    return send_file(buf, as_attachment=True, download_name=nome,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/ajustes", methods=["GET","POST"])
@requer_login
def ajustes():
    if request.method == "POST":
        config = {k: request.form.get(k,"").strip()
                  for k in ("filial_cnpj","filial_data_inicio","filial_data_fim",
                             "transicao_inicio","transicao_fim")}
        session["config_ajustes"] = json.dumps(config)
        flash("Configurações salvas!", "success")
        return redirect(url_for("ajustes"))
    config = json.loads(session.get("config_ajustes","{}"))
    return render(TMPL_AJUSTES, config=config, usuario=session.get("usuario"))


@app.route("/debug-token")
@requer_login
def debug_token():
    if os.environ.get("FLASK_ENV") == "production":
        return "Não disponível em produção.", 403
    return jsonify({
        "ca_conectado":  ca_conectado(),
        "access_token":  (session.get("ca_access_token","")[:20] + "…") if session.get("ca_access_token") else None,
        "refresh_token": bool(session.get("ca_refresh_token")),
        "redirect_uri":  CA_REDIRECT_URI,
        "client_id":     CA_CLIENT_ID,
    })


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
