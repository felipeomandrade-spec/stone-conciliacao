"""
Conciliação Stone ↔ Conta Azul — Mix Shop Limpeza Bem Estar
CNPJ 51.103.649/0001-79 | Stone conta 19688616-2

Fluxo:
  1. Upload do relatório Stone (xlsx/csv)
  2. OAuth2 Conta Azul (authorization_code)
  3. Busca parcelas EM_ABERTO/ATRASADO no CA por período
  4. Cruza por NSU (preferencial) ou valor bruto + data
  5. PATCH em cada parcela: taxa, valor_liquido, metodo_pagamento
"""

import base64
import io
import json
import logging
import os
import secrets
import tempfile
import unicodedata
from datetime import date, timedelta
from functools import wraps

import pandas as pd
import requests
from flask import (Flask, flash, jsonify, redirect, render_template,
                   request, send_file, session, url_for)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ─── App ──────────────────────────────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-local-mude-em-prod")

logging.basicConfig(level=logging.INFO, format="%(levelname)s %(name)s: %(message)s")
log = logging.getLogger(__name__)

# ─── Conta Azul OAuth2 ────────────────────────────────────────────────────────
CA_CLIENT_ID     = os.environ.get("CA_CLIENT_ID",     "76ign1707cn1v2qb6lgutfk7m9")
CA_CLIENT_SECRET = os.environ.get("CA_CLIENT_SECRET", "cvu7ahkg3mukmmndaimg21enede6sn6sgq51e2l11mte2hbp56l")
CA_REDIRECT_URI  = os.environ.get("CA_REDIRECT_URI",  "https://stone-conciliacao.onrender.com/callback")
CA_SCOPE         = "openid+profile+aws.cognito.signin.user.admin"

CA_AUTH_URL  = "https://login.contaazul.com/#/oauth/authorize"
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
        unif    = parse_br(g("unificado",0))
        taxa    = mdr + unif if (mdr + unif) > 0 else round(bruto - liquido, 2)
        dr      = data_recebimento(dv, tipo)

        # Mapear para metodo_pagamento do CA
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
    token = session.get("ca_access_token", "")
    return {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}


def _refresh_token_se_necessario():
    """Renova o access_token usando o refresh_token se disponível."""
    refresh = session.get("ca_refresh_token")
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
            session["ca_access_token"]  = d["access_token"]
            session["ca_refresh_token"] = d.get("refresh_token", refresh)
            return True
    except Exception as e:
        log.error("Erro ao renovar token: %s", e)
    return False


def ca_get(path: str, params: dict = None):
    r = requests.get(f"{CA_API_BASE}{path}", headers=_ca_bearer(),
                     params=params, timeout=30)
    if r.status_code == 401:
        if _refresh_token_se_necessario():
            r = requests.get(f"{CA_API_BASE}{path}", headers=_ca_bearer(),
                             params=params, timeout=30)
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
    """
    Busca todas as parcelas de contas a receber EM_ABERTO e ATRASADO
    no período de vencimento dado. Pagina automaticamente.
    """
    parcelas = []
    pagina   = 1
    tamanho  = 200

    # Estende o intervalo de vencimento para pegar recebimentos futuros (cartão D+5)
    data_ate_ext = data_ate + timedelta(days=7)

    while True:
        params = {
            "pagina":             pagina,
            "tamanho_pagina":     tamanho,
            "data_vencimento_de": str(data_de),
            "data_vencimento_ate":str(data_ate_ext),
            "status":             ["EM_ABERTO", "ATRASADO"],
        }
        try:
            data = ca_get(
                "/v1/financeiro/eventos-financeiros/contas-a-receber/buscar",
                params=params,
            )
        except Exception as e:
            log.error("Erro buscar parcelas CA: %s", e)
            break

        items = data if isinstance(data, list) else data.get("items", data.get("content", []))
        if not items:
            break
        parcelas.extend(items)
        # Verifica paginação
        total_paginas = data.get("total_paginas") or data.get("totalPages")
        if total_paginas and pagina >= total_paginas:
            break
        if len(items) < tamanho:
            break
        pagina += 1

    return parcelas


def atualizar_parcela_ca(parcela_id: str, versao: int, payload_extra: dict) -> dict:
    """
    PATCH na parcela: atualiza composicao_valor (taxa, valor_liquido, valor_bruto)
    e metodo_pagamento. Retorna {"ok": bool, "status": int, "body": str}.
    """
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


def _vencimento_parcela(p: dict) -> date | None:
    raw = p.get("data_vencimento") or p.get("data_pagamento_previsto")
    if not raw:
        return None
    try:
        return pd.to_datetime(raw).date()
    except Exception:
        return None


def cruzar(vendas_df: pd.DataFrame, parcelas_ca: list) -> list:
    """
    1ª tentativa: cruzar por NSU (Stone ↔ CA)
    2ª tentativa: cruzar por valor bruto + data de vencimento ≈ data_recebimento
    Cada parcela CA é usada no máximo uma vez.
    """
    # Índice por NSU
    ca_por_nsu: dict[str, list] = {}
    for p in parcelas_ca:
        nsu = _nsu_parcela(p)
        if nsu:
            ca_por_nsu.setdefault(nsu, []).append(p)

    # Índice por (valor_bruto, data_vencimento)
    ca_por_valor: dict[tuple, list] = {}
    for p in parcelas_ca:
        v = _valor_bruto_parcela(p)
        d = _vencimento_parcela(p)
        if v:
            ca_por_valor.setdefault((v, d), []).append(p)

    usados: set[str] = set()

    def pegar(pool: list) -> dict | None:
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

        # 1) NSU
        if nsu and nsu in ca_por_nsu:
            match = pegar(ca_por_nsu[nsu])

        # 2) Valor + data
        if match is None:
            match = pegar(ca_por_valor.get((bruto, dr), []))
            if match:
                metodo_match = "VALOR+DATA"

        # 3) Valor sem data (fallback)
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
        ok  = r["status"]     == "CONCILIADO"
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

    # Resumo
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


# ─── Planilha Stone 3 abas (formato legado) ───────────────────────────────────
def gerar_planilha_stone(df: pd.DataFrame) -> io.BytesIO:
    """Gera planilha com Detalhe, Por Recebimento e Resumo."""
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

    # ── Detalhe ───────────────────────────────────────────────────────────────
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

    # ── Por Recebimento ───────────────────────────────────────────────────────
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
            # Subtotal cartão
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

    # ── Resumo ────────────────────────────────────────────────────────────────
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


# ─── Auth helpers ─────────────────────────────────────────────────────────────
def requer_login(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("usuario"):
            return redirect(url_for("pagina_login"))
        return f(*args, **kwargs)
    return decorated


def ca_conectado() -> bool:
    return bool(session.get("ca_access_token"))


# ─── Rotas de autenticação do app ─────────────────────────────────────────────
@app.route("/login", methods=["GET", "POST"])
def pagina_login():
    if session.get("usuario"):
        return redirect(url_for("index"))
    erro = None
    if request.method == "POST":
        u = request.form.get("usuario","").strip()
        s = request.form.get("senha","").strip()
        senha_ok = os.environ.get("APP_SENHA") or os.environ.get("APP_PASSWORD","mixshop2024")
        usuario_ok = os.environ.get("APP_USUARIO","admin")
        # Aceita login só com senha (campo usuario vazio = usa "admin")
        if (not u or u == usuario_ok) and s == senha_ok:
            session["usuario"] = u
            return redirect(url_for("index"))
        erro = "Usuário ou senha incorretos."
    return render_template("login.html", erro=erro)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("pagina_login"))


# ─── Rotas principais ─────────────────────────────────────────────────────────
@app.route("/")
@requer_login
def index():
    return render_template("index.html",
                           ca_conectado=ca_conectado(),
                           usuario=session.get("usuario"))


# ─── OAuth Conta Azul ─────────────────────────────────────────────────────────
@app.route("/conectar-ca")
@requer_login
def conectar_ca():
    import urllib.parse
    state = secrets.token_urlsafe(16)
    session["oauth_state"] = state
    # O Conta Azul usa Cognito Hosted UI com SPA — o # é processado pelo browser.
    # Usamos uma página HTML intermediária que redireciona via JS (window.location)
    # para que o browser envie o fragment corretamente.
    params = urllib.parse.urlencode({
        "response_type": "code",
        "client_id":     CA_CLIENT_ID,
        "redirect_uri":  CA_REDIRECT_URI,
        "state":         state,
        "scope":         "openid profile aws.cognito.signin.user.admin",
    })
    target = f"https://login.contaazul.com/#/oauth/authorize?{params}"
    # Retorna página HTML que redireciona via JS (necessário para SPA com #)
    return f"""<!DOCTYPE html>
<html><head><meta charset="UTF-8">
<title>Conectando Conta Azul...</title>
</head><body>
<p style="font-family:sans-serif;text-align:center;margin-top:3rem">
  Redirecionando para o Conta Azul...</p>
<script>window.location.href = {repr(target)};</script>
</body></html>"""


@app.route("/callback")
def callback():
    # Garante sessão válida (sem @requer_login pois o CA redireciona de volta aqui)
    if not session.get("usuario"):
        return redirect(url_for("pagina_login"))

    code  = request.args.get("code")
    state = request.args.get("state")
    error = request.args.get("error")

    log.info("Callback CA: code=%s state=%s error=%s", bool(code), state, error)

    if error:
        flash(f"Autorização cancelada pelo Conta Azul: {error}", "danger")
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
        session["ca_access_token"]  = d["access_token"]
        session["ca_refresh_token"] = d.get("refresh_token", "")
        session.pop("oauth_state", None)
        flash("Conta Azul conectado com sucesso! ✅", "success")
    except Exception as e:
        log.error("Erro token CA: %s — resposta: %s", e,
                  getattr(e, "response", None) and e.response.text)
        flash(f"Erro ao obter token do Conta Azul: {e}", "danger")

    return redirect(url_for("index"))


@app.route("/desconectar-ca")
@requer_login
def desconectar_ca():
    session.pop("ca_access_token",  None)
    session.pop("ca_refresh_token", None)
    flash("Conta Azul desconectado.", "info")
    return redirect(url_for("index"))


# ─── Processamento (cruzamento Stone ↔ CA) ────────────────────────────────────
@app.route("/processar", methods=["POST"])
@requer_login
def processar():
    arquivo = request.files.get("arquivo")
    if not arquivo or not arquivo.filename:
        return jsonify({"erro": "Nenhum arquivo enviado."}), 400

    ext = arquivo.filename.lower().rsplit(".", 1)[-1]
    if ext not in ("xlsx", "xls", "csv"):
        return jsonify({"erro": "Envie um arquivo .xlsx ou .csv da Stone."}), 400

    with tempfile.NamedTemporaryFile(suffix=f".{ext}", delete=False) as tmp:
        arquivo.save(tmp.name)
        tmp_path = tmp.name

    try:
        df = ler_stone(tmp_path)
    except Exception as e:
        return jsonify({"erro": f"Erro ao ler arquivo: {e}"}), 500
    finally:
        os.unlink(tmp_path)

    if df.empty:
        return jsonify({"erro": "Nenhuma venda APROVADA encontrada."}), 400

    data_min = df["data_venda"].min()
    data_max = df["data_venda"].max()

    parcelas_ca = []
    if ca_conectado():
        try:
            parcelas_ca = buscar_parcelas_ca(data_min, data_max)
            log.info("Parcelas CA encontradas: %d", len(parcelas_ca))
        except Exception as e:
            log.error("Erro buscar parcelas: %s", e)

    resultados = cruzar(df, parcelas_ca)

    # Salva na sessão para /atualizar-ca e /exportar
    session["ultimo_resultado"] = json.dumps(resultados, default=str)

    total_bruto   = round(sum(r["bruto"]   for r in resultados), 2)
    total_liquido = round(sum(r["liquido"] for r in resultados), 2)
    total_taxa    = round(sum(r["taxa"]    for r in resultados), 2)
    conciliados   = sum(1 for r in resultados if r["status"] == "CONCILIADO")

    return jsonify({
        "total":           len(resultados),
        "conciliados":     conciliados,
        "nao_encontrados": len(resultados) - conciliados,
        "total_bruto":     total_bruto,
        "total_liquido":   total_liquido,
        "total_taxa":      total_taxa,
        "ca_conectado":    ca_conectado(),
        "parcelas_ca_total": len(parcelas_ca),
        "resultados":      resultados,
    })


@app.route("/atualizar-ca", methods=["POST"])
@requer_login
def atualizar_ca_route():
    if not ca_conectado():
        return jsonify({"erro": "Conta Azul não conectado."}), 403

    dados = request.json or {}
    ids_sel = set(dados.get("ids", []))  # vazio = todos conciliados

    ultimo = session.get("ultimo_resultado")
    if not ultimo:
        return jsonify({"erro": "Processe um arquivo primeiro."}), 400

    resultados = json.loads(ultimo)
    atualizados = 0
    erros = []

    for r in resultados:
        if r["status"] != "CONCILIADO":
            continue
        if ids_sel and r["ca_id"] not in ids_sel:
            continue
        if r.get("atualizado"):
            continue  # já feito

        payload_extra = {
            "composicao_valor": {
                "valor_bruto":  r["bruto"],
                "taxa":         r["taxa"],
                "valor_liquido": r["liquido"],
            },
            "metodo_pagamento": r["metodo_ca"],
        }

        res = atualizar_parcela_ca(r["ca_id"], r["ca_versao"], payload_extra)
        if res["ok"]:
            r["atualizado"]  = True
            r["erro_patch"]  = ""
            atualizados += 1
        else:
            r["atualizado"] = False
            r["erro_patch"] = f"HTTP {res['status']}: {res['body']}"
            erros.append({"id": r["ca_id"], "erro": r["erro_patch"]})

    # Atualiza sessão com status de atualizado
    session["ultimo_resultado"] = json.dumps(resultados, default=str)

    return jsonify({
        "atualizados": atualizados,
        "erros":       erros,
        "total":       len([r for r in resultados if r["status"]=="CONCILIADO"]),
    })


@app.route("/exportar")
@requer_login
def exportar():
    ultimo = session.get("ultimo_resultado")
    if not ultimo:
        flash("Processe um arquivo primeiro.", "warning")
        return redirect(url_for("index"))
    resultados = json.loads(ultimo)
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
    return render_template("ajustes.html", config=config, usuario=session.get("usuario"))


@app.route("/debug-token")
@requer_login
def debug_token():
    """Rota de diagnóstico — só em dev."""
    if os.environ.get("FLASK_ENV") == "production":
        return "Não disponível em produção.", 403
    return jsonify({
        "ca_conectado":    ca_conectado(),
        "access_token":    session.get("ca_access_token","")[:20] + "…" if session.get("ca_access_token") else None,
        "refresh_token":   bool(session.get("ca_refresh_token")),
        "redirect_uri":    CA_REDIRECT_URI,
        "client_id":       CA_CLIENT_ID,
    })


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
