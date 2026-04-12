import os, re, time, uuid, json, requests
from datetime import date, timedelta
from functools import wraps
from flask import Flask, request, redirect, url_for, session, render_template, flash, jsonify
from openpyxl import load_workbook

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or "stone-conciliacao-chave-secreta-2026"
app.config["PERMANENT_SESSION_LIFETIME"] = 86400
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

CA_CLIENT_ID     = os.environ.get("CA_CLIENT_ID") or "76ign1707cn1v2qb6lgutfk7m9"
CA_CLIENT_SECRET = os.environ.get("CA_CLIENT_SECRET") or "cvu7ahkg3mukmmndaimg21enede6sn6sgq51e2l11mte2hbp56l"
CA_AUTH_URL      = "https://auth.contaazul.com/login"
CA_TOKEN_URL     = "https://auth.contaazul.com/oauth2/token"
CA_API_BASE      = "https://api-v2.contaazul.com"
CA_REDIRECT_URI  = os.environ.get("CA_REDIRECT_URI") or "https://stone-conciliacao.onrender.com/callback"
APP_PASSWORD     = os.environ.get("APP_PASSWORD") or "stone2024"

FERIADOS = {
    "2025-01-01","2025-04-18","2025-04-21","2025-05-01","2025-06-19",
    "2025-09-07","2025-10-12","2025-11-02","2025-11-15","2025-11-20","2025-12-25",
    "2026-01-01","2026-04-03","2026-04-21","2026-05-01","2026-06-04",
    "2026-09-07","2026-10-12","2026-11-02","2026-11-15","2026-11-20","2026-12-25",
    "2027-01-01","2027-04-02","2027-04-21","2027-05-01","2027-09-07",
    "2027-10-12","2027-11-02","2027-11-15","2027-11-20","2027-12-25",
}

import zlib, base64

DADOS_DIR = "/tmp/stone_dados"
os.makedirs(DADOS_DIR, exist_ok=True)

def salvar_vendas_sessao(vendas):
    raw = json.dumps(vendas, separators=(',',':'))
    compressed = base64.b64encode(zlib.compress(raw.encode())).decode()
    session["vd"] = compressed
    session.modified = True

def get_vendas():
    compressed = session.get("vd")
    if not compressed:
        return []
    try:
        raw = zlib.decompress(base64.b64decode(compressed))
        return json.loads(raw)
    except:
        return []

def is_util(ds):
    d = date.fromisoformat(ds)
    return d.weekday() < 5 and ds not in FERIADOS

def prox_util(ds):
    d = date.fromisoformat(ds) + timedelta(days=1)
    while not is_util(d.isoformat()):
        d += timedelta(days=1)
    return d.isoformat()

def data_recebimento(dv, tipo):
    return dv if tipo == "pix" else prox_util(dv)

def parseBR(v):
    if v is None or v == "": return 0.0
    if isinstance(v, (int, float)): return float(v)
    return float(str(v).replace(",", ".")) or 0.0

def parse_data_stone(s):
    if hasattr(s, 'strftime'):
        return s.strftime('%Y-%m-%d')
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", str(s or ""))
    return f"{m.group(3)}-{m.group(2)}-{m.group(1)}" if m else None

def norm_tipo(p):
    s = str(p or "").lower()
    if "pix" in s: return "pix"
    if "debito" in s or "débito" in s: return "debito"
    if "credito" in s or "crédito" in s: return "credito"
    return "outro"

def metodo_pag(tipo):
    if tipo == "pix": return "PIX_PAGAMENTO_INSTANTANEO"
    if tipo == "credito": return "CARTAO_CREDITO"
    return "CARTAO_DEBITO"

def processar_excel(caminho):
    wb = load_workbook(caminho, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if len(rows) < 2:
        return [], {"erro": "Arquivo sem dados"}
    hdr = [str(h or "").strip().upper() for h in rows[0]]
    def idx(n):
        try: return hdr.index(n)
        except ValueError: return -1
    I = {
        "data": idx("DATA DA VENDA"), "band": idx("BANDEIRA"),
        "prod": idx("PRODUTO"), "bruto": idx("VALOR BRUTO"),
        "liq": idx("VALOR LIQUIDO"), "mdr": idx("DESCONTO DE MDR"),
        "unif": idx("DESCONTO UNIFICADO"), "stat": idx("ULTIMO STATUS"),
    }
    miss = [k for k, v in I.items() if v == -1]
    if miss:
        return [], {"erro": f"Colunas nao encontradas: {', '.join(miss)}"}
    vendas, stats = [], {"ok": 0, "skip": 0, "erro": 0}
    for row in rows[1:]:
        if not row or all(c is None or c == "" for c in row): continue
        stat = str(row[I["stat"]] or "").strip().lower()
        if stat and stat not in ("aprovada", "approved", ""):
            stats["skip"] += 1; continue
        dv = parse_data_stone(row[I["data"]])
        if not dv: stats["erro"] += 1; continue
        tipo = norm_tipo(row[I["prod"]])
        band = "PIX" if tipo == "pix" else (str(row[I["band"]] or "").strip() or "Outros")
        bruto = abs(parseBR(row[I["bruto"]]))
        if tipo == "pix":
            taxa = abs(parseBR(row[I["mdr"]]))
            liquido = abs(parseBR(row[I["liq"]]))
        else:
            taxa = abs(parseBR(row[I["unif"]]))
            liquido = round(bruto - taxa, 2)
        receb = data_recebimento(dv, tipo)
        vendas.append({
            "dv": dv, "tipo": tipo, "bandeira": band,
            "bruto": round(bruto, 2), "taxa": round(taxa, 2),
            "liquido": liquido, "recebimento": receb,
            "metodo": metodo_pag(tipo),
        })
        stats["ok"] += 1
    return vendas, stats

def salvar_tokens(access, refresh, expires_in):
    session["ca_access"] = access
    session["ca_refresh"] = refresh
    session["ca_expiry"] = time.time() + int(expires_in) - 60

def get_token():
    if time.time() < session.get("ca_expiry", 0):
        return session.get("ca_access")
    refresh = session.get("ca_refresh")
    if not refresh: return None
    r = requests.post(CA_TOKEN_URL, data={
        "grant_type": "refresh_token", "refresh_token": refresh,
        "client_id": CA_CLIENT_ID, "client_secret": CA_CLIENT_SECRET,
    }, timeout=15)
    if r.ok:
        d = r.json()
        salvar_tokens(d["access_token"], d.get("refresh_token", refresh), d.get("expires_in", 3600))
        return session["ca_access"]
    return None

def ca_hdrs():
    t = get_token()
    if not t: raise PermissionError("Token expirado. Reconecte o Conta Azul.")
    return {"Authorization": f"Bearer {t}", "Content-Type": "application/json"}

def buscar_contas_abertas(data_de, data_ate):
    itens, pagina = [], 1
    while True:
        r = requests.get(
            f"{CA_API_BASE}/v1/financeiro/eventos-financeiros/contas-a-receber/buscar",
            headers=ca_hdrs(),
            params={
                "pagina": pagina, "tamanho_pagina": 500,
                "data_vencimento_de": data_de, "data_vencimento_ate": data_ate,
                "status": ["EM_ABERTO", "ATRASADO"],
            }, timeout=30
        )
        if not r.ok: break
        data = r.json()
        batch = data.get("itens", [])
        itens.extend(batch)
        if len(itens) >= data.get("itens_totais", 0) or not batch: break
        pagina += 1
    return itens

def buscar_parcelas_evento(id_evento):
    r = requests.get(
        f"{CA_API_BASE}/v1/financeiro/eventos-financeiros/{id_evento}/parcelas",
        headers=ca_hdrs(), timeout=15
    )
    if not r.ok: return []
    data = r.json()
    return data.get("itens", data if isinstance(data, list) else [])

def atualizar_parcela(id_parcela, versao, data_receb, bruto, liquido, taxa, metodo, id_conta):
    r = requests.patch(
        f"{CA_API_BASE}/v1/financeiro/eventos-financeiros/parcelas/{id_parcela}",
        headers=ca_hdrs(),
        json={
            "versao": versao,
            "vencimento": data_receb,
            "data_pagamento_esperado": data_receb,
            "metodo_pagamento": metodo,
            "id_conta_financeira": id_conta,
            "composicao_valor": {
                "valor_bruto": bruto,
                "valor_liquido": liquido,
                "taxa": taxa,
                "desconto": 0, "juros": 0, "multa": 0,
            }
        }, timeout=20
    )
    return r.ok, r.status_code, r.text[:400]

def cruzar(vendas_stone, contas_ca):
    idx_stone = {}
    for v in vendas_stone:
        k = round(v["bruto"], 2)
        idx_stone.setdefault(k, []).append(v)
    matches, sem_match = [], []
    for conta in contas_ca:
        valor = round(float(conta.get("total") or conta.get("nao_pago") or 0), 2)
        data_comp = (conta.get("data_competencia") or "")[:10]
        candidatos = [c for c in idx_stone.get(valor, []) if not c.get("_usado")]
        match = None
        for c in candidatos:
            if c["dv"] == data_comp:
                match = c; break
        if not match and candidatos:
            match = candidatos[0]
        if match:
            match["_usado"] = True
            matches.append({"conta": conta, "stone": match})
        else:
            sem_match.append(conta)
    return matches, sem_match

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("autenticado"):
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


@app.route("/diagnostico", methods=["GET", "POST"])
def diagnostico():
    if request.method == "GET":
        return '''<form method="POST" enctype="multipart/form-data">
        <input type="file" name="arquivo"><button type="submit">Testar</button></form>'''
    arquivo = request.files.get("arquivo")
    if not arquivo:
        return "Nenhum arquivo recebido"
    import io, zlib, base64
    conteudo = arquivo.read()
    resultado = f"Nome: {arquivo.filename}<br>Tamanho: {len(conteudo)} bytes<br>"
    try:
        caminho = f"/tmp/diag_{uuid.uuid4().hex}.xlsx"
        with open(caminho, 'wb') as f:
            f.write(conteudo)
        vendas, stats = processar_excel(caminho)
        os.remove(caminho)
        resultado += f"Stats: {stats}<br>"
        resultado += f"Vendas processadas: {len(vendas)}<br>"
        # Testa compressao
        raw = json.dumps(vendas, separators=(',',':'))
        compressed = base64.b64encode(zlib.compress(raw.encode())).decode()
        resultado += f"JSON size: {len(raw)} bytes<br>"
        resultado += f"Compressed size: {len(compressed)} bytes<br>"
        resultado += f"Cabe em cookie (4096): {len(compressed) < 4000}<br>"
        # Testa salvar na sessao
        session["vd"] = compressed
        session.modified = True
        resultado += f"Sessao salva: OK<br>"
        resultado += f"Sessao vd len: {len(session.get('vd',''))}<br>"
        # Testa recuperar
        recovered = json.loads(zlib.decompress(base64.b64decode(session["vd"])))
        resultado += f"Sessao recuperada: {len(recovered)} vendas<br>"
    except Exception as e:
        resultado += f"Erro: {e}<br>"
    return resultado


@app.route("/teste-upload", methods=["GET", "POST"])
def teste_upload():
    if request.method == "GET":
        return '''<form method="POST" enctype="multipart/form-data">
        <input type="file" name="arquivo"><button type="submit">Testar Upload</button></form>'''
    import sys
    print("[TESTE-UPLOAD] iniciado", file=sys.stderr)
    arquivo = request.files.get("arquivo")
    if not arquivo:
        return "Nenhum arquivo"
    caminho = f"/tmp/teste_{uuid.uuid4().hex}.xlsx"
    arquivo.save(caminho)
    try:
        vendas, stats = processar_excel(caminho)
        print(f"[TESTE-UPLOAD] stats={stats} vendas={len(vendas)}", file=sys.stderr)
        salvar_vendas_sessao(vendas)
        vd_len = len(session.get("vd", ""))
        print(f"[TESTE-UPLOAD] vd_len={vd_len}", file=sys.stderr)
        recuperado = get_vendas()
        print(f"[TESTE-UPLOAD] recuperado={len(recuperado)}", file=sys.stderr)
        return f"Stats: {stats}<br>Vendas: {len(vendas)}<br>Cookie: {vd_len} bytes<br>Recuperado: {len(recuperado)}<br><a href='/'>Ir para home</a>"
    except Exception as e:
        return f"Erro: {e}"
    finally:
        try: os.remove(caminho)
        except: pass


@app.route("/login", methods=["GET", "POST"])
def login():
    erro = None
    if request.method == "POST":
        if request.form.get("senha") == (os.environ.get("APP_PASSWORD") or "stone2024"):
            session.permanent = True
            session["autenticado"] = True
            return redirect(url_for("index"))
        erro = "Senha incorreta."
    return render_template("login.html", erro=erro)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
@login_required
def index():
    vendas = get_vendas()
    return render_template("index.html",
        conectado=bool(session.get("ca_access")),
        ca_configurado=bool(CA_CLIENT_ID),
        vendas=vendas,
        resultado=session.pop("resultado", None),
    )

@app.route("/upload", methods=["POST"])
@login_required
def upload():
    import sys
    print("[UPLOAD] iniciado", file=sys.stderr)
    arquivo = request.files.get("arquivo")
    if not arquivo or not arquivo.filename.endswith(".xlsx"):
        flash("Envie um arquivo .xlsx valido.", "erro")
        return redirect("/")
    caminho = f"/tmp/stone_{uuid.uuid4().hex}.xlsx"
    arquivo.save(caminho)
    try:
        vendas, stats = processar_excel(caminho)
        print(f"[UPLOAD] stats={stats} vendas={len(vendas)}", file=sys.stderr)
    except Exception as e:
        print(f"[UPLOAD] erro={e}", file=sys.stderr)
        flash(f"Erro ao processar: {str(e)}", "erro")
        return redirect("/")
    finally:
        try: os.remove(caminho)
        except: pass
    if "erro" in stats:
        flash(stats["erro"], "erro")
        return redirect("/")
    if stats["ok"] == 0:
        flash(f"Nenhuma transacao encontrada. Puladas:{stats.get('skip',0)}", "erro")
        return redirect("/")
    salvar_vendas_sessao(vendas)
    print(f"[UPLOAD] vd_len={len(session.get('vd',''))}", file=sys.stderr)
    # Renderiza diretamente sem redirect para evitar perda de sessão
    return render_template("index.html",
        conectado=bool(session.get("ca_access")),
        ca_configurado=bool(CA_CLIENT_ID),
        vendas=vendas,
        resultado=None,
        ok_msg=f"{stats['ok']} transacoes carregadas com sucesso.")

@app.route("/limpar")
@login_required
def limpar():
    session.pop("vd", None)
    flash("Dados limpos.", "ok")
    return redirect(url_for("index"))

@app.route("/conectar")
@login_required
def conectar():
    state = uuid.uuid4().hex
    session["oauth_state"] = state
    url = (f"{CA_AUTH_URL}?response_type=code&client_id={CA_CLIENT_ID}"
           f"&redirect_uri={CA_REDIRECT_URI}&scope=openid+profile+aws.cognito.signin.user.admin&state={state}")
    return redirect(url)

@app.route("/callback")
@login_required
def callback():
    if request.args.get("state") != session.pop("oauth_state", None):
        flash("Falha OAuth.", "erro"); return redirect(url_for("index"))
    code = request.args.get("code")
    if not code:
        flash("Autorizacao cancelada.", "erro"); return redirect(url_for("index"))
    r = requests.post(CA_TOKEN_URL, data={
        "grant_type": "authorization_code", "code": code,
        "redirect_uri": CA_REDIRECT_URI,
        "client_id": CA_CLIENT_ID,
        "client_secret": CA_CLIENT_SECRET,
    }, timeout=15)
    if not r.ok:
        flash(f"Erro ao obter token: {r.text[:200]}", "erro"); return redirect(url_for("index"))
    d = r.json()
    salvar_tokens(d["access_token"], d.get("refresh_token", ""), d.get("expires_in", 3600))
    flash("Conta Azul conectado!", "ok")
    return redirect(url_for("index"))

@app.route("/desconectar")
@login_required
def desconectar():
    for k in ("ca_access", "ca_refresh", "ca_expiry"):
        session.pop(k, None)
    flash("Desconectado.", "ok")
    return redirect(url_for("index"))

@app.route("/api/contas-financeiras")
@login_required
def api_contas():
    try:
        r = requests.get(f"{CA_API_BASE}/v1/conta-financeira", headers=ca_hdrs(), timeout=15)
        if r.ok:
            return jsonify([{"id": c["id"], "nome": c["nome"]} for c in r.json().get("content", [])])
        return jsonify([]), 400
    except Exception as e:
        return jsonify({"erro": str(e)}), 500

@app.route("/processar", methods=["POST"])
@login_required
def processar():
    vendas_stone = get_vendas()
    if not vendas_stone:
        flash("Importe o Excel da Stone primeiro.", "erro")
        return redirect(url_for("index"))
    id_conta = request.form.get("id_conta")
    data_de  = request.form.get("data_de")
    data_ate = request.form.get("data_ate")
    if not all([id_conta, data_de, data_ate]):
        flash("Preencha todos os campos.", "erro")
        return redirect(url_for("index"))
    try:
        contas_ca = buscar_contas_abertas(data_de, data_ate)
        if not contas_ca:
            flash(f"Nenhuma conta a receber em aberto entre {data_de} e {data_ate}.", "erro")
            return redirect(url_for("index"))
        matches, sem_match = cruzar(vendas_stone, contas_ca)
        ok_count, erros, detalhes = 0, [], []
        for m in matches:
            conta = m["conta"]
            stone = m["stone"]
            parcelas = buscar_parcelas_evento(conta["id"])
            if not parcelas:
                erros.append(f"Sem parcelas: {conta.get('descricao', conta['id'])}")
                detalhes.append({
                    "descricao": conta.get("descricao", "—"),
                    "bruto": stone["bruto"], "liquido": stone["liquido"],
                    "taxa": stone["taxa"], "recebimento": stone["recebimento"],
                    "tipo": stone["tipo"], "bandeira": stone["bandeira"],
                    "status": "erro", "detalhe": "Parcela nao encontrada",
                })
                continue
            parcela = parcelas[0]
            sucesso, status_code, body = atualizar_parcela(
                id_parcela=parcela["id"], versao=parcela.get("versao", 1),
                data_receb=stone["recebimento"], bruto=stone["bruto"],
                liquido=stone["liquido"], taxa=stone["taxa"],
                metodo=stone["metodo"], id_conta=id_conta,
            )
            detalhes.append({
                "descricao": conta.get("descricao", "—"),
                "bruto": stone["bruto"], "liquido": stone["liquido"],
                "taxa": stone["taxa"], "recebimento": stone["recebimento"],
                "tipo": stone["tipo"], "bandeira": stone["bandeira"],
                "status": "ok" if sucesso else "erro",
                "detalhe": "" if sucesso else f"HTTP {status_code}: {body}",
            })
            if sucesso: ok_count += 1
            else: erros.append(f"{conta.get('descricao','?')}: HTTP {status_code}")
        session["resultado"] = {
            "ok": ok_count, "erros": erros,
            "sem_match": [c.get("descricao", c.get("id", "?")) for c in sem_match],
            "detalhes": detalhes,
            "total_ca": len(contas_ca), "total_stone": len(vendas_stone),
        }
    except PermissionError as e:
        flash(str(e), "erro")
    except Exception as e:
        flash(f"Erro inesperado: {str(e)}", "erro")
    return redirect(url_for("index"))

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
