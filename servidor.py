"""Erros de Separação: servidor web. Precisa apenas do Python 3.8 ou mais novo."""
import hashlib, hmac, io, json, os, re, secrets, socket, sqlite3, sys, threading, time, zipfile
from contextlib import closing
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs
from xml.etree import ElementTree
from xml.sax.saxutils import escape

PASTA = Path(__file__).resolve().parent
BANCO = Path(os.environ.get("ERROS_BANCO", PASTA / "erros.db"))
PORTA = int(os.environ.get("PORTA") or os.environ.get("PORT") or "8080")  # PORT: Railway

# Cadastro inicial. Depois, inclua e desative pelo modo administrador.
COLABORADORES = """ALEX.FREITAS ALISON.PEREIRA ARTHUR.SILVA CLAUDIO.SOUZA CLEITON.ALBUQUERQUE
ELAINE.GOULARTE ENDRICK.PESSOA GABRIEL.BORGES GABRYEL.SOUZA GIOVANE.FERREIRA JONATAN.VIEIRA
JORGE.SOUSA JULIO.CARVALHO JULIO.SILVA LEANDRO.DANTAS LEANDRO.LEMOS LUCAS.JESUS NILSON.ARAUJO
RAQUEL.XAVIER RICARDO.REZENDE RICHARD.TOMAZ""".split()
TIPOS = {"inversao": "Inversão de produto", "falta": "Falta de produto",
         "avaria": "Produto avariado", "aplicador": "Faltando aplicador", "sobra": "Produto a mais", "caixa": "Caixa desarrumada"}

CORES = ["#2a6fdb", "#d97b00", "#c23b4e", "#14866d", "#8250c4", "#0891b2", "#a16207", "#db2777", "#64748b", "#4d7c0f"]

def senha_admin():
    if os.environ.get("ADMIN_SENHA", "").strip():  # na nuvem (Railway): senha definida em Variables
        return os.environ["ADMIN_SENHA"].strip()
    arq = PASTA / "admin.txt"
    if not arq.exists() or not arq.read_text(encoding="utf-8-sig").strip():
        arq.write_text(secrets.token_hex(8), encoding="utf-8")
    return arq.read_text(encoding="utf-8-sig").strip()

# campos extras de cada registro e o tamanho máximo de cada um
EXTRAS = {"volume": 40, "sku_certo": 40, "prod_certo": 80, "sku_errado": 40, "prod_errado": 80,
          "end_certo": 300, "end_errado": 300,
          "codigo": 40, "produto": 80, "endereco": 300}

# ---------- cadastro de produtos (produtos.xlsx) ----------
def ler_produtos(arquivo):
    """Lê as colunas Endereço, Cód. Produto e Desc. Produto de uma planilha .xlsx."""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    produtos = {}
    with zipfile.ZipFile(arquivo) as z:
        textos = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ElementTree.fromstring(z.read("xl/sharedStrings.xml")).findall(ns + "si"):
                textos.append("".join(t.text or "" for t in si.iter(ns + "t")))
        for nome in sorted(n for n in z.namelist() if re.fullmatch(r"xl/worksheets/[^/]+\.xml", n)):
            colunas = None
            for linha in ElementTree.fromstring(z.read(nome)).iter(ns + "row"):
                cels = {}
                for c in linha.findall(ns + "c"):
                    tipo = c.get("t")
                    if tipo == "inlineStr":
                        v = "".join(t.text or "" for t in c.iter(ns + "t"))
                    else:
                        v = c.findtext(ns + "v", "")
                        if tipo == "s" and v: v = textos[int(v)]
                    cels[re.sub(r"\d", "", c.get("r", ""))] = " ".join(v.split())
                if colunas is None:
                    titulos = {v.casefold().replace(".", ""): k for k, v in cels.items()}
                    achadas = [titulos.get(t) for t in ("endereço", "cód produto", "desc produto")]
                    if all(achadas): colunas = achadas
                    continue
                end, cod, desc = (cels.get(k, "") for k in colunas)
                cod = chave_produto(cod)
                if not cod or not desc: continue
                p = produtos.setdefault(cod, {"codigo": cod, "nome": desc[:80], "enderecos": []})
                if end and end not in p["enderecos"]: p["enderecos"].append(end)
    return produtos

def chave_produto(codigo):
    c = codigo.strip().upper()
    if re.fullmatch(r"\d+(\.0)?", c): c = str(int(c.split(".")[0]))
    return c

catalogo = {"versao": None, "itens": {}}

def produtos():
    """Recarrega sozinho quando o arquivo produtos.xlsx é substituído."""
    arq = PASTA / "produtos.xlsx"
    try:
        info = arq.stat()
        versao = (info.st_mtime_ns, info.st_size)
        if versao != catalogo["versao"]:
            itens = ler_produtos(arq)
            if not itens: raise ValueError("nenhum produto encontrado; confira os títulos das colunas")
            catalogo.update(versao=versao, itens=itens)
    except Exception as e:  # arquivo ausente, aberto ou com defeito: mantém o último cadastro lido
        print(f"Aviso: não foi possível ler produtos.xlsx ({e})", flush=True)
    return catalogo["itens"]

def conectar():
    con = sqlite3.connect(BANCO, timeout=15)
    con.row_factory = sqlite3.Row
    return con

def preparar():
    with closing(conectar()) as con, con:
        con.execute("PRAGMA journal_mode=WAL")
        con.execute("""CREATE TABLE IF NOT EXISTS erros(
            id TEXT PRIMARY KEY, ts INTEGER NOT NULL, colab TEXT NOT NULL, tipo TEXT NOT NULL,
            qtd INTEGER NOT NULL, conferente TEXT NOT NULL, obs TEXT NOT NULL, chave TEXT NOT NULL)""")
        con.execute("CREATE TABLE IF NOT EXISTS tipos(id TEXT PRIMARY KEY, nome TEXT NOT NULL, ativo INTEGER NOT NULL DEFAULT 1)")
        con.execute("CREATE TABLE IF NOT EXISTS colaboradores(id TEXT PRIMARY KEY, nome TEXT NOT NULL, ativo INTEGER NOT NULL DEFAULT 1)")
        if not con.execute("SELECT 1 FROM tipos").fetchone():
            con.executemany("INSERT INTO tipos(id,nome) VALUES(?,?)", TIPOS.items())
        if not con.execute("SELECT 1 FROM colaboradores").fetchone():
            con.executemany("INSERT INTO colaboradores(id,nome) VALUES(?,?)", [(n, n) for n in COLABORADORES])
        # atualização de bancos criados por versões anteriores, sem apagar registros
        colunas = {r["name"] for r in con.execute("PRAGMA table_info(erros)")}
        for c in ("chave", "login", *EXTRAS):
            if c not in colunas:
                con.execute(f"ALTER TABLE erros ADD COLUMN {c} TEXT NOT NULL DEFAULT ''")
        cols_tipos = {r["name"] for r in con.execute("PRAGMA table_info(tipos)")}
        novas = [c for c in ("modo", "pede_separador", "pede_produto", "pede_volume") if c not in cols_tipos]
        for c in novas:
            padrao = "'simples'" if c == "modo" else ("1" if c == "pede_separador" else "0")
            con.execute(f"ALTER TABLE tipos ADD COLUMN {c} {'TEXT' if c == 'modo' else 'INTEGER'} NOT NULL DEFAULT {padrao}")
        if not any(r["nome"].casefold() == "produto a mais" for r in con.execute("SELECT nome FROM tipos").fetchall()):
            con.execute("INSERT OR IGNORE INTO tipos(id,nome) VALUES('sobra','Produto a mais')")
        # "Caixa desarrumada" precisa do identificador fixo, mesmo se já foi criada pelo administrador
        for r in con.execute("SELECT id,nome FROM tipos").fetchall():
            if r["nome"].casefold() == "caixa desarrumada" and r["id"] != "caixa":
                con.execute("UPDATE erros SET tipo='caixa' WHERE tipo=?", (r["id"],))
                con.execute("UPDATE tipos SET id='caixa' WHERE id=?", (r["id"],))
        con.execute("INSERT OR IGNORE INTO tipos(id,nome) VALUES('caixa','Caixa desarrumada')")
        if novas:  # primeira vez com estas colunas: reproduz o comportamento que os tipos originais já tinham
            con.execute("UPDATE tipos SET modo='inversao' WHERE id='inversao'")
            con.execute("UPDATE tipos SET pede_produto=1, pede_volume=1 WHERE id IN ('falta','avaria','aplicador','sobra')")
            con.execute("UPDATE tipos SET pede_separador=0, pede_volume=1 WHERE id='caixa'")
        con.execute("""CREATE TABLE IF NOT EXISTS conferentes(login TEXT PRIMARY KEY, nome TEXT NOT NULL,
            sal TEXT NOT NULL, hash TEXT NOT NULL, ativo INTEGER NOT NULL DEFAULT 1)""")
        con.execute("CREATE TABLE IF NOT EXISTS sessoes(token TEXT PRIMARY KEY, login TEXT NOT NULL, expira INTEGER NOT NULL, marca TEXT NOT NULL)")
        con.execute("CREATE TABLE IF NOT EXISTS config(chave TEXT PRIMARY KEY, valor TEXT NOT NULL)")
        con.execute("INSERT OR IGNORE INTO config VALUES('sal',?)", (secrets.token_hex(16),))
        # acessos antigos (login e senha) de conferentes deixam de valer até receberem um código
        con.execute("DELETE FROM sessoes WHERE login IN (SELECT login FROM conferentes WHERE sal<>'codigo')")

def listar():
    with closing(conectar()) as con:
        return [dict(r) for r in con.execute(
            f"SELECT id,ts,colab,tipo,qtd,conferente,login,obs,{','.join(EXTRAS)} FROM erros ORDER BY ts DESC, rowid DESC")]

def cadastro(tabela):
    with closing(conectar()) as con:
        extra = ",modo,pede_separador,pede_produto,pede_volume" if tabela == "tipos" else ""
        linhas = [dict(r) for r in con.execute(f"SELECT id,nome,ativo{extra} FROM {tabela} ORDER BY rowid")]
    if tabela == "colaboradores":
        linhas.sort(key=lambda x: x["nome"])
    else:
        for i, t in enumerate(linhas): t["cor"] = CORES[i % len(CORES)]
    return linhas

def config_tipo(c):
    """Normaliza o comportamento escolhido pelo administrador para um tipo de erro."""
    c = c if isinstance(c, dict) else {}
    modo = c.get("modo") if c.get("modo") in ("simples", "inversao") else "simples"
    b = lambda k, padrao: int(bool(c.get(k, padrao)))
    return {"modo": modo, "pede_separador": b("pede_separador", 1), "pede_produto": b("pede_produto", 0) if modo == "simples" else 0,
            "pede_volume": b("pede_volume", 0)}

def configurar_tipo(ident, c):
    c = config_tipo(c)
    with closing(conectar()) as con, con:
        if not con.execute("SELECT 1 FROM tipos WHERE id=?", (str(ident),)).fetchone(): raise ValueError("Tipo não encontrado.")
        con.execute("UPDATE tipos SET modo=?, pede_separador=?, pede_produto=?, pede_volume=? WHERE id=?",
                    (c["modo"], c["pede_separador"], c["pede_produto"], c["pede_volume"], str(ident)))

def incluir(tabela, nome, config=None):
    nome = " ".join(nome.split()) if isinstance(nome, str) else ""
    if tabela == "colaboradores": nome = nome.upper()
    if not 2 <= len(nome) <= 60: raise ValueError("O nome deve ter de 2 a 60 caracteres.")
    with closing(conectar()) as con, con:
        con.execute("BEGIN IMMEDIATE")
        for r in con.execute(f"SELECT id,nome FROM {tabela}").fetchall():
            if r["nome"].casefold() == nome.casefold():
                con.execute(f"UPDATE {tabela} SET ativo=1 WHERE id=?", (r["id"],)); return
        ident = nome if tabela == "colaboradores" else "t-" + secrets.token_hex(6)
        con.execute(f"INSERT INTO {tabela}(id,nome) VALUES(?,?)", (ident, nome))
        if tabela == "tipos":
            c = config_tipo(config)
            con.execute("UPDATE tipos SET modo=?, pede_separador=?, pede_produto=?, pede_volume=? WHERE id=?",
                        (c["modo"], c["pede_separador"], c["pede_produto"], c["pede_volume"], ident))

# ---------- logins ----------
def resumo(texto):
    return hashlib.sha256(texto.encode()).hexdigest()

def cifrar(senha, sal):
    return hashlib.pbkdf2_hmac("sha256", senha.encode(), bytes.fromhex(sal), 200_000).hex()

def cifrar_codigo(con, codigo):
    return cifrar(codigo, con.execute("SELECT valor FROM config WHERE chave='sal'").fetchone()[0])

def normalizar(codigo):
    return str(codigo or "").strip().upper()

def conferentes():
    with closing(conectar()) as con:
        return [dict(r) for r in con.execute(
            "SELECT login AS id, nome, ativo, sal='codigo' AS tem_codigo FROM conferentes ORDER BY nome")]

def salvar_conferente(d):
    ident, acao = str(d.get("id", "")), d.get("acao")
    with closing(conectar()) as con, con:
        con.execute("BEGIN IMMEDIATE")
        if acao in ("novo", "codigo"):
            codigo = normalizar(d.get("codigo"))
            if not re.fullmatch(r"[A-Z0-9._-]{6,40}", codigo) or codigo == "ADMIN":
                raise ValueError("O código deve ter de 6 a 40 números ou letras, sem espaços.")
            cifrado = cifrar_codigo(con, codigo)
            if con.execute("SELECT 1 FROM conferentes WHERE sal='codigo' AND hash=? AND login<>?", (cifrado, ident)).fetchone():
                raise ValueError("Esse código já está em uso. Escolha outro.")
        if acao == "novo":
            nome = " ".join(str(d.get("nome", "")).split())
            if not 2 <= len(nome) <= 60: raise ValueError("O nome deve ter de 2 a 60 caracteres.")
            if any(r["nome"].casefold() == nome.casefold() for r in con.execute("SELECT nome FROM conferentes").fetchall()):
                raise ValueError("Já existe um conferente com esse nome. Use a lista para trocar o código.")
            con.execute("INSERT INTO conferentes(login,nome,sal,hash) VALUES(?,?,'codigo',?)",
                        ("c-" + secrets.token_hex(6), nome, cifrado))
            return
        if acao == "codigo":
            feito = con.execute("UPDATE conferentes SET sal='codigo', hash=? WHERE login=?", (cifrado, ident))
        elif acao == "estado":
            feito = con.execute("UPDATE conferentes SET ativo=? WHERE login=?", (int(bool(d.get("ativo"))), ident))
        else:
            raise ValueError("Ação desconhecida.")
        if not feito.rowcount: raise ValueError("Conferente não encontrado.")
        con.execute("DELETE FROM sessoes WHERE login=?", (ident,))

falhas, trava = {}, threading.Lock()

def entrar(d, ip):
    como_admin = "codigo" not in d
    chave, agora = (ip, como_admin), time.time()
    with trava:
        # no máximo 10 erros a cada 5 minutos por computador
        recentes = [t for t in falhas.get(chave, []) if agora - t < 300]
        if len(recentes) >= 10: raise ValueError("Muitas tentativas. Aguarde 5 minutos.")
        falhas[chave] = recentes + [agora]  # conta já, para valer também em tentativas simultâneas
    usuario = None
    if como_admin:
        certa = senha_admin()
        if str(d.get("login", "")).strip().lower() == "admin" and hmac.compare_digest(str(d.get("senha", ""))[:100].encode(), certa.encode()):
            usuario = {"login": "admin", "nome": "Administrador", "marca": resumo(certa)}
    else:
        codigo = normalizar(d.get("codigo"))[:40]
        with closing(conectar()) as con:
            r = con.execute("SELECT * FROM conferentes WHERE sal='codigo' AND hash=? AND ativo=1",
                            (cifrar_codigo(con, codigo),)).fetchone()
        if r: usuario = {"login": r["login"], "nome": r["nome"], "marca": r["hash"]}
    if not usuario:
        time.sleep(1)
        raise ValueError("Login ou senha incorretos." if como_admin else "Código de acesso incorreto.")
    with trava:
        if agora in falhas.get(chave, []): falhas[chave].remove(agora)  # acerto não conta como erro
    token, ms = secrets.token_urlsafe(32), int(time.time() * 1000)
    with closing(conectar()) as con, con:
        con.execute("DELETE FROM sessoes WHERE expira<?", (ms,))
        con.execute("INSERT INTO sessoes VALUES(?,?,?,?)", (resumo(token), usuario["login"], ms + 12 * 3600 * 1000, usuario.pop("marca")))
    return {"token": token, "usuario": usuario}

def sessao(token):
    with closing(conectar()) as con:
        s = con.execute("SELECT * FROM sessoes WHERE token=? AND expira>?", (resumo(token), int(time.time() * 1000))).fetchone()
        if not s: return None
        if s["login"] == "admin":
            return {"login": "admin", "nome": "Administrador"} if s["marca"] == resumo(senha_admin()) else None
        c = con.execute("SELECT * FROM conferentes WHERE login=? AND ativo=1", (s["login"],)).fetchone()
    return {"login": c["login"], "nome": c["nome"]} if c and c["hash"] == s["marca"] else None

def validar(d, usuario):
    if not isinstance(d, dict):
        raise ValueError("Dados inválidos.")
    texto = lambda k: d.get(k, "").strip() if isinstance(d.get(k, ""), str) else ""
    ident, colab, tipo, obs = (texto(k) for k in ("id", "colab", "tipo", "obs"))
    qtd = d.get("qtd")
    if not re.fullmatch(r"[A-Za-z0-9-]{8,64}", ident): raise ValueError("Identificador inválido.")
    cfg = {x["id"]: x for x in cadastro("tipos") if x["ativo"]}.get(tipo)
    if not cfg: raise ValueError("Tipo de erro não está ativo.")
    if cfg["pede_separador"]:
        if colab not in {x["id"] for x in cadastro("colaboradores") if x["ativo"]}: raise ValueError("Separador não está ativo.")
    else:
        colab = ""  # este tipo não é ligado a um separador
    if type(qtd) is not int or not 1 <= qtd <= 999: raise ValueError("Quantidade deve ser de 1 a 999.")
    if len(obs) > 120: raise ValueError("A observação é muito longa.")
    extras = {k: "" if k.startswith("end") or k == "produto" else " ".join(texto(k).split()) for k in EXTRAS}
    if any(len(v) > EXTRAS[k] for k, v in extras.items()): raise ValueError("Volume, SKU ou produto longo demais.")
    for k in ("sku_certo", "sku_errado"): extras[k] = extras[k].upper()
    if cfg["modo"] != "inversao":
        extras = {k: v if k in ("volume", "codigo") else "" for k, v in extras.items()}
        extras["codigo"] = extras["codigo"].upper()
        if cfg["pede_produto"]:
            if not extras["codigo"]: raise ValueError("Informe o código do produto.")
            p = produtos().get(chave_produto(extras["codigo"]))
            if p:
                extras.update(codigo=p["codigo"], produto=p["nome"], endereco=", ".join(p["enderecos"])[:300])
        else:
            extras["codigo"] = ""
    elif not all(extras["sku_" + lado] or extras["prod_" + lado] for lado in ("certo", "errado")):
        raise ValueError("Na inversão, informe o item certo e o errado (código ou produto).")
    else:
        extras.update(codigo="", produto="", endereco="")
        for lado in ("certo", "errado"):
            # nome e endereço vêm do cadastro quando o código existe
            p = produtos().get(chave_produto(extras["sku_" + lado]))
            if p:
                extras["sku_" + lado], extras["prod_" + lado] = p["codigo"], p["nome"]
                extras["end_" + lado] = ", ".join(p["enderecos"])[:300]
    if cfg["pede_volume"] and not extras["volume"]:
        raise ValueError("Informe o volume (código da etiqueta).")
    # quem registrou vem do login, nunca da tela
    return {"id": ident, "ts": int(time.time() * 1000), "colab": colab, "tipo": tipo, "qtd": qtd,
            "conferente": usuario["nome"], "obs": obs, "login": usuario["login"], "chave": "", **extras}

# ---------- planilha Excel ----------
def coluna(i):
    letras = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        letras = chr(65 + r) + letras
    return letras

def aba(linhas, larguras):
    xml = []
    for n, linha in enumerate(linhas, 1):
        cels = []
        for i, v in enumerate(linha):
            ref = f'{coluna(i)}{n}'
            if isinstance(v, datetime):
                serial = (v - datetime(1899, 12, 30)).total_seconds() / 86400
                cels.append(f'<c r="{ref}" s="2"><v>{serial}</v></c>')
            elif isinstance(v, int):
                cels.append(f'<c r="{ref}"><v>{v}</v></c>')
            else:
                t = escape(re.sub(r"[^\t\n\r\x20-\uD7FF\uE000-\uFFFD\U00010000-\U0010FFFF]", "", str(v)))
                estilo = ' s="1"' if n == 1 else ""
                cels.append(f'<c r="{ref}" t="inlineStr"{estilo}><is><t xml:space="preserve">{t}</t></is></c>')
        xml.append(f'<row r="{n}">{"".join(cels)}</row>')
    cols = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(larguras, 1))
    fim = f"{coluna(len(larguras) - 1)}{len(linhas)}"
    return ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>'
            f'<cols>{cols}</cols><sheetData>{"".join(xml)}</sheetData><autoFilter ref="A1:{fim}"/></worksheet>')

def planilha():
    """Uma única planilha .xlsx com TODOS os registros e o ranking geral."""
    regs = listar()
    nomes = {t["id"]: t["nome"] for t in cadastro("tipos")}
    usados = {r["tipo"] for r in regs}
    tipos = [t for t in cadastro("tipos") if t["ativo"] or t["id"] in usados]
    registros = [["Data e hora", "Separador", "Tipo de erro", "Quantidade", "Conferente", "Pedido / observação",
                  "Volume / caixa", "Código certo", "Produto certo", "Código errado", "Produto errado",
                  "Endereço certo", "Endereço errado",
                  "Código do produto", "Produto", "Endereço"]]
    registros += [[datetime.fromtimestamp(r["ts"] / 1000), r["colab"] or "(sem separador)", nomes.get(r["tipo"], r["tipo"]),
                   r["qtd"], r["conferente"], r["obs"], *[r[k] for k in EXTRAS]] for r in regs]
    zero = lambda: {t["id"]: 0 for t in tipos}
    totais = {c["id"]: zero() for c in cadastro("colaboradores") if c["ativo"]}
    for r in regs:
        if not r["colab"]: continue
        t = totais.setdefault(r["colab"], zero())
        t[r["tipo"]] = t.get(r["tipo"], 0) + r["qtd"]
    ordem = sorted(totais.items(), key=lambda x: (-sum(x[1].values()), x[0]))
    ranking = [["Posição", "Separador", *[t["nome"] for t in tipos], "Total"]]
    pos, anterior = 0, None
    for i, (nome, t) in enumerate(ordem, 1):
        total = sum(t.values())
        if total != anterior: pos, anterior = i, total
        ranking.append([pos if total else "-", nome, *[t[x["id"]] for x in tipos], total])
    abas = [("Registros", aba(registros, [18, 26, 26, 12, 24, 32, 18, 18, 50, 18, 50, 32, 32, 20, 50, 32])),
            ("Ranking geral", aba(ranking, [10, 26, *[24] * len(tipos), 10]))]
    ns = "http://schemas.openxmlformats.org"
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    arquivos = {
        "[Content_Types].xml": f'<Types xmlns="{ns}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{ct}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="{ct}.styles+xml"/>'
            + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="{ct}.worksheet+xml"/>' for i in (1, 2)) + "</Types>",
        "_rels/.rels": f'<Relationships xmlns="{ns}/package/2006/relationships"><Relationship Id="rId1" Type="{ns}/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{ns}/spreadsheetml/2006/main" xmlns:r="{ns}/officeDocument/2006/relationships"><sheets>'
            + "".join(f'<sheet name="{n}" sheetId="{i}" r:id="rId{i}"/>' for i, (n, _) in enumerate(abas, 1)) + "</sheets></workbook>",
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{ns}/package/2006/relationships">'
            + "".join(f'<Relationship Id="rId{i}" Type="{ns}/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in (1, 2))
            + f'<Relationship Id="rId3" Type="{ns}/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": f'<styleSheet xmlns="{ns}/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy hh:mm"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf fontId="1" applyFont="1"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>',
    }
    for i, (_, xml) in enumerate(abas, 1):
        arquivos[f"xl/worksheets/sheet{i}.xml"] = xml
    saida = io.BytesIO()
    with zipfile.ZipFile(saida, "w", zipfile.ZIP_DEFLATED) as z:
        for nome, conteudo in arquivos.items():
            z.writestr(nome, '<?xml version="1.0" encoding="UTF-8"?>' + conteudo)
    return saida.getvalue()

# ---------- servidor web ----------
class Atendimento(BaseHTTPRequestHandler):
    timeout = 30

    def responder(self, codigo, corpo=b"", tipo="application/json; charset=utf-8", extra=()):
        if isinstance(corpo, (dict, list)):
            corpo = json.dumps(corpo, ensure_ascii=False).encode()
        self.send_response(codigo)
        for k, v in [("Content-Type", tipo), ("Content-Length", str(len(corpo))),
                     ("Cache-Control", "no-store"), ("X-Content-Type-Options", "nosniff"), *extra]:
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(corpo)

    def corpo(self):
        if not self.headers.get("Content-Type", "").startswith("application/json"):
            raise ValueError("Envie os dados em JSON.")
        tam = int(self.headers.get("Content-Length", 0))
        if not 0 < tam <= 5000: raise ValueError("Tamanho inválido.")
        d = json.loads(self.rfile.read(tam))
        if not isinstance(d, dict): raise ValueError("Dados inválidos.")
        return d

    def tratar(self, acao):
        try:
            acao(self.path.split("?")[0])
        except ValueError as e:
            self.responder(400, {"erro": str(e)})
        except (sqlite3.Error, OSError) as e:
            self.log_error("Falha: %r", e)
            try: self.responder(500, {"erro": "Falha no servidor."})
            except OSError: pass

    def usuario(self):
        u = sessao(self.headers.get("X-Sessao", ""))
        if not u: self.responder(401, {"erro": "Entre com seu acesso."})
        return u

    def do_GET(self):
        def acao(p):
            if p == "/":
                return self.responder(200, (PASTA / "index.html").read_bytes(), "text/html; charset=utf-8")
            if p not in ("/api/dados", "/api/produto", "/planilha.xlsx"):
                return self.responder(404, {"erro": "Não encontrado."})
            u = self.usuario()
            if not u: return
            if p == "/api/produto":
                codigo = parse_qs(self.path.partition("?")[2]).get("codigo", [""])[0][:40]
                return self.responder(200, {"produto": produtos().get(chave_produto(codigo))})
            if p == "/api/dados":
                d = {"usuario": u, "colaboradores": cadastro("colaboradores"), "tipos": cadastro("tipos"), "erros": []}
                # histórico e ranking: os registros só são enviados ao administrador
                if u["login"] == "admin": d.update(erros=listar(), conferentes=conferentes())
                return self.responder(200, d)
            if u["login"] != "admin":
                return self.responder(403, {"erro": "Somente o administrador pode baixar a planilha."})
            nome = f"erros-separacao-{datetime.now():%Y-%m-%d_%Hh%M}.xlsx"
            self.responder(200, planilha(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           [("Content-Disposition", f'attachment; filename="{nome}"')])
        self.tratar(acao)

    def do_POST(self):
        def acao(p):
            d = self.corpo()
            if p == "/api/entrar":
                return self.responder(200, entrar(d, self.client_address[0]))
            u = self.usuario()
            if not u: return
            if p == "/api/sair":
                with closing(conectar()) as con, con:
                    con.execute("DELETE FROM sessoes WHERE token=?", (resumo(self.headers.get("X-Sessao", "")),))
                return self.responder(200, {"ok": True})
            if p == "/api/erros":
                reg = validar(d, u)
                with closing(conectar()) as con, con:
                    # o mesmo id reenviado não duplica o registro
                    con.execute(f"INSERT OR IGNORE INTO erros({','.join(reg)}) VALUES({','.join('?' * len(reg))})", list(reg.values()))
                return self.responder(201, {"id": reg["id"], "produto": reg["produto"], "prod_certo": reg["prod_certo"], "prod_errado": reg["prod_errado"]})
            m = re.fullmatch(r"/api/admin/(tipos|colaboradores|conferentes)", p)
            if not m: return self.responder(404, {"erro": "Não encontrado."})
            if u["login"] != "admin":
                return self.responder(403, {"erro": "Acesso exclusivo do administrador."})
            if m[1] == "conferentes":
                salvar_conferente(d)
            elif "ativo" in d:
                with closing(conectar()) as con, con:
                    con.execute(f"UPDATE {m[1]} SET ativo=? WHERE id=?", (int(bool(d["ativo"])), str(d.get("id"))))
            elif m[1] == "tipos" and "config" in d and d.get("id"):
                configurar_tipo(d.get("id"), d["config"])
            else:
                incluir(m[1], d.get("nome"), d.get("config") if m[1] == "tipos" else None)
            self.responder(200, {"ok": True})
        self.tratar(acao)

    def do_DELETE(self):
        def acao(p):
            m = re.fullmatch(r"/api/erros/([A-Za-z0-9-]{8,64})", p)
            if not m: return self.responder(404, {"erro": "Não encontrado."})
            u = self.usuario()
            if not u: return
            with closing(conectar()) as con, con:
                if u["login"] == "admin":
                    feito = con.execute("DELETE FROM erros WHERE id=?", (m[1],))
                else:
                    # o conferente só desfaz o próprio lançamento, em até 2 minutos
                    feito = con.execute("DELETE FROM erros WHERE id=? AND login=? AND ts>?",
                        (m[1], u["login"], int(time.time() * 1000) - 120000))
            if feito.rowcount: self.responder(200, {"ok": True})
            else: self.responder(403, {"erro": "Somente o administrador pode excluir este lançamento."})
        self.tratar(acao)

    def log_message(self, fmt, *args):
        if self.command != "GET": super().log_message(fmt, *args)

class Servidor(ThreadingHTTPServer):
    request_queue_size = 64
    allow_reuse_address = os.name != "nt"  # no Windows, evita dois servidores na mesma porta

def ip_local():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("10.255.255.255", 1)); return s.getsockname()[0]
    except OSError:
        return "IP-DO-SERVIDOR"

if __name__ == "__main__":
    preparar()
    senha_admin()
    print(f"Produtos no cadastro: {len(produtos())}")
    try:
        servidor = Servidor(("0.0.0.0", PORTA), Atendimento)
    except OSError as e:
        sys.exit(f"Não foi possível usar a porta {PORTA}: {e}")
    print(f"Servidor ligado.\n  Neste computador:  http://localhost:{PORTA}\n  Nos outros:        http://{ip_local()}:{PORTA}")
    print(f"  Administrador: login admin, senha no arquivo {PASTA / 'admin.txt'}")
    print("Mantenha esta janela aberta.", flush=True)
    try: servidor.serve_forever()
    except KeyboardInterrupt: pass
