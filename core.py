import sys, re, json, sqlite3, shutil, zipfile, getpass, unicodedata, datetime as dt
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation
from pathlib import Path
import openpyxl

BASE = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
CFG = {"prazo_dias": 30, "tolerancia": "0", "email": "",
       "url": "https://app.tributum.com.br/simpress/nfes",
       "padroes_serie": [r"(?:S[ÉE]RIE|SERIAL|S/N|\bN/S|\bNS\b|\bSN\b)\s*[:#.\-]?\s*([A-Z0-9\-]{5,})"]}
FIELDS = {"chave":["chave"], "cliente":["cliente","destinat"], "cnpj":["cnpj"], "valor":["valor"],
          "equipamento":["equipamento","produto"], "modelo":["modelo"], "serie":["serie","serial"],
          "quantidade":["quantidade","qtd"], "data":["data","emissao"], "numero":["numero","nf"]}

def setup(base=BASE):
    for d in ("entrada/download_notas","entrada/validacao_remessas","clientes","backups","exports"):
        (base/d).mkdir(parents=True, exist_ok=True)
    f = base/"settings.json"
    if not f.exists(): f.write_text(json.dumps(CFG, indent=2, ensure_ascii=False), "utf-8")
    db = sqlite3.connect(base/"fiscal.db"); db.row_factory = sqlite3.Row
    db.executescript("""
    CREATE TABLE IF NOT EXISTS notas(chave TEXT PRIMARY KEY, numero TEXT, cliente TEXT, cnpj TEXT,
      emissao TEXT, valor TEXT, status TEXT, arquivo TEXT);
    CREATE TABLE IF NOT EXISTS historico(id INTEGER PRIMARY KEY, quando TEXT, usuario TEXT, chave TEXT,
      operacao TEXT, resultado TEXT, detalhe TEXT);
    CREATE TABLE IF NOT EXISTS importados(arquivo TEXT PRIMARY KEY);
    CREATE TABLE IF NOT EXISTS cancelados(chave TEXT PRIMARY KEY);""")
    if "series" not in [c[1] for c in db.execute("PRAGMA table_info(notas)")]:
        db.execute("ALTER TABLE notas ADD COLUMN series TEXT DEFAULT ''")
    return db, {**CFG, **json.loads(f.read_text("utf-8"))}

def log(db, chave, op, res, det=""):
    db.execute("INSERT INTO historico VALUES(NULL,?,?,?,?,?,?)",
               (dt.datetime.now().isoformat(" ","seconds"), getpass.getuser(), chave, op, res, det))
    db.commit()

def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii","ignore").decode()
    return " ".join(s.upper().split())

def alnum(s): return re.sub(r"[^A-Z0-9]", "", norm(s))

def money(v):
    if isinstance(v,(int,float)): return Decimal(str(v)).quantize(Decimal("0.01"))
    s = re.sub(r"[^\d,.\-]", "", str(v))
    if "," in s: s = s.replace(".","").replace(",",".")
    try: return Decimal(s).quantize(Decimal("0.01"))
    except InvalidOperation: return None

def date(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    for t, f in ((str(v)[:10],"%Y-%m-%d"), (str(v)[:10],"%d/%m/%Y")):
        try: return dt.datetime.strptime(t,f).date()
        except ValueError: pass

def valid_key(k):
    # aceita CNPJ alfanumérico: valor do caractere = ASCII - 48
    if not re.fullmatch(r"\d{6}[0-9A-Z]{12}\d{26}", k): return False
    total = sum((ord(c)-48)*(2+i%8) for i,c in enumerate(reversed(k[:43])))
    r = 11 - total % 11
    return int(k[43]) == (0 if r >= 10 else r)

def read_xml(path, cfg=CFG):
    root = ET.parse(path).getroot()
    for e in root.iter(): e.tag = e.tag.split("}")[-1]
    t = lambda n,p: (n.findtext(p) or "").strip() if n is not None else ""
    if root.find(".//infEvento") is not None and root.find(".//infNFe") is None:
        ev = root.find(".//infEvento")
        ok = any(c.text in ("135","136","155") for c in root.iter("cStat"))
        return {"evento_cancel": t(ev,"chNFe") if t(ev,"tpEvento")=="110111" and ok else None}
    inf = root.find(".//infNFe")
    if inf is None: raise ValueError("XML não é uma NF-e")
    itens, series = [], []
    textos = [t(inf,"infAdic/infCpl")]
    for det in inf.findall("det"):
        itens.append({"desc":t(det,"prod/xProd"), "qtd":t(det,"prod/qCom"), "cfop":t(det,"prod/CFOP")})
        textos += [t(det,"prod/xProd"), t(det,"infAdProd"), t(det,"prod/nSerie")]
        if t(det,"prod/nSerie"): series.append(alnum(t(det,"prod/nSerie")))
    for padrao in cfg["padroes_serie"]:
        for x in textos:
            series += [alnum(m) for m in re.findall(padrao, x, re.I) if re.search(r"\d", m)]
    return {"chave": inf.get("Id","")[3:], "numero": t(inf,"ide/nNF"),
        "data": (t(inf,"ide/dhEmi") or t(inf,"ide/dEmi"))[:10],
        "cliente": t(inf,"dest/xNome"), "cnpj": t(inf,"dest/CNPJ") or t(inf,"dest/CPF"),
        "valor": t(inf,"total/ICMSTot/vNF"), "itens": itens, "series": sorted(set(series)),
        "textos": " ".join(textos), "cstat": t(root,".//protNFe/infProt/cStat"), "path": str(path)}

def read_sheet(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = list(wb.active.iter_rows(values_only=True)); wb.close()
    head = [str(h or f"coluna {i+1}") for i,h in enumerate(rows[0])]
    return head, [dict(zip(head,r)) for r in rows[1:] if any(r)]

def guess_map(head):
    out = {}
    for f, words in FIELDS.items():
        for h in head:
            if h not in out.values() and any(w in norm(h).lower() for w in words):
                out[f] = h; break
    return out

def validate(nota, fontes, cfg=CFG, cancelada=False):
    """fontes: [(origem, {campo: valor})]. Retorna (status, comparações)."""
    if nota is None: return "DOCUMENTO INDISPONÍVEL", []
    comps = []
    for origem, esp in fontes:
        for campo, v in esp.items():
            if campo == "chave" or v in (None, ""): continue
            achado = nota.get(campo, "")
            if campo == "valor":
                a, b = money(v), money(achado)
                ok = None not in (a,b) and abs(a-b) <= Decimal(cfg["tolerancia"])
            elif campo == "data": ok = date(v) is not None and date(v) == date(achado)
            elif campo == "serie":
                achado = ", ".join(nota["series"]); ok = alnum(v) in nota["series"]
            elif campo == "quantidade":
                achado = sum((Decimal(i["qtd"] or 0) for i in nota["itens"]), Decimal(0))
                ok = money(v) == money(float(achado))
            elif campo in ("equipamento","modelo"):
                achado = " | ".join(i["desc"] for i in nota["itens"]); ok = norm(v) in norm(nota["textos"])
            elif campo == "cnpj": ok = alnum(v).zfill(14) == alnum(achado).zfill(14)
            elif campo == "numero": ok = alnum(v).lstrip("0") == alnum(achado).lstrip("0")
            else: ok = norm(v) == norm(achado)
            comps.append({"campo":campo, "esperado":str(v), "encontrado":str(achado), "origem":origem,
                          "resultado":"OK" if ok else "DIVERGE",
                          "justificativa":"confere" if ok else f"{campo}: esperado {v}, encontrado {achado or 'nada'}"})
    bad = {c["campo"] for c in comps if c["resultado"]=="DIVERGE"}
    seen = {c["campo"] for c in comps}
    if cancelada or nota["cstat"] in ("101","151"): return "DOCUMENTO CANCELADO", comps
    if nota["cstat"] not in ("100","150"): return "PENDENTE DE ANÁLISE", comps
    for campos, st in ((("cnpj","cliente"),"CLIENTE DIVERGENTE"), (("serie",),"DIVERGÊNCIA DE SÉRIE"),
        (("equipamento","modelo"),"DIVERGÊNCIA DE EQUIPAMENTO"), (("valor",),"DIVERGÊNCIA DE VALOR"),
        (("quantidade",),"QUANTIDADE DIVERGENTE"), (("data",),"DATA DIVERGENTE")):
        if bad & set(campos): return st, comps
    if "serie" not in seen or not seen & {"cnpj","cliente"}: return "PENDENTE DE ANÁLISE", comps
    return ("APROVADA COM RESSALVA" if bad else "APROVADA"), comps

def organize(base, n):
    safe = re.sub(r"[^A-Z0-9 _-]", "", norm(n["cliente"]))[:60].strip() or "SEM_CLIENTE"
    d = date(n["data"]) or dt.date.today()
    pasta = base/"clientes"/safe/str(d.year)/f"{d.month:02}"/"XML"; pasta.mkdir(parents=True, exist_ok=True)
    dest = pasta/f"NF_{n['numero'].zfill(6)}_{safe}_{d:%d-%m-%Y}_{n['chave']}.xml"
    if not dest.exists(): shutil.copy2(n["path"], dest)
    return dest

def run(db, cfg, rows, mapa, xmls, refs, base=BASE):
    """Planilha, XML de referência ou os dois."""
    notas, cancel = {}, set()
    for p in xmls:
        n = read_xml(p, cfg)
        if "evento_cancel" in n: cancel.add(n["evento_cancel"])
        else: notas[n["chave"]] = n
    ref = [read_xml(p, cfg) for p in refs]
    linhas = {}
    for r in rows:
        e = {f: r.get(c) for f,c in mapa.items()}
        k = re.sub(r"[^0-9A-Z]", "", str(e.get("chave") or "").upper())
        if k in linhas: log(db, k, "planilha", "CHAVE DUPLICADA", "usada a primeira linha")
        else: linhas[k] = e
    out = []
    for k in linhas or notas:
        n = notas.get(k); fontes = [("planilha", linhas[k])] if k in linhas else []
        for r in ref if n else []:
            if "series" in r and (r["chave"] in Path(n["path"]).read_text("utf-8","ignore") or set(r["series"]) & set(n["series"])):
                e = {"cnpj": r["cnpj"]}
                fontes.append(("XML " + r["numero"], e))
                fontes += [("XML " + r["numero"], {"serie": s}) for s in r["series"]]
        cancelada = k in cancel or bool(db.execute("SELECT 1 FROM cancelados WHERE chave=?",(k,)).fetchone())
        status, comps = ("CHAVE INVÁLIDA", []) if not valid_key(k) else validate(n, fontes, cfg, cancelada)
        arq = str(organize(base, n)) if n else ""
        n = n or {}
        db.execute("INSERT OR REPLACE INTO notas VALUES(?,?,?,?,?,?,?,?,?)", (k, n.get("numero",""),
            n.get("cliente") or str(linhas.get(k,{}).get("cliente") or ""), n.get("cnpj",""),
            n.get("data",""), n.get("valor",""), status, arq, " ".join(n.get("series",[]))))
        log(db, k, "validação", status, json.dumps(comps, ensure_ascii=False))
        out.append((k, status, comps))
    return out

def vencidas(db, cfg):
    limite = dt.date.today() - dt.timedelta(days=cfg["prazo_dias"])
    return db.execute("SELECT count(*) FROM notas WHERE emissao<>'' AND emissao<?", (str(limite),)).fetchone()[0]

def export(db, base=BASE):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    for tab in ("notas","historico"):
        ws = wb.create_sheet(tab); cur = db.execute(f"SELECT * FROM {tab}")
        ws.append([c[0] for c in cur.description])
        for r in cur: ws.append(list(r))
    p = base/"exports"/f"relatorio_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"; wb.save(p); return p

def backup(db, base=BASE):
    p = base/"backups"/f"backup_{dt.datetime.now():%Y%m%d_%H%M%S_%f}.zip"
    tmp = base/"backups"/"snapshot.db"; c = sqlite3.connect(tmp); db.backup(c); c.close()
    with zipfile.ZipFile(p,"w",zipfile.ZIP_DEFLATED) as z:
        z.write(tmp,"fiscal.db")
        for f in (base/"clientes").rglob("*"):
            if f.is_file(): z.write(f, f.relative_to(base))
    tmp.unlink(); return p

def prazo(emissao, cfg, hoje=None):
    d = date(emissao)
    if not d: return "SEM DATA"
    resta = cfg["prazo_dias"] - ((hoje or dt.date.today()) - d).days
    return "OBSOLETA" if resta < 0 else f"VENCE EM {resta}d" if resta <= 5 else "NO PRAZO"

def import_folder(db, cfg, base=BASE):
    """Importa o que chegou em entrada/download_notas. Os originais ficam onde estão."""
    novos = 0
    for f in (base/"entrada"/"download_notas").iterdir():
        ext = f.suffix.lower()
        if ext not in (".xml",".zip") or db.execute("SELECT 1 FROM importados WHERE arquivo=?",(f.name,)).fetchone():
            continue
        try:
            xmls = [f]
            if ext == ".zip":
                pasta = f.with_suffix(""); pasta.mkdir(exist_ok=True); xmls = []
                with zipfile.ZipFile(f) as z:
                    for i, m in enumerate(z.namelist()):
                        if m.lower().endswith(".xml"):
                            x = pasta/f"{i}_{Path(m).name}"; x.write_bytes(z.read(m)); xmls.append(x)
            for x in xmls:
                n = read_xml(x, cfg)
                if "evento_cancel" in n:
                    k = n["evento_cancel"]
                    if k:
                        db.execute("INSERT OR IGNORE INTO cancelados VALUES(?)",(k,))
                        db.execute("UPDATE notas SET status='DOCUMENTO CANCELADO' WHERE chave=?",(k,))
                    continue
                k = n["chave"]
                cancel = db.execute("SELECT 1 FROM cancelados WHERE chave=?",(k,)).fetchone()
                st = "DOCUMENTO CANCELADO" if cancel or n["cstat"] in ("101","151") else "PENDENTE DE ANÁLISE"
                db.execute("INSERT OR IGNORE INTO notas VALUES(?,?,?,?,?,?,?,?,?)", (k, n["numero"], n["cliente"],
                    n["cnpj"], n["data"], n["valor"], st, str(organize(base,n)), " ".join(n["series"])))
                log(db, k, "importação", st, x.name); novos += 1
            db.execute("INSERT INTO importados VALUES(?)",(f.name,)); db.commit()
        except Exception as e:
            log(db, "", "importação", "FALHA", f"{f.name}: {e}")
            db.execute("INSERT INTO importados VALUES(?)",(f.name,)); db.commit()
    return novos
