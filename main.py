import sys, json, time
from pathlib import Path
from PySide6.QtWidgets import *
from PySide6.QtCore import QUrl, QTimer
from PySide6.QtGui import QDesktopServices, QPainter, QColor, QFontDatabase
import core
import tributum_connector as tributum

QSS = """*{font-family:'VT323',Consolas;font-size:18px;color:#00e5ff;background:#0a0a1a}
QFrame#topo,QListWidget{background:#10122a;border:2px solid #1e4a60}
QLabel#titulo{font-size:34px;background:#10122a} QLabel#relogio{color:#00ff88;font-size:28px;background:#10122a}
QListWidget::item{padding:12px} QListWidget::item:selected{background:#00e5ff;color:#0a0a1a}
QPushButton{border:2px solid #00e5ff;padding:8px 14px;background:#10122a}
QPushButton:hover{background:#17384a}
QLineEdit,QSpinBox,QComboBox,QTableWidget,QLabel#card{background:#10122a;border:2px solid #00e5ff;padding:4px}
QTableWidget{color:#dbe7ff;gridline-color:#1e4a60}
QHeaderView::section{background:#17384a;border:1px solid #1e4a60;padding:6px}"""
COR = {"APROVADA":"#00ff88","PENDENTE":"#ffaa00","INDISPON":"#ffaa00","RESSALVA":"#ffaa00"}
cor = lambda s: next((c for k,c in reversed(COR.items()) if k in s), "#ff3366")

class Barra(QWidget):
    def __init__(s, nome, cor_):
        super().__init__(); s.nome, s.c, s.v, s.t = nome, cor_, 0, 1; s.setMinimumHeight(58)
    def definir(s, v, t): s.v, s.t = v, max(t,1); s.update()
    def paintEvent(s, _):
        p = QPainter(s); p.setPen(QColor("#6f93a8")); p.drawText(0,16,f"{s.nome}: {s.v}")
        w = s.width()/20; cheios = -(-s.v*20//s.t)
        for i in range(20):
            p.fillRect(int(i*w),24,int(w)-3,28,QColor(s.c if i < cheios else "#26263f"))

def table(cols):
    t = QTableWidget(0,len(cols)); t.setHorizontalHeaderLabels(cols)
    t.horizontalHeader().setStretchLastSection(True); t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    t.setSelectionBehavior(QAbstractItemView.SelectRows); return t

def fill(t, rows):
    t.setRowCount(len(rows))
    for i,r in enumerate(rows):
        for j,v in enumerate(r): t.setItem(i,j,QTableWidgetItem(str(v)))
    t.resizeColumnsToContents()

class App(QMainWindow):
    def __init__(s):
        super().__init__(); s.db, s.cfg = core.setup()
        s.rows, s.mapa, s.xmls, s.refs, s.sessao = [], {}, [], [], None
        s.setWindowTitle("FISCAL PIXEL MANAGER"); s.resize(1200,760)
        raiz = QWidget(); s.setCentralWidget(raiz); geral = QVBoxLayout(raiz)
        topo = QFrame(objectName="topo"); h = QHBoxLayout(topo)
        s.relogio = QLabel(objectName="relogio")
        h.addWidget(QLabel("▣ FISCAL PIXEL MANAGER", objectName="titulo")); h.addStretch(); h.addWidget(s.relogio)
        geral.addWidget(topo)
        s.busca = QLineEdit(placeholderText="Pesquisar cliente, número, chave, série ou status...")
        s.busca.textChanged.connect(lambda _: s.refresh()); geral.addWidget(s.busca)
        meio = QHBoxLayout(); geral.addLayout(meio,1)
        menu = QListWidget(); menu.setFixedWidth(210); pilha = QStackedWidget()
        meio.addWidget(menu); meio.addWidget(pilha,1)
        menu.currentRowChanged.connect(pilha.setCurrentIndex)
        def page(nome, botoes=()):
            w = QWidget(); v = QVBoxLayout(w); h = QHBoxLayout(); v.addLayout(h)
            for txt, fn in botoes:
                b = QPushButton(txt); b.clicked.connect(lambda _=0,f=fn: s.safe(f)); h.addWidget(b)
            h.addStretch(); menu.addItem(nome); pilha.addWidget(w); return v
        v = page("> PAINEL")
        s.barras = [Barra("APROVADAS","#00ff88"), Barra("PENDENTES","#ffaa00"),
                    Barra("COM PROBLEMA","#ff3366"), Barra("OBSOLETAS","#b45cff")]
        for b in s.barras: v.addWidget(b)
        s.notas = table(["Número","Cliente","Emissão","Valor","Séries","Status","Prazo","Chave"]); v.addWidget(s.notas,1)
        v = page("@ TRIBUTUM", [("Conectar e abrir", s.conectar),
              ("Pasta de downloads", lambda: s.open(core.BASE/"entrada"/"download_notas"))])
        s.estado = QLabel(objectName="card"); s.estado.setWordWrap(True); v.addWidget(s.estado); v.addStretch()
        v = page("+ VALIDAÇÃO", [("1. Planilha",s.planilha), ("2. XMLs",lambda: s.pick("xmls")),
              ("3. Referências",lambda: s.pick("refs")), ("Comparar",s.compare), ("Revisar",s.review), ("Limpar",s.clear)])
        s.info = QLabel("Selecione a planilha e os XMLs (estão na pasta clientes)."); v.addWidget(s.info)
        s.res = table(["Chave","Status","Campo","Esperado","Encontrado","Origem","Resultado"]); v.addWidget(s.res)
        v = page("# DADOS", [("Exportar Excel", lambda: s.open(core.export(s.db))),
              ("Criar backup", lambda: s.msg(f"Backup criado: {core.backup(s.db)}")),
              ("Abrir clientes", lambda: s.open(core.BASE/"clientes"))])
        s.clientes = table(["Cliente","Notas","Válidas (com série)","Séries distintas","Obsoletas"]); v.addWidget(s.clientes)
        s.hist = table(["Quando","Usuário","Chave","Operação","Resultado"]); v.addWidget(s.hist)
        v = page("* CONFIGURAÇÕES")
        f = QFormLayout(); v.addLayout(f)
        s.url = QLineEdit(s.cfg["url"]); s.email = QLineEdit(s.cfg["email"])
        s.senha = QLineEdit(echoMode=QLineEdit.Password, placeholderText="deixe vazio para manter a salva")
        s.dias = QSpinBox(minimum=1, maximum=3650); s.dias.setValue(s.cfg["prazo_dias"])
        s.tol = QLineEdit(s.cfg["tolerancia"])
        for rotulo, w in (("Endereço do Tributum",s.url),("Usuário",s.email),("Senha",s.senha),
                          ("Dias até ficar obsoleta",s.dias),("Tolerância de valor (R$)",s.tol)): f.addRow(rotulo,w)
        b = QPushButton("Salvar configurações"); b.clicked.connect(lambda: s.safe(s.salvar)); f.addRow(b); v.addStretch()
        menu.setCurrentRow(0)
        s.timer = QTimer(s); s.timer.timeout.connect(s.tick); s.timer.start(1000); s.n = 0
        core.import_folder(s.db, s.cfg); s.refresh()
    def tick(s):
        s.n += 1; s.relogio.setText(time.strftime("%H:%M:%S"))
        s.estado.setText("Tributum: " + (s.sessao.estado if s.sessao else "não conectado") +
            "\n\n1. Salve usuário e senha em Configurações.\n2. Clique em Conectar e abrir.\n"
            "3. No Tributum, baixe os XMLs (ou ZIP). Eles são separados por cliente e data automaticamente.")
        try:
            if s.n % 3 == 0 and core.import_folder(s.db, s.cfg): s.refresh()
            elif s.n % 60 == 0: s.refresh()  # atualiza o prazo com o passar do tempo
        except Exception as e: s.estado.setText(f"Importação falhou: {e}")
    def conectar(s):
        if s.sessao and s.sessao.is_alive(): raise ValueError("o navegador já está aberto")
        s.sessao = tributum.Sessao(core.BASE, s.cfg["url"], s.cfg["email"]); s.sessao.start()
    def salvar(s):
        url, email = s.url.text().strip(), s.email.text().strip()
        if not tributum.oficial(url): raise ValueError("use um endereço https do tributum.com.br")
        tol = core.money(s.tol.text())
        if tol is None or tol < 0: raise ValueError("tolerância inválida")
        if s.senha.text():
            if not email: raise ValueError("informe o usuário")
            tributum.salvar_senha(email, s.senha.text()); s.senha.clear()
        s.cfg.update(url=url, email=email, prazo_dias=s.dias.value(), tolerancia=str(tol))
        (core.BASE/"settings.json").write_text(json.dumps(s.cfg, indent=2, ensure_ascii=False), "utf-8")
        s.msg("Configurações salvas.")
    def safe(s, fn):
        try: fn(); s.refresh()
        except Exception as e: s.msg(f"Não foi possível concluir: {e}")
    def msg(s, t): QMessageBox.information(s,"Fiscal Pixel",str(t))
    def open(s, p): QDesktopServices.openUrl(QUrl.fromLocalFile(str(p)))
    def planilha(s):
        p,_ = QFileDialog.getOpenFileName(s,"Planilha",str(core.BASE/"entrada"/"validacao_remessas"),"Excel (*.xlsx)")
        if not p: return
        head, rows = core.read_sheet(p); guess = core.guess_map(head)
        d = QDialog(s); f = QFormLayout(d); boxes = {}
        for campo in core.FIELDS:
            c = QComboBox(); c.addItems(["(não informado)"]+head); c.setCurrentText(guess.get(campo,"(não informado)"))
            f.addRow(campo,c); boxes[campo]=c
        ok = QPushButton("Usar este mapeamento"); ok.clicked.connect(d.accept); f.addRow(ok)
        if d.exec():
            s.mapa = {k:c.currentText() for k,c in boxes.items() if c.currentIndex()}
            if "chave" not in s.mapa: raise ValueError("indique a coluna da chave de acesso")
            s.rows = rows; s.status()
    def pick(s, attr):
        p,_ = QFileDialog.getOpenFileNames(s,"XMLs",str(core.BASE/"entrada"),"XML (*.xml)")
        if p: setattr(s,attr,p); s.status()
    def status(s): s.info.setText(f"Linhas: {len(s.rows)} | XMLs: {len(s.xmls)} | Referências: {len(s.refs)}")
    def clear(s): s.rows, s.mapa, s.xmls, s.refs = [],{},[],[]; s.res.setRowCount(0); s.status()
    def compare(s):
        if not (s.rows or s.xmls): raise ValueError("selecione uma planilha ou XMLs")
        out = core.run(s.db,s.cfg,s.rows,s.mapa,s.xmls,s.refs)
        fill(s.res, [[k,st]+[c.get(x,"") for x in ("campo","esperado","encontrado","origem","resultado")]
                     for k,st,cs in out for c in (cs or [{}])])
    def review(s):
        i = s.res.currentRow()
        if i < 0: raise ValueError("selecione uma linha do resultado")
        t,ok = QInputDialog.getText(s,"Revisão manual","Decisão e motivo (o resultado original é mantido):")
        if ok and t: core.log(s.db, s.res.item(i,0).text(), "revisão manual", s.res.item(i,1).text(), t)
    def refresh(s):
        todas = [dict(r) for r in s.db.execute("SELECT * FROM notas ORDER BY emissao DESC")]
        for r in todas: r["prazo"] = core.prazo(r["emissao"], s.cfg)
        q = core.norm(s.busca.text())
        ver = [r for r in todas if q in core.norm(" ".join(map(str, r.values())))]
        campos = ["numero","cliente","emissao","valor","series","status","prazo","chave"]
        fill(s.notas, [[r[c] for c in campos] for r in ver])
        for i,r in enumerate(ver):
            s.notas.item(i,5).setForeground(QColor(cor(r["status"])))
            if r["prazo"] == "OBSOLETA": s.notas.item(i,6).setForeground(QColor("#b45cff"))
        ok = sum(r["status"].startswith("APROVADA") for r in todas)
        pend = sum(r["status"].startswith("PENDENTE") for r in todas)
        velhas = sum(r["prazo"] == "OBSOLETA" for r in todas)
        for b,v in zip(s.barras, (ok, pend, len(todas)-ok-pend, velhas)): b.definir(v, len(todas))
        grupos = {}
        for r in ver: grupos.setdefault(r["cliente"] or "SEM CLIENTE", []).append(r)
        linhas = []
        for nome, g in sorted(grupos.items()):
            validas = [r for r in g if r["status"].startswith("APROVADA") and r["series"]]
            linhas.append([nome, len(g), len(validas), len({x for r in g for x in (r["series"] or "").split()}),
                           sum(r["prazo"] == "OBSOLETA" for r in g)])
        fill(s.clientes, linhas)
        fill(s.hist,[list(r)[1:6] for r in s.db.execute("SELECT * FROM historico ORDER BY id DESC LIMIT 500")])

if __name__ == "__main__":
    q = QApplication(sys.argv)
    QFontDatabase.addApplicationFont(str(Path(__file__).parent/"assets"/"VT323-Regular.ttf"))
    q.setStyleSheet(QSS); w = App(); w.show()
    if "--smoke" in sys.argv:
        q.processEvents(); w.grab().save("/tmp/tela.png")
    else: sys.exit(q.exec())
