"""Navegador assistido: entra com a conta do usuário e guarda tudo o que for baixado.
Não contorna CAPTCHA nem verificação em duas etapas: isso é feito pelo usuário na janela."""
import threading, uuid
from urllib.parse import urlparse
import keyring

APP = "FiscalPixelManager"

def oficial(url):
    u = urlparse(url); h = u.hostname or ""
    return u.scheme == "https" and (h == "tributum.com.br" or h.endswith(".tributum.com.br"))

def salvar_senha(email, senha): keyring.set_password(APP, email, senha)

class Sessao(threading.Thread):
    def __init__(self, base, url, email):
        super().__init__(daemon=True)
        self.base, self.url, self.email, self.estado = base, url, email, "abrindo navegador"

    def run(self):
        try:
            from playwright.sync_api import sync_playwright
            if not oficial(self.url): raise ValueError("o endereço não é do Tributum")
            destino = self.base/"entrada"/"download_notas"
            def baixar(d):
                d.save_as(destino/f"{uuid.uuid4().hex[:8]}_{d.suggested_filename}")
            with sync_playwright() as p:
                ctx = p.chromium.launch_persistent_context(str(self.base/"sessao_tributum"),
                      channel="msedge", headless=False, accept_downloads=True)
                preparar = lambda pg: pg.on("download", baixar)
                ctx.on("page", preparar)
                page = ctx.pages[0] if ctx.pages else ctx.new_page(); preparar(page)
                page.goto(self.url)
                senha = keyring.get_password(APP, self.email) if self.email else None
                if senha:
                    try:
                        campo = page.locator("input[type=password]").first
                        campo.wait_for(timeout=10000)
                        if oficial(page.url):
                            page.locator("input[type=email], input[type=text]").first.fill(self.email)
                            campo.fill(senha); campo.press("Enter")
                    except Exception:
                        pass  # já conectado ou tela diferente: o usuário entra manualmente
                self.estado = "navegador aberto, aguardando seus downloads"
                while ctx.pages:
                    ctx.pages[0].wait_for_timeout(500)
            self.estado = "navegador fechado"
        except Exception as e:
            self.estado = "navegador fechado" if "closed" in str(e) else f"falha: {e}"
