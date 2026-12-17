"""Robô de saída e chegada (JMS) - aplicativo de desktop.

Precisa do Chrome aberto e logado no JMS (pode ficar minimizado): a extensão
"JMS - Robô de saída e chegada" envia o token da sessão para este app em
http://127.0.0.1:8765/token. Todo o resto (baixar, limpar, bater) é feito aqui.
"""
import calendar
import json
import os
import queue
import re
import sys
import threading
import time
import tkinter as tk
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from tkinter import messagebox, simpledialog, ttk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import robo_core as core   # noqa: E402

PORTA = 8765
# Tema J&T Express
VERMELHO = "#E60012"        # vermelho J&T
VERMELHO_ESCURO = "#B3000E"
GRAFITE = "#2B2B2B"
CINZA = "#F2F2F2"
CINZA_BORDA = "#D9D9D9"
TEXTO = "#1F1F1F"
TEXTO_SUAVE = "#6B6B6B"
VERDE = "#1E8E3E"
LARANJA = "#C26A00"
FONTE = "Segoe UI"


def completar_horario(texto):
    """'14:35' / '14:35:20' / '1435' -> data de HOJE + hora; 'AAAA-MM-DD HH:MM[:SS]' ou 'DD/MM/AAAA HH:MM[:SS]' -> como veio.
    Devolve 'AAAA-MM-DD HH:MM:SS' ou None se inválido."""
    t = re.sub(r"\s+", " ", str(texto or "").strip())
    m = re.fullmatch(r"(\d{1,2}):?(\d{2})(?::?(\d{2}))?", t)
    if m:
        data = datetime.now().strftime("%Y-%m-%d")
        h, mi, s = int(m[1]), int(m[2]), int(m[3] or 0)
    else:
        m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?", t)
        if m:
            data, h, mi, s = f"{m[1]}-{m[2]}-{m[3]}", int(m[4]), int(m[5]), int(m[6] or 0)
        else:
            m = re.fullmatch(r"(\d{2})/(\d{2})/(\d{4}) (\d{1,2}):(\d{2})(?::(\d{2}))?", t)
            if not m:
                return None
            data, h, mi, s = f"{m[3]}-{m[2]}-{m[1]}", int(m[4]), int(m[5]), int(m[6] or 0)
    try:
        return datetime.strptime(f"{data} {h:02d}:{mi:02d}:{s:02d}", "%Y-%m-%d %H:%M:%S").strftime("%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None


def completar_hhmm(texto):
    """'7' / '07' / '7:5' / '0730' / '07:30' -> 'HH:MM' (ou None)."""
    t = str(texto or "").strip()
    m = re.fullmatch(r"(\d{1,2})(?::?(\d{2}))?", t) or re.fullmatch(r"(\d{1,2}):(\d{1,2})", t)
    if not m:
        return None
    h, mi = int(m[1]), int(m[2] or 0)
    return f"{h:02d}:{mi:02d}" if h < 24 and mi < 60 else None


def aplicar_tema(raiz):
    """Visual J&T Express: vermelho, branco e grafite."""
    raiz.configure(bg="white")
    s = ttk.Style(raiz)
    s.theme_use("clam")   # o tema "clam" aceita cores; o "vista" ignora
    s.configure(".", font=(FONTE, 10), background="white", foreground=TEXTO)
    s.configure("TFrame", background="white")
    s.configure("TLabel", background="white", foreground=TEXTO)
    s.configure("Suave.TLabel", foreground=TEXTO_SUAVE, font=(FONTE, 9))
    s.configure("Info.TLabel", foreground=GRAFITE, font=(FONTE, 10, "bold"))
    s.configure("TLabelframe", background="white", bordercolor=CINZA_BORDA)
    s.configure("TLabelframe.Label", background="white", foreground=VERMELHO, font=(FONTE, 10, "bold"))
    # abas
    s.configure("TNotebook", background="white", borderwidth=0, tabmargins=(0, 4, 0, 0))
    s.configure("TNotebook.Tab", background=CINZA, foreground=GRAFITE, padding=(16, 7), font=(FONTE, 10, "bold"), borderwidth=0)
    s.map("TNotebook.Tab", background=[("selected", VERMELHO), ("active", "#FFD9DC")],
          foreground=[("selected", "white")], expand=[("selected", (0, 0, 0, 0))], padding=[("selected", (16, 7))])
    # botões
    s.configure("Primario.TButton", background=VERMELHO, foreground="white", font=(FONTE, 10, "bold"),
                borderwidth=0, focusthickness=0, padding=(14, 7))
    s.map("Primario.TButton", background=[("disabled", "#F3A3A8"), ("pressed", VERMELHO_ESCURO), ("active", VERMELHO_ESCURO)],
          foreground=[("disabled", "white")])
    s.configure("TButton", background="white", foreground=VERMELHO, font=(FONTE, 10, "bold"),
                bordercolor=VERMELHO, lightcolor="white", darkcolor="white", borderwidth=1, focusthickness=0, padding=(12, 6))
    s.map("TButton", background=[("disabled", "white"), ("pressed", "#FFE5E7"), ("active", "#FFF0F1")],
          foreground=[("disabled", "#BDBDBD")], bordercolor=[("disabled", CINZA_BORDA)])
    s.configure("Grafite.TButton", background=GRAFITE, foreground="white", bordercolor=GRAFITE, lightcolor=GRAFITE, darkcolor=GRAFITE)
    s.map("Grafite.TButton", background=[("disabled", "#9E9E9E"), ("active", "#444444")], foreground=[("disabled", "white")])
    # tabelas
    s.configure("Treeview", background="white", fieldbackground="white", foreground=TEXTO, rowheight=24,
                bordercolor=CINZA_BORDA, font=(FONTE, 9))
    s.configure("Treeview.Heading", background=GRAFITE, foreground="white", font=(FONTE, 9, "bold"), relief="flat", padding=(6, 5))
    s.map("Treeview.Heading", background=[("active", VERMELHO)])
    s.map("Treeview", background=[("selected", VERMELHO)], foreground=[("selected", "white")])
    s.configure("TEntry", fieldbackground="white", bordercolor=CINZA_BORDA, padding=5)
    s.map("TEntry", bordercolor=[("focus", VERMELHO)])
    s.configure("Vertical.TScrollbar", background=CINZA, troughcolor="white", bordercolor="white", arrowcolor=GRAFITE)
    s.configure("TPanedwindow", background="white")

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro",
         "Novembro", "Dezembro"]


class SeletorData(ttk.Frame):
    """Campo DD/MM/AAAA + botão que abre um calendário (sem dependências externas). Datas futuras ficam bloqueadas."""

    def __init__(self, pai, inicial, ao_mudar=None):
        super().__init__(pai)
        self.ao_mudar = ao_mudar
        self.var = tk.StringVar(value=inicial.strftime("%d/%m/%Y"))
        ttk.Entry(self, textvariable=self.var, width=11, font=(FONTE, 10)).pack(side="left")
        ttk.Button(self, text="Calendário ▾", command=self.abrir).pack(side="left", padx=(4, 0))

    def get(self):
        try:
            d = datetime.strptime(self.var.get().strip(), "%d/%m/%Y").date()
        except ValueError:
            return None
        return d if d <= date.today() else None

    def _definir(self, d):
        self.var.set(d.strftime("%d/%m/%Y"))
        if self.ao_mudar:
            self.ao_mudar()

    def abrir(self):
        atual = self.get() or date.today() - timedelta(days=1)
        top = tk.Toplevel(self)
        top.title("Escolher data")
        top.configure(bg="white")
        top.resizable(False, False)
        top.transient(self.winfo_toplevel())
        top.geometry(f"+{self.winfo_rootx()}+{self.winfo_rooty() + self.winfo_height() + 2}")
        mes = {"a": atual.year, "m": atual.month}
        cab = tk.Frame(top, bg=VERMELHO)
        cab.pack(fill="x")
        grade = tk.Frame(top, bg="white", padx=6, pady=6)
        grade.pack()
        titulo = tk.Label(cab, bg=VERMELHO, fg="white", font=(FONTE, 11, "bold"), width=16)

        def mover(delta):
            m = mes["m"] + delta
            mes["a"], mes["m"] = mes["a"] + (m - 1) // 12, (m - 1) % 12 + 1
            desenhar()

        def escolher(d):
            top.destroy()
            self._definir(d)

        def desenhar():
            for w in grade.winfo_children():
                w.destroy()
            titulo.configure(text=f'{MESES[mes["m"] - 1]} {mes["a"]}')
            for c, nome in enumerate(("Dom", "Seg", "Ter", "Qua", "Qui", "Sex", "Sáb")):
                tk.Label(grade, text=nome, bg="white", fg=TEXTO_SUAVE, font=(FONTE, 8, "bold"), width=4).grid(row=0, column=c)
            hoje = date.today()
            for lin, semana in enumerate(calendar.Calendar(firstweekday=6).monthdatescalendar(mes["a"], mes["m"]), 1):
                for c, d in enumerate(semana):
                    if d.month != mes["m"]:
                        tk.Label(grade, text="", bg="white", width=4).grid(row=lin, column=c)
                        continue
                    sel, futuro = d == atual, d > hoje
                    tk.Button(grade, text=str(d.day), width=4, relief="flat", bd=0, cursor="hand2",
                              font=(FONTE, 9, "bold" if sel or d == hoje else "normal"),
                              bg=VERMELHO if sel else "#FFE5E7" if d == hoje else "white",
                              fg="white" if sel else TEXTO, disabledforeground="#BDBDBD",
                              activebackground=VERMELHO_ESCURO, activeforeground="white",
                              state="disabled" if futuro else "normal",
                              command=lambda d=d: escolher(d)).grid(row=lin, column=c, padx=1, pady=1)
            bt_prox.configure(state="normal" if (mes["a"], mes["m"]) < (hoje.year, hoje.month) else "disabled")

        tk.Button(cab, text="◀", bg=VERMELHO, fg="white", relief="flat", bd=0, font=(FONTE, 11, "bold"),
                  activebackground=VERMELHO_ESCURO, activeforeground="white", cursor="hand2",
                  command=lambda: mover(-1)).pack(side="left", padx=6, pady=4)
        titulo.pack(side="left", expand=True)
        bt_prox = tk.Button(cab, text="▶", bg=VERMELHO, fg="white", relief="flat", bd=0, font=(FONTE, 11, "bold"),
                            activebackground=VERMELHO_ESCURO, activeforeground="white", disabledforeground="#FF9AA2",
                            cursor="hand2", command=lambda: mover(1))
        bt_prox.pack(side="right", padx=6, pady=4)
        rod = tk.Frame(top, bg="white")
        rod.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Button(rod, text="Ontem", command=lambda: escolher(date.today() - timedelta(days=1))).pack(side="left")
        ttk.Button(rod, text="Hoje", command=lambda: escolher(date.today())).pack(side="left", padx=4)
        desenhar()
        top.bind("<Escape>", lambda e: top.destroy())
        top.grab_set()
        top.focus_set()


class SeletorPeriodo(ttk.Frame):
    """Período 'de DD/MM/AAAA até DD/MM/AAAA' + calendário de intervalo (1º clique = início, 2º = fim),
    com navegação por mês (◀ ▶) e por ano (« »). Datas futuras ficam bloqueadas."""

    def __init__(self, pai, inicial):
        super().__init__(pai)
        self.v_ini = tk.StringVar(value=inicial.strftime("%d/%m/%Y"))
        self.v_fim = tk.StringVar(value=inicial.strftime("%d/%m/%Y"))
        ttk.Entry(self, textvariable=self.v_ini, width=11, font=(FONTE, 10)).pack(side="left")
        ttk.Label(self, text="a", style="Info.TLabel").pack(side="left", padx=4)
        ttk.Entry(self, textvariable=self.v_fim, width=11, font=(FONTE, 10)).pack(side="left")
        ttk.Button(self, text="Calendário ▾", command=self.abrir).pack(side="left", padx=(4, 0))

    @staticmethod
    def _ler(txt):
        try:
            return datetime.strptime(txt.strip(), "%d/%m/%Y").date()
        except ValueError:
            return None

    def get(self):
        """(inicio, fim) como date, ou None se inválido / no futuro / início depois do fim."""
        a, b = self._ler(self.v_ini.get()), self._ler(self.v_fim.get() or self.v_ini.get())
        if not a or not b or a > b or b > date.today():
            return None
        return a, b

    def definir(self, a, b):
        self.v_ini.set(a.strftime("%d/%m/%Y"))
        self.v_fim.set(b.strftime("%d/%m/%Y"))

    def abrir(self):
        hoje = date.today()
        atual = self.get() or (hoje - timedelta(days=1),) * 2
        sel = {"ini": atual[0], "fim": atual[1], "esperando_fim": False}
        top = tk.Toplevel(self)
        top.title("Escolher período")
        top.configure(bg="white")
        top.resizable(False, False)
        top.transient(self.winfo_toplevel())
        top.geometry(f"+{self.winfo_rootx()}+{self.winfo_rooty() + self.winfo_height() + 2}")
        mes = {"a": atual[1].year, "m": atual[1].month}
        cab = tk.Frame(top, bg=VERMELHO)
        cab.pack(fill="x")
        grade = tk.Frame(top, bg="white", padx=6, pady=6)
        grade.pack()
        dica = tk.Label(top, bg="white", fg=TEXTO_SUAVE, font=(FONTE, 8))
        dica.pack(padx=6)
        titulo = tk.Label(cab, bg=VERMELHO, fg="white", font=(FONTE, 11, "bold"), width=15)

        def mover(delta):
            m = mes["m"] + delta
            mes["a"], mes["m"] = mes["a"] + (m - 1) // 12, (m - 1) % 12 + 1
            desenhar()

        def aplicar(a, b):
            top.destroy()
            self.definir(min(a, b), max(a, b))

        def clicar(d):
            if not sel["esperando_fim"]:
                sel["ini"], sel["fim"], sel["esperando_fim"] = d, d, True
                desenhar()
            else:
                aplicar(sel["ini"], d)

        def desenhar():
            for w in grade.winfo_children():
                w.destroy()
            titulo.configure(text=f'{MESES[mes["m"] - 1]} {mes["a"]}')
            dica.configure(text="Agora clique na data FINAL (ou na mesma para um dia só)." if sel["esperando_fim"] else
                           f'Período: {sel["ini"]:%d/%m/%Y} a {sel["fim"]:%d/%m/%Y} · clique na data INICIAL para mudar')
            for c, nome in enumerate(("Dom", "Seg", "Ter", "Qua", "Qui", "Sex", "Sáb")):
                tk.Label(grade, text=nome, bg="white", fg=TEXTO_SUAVE, font=(FONTE, 8, "bold"), width=4).grid(row=0, column=c)
            a, b = min(sel["ini"], sel["fim"]), max(sel["ini"], sel["fim"])
            for lin, semana in enumerate(calendar.Calendar(firstweekday=6).monthdatescalendar(mes["a"], mes["m"]), 1):
                for c, d in enumerate(semana):
                    if d.month != mes["m"]:
                        tk.Label(grade, text="", bg="white", width=4).grid(row=lin, column=c)
                        continue
                    ponta, dentro, futuro = d in (a, b), a < d < b, d > hoje
                    tk.Button(grade, text=str(d.day), width=4, relief="flat", bd=0, cursor="hand2",
                              font=(FONTE, 9, "bold" if ponta or d == hoje else "normal"),
                              bg=VERMELHO if ponta else "#FFD9DC" if dentro else "#FFF0F1" if d == hoje else "white",
                              fg="white" if ponta else TEXTO, disabledforeground="#BDBDBD",
                              activebackground=VERMELHO_ESCURO, activeforeground="white",
                              state="disabled" if futuro else "normal",
                              command=lambda d=d: clicar(d)).grid(row=lin, column=c, padx=1, pady=1)
            bt_prox.configure(state="normal" if (mes["a"], mes["m"]) < (hoje.year, hoje.month) else "disabled")
            bt_prox_ano.configure(state="normal" if mes["a"] < hoje.year else "disabled")

        def botao(txt, cmd):
            return tk.Button(cab, text=txt, bg=VERMELHO, fg="white", relief="flat", bd=0, font=(FONTE, 11, "bold"),
                             activebackground=VERMELHO_ESCURO, activeforeground="white", disabledforeground="#FF9AA2",
                             cursor="hand2", command=cmd)
        botao("«", lambda: mover(-12)).pack(side="left", padx=(6, 0), pady=4)
        botao("◀", lambda: mover(-1)).pack(side="left", padx=6, pady=4)
        titulo.pack(side="left", expand=True)
        bt_prox_ano = botao("»", lambda: mover(12))
        bt_prox_ano.pack(side="right", padx=(0, 6), pady=4)
        bt_prox = botao("▶", lambda: mover(1))
        bt_prox.pack(side="right", padx=6, pady=4)
        rod = tk.Frame(top, bg="white")
        rod.pack(fill="x", padx=6, pady=(4, 6))
        ontem = hoje - timedelta(days=1)
        ini_mes = hoje.replace(day=1)
        fim_mes_ant = ini_mes - timedelta(days=1)
        for txt, a, b in (("Ontem", ontem, ontem), ("Hoje", hoje, hoje), ("Este mês", ini_mes, hoje),
                          ("Mês passado", fim_mes_ant.replace(day=1), fim_mes_ant),
                          ("Este ano", hoje.replace(month=1, day=1), hoje)):
            ttk.Button(rod, text=txt, command=lambda a=a, b=b: aplicar(a, b)).pack(side="left", padx=(0, 4))
        desenhar()
        top.bind("<Escape>", lambda e: top.destroy())
        top.grab_set()
        top.focus_set()


# ----------------------------------------------------------------------------- token vindo da extensão
_token = {"valor": None, "quando": None}
_sessao = {"deslogado": False}   # True quando o checkToken do JMS diz que a sessão caiu


class ReceberToken(BaseHTTPRequestHandler):
    def do_POST(self):
        if self.path != "/token" or self.client_address[0] != "127.0.0.1":
            self.send_response(404)
            self.end_headers()
            return
        try:
            n = int(self.headers.get("Content-Length") or 0)
            tok = str(json.loads(self.rfile.read(n).decode("utf-8")).get("token") or "").strip()
        except (ValueError, OSError):
            tok = ""
        if tok:
            _token["valor"], _token["quando"] = tok, datetime.now()
        self.send_response(200 if tok else 400)
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        self.wfile.write(b'{"ok": true}' if tok else b'{"ok": false}')

    def do_GET(self):
        if self.path == "/status" and self.client_address[0] == "127.0.0.1":
            # a extensão consulta: se o JMS deslogou, ela abre/mostra a tela de login no Chrome
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(json.dumps({"deslogado": bool(_sessao["deslogado"])}).encode("utf-8"))
            return
        self.send_response(200 if self.path == "/saude" else 404)
        self.end_headers()
        if self.path == "/saude":
            self.wfile.write(b"ok")

    def log_message(self, *a):
        pass


def iniciar_servidor():
    srv = ThreadingHTTPServer(("127.0.0.1", PORTA), ReceberToken)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv


# ----------------------------------------------------------------------------- janela
class App:
    def __init__(self, raiz):
        self.raiz = raiz
        self.jms = core.JMS(lambda: _token["valor"])
        self.fila_ui = queue.Queue()
        self.parar = threading.Event()
        self.ocupado = False
        _e = core.carregar_estado()   # regionais da limpeza (padrão SPS->SPS; "regional" = versão anterior, 1 campo)
        core.set_regional(_e.get("regional_origem") or _e.get("regional"), _e.get("regional_destino") or _e.get("regional"))

        raiz.title("Robô de saída e chegada - JMS")
        try:
            raiz.iconbitmap(os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), "robo.ico"))
        except tk.TclError:
            pass
        raiz.geometry("1250x760")
        raiz.minsize(950, 600)
        aplicar_tema(raiz)

        # cabeçalho J&T Express
        topo = tk.Frame(raiz, bg=VERMELHO, height=64)
        topo.pack(fill="x")
        marca = tk.Frame(topo, bg=VERMELHO)
        marca.pack(side="left", padx=(18, 0), pady=8)
        tk.Label(marca, text="J&T", bg=VERMELHO, fg="white", font=(FONTE, 22, "bold italic")).pack(side="left")
        tk.Label(marca, text=" EXPRESS", bg=VERMELHO, fg="white", font=(FONTE, 13, "bold italic")).pack(side="left", anchor="s", pady=(0, 5))
        tk.Frame(topo, bg="white", width=2, height=34).pack(side="left", padx=16)
        titulo = tk.Frame(topo, bg=VERMELHO)
        titulo.pack(side="left")
        tk.Label(titulo, text="Robô de saída e chegada", bg=VERMELHO, fg="white", font=(FONTE, 13, "bold")).pack(anchor="w")
        self.lbl_regional = tk.Label(titulo, text=f"Linha secundária · Regional {core.REGIONAL} · JMS", bg=VERMELHO,
                                     fg="#FFD9DC", font=(FONTE, 9))
        self.lbl_regional.pack(anchor="w")
        self.lbl_token = tk.Label(topo, bg="white", fg=GRAFITE, font=(FONTE, 9, "bold"), padx=12, pady=5)
        self.lbl_token.pack(side="right", padx=16)
        tk.Frame(raiz, bg=GRAFITE, height=3).pack(fill="x")

        # rodapé
        rodape = tk.Frame(raiz, bg=CINZA)
        rodape.pack(side="bottom", fill="x")
        tk.Label(rodape, text="J&T Express · Filial SP · Robô de saída e chegada", bg=CINZA, fg=TEXTO_SUAVE,
                 font=(FONTE, 8)).pack(side="left", padx=12, pady=3)

        corpo = ttk.PanedWindow(raiz, orient="vertical")
        corpo.pack(fill="both", expand=True, padx=12, pady=10)
        self.abas = ttk.Notebook(corpo)
        corpo.add(self.abas, weight=4)
        self.telas = {}
        for modo in core.MODOS:
            self.telas[modo] = self._aba_modo(modo)
        # aba Pontualidade removida (2026-12-08): a pontualidade agora fica dentro da aba Batida BRDrive
        self._aba_avulsa()
        self._aba_originais()
        self._aba_historico()

        caixa_log = ttk.LabelFrame(corpo, text="Registro")
        corpo.add(caixa_log, weight=1)
        self.txt_log = tk.Text(caixa_log, height=5, font=("Consolas", 9), state="disabled", wrap="word",
                               bg="#FAFAFA", fg=TEXTO, relief="flat", highlightthickness=1, highlightbackground=CINZA_BORDA)
        sb = ttk.Scrollbar(caixa_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt_log.pack(fill="both", expand=True)
        self.txt_log.tag_configure("erro", foreground="#b91c1c")
        self.txt_log.tag_configure("ok", foreground="#15803d")

        for m in self.telas:
            self.atualizar_lista(m)
        self.atualizar_historico()
        self.atualizar_originais()
        self.atualizar_pontualidade()
        self._tick()
        for m in self.telas:
            self._auto_status(m)
        self.raiz.after(5000, self._agendador)
        self.alerta_login = None
        threading.Thread(target=self._vigiar_sessao, daemon=True).start()

    # ---------------------------------------------------------------- abas
    def _aba_modo(self, modo):
        cfg = core.MODOS[modo]
        f = ttk.Frame(self.abas, padding=8)
        self.abas.add(f, text=cfg["nome"])
        barra = ttk.Frame(f)
        barra.pack(fill="x")
        t = {"modo": modo}
        barra2 = ttk.Frame(f)
        t["baixar"] = ttk.Button(barra2, text="Baixar relatório", command=lambda: self.baixar(modo))
        t["lote"] = ttk.Button(barra2, text="Bater todas", style="Primario.TButton", command=lambda: self.lote(modo))
        t["parar"] = ttk.Button(barra2, text="Parar", style="Grafite.TButton", command=self.parar.set, state="disabled")
        t["uma"] = ttk.Button(barra2, text="Bater selecionada", command=lambda: self.bater_selecionada(modo))
        t["abrir"] = ttk.Button(barra2, text="Abrir planilha", command=lambda: self.abrir_planilha_modo(modo))
        # data + horário (1ª partida planejada do ID)
        ttk.Label(barra, text="Partida planejada de:", style="Info.TLabel").pack(side="left", padx=(0, 6))
        t["data"] = SeletorPeriodo(barra, date.today() - timedelta(days=1))
        t["data"].pack(side="left", padx=(0, 10))
        ttk.Label(barra, text="das", style="Info.TLabel").pack(side="left")
        t["h_ini"] = tk.StringVar(value="00:00")
        t["h_fim"] = tk.StringVar(value="23:59")
        ttk.Entry(barra, textvariable=t["h_ini"], width=6, font=(FONTE, 10), justify="center").pack(side="left", padx=4)
        ttk.Label(barra, text="até", style="Info.TLabel").pack(side="left")
        ttk.Entry(barra, textvariable=t["h_fim"], width=6, font=(FONTE, 10), justify="center").pack(side="left", padx=(4, 10))
        # regionais: a limpeza mantém só viagens com regional de saída = origem E de chegada = destino (padrão SPS->SPS)
        for chave, rot, val in (("reg_origem", "Regional origem:", core.REG_ORIGEM), ("reg_destino", "destino:", core.REG_DESTINO)):
            ttk.Label(barra, text=rot, style="Info.TLabel").pack(side="left", padx=(6, 4))
            t[chave] = tk.StringVar(value=val)
            en_reg = ttk.Entry(barra, textvariable=t[chave], width=7, font=(FONTE, 10, "bold"), justify="center")
            en_reg.pack(side="left")
            en_reg.bind("<FocusOut>", lambda e: self._regional_salvar(modo))
            en_reg.bind("<Return>", lambda e: self._regional_salvar(modo))

        barra2.pack(fill="x", pady=(8, 0))
        for b in ("baixar", "lote", "parar", "uma", "abrir"):
            t[b].pack(side="left", padx=(0, 6))
        t["filtro"] = self._filtro_tipo(barra2, lambda: self.atualizar_lista(modo))
        # pontualidade na mesma aba: regrava as batidas Concluído atrasadas dentro da janela de atraso
        barra3 = ttk.Frame(f)
        barra3.pack(fill="x", pady=(8, 0))
        t["pont_on"] = tk.BooleanVar(value=False)
        tk.Checkbutton(barra3, text="Deseja ajustar pontualidade?", variable=t["pont_on"], bg="white", fg=GRAFITE,
                       activebackground="white", selectcolor="white", font=(FONTE, 10, "bold"), cursor="hand2",
                       highlightthickness=0, command=lambda: self._pont_modo_mudou(modo)).pack(side="left")
        t["pont_lbl1"] = ttk.Label(barra3, text="Ajusta atraso acima de", style="Info.TLabel")
        t["pont_lbl1"].pack(side="left", padx=(14, 0))
        t["pont_tol"] = tk.StringVar(value=str(core.TOLERANCIA_MIN))
        t["pont_max"] = tk.StringVar(value=str(core.ATRASO_MAX_MIN))
        t["pont_w"] = [t["pont_lbl1"]]
        for var, depois in ((t["pont_tol"], "min e até"), (t["pont_max"], "min de atraso")):
            sp = ttk.Spinbox(barra3, from_=0, to=240, width=4, textvariable=var, font=(FONTE, 10),
                             command=lambda: self.atualizar_lista(modo))
            sp.pack(side="left", padx=4)
            lb = ttk.Label(barra3, text=depois, style="Info.TLabel")
            lb.pack(side="left")
            t["pont_w"] += [sp, lb]
            var.trace_add("write", lambda *_: self.raiz.after(300, lambda: self.atualizar_lista(modo)))
        ttk.Label(barra3, text=f"(regrava com o planejado - {core.MINUTOS} min; só Concluído; confere no JMS antes)",
                  style="Suave.TLabel").pack(side="left", padx=(10, 0))
        # modo automático: nos horários definidos baixa ONTEM inteiro e faz o Bater todas completo, sem perguntar
        cfg = core.carregar_estado().get("auto") or {}
        barra_auto = ttk.Frame(f)
        barra_auto.pack(fill="x", pady=(6, 0))
        t["auto_on"] = tk.BooleanVar(value=bool(cfg.get("ligado")))
        tk.Checkbutton(barra_auto, text="Modo automático", variable=t["auto_on"], bg="white", fg=GRAFITE,
                       activebackground="white", selectcolor="white", font=(FONTE, 10, "bold"), cursor="hand2",
                       highlightthickness=0, command=lambda: self._auto_salvar(modo, ligou=True)).pack(side="left")
        ttk.Label(barra_auto, text="Horários:", style="Info.TLabel").pack(side="left", padx=(14, 4))
        t["auto_hor"] = tk.StringVar(value=cfg.get("horarios") or "07:00")
        en = ttk.Entry(barra_auto, textvariable=t["auto_hor"], width=26, font=(FONTE, 10))
        en.pack(side="left")
        en.bind("<FocusOut>", lambda e: self._auto_salvar(modo))
        en.bind("<Return>", lambda e: self._auto_salvar(modo))
        ttk.Label(barra_auto, text="(ex.: 07:00, 13:00, 18:30 · baixa o dia de ONTEM inteiro)", style="Suave.TLabel").pack(side="left", padx=(8, 0))
        t["auto_status"] = ttk.Label(barra_auto, text="", style="Info.TLabel")
        t["auto_status"].pack(side="right")
        if cfg.get("pont_on") is not None:   # pontualidade também fica salva (o automático usa)
            t["pont_on"].set(bool(cfg.get("pont_on")))
            t["pont_tol"].set(str(cfg.get("pont_tol", core.TOLERANCIA_MIN)))
            t["pont_max"].set(str(cfg.get("pont_max", core.ATRASO_MAX_MIN)))
        for var in (t["pont_on"], t["pont_tol"], t["pont_max"]):
            var.trace_add("write", lambda *_: self.raiz.after(500, lambda: self._auto_salvar(modo)))
        t["info"] = ttk.Label(f, text="", style="Info.TLabel", wraplength=1150)
        t["info"].pack(fill="x", pady=(8, 8))
        regra = ("No fim do Bater todas o robô baixa o relatório de novo e CANCELA todo ID que ainda está Planejado ou "
                 "Programado (Franqueado inclusive; só não cancela se tiver lacre no JMS). "
                 "Recebem batida: Concluído, Programado e Em Trânsito (Planejado fica fora). Em Trânsito só ganha chegada "
                 "depois da chegada planejada. Sem lacre/deslacre/Pedido mãe/base = nada é feito.")
        regra = ("Só entram os IDs cuja 1ª partida planejada está no período (da data inicial no horário 'das' até a data "
                 "final no horário 'até'). Período de vários meses/anos é baixado mês a mês e juntado. " + regra)
        # (texto de observações removido da tela a pedido do usuário, 2026-12-08)
        cols = ("tarefa", "nome", "status", "tipo", "base", "hora", "situacao", "regra")
        larg = (130, 170, 90, 70, 170, 140, 110, 420)
        tv = ttk.Treeview(f, columns=cols, show="headings", selectmode="extended")
        for c, w, tit in zip(cols, larg, ("Tarefa", "Nome", "Status", "Batida", "Base", "Horário a bater", "Situação", "Regra do horário")):
            tv.heading(c, text=tit)
            tv.column(c, width=w, stretch=(c == "regra"))
        tv.tag_configure("par", background=CINZA)
        tv.tag_configure("feita", foreground=VERDE)
        tv.tag_configure("manual", foreground=LARANJA)
        tv.tag_configure("fora", foreground="#A0A0A0")
        sb = ttk.Scrollbar(f, command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        tv.pack(fill="both", expand=True)
        tv.tag_configure("pont", foreground="#1D4ED8")
        tv.tag_configure("cancelar", foreground="#B91C1C")
        tv.tag_configure("cancelada", foreground="#7F1D1D", background="#FDE2E2")
        tv.bind("<Double-1>", lambda e: self.bater_selecionada(modo))
        t["tv"] = tv
        self._pont_modo_mudou(modo, t, atualizar=False)
        return t

    def _pont_modo_mudou(self, modo, t=None, atualizar=True):
        t = t or self.telas[modo]
        for w in t["pont_w"]:
            w.configure(state="normal" if t["pont_on"].get() else "disabled")
        if atualizar:
            self.atualizar_lista(modo)

    # ---------------------------------------------------------------- sessão do JMS (aviso de deslogado)
    def _vigiar_sessao(self):
        """Thread: confere a sessão no JMS a cada 60 s (e na hora em que chega um token novo)."""
        ultimo_tok, ultima = None, 0.0
        while True:
            time.sleep(5)
            tok = _token["valor"]
            if not tok:
                continue
            if tok != ultimo_tok or time.time() - ultima >= 60:
                ultimo_tok, ultima = tok, time.time()
                ok = self.jms.sessao_ok()
                if ok is not None:
                    self.fila_ui.put(("sessao", ok))

    def _sessao_mudou(self, ok):
        if not ok and not _sessao["deslogado"]:
            _sessao["deslogado"] = True
            e = core.carregar_estado()   # guarda quando deslogou (para ver se a sessão mantida resolve)
            e["deslogamentos"] = ([datetime.now().strftime("%d/%m/%Y %H:%M:%S")] + (e.get("deslogamentos") or []))[:200]
            core.salvar_estado(e)
            self.log("ERRO: o JMS DESLOGOU. Faça login no Chrome (a extensão abre a tela de login). "
                     "O robô continua sozinho quando você entrar.")
            self._mostrar_alerta_login()
        elif ok and _sessao["deslogado"]:
            _sessao["deslogado"] = False
            self.log("✔ JMS conectado de novo.")
            if self.alerta_login is not None:
                try:
                    self.alerta_login.destroy()
                except tk.TclError:
                    pass
                self.alerta_login = None

    def _mostrar_alerta_login(self):
        if self.alerta_login is not None and self.alerta_login.winfo_exists():
            self.alerta_login.lift()
            return
        top = tk.Toplevel(self.raiz)
        self.alerta_login = top
        top.title("JMS deslogado")
        top.configure(bg="white")
        top.resizable(False, False)
        top.attributes("-topmost", True)
        tk.Label(top, text="JMS DESLOGADO", bg=VERMELHO, fg="white", font=(FONTE, 14, "bold"), padx=20, pady=10).pack(fill="x")
        tk.Label(top, text="A sessão do JMS caiu. Entre de novo no Chrome:\n"
                           "a extensão do robô abre a tela de login, é só resolver o captcha e clicar em Entrar.\n\n"
                           "Quando você logar, o robô volta sozinho e esta janela fecha.",
                 bg="white", fg=TEXTO, font=(FONTE, 10), justify="left", padx=20, pady=14).pack()
        ttk.Button(top, text="Ok", style="Primario.TButton", command=top.destroy).pack(pady=(0, 14))
        top.update_idletasks()
        x = self.raiz.winfo_rootx() + (self.raiz.winfo_width() - top.winfo_width()) // 2
        y = self.raiz.winfo_rooty() + 120
        top.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        try:
            self.raiz.bell()
        except tk.TclError:
            pass

    # ---------------------------------------------------------------- modo automático
    @staticmethod
    def _horarios_auto(texto):
        """'07:00, 13:00 18:30' -> ['07:00', '13:00', '18:30'] (ordenados, sem repetir); None se algum for inválido."""
        partes = [p for p in re.split(r"[\s,;]+", str(texto or "").strip()) if p]
        hs = [completar_hhmm(p) for p in partes]
        return None if not hs or None in hs else sorted(set(hs))

    def _regional_salvar(self, modo):
        t = self.telas.get(modo)
        if not t:
            return core.REGIONAL
        antes = core.REGIONAL
        nova = core.set_regional(t["reg_origem"].get(), t["reg_destino"].get())
        t["reg_origem"].set(core.REG_ORIGEM)
        t["reg_destino"].set(core.REG_DESTINO)
        if nova != antes:
            e = core.carregar_estado()
            e["regional_origem"], e["regional_destino"] = core.REG_ORIGEM, core.REG_DESTINO
            core.salvar_estado(e)
            self.lbl_regional.configure(text=f"Linha secundária · Regional {nova} · JMS")
            self.log(f"Regional (origem->destino) alterada: {antes} para {nova}. Baixe o relatório de novo para aplicar a nova regional.")
        return nova

    def _auto_salvar(self, modo, ligou=False):
        t = self.telas.get(modo)
        if not t:
            return
        hs = self._horarios_auto(t["auto_hor"].get())
        if hs:
            t["auto_hor"].set(", ".join(hs))
        elif t["auto_on"].get():
            t["auto_on"].set(False)
            messagebox.showwarning("Modo automático", "Horários inválidos. Use HH:MM separados por vírgula (ex.: 07:00, 13:00).")
        e = core.carregar_estado()
        cfg = e.get("auto") or {}
        feitos = set(e.get("auto_feitos") or [])
        if ligou and t["auto_on"].get() and hs:
            # horários de hoje que já passaram não rodam ao ligar (só os próximos)
            agora, hoje = datetime.now().strftime("%H:%M"), date.today().strftime("%Y-%m-%d")
            feitos |= {f"{hoje} {h}" for h in hs if h <= agora}
            self.log(f"Modo automático LIGADO: {', '.join(hs)} (baixa ontem inteiro, bate, confere e cancela).")
        elif ligou:
            self.log("Modo automático DESLIGADO.")
        cfg.update({"ligado": bool(t["auto_on"].get()), "horarios": ", ".join(hs or []) or t["auto_hor"].get(),
                    "pont_on": bool(t["pont_on"].get()), "pont_tol": t["pont_tol"].get(), "pont_max": t["pont_max"].get()})
        e["auto"] = cfg
        e["auto_feitos"] = sorted(feitos)[-60:]
        core.salvar_estado(e)
        self._auto_status(modo)

    def _auto_status(self, modo):
        t = self.telas[modo]
        hs = self._horarios_auto(t["auto_hor"].get())
        if not t["auto_on"].get() or not hs:
            t["auto_status"].configure(text="", foreground=TEXTO_SUAVE)
            return
        feitos = set(core.carregar_estado().get("auto_feitos") or [])
        hoje = date.today().strftime("%Y-%m-%d")
        prox = next((h for h in hs if f"{hoje} {h}" not in feitos), None)
        t["auto_status"].configure(text=f"● Automático ligado · próxima rodada: {'hoje ' + prox if prox else 'amanhã ' + hs[0]}",
                                   foreground=VERDE)

    def _agendador(self):
        """A cada 20 s: roda o automático no horário (até 60 min de atraso, se o robô estava ocupado ou sem token)."""
        try:
            for modo, t in self.telas.items():
                hs = self._horarios_auto(t["auto_hor"].get())
                if not t["auto_on"].get() or not hs:
                    continue
                agora = datetime.now()
                hoje = agora.strftime("%Y-%m-%d")
                feitos = set(core.carregar_estado().get("auto_feitos") or [])
                for h in hs:
                    chave = f"{hoje} {h}"
                    alvo = datetime.strptime(chave, "%Y-%m-%d %H:%M")
                    if chave in feitos or agora < alvo:
                        continue
                    if agora - alvo > timedelta(minutes=60):
                        self._auto_marcar(chave)
                        self.log(f"AUTOMÁTICO: rodada das {h} perdida (passou 1 h e o robô estava ocupado ou sem JMS).")
                        continue
                    if self.ocupado or not _token["valor"] or _sessao["deslogado"]:
                        continue   # tenta de novo em 20 s
                    self._auto_marcar(chave)
                    self._rodar_auto(modo, h)
                    break
                self._auto_status(modo)
        finally:
            self.raiz.after(20000, self._agendador)

    def _auto_marcar(self, chave):
        e = core.carregar_estado()
        e["auto_feitos"] = sorted(set(e.get("auto_feitos") or []) | {chave})[-60:]
        core.salvar_estado(e)

    def _rodar_auto(self, modo, h):
        t = self.telas[modo]
        ontem = date.today() - timedelta(days=1)
        t["data"].definir(ontem, ontem)
        t["h_ini"].set("00:00")
        t["h_fim"].set("23:59")
        jan = self._janela_pont_modo(modo)

        chave = f"{date.today():%Y-%m-%d} {h}"

        def f():
            try:
                core.rodada_automatica(self.jms, modo, ontem.strftime("%Y-%m-%d"), self.parar, self.log, jan)
            except core.SessaoExpirada as ex:   # deslogou no meio: o horário volta para a fila (roda quando logar)
                self.log(f"ERRO (automático {h}): {ex} A rodada roda de novo assim que o JMS voltar (até 1 h).")
                e = core.carregar_estado()
                e["auto_feitos"] = [k for k in e.get("auto_feitos") or [] if k != chave]
                core.salvar_estado(e)
                self.fila_ui.put(("sessao", False))
            except Exception as ex:   # automático: só registra, sem janela de erro
                self.log(f"ERRO (automático {h}): {ex}")
        self.rodar(f"automático {h}", f, modo)

    def _janela_pont_modo(self, modo):
        """(tolerância, máximo) da pontualidade na aba, ou None se desligada/inválida."""
        t = self.telas[modo]
        if not t["pont_on"].get():
            return None
        try:
            tol, mx = int(t["pont_tol"].get()), int(t["pont_max"].get())
        except ValueError:
            return None
        return (tol, mx) if 0 <= tol < mx else None

    def _filtro_tipo(self, pai, ao_mudar):
        """Seletor 'Tipo de batida: Todas / Só saída / Só chegada' (vale para a lista e para o Bater todas)."""
        caixa = ttk.Frame(pai)
        caixa.pack(side="right")
        ttk.Label(caixa, text="Tipo de batida:", style="Info.TLabel").pack(side="left", padx=(12, 6))
        var = tk.StringVar(value="Todas")
        for rot in core.TIPOS_FILTRO:
            tk.Radiobutton(caixa, text=rot, value=rot, variable=var, command=ao_mudar, indicatoron=False,
                           font=(FONTE, 9, "bold"), padx=10, pady=4, bd=1, relief="solid", cursor="hand2",
                           bg="white", fg=VERMELHO, selectcolor=VERMELHO, activebackground="#FFF0F1",
                           activeforeground=VERMELHO, highlightthickness=0).pack(side="left", padx=1)
        # texto branco no botão selecionado
        def pintar(*_):
            for w in caixa.winfo_children():
                if isinstance(w, tk.Radiobutton):
                    w.configure(fg="white" if var.get() == w.cget("value") else VERMELHO)
        var.trace_add("write", pintar)
        pintar()
        return var

    def _tipo(self, var):
        return core.TIPOS_FILTRO.get(var.get())

    def _aba_pontualidade(self):
        f = ttk.Frame(self.abas, padding=8)
        self.abas.add(f, text="Pontualidade")
        barra = ttk.Frame(f)
        barra.pack(fill="x")
        ttk.Label(barra, text="Partida planejada em:", style="Info.TLabel").pack(side="left", padx=(0, 6))
        self.pt_data = SeletorData(barra, date.today() - timedelta(days=1))
        self.pt_data.pack(side="left", padx=(0, 10))
        ttk.Label(barra, text="das", style="Info.TLabel").pack(side="left")
        self.pt_h_ini = tk.StringVar(value="00:00")
        self.pt_h_fim = tk.StringVar(value="23:59")
        ttk.Entry(barra, textvariable=self.pt_h_ini, width=6, font=(FONTE, 10), justify="center").pack(side="left", padx=4)
        ttk.Label(barra, text="até", style="Info.TLabel").pack(side="left")
        ttk.Entry(barra, textvariable=self.pt_h_fim, width=6, font=(FONTE, 10), justify="center").pack(side="left", padx=(4, 12))
        for var in (self.pt_h_ini, self.pt_h_fim):
            var.trace_add("write", lambda *_: self.raiz.after(300, self.atualizar_pontualidade))
        self.pt_buscar = ttk.Button(barra, text="Buscar concluídos", command=self.buscar_pontualidade)
        self.pt_buscar.pack(side="left")
        # lote de IDs (igual à Batida avulsa): consulta cada ID direto no JMS, sem depender da data
        barra_ids = ttk.Frame(f)
        barra_ids.pack(fill="x", pady=(8, 0))
        esq = ttk.Frame(barra_ids)
        esq.pack(side="left")
        ttk.Label(esq, text="Ou por lote de IDs (Número da tarefa) - cole do Excel, um por linha ou separados por vírgula/espaço:",
                  style="Suave.TLabel").pack(anchor="w")
        self.pt_txt_ids = tk.Text(esq, width=60, height=3, font=("Consolas", 10), relief="flat",
                                  highlightthickness=1, highlightbackground=CINZA_BORDA, highlightcolor=VERMELHO)
        self.pt_txt_ids.pack(anchor="w", pady=(2, 0))
        dir_ = ttk.Frame(barra_ids)
        dir_.pack(side="left", fill="y", padx=12, pady=(16, 0))
        self.pt_consultar = ttk.Button(dir_, text="Consultar IDs", command=self.consultar_ids_pont)
        self.pt_consultar.pack(anchor="w", fill="x", pady=2)
        ttk.Button(dir_, text="Limpar IDs", command=lambda: self.pt_txt_ids.delete("1.0", "end")).pack(anchor="w", fill="x", pady=2)
        barra_b = ttk.Frame(f)
        barra_b.pack(fill="x", pady=(8, 0))
        self.pt_todos = ttk.Button(barra_b, text="Ajustar todos", style="Primario.TButton", command=self.ajustar_todos_pont)
        self.pt_sel = ttk.Button(barra_b, text="Ajustar selecionados", command=self.ajustar_selecionados_pont)
        self.pt_parar = ttk.Button(barra_b, text="Parar", style="Grafite.TButton", command=self.parar.set, state="disabled")
        self.pt_abrir = ttk.Button(barra_b, text="Abrir planilha", command=self.abrir_planilha_pont)
        for b in (self.pt_todos, self.pt_sel, self.pt_parar, self.pt_abrir):
            b.pack(side="left", padx=(0, 6))
        linha2 = ttk.Frame(f)
        linha2.pack(fill="x", pady=(8, 0))
        ttk.Label(linha2, text="Ajusta atraso acima de", style="Info.TLabel").pack(side="left")
        self.pt_tol = tk.StringVar(value=str(core.TOLERANCIA_MIN))
        self.pt_max = tk.StringVar(value=str(core.ATRASO_MAX_MIN))
        for var, depois in ((self.pt_tol, "min e até"), (self.pt_max, "min de atraso")):
            ttk.Spinbox(linha2, from_=0, to=240, width=4, textvariable=var, font=(FONTE, 10),
                        command=self.atualizar_pontualidade).pack(side="left", padx=4)
            ttk.Label(linha2, text=depois, style="Info.TLabel").pack(side="left")
            var.trace_add("write", lambda *_: self.raiz.after(300, self.atualizar_pontualidade))
        ttk.Label(linha2, text="IDs que ficam com atraso:", style="Info.TLabel").pack(side="left", padx=(16, 0))
        self.pt_qtd = tk.StringVar(value="")
        ttk.Spinbox(linha2, from_=0, to=999, width=5, textvariable=self.pt_qtd, font=(FONTE, 10),
                    command=self.atualizar_pontualidade).pack(side="left", padx=4)
        self.pt_qtd.trace_add("write", lambda *_: self.raiz.after(300, self.atualizar_pontualidade))
        self.pt_so_janela = tk.BooleanVar(value=True)
        bt_j = tk.Checkbutton(linha2, text="Só os que entram no ajuste", variable=self.pt_so_janela,
                              command=self.atualizar_pontualidade, indicatoron=False, font=(FONTE, 9, "bold"), padx=10,
                              pady=4, bd=1, relief="solid", cursor="hand2", bg="white", fg="white", selectcolor=VERMELHO,
                              activebackground="#FFF0F1", activeforeground=VERMELHO, highlightthickness=0)
        bt_j.pack(side="right", padx=(12, 0))
        self.pt_so_janela.trace_add("write", lambda *_: bt_j.configure(fg="white" if self.pt_so_janela.get() else VERMELHO))
        self.pt_filtro = self._filtro_tipo(barra_b, self.atualizar_pontualidade)
        self.pt_info = ttk.Label(f, text="", style="Info.TLabel")
        self.pt_info.pack(fill="x", pady=(8, 2))
        ttk.Label(f, text=f"Só viagens Concluído. A batida (saída ou chegada) que passou da tolerância e está dentro do atraso "
                          f"máximo é REGRAVADA com o planejado - {core.MINUTOS} min. Antes de gravar o robô confere no JMS: se a "
                          f"batida mudou desde a busca, pula. Novo horário incoerente (saída depois da chegada etc.) = manual.",
                  style="Suave.TLabel", wraplength=1150).pack(fill="x", pady=(0, 8))
        cols = ("tarefa", "nome", "tipo", "base", "planejado", "real", "atraso", "novo", "situacao", "obs")
        larg = (130, 150, 65, 150, 140, 140, 95, 140, 90, 300)
        tits = ("Tarefa", "Nome", "Batida", "Base", "Planejado", "Batida atual", "Atraso (min)", "Novo horário", "Situação", "Observação")
        self.tv_pt = ttk.Treeview(f, columns=cols, show="headings", selectmode="extended")
        for c, w, tit in zip(cols, larg, tits):
            self.tv_pt.heading(c, text=tit)
            self.tv_pt.column(c, width=w, stretch=(c == "obs"), anchor="center" if c == "atraso" else "w")
        self.tv_pt.tag_configure("par", background=CINZA)
        self.tv_pt.tag_configure("feita", foreground=VERDE)
        self.tv_pt.tag_configure("manual", foreground=LARANJA)
        self.tv_pt.tag_configure("fora", foreground="#A0A0A0")
        self.tv_pt.tag_configure("fica", foreground="#7C3AED")
        sb = ttk.Scrollbar(f, command=self.tv_pt.yview)
        self.tv_pt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tv_pt.pack(fill="both", expand=True)
        self.tv_pt.bind("<Control-a>", lambda e: (self.tv_pt.selection_set(self.tv_pt.get_children()), "break")[1])
        self.tv_pt.bind("<Control-A>", lambda e: (self.tv_pt.selection_set(self.tv_pt.get_children()), "break")[1])

    def _janela_pont(self):
        try:
            tol, mx = int(self.pt_tol.get()), int(self.pt_max.get())
        except ValueError:
            return None
        return (tol, mx) if 0 <= tol < mx else None

    def _horario_pont(self):
        """Janela de horário da 1ª partida planejada do ID ('HH:MM', 'HH:MM') ou None (inválida/dia todo)."""
        ini, fim = completar_hhmm(self.pt_h_ini.get()), completar_hhmm(self.pt_h_fim.get())
        if not ini or not fim or ini > fim or (ini, fim) == ("00:00", "23:59"):
            return None
        return ini, fim

    def _no_horario(self, p, h=None):
        h = h if h is not None else self._horario_pont()
        if not h:
            return True
        hh = (p.get("partida_id") or "")[11:16]
        return not hh or h[0] <= hh <= h[1]   # busca antiga (sem partida_id) não é filtrada

    def _itens_pont(self):
        return (core.carregar_estado().get("pontualidade") or {}).get("itens", [])

    def _fila_pont(self, itens=None):
        """Batidas que entram no ajuste: na janela, com novo horário, filtro de tipo, ainda não ajustadas."""
        jan = self._janela_pont()
        if not jan:
            return []
        tipo = self._tipo(self.pt_filtro)
        feitas = core.ajustadas()
        return [p for p in (self._itens_pont() if itens is None else itens)
                if p["novo"] and core.na_janela(p, *jan) and (not tipo or p["tipo"] == tipo) and self._no_horario(p)
                and f'{p["tarefa"]}|{p["tipo"]}|{p["base"]}|{p["novo"]}' not in feitas]

    def atualizar_pontualidade(self):
        if not hasattr(self, "pt_info"):
            return
        tv = self.tv_pt
        tv.delete(*tv.get_children())
        dados = core.carregar_estado().get("pontualidade") or {}
        itens = dados.get("itens", [])
        jan = self._janela_pont()
        tipo = self._tipo(self.pt_filtro)
        feitas = core.ajustadas()
        fila, ids_total, ids_usados, ficam = self._limitar_ids(self._fila_pont() if dados and jan else [])
        cont = {"fila": 0, "feita": 0, "manual": 0, "fora": 0, "ficam": 0}
        mostradas = 0
        hor = self._horario_pont()
        for i, p in enumerate(itens):
            if tipo and p["tipo"] != tipo:
                continue
            if not self._no_horario(p, hor):
                continue
            dentro = bool(jan) and core.na_janela(p, *jan)
            if self.pt_so_janela.get() and not dentro:
                continue
            if f'{p["tarefa"]}|{p["tipo"]}|{p["base"]}|{p["novo"]}' in feitas:
                sit, tag = "✔ ajustada", "feita"
            elif not dentro:
                sit, tag = ("pontual" if jan and p["atraso"] <= jan[0] else "atraso maior"), "fora"
            elif not p["novo"]:
                sit, tag = "manual", "manual"
            elif p["tarefa"] in ficam:
                sit, tag = "fica com atraso", "fica"
            else:
                sit, tag = "ajustar", ""
            cont["fila" if sit == "ajustar" else "ficam" if tag == "fica" else "feita" if tag == "feita" else "manual" if tag == "manual" else "fora"] += 1
            mostradas += 1
            tv.insert("", "end", iid=str(i), tags=(tag, "par") if mostradas % 2 == 0 else (tag,), values=(
                p["tarefa"], p["nome"], "Saída" if p["tipo"] == "saida" else "Chegada", p["base"], p["planejado"], p["real"],
                f'{p["atraso"]:g}', p["novo"] or "-", sit, p["obs"]))
        if not dados:
            self.pt_info.configure(text="Escolha a data no calendário e clique em Buscar concluídos.")
        elif not jan:
            self.pt_info.configure(text="Janela inválida: o primeiro número tem que ser menor que o segundo.")
        else:
            if dados.get("lote") is not None:
                origem = (f'Lote de {dados["lote"]} IDs' + (f' ({len(dados.get("ids_erro") or [])} com erro)' if dados.get("ids_erro") else "")
                          + f'{" · 1ª partida das " + hor[0] + " até " + hor[1] if hor else ""} (consultado {dados["baixado"]}): '
                          f'{len(itens)} batidas com atraso · ')
            else:
                origem = (f'Partida planejada em {datetime.strptime(dados["dia"], "%Y-%m-%d"):%d/%m/%Y}'
                          f'{" das " + hor[0] + " até " + hor[1] if hor else ""} '
                          f'(buscado {dados["baixado"]}): {len(itens)} batidas Concluído com atraso · ')
            self.pt_info.configure(text=origem +
                                        f'{cont["fila"]} para ajustar (atraso > {jan[0]} e ≤ {jan[1]} min) · '
                                        f'{cont["ficam"]} ficam com atraso · '
                                        f'{cont["feita"]} já ajustadas · {cont["manual"]} manuais')
        if ids_usados < ids_total:
            self.pt_todos.configure(text=f"Ajustar {ids_usados} de {ids_total} IDs ({len(fila)} batidas)")
        else:
            self.pt_todos.configure(text=f"Ajustar todos ({ids_total} IDs, {len(fila)} batidas)")

    def _qtd_ids(self):
        """Quantidade de IDs que NÃO serão ajustados (ficam com atraso). None = ajusta todos."""
        t = str(self.pt_qtd.get() or "").strip()
        return int(t) if t.isdigit() and int(t) > 0 else None

    def _limitar_ids(self, fila):
        """Deixa N IDs com atraso (os de MAIOR atraso) e ajusta o resto, com todas as batidas de cada ID.
        Devolve (fila_a_ajustar, total_de_ids, ids_ajustados, ids_que_ficam)."""
        pior = {}
        for p in fila:
            pior[p["tarefa"]] = max(pior.get(p["tarefa"], 0), p["atraso"])
        qtd = self._qtd_ids() or 0
        ficam = set(sorted(pior, key=lambda t: -pior[t])[:qtd])
        return [p for p in fila if p["tarefa"] not in ficam], len(pior), len(pior) - len(ficam), ficam

    def buscar_pontualidade(self):
        d = self.pt_data.get()
        if not d:
            messagebox.showwarning("Data", "Data inválida ou no futuro. Use DD/MM/AAAA ou o calendário.")
            return
        self.rodar("pontualidade", lambda: core.baixar_pontualidade(self.jms, d.strftime("%Y-%m-%d"), self.log), "pont")

    def consultar_ids_pont(self):
        ids = core.separar_ids(self.pt_txt_ids.get("1.0", "end"))
        if not ids:
            messagebox.showinfo("Consultar", "Cole pelo menos um ID (Número da tarefa).")
            return

        def prog(n, total):
            self.fila_ui.put(("log_info", f"Consultando IDs no JMS: {n}/{total}..."))
        self.rodar("pontualidade lote", lambda: core.consultar_pontualidade_ids(self.jms, ids, self.parar, self.log, prog), "pont")

    def abrir_planilha_pont(self):
        dados = core.carregar_estado().get("pontualidade") or {}
        if dados.get("arquivo"):
            self.abrir(dados["arquivo"])
            return
        dia = dados.get("dia") or (self.pt_data.get() or date.today()).strftime("%Y-%m-%d")
        self.abrir(os.path.join(core.PASTA_RELATORIO, f"Pontualidade_{dia}.xlsx"))

    def _confirmar_ajuste(self, fila, titulo):
        dados = core.carregar_estado().get("pontualidade") or {}
        origem = f"lote de {dados['lote']} IDs colados" if dados.get("lote") is not None else f"partida planejada em {dados.get('dia', '')}"
        s = sum(1 for p in fila if p["tipo"] == "saida")
        n_ids = len({p["tarefa"] for p in fila})
        if not messagebox.askyesno(titulo, f"REGRAVAR {len(fila)} batidas de {n_ids} IDs no JMS ({origem})?\n\n"
                                           f"{s} saídas e {len(fila) - s} chegadas, cada uma com o planejado - {core.MINUTOS} min.\n"
                                           f"Antes de cada uma o robô confere no JMS e pula se a batida mudou."):
            return

        def prog(n, total, ok, pul, err):
            self.fila_ui.put(("prog", "pont", n, total, ok, pul, err))
        self.rodar("ajuste pontualidade", lambda: core.ajustar_pontualidade(self.jms, fila, self.parar, self.log, prog), "pont")

    def ajustar_todos_pont(self):
        fila, ids_total, ids_usados, _ = self._limitar_ids(self._fila_pont())
        if not fila:
            messagebox.showinfo("Ajustar", "Nada para ajustar: busque os concluídos ou confira a janela de atraso.")
            return
        self._confirmar_ajuste(fila, f"Ajustar {ids_usados} de {ids_total} IDs")

    def ajustar_selecionados_pont(self):
        itens = self._itens_pont()
        sel = [itens[int(i)] for i in self.tv_pt.selection()]
        if not sel:
            messagebox.showinfo("Ajustar", "Selecione as linhas (Ctrl/Shift + clique).")
            return
        fila = self._fila_pont(sel)
        if len(fila) < len(sel):
            messagebox.showinfo("Ajustar", f"{len(sel) - len(fila)} das {len(sel)} selecionadas não entram "
                                           f"(fora da janela, manuais ou já ajustadas).")
        if fila:
            self._confirmar_ajuste(fila, "Ajustar selecionados")

    def _aba_avulsa(self):
        f = ttk.Frame(self.abas, padding=8)
        self.abas.add(f, text="Batida avulsa (lote de IDs)")
        topo = ttk.Frame(f)
        topo.pack(fill="x")
        esq = ttk.Frame(topo)
        esq.pack(side="left", fill="y")
        ttk.Label(esq, text="IDs (Número da tarefa) - cole do Excel, um por linha ou separados por vírgula/espaço:",
                  style="Suave.TLabel").pack(anchor="w")
        self.txt_ids = tk.Text(esq, width=46, height=6, font=("Consolas", 10), relief="flat",
                               highlightthickness=1, highlightbackground=CINZA_BORDA, highlightcolor=VERMELHO)
        self.txt_ids.pack(anchor="w", pady=(2, 0))
        dir_ = ttk.Frame(topo)
        dir_.pack(side="left", fill="y", padx=12)
        self.btn_av_consultar = ttk.Button(dir_, text="Consultar IDs", command=self.consultar_lote)
        self.btn_av_lote = ttk.Button(dir_, text="Bater todas sem batida", style="Primario.TButton", command=self.bater_lote_avulso)
        self.btn_av_selsem = ttk.Button(dir_, text="Selecionar todas sem batida", command=self.selecionar_sem_batida)
        self.btn_av_sel = ttk.Button(dir_, text="Bater selecionadas", command=self.bater_selecionadas_avulso)
        self.btn_av_parar = ttk.Button(dir_, text="Parar", style="Grafite.TButton", command=self.parar.set, state="disabled")
        ttk.Button(dir_, text="Limpar", command=self.limpar_avulso).pack(side="bottom", anchor="w", pady=(4, 0))
        self.filtro_av = self._filtro_tipo(topo, self._mostrar_avulsa)
        self.av_so_sem = tk.BooleanVar(value=False)
        bt_sem = tk.Checkbutton(topo, text="Só sem batida", variable=self.av_so_sem, command=self._mostrar_avulsa,
                                indicatoron=False, font=(FONTE, 9, "bold"), padx=10, pady=4, bd=1, relief="solid",
                                cursor="hand2", bg="white", fg=VERMELHO, selectcolor=VERMELHO, activebackground="#FFF0F1",
                                activeforeground=VERMELHO, highlightthickness=0)
        bt_sem.pack(side="right", padx=(12, 0))
        self.av_so_sem.trace_add("write", lambda *_: bt_sem.configure(fg="white" if self.av_so_sem.get() else VERMELHO))
        for b in (self.btn_av_consultar, self.btn_av_lote, self.btn_av_selsem, self.btn_av_sel, self.btn_av_parar):
            b.pack(anchor="w", fill="x", pady=2)
        self.lbl_avulsa = ttk.Label(f, text="Cole os IDs e clique em Consultar IDs. Dois cliques numa linha batem só ela (com horário editável).",
                                    style="Info.TLabel")
        self.lbl_avulsa.pack(fill="x", pady=(8, 4))
        cols = ("tarefa", "parada", "tipo", "base", "atual", "hora", "situacao", "regra")
        larg = (130, 55, 70, 190, 140, 140, 110, 420)
        self.tv_av = ttk.Treeview(f, columns=cols, show="headings", selectmode="extended")
        for c, w, tit in zip(cols, larg, ("Tarefa", "Parada", "Batida", "Base", "Batida atual no JMS", "Horário sugerido", "Situação", "Regra")):
            self.tv_av.heading(c, text=tit)
            self.tv_av.column(c, width=w, stretch=(c == "regra"))
        self.tv_av.tag_configure("par", background=CINZA)
        self.tv_av.tag_configure("feita", foreground=VERDE)
        self.tv_av.tag_configure("manual", foreground=LARANJA)
        self.tv_av.tag_configure("erro", foreground="#B91C1C")
        sb = ttk.Scrollbar(f, command=self.tv_av.yview)
        self.tv_av.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tv_av.pack(fill="both", expand=True)
        self.tv_av.bind("<Double-1>", lambda e: self.bater_uma_avulso())
        self.tv_av.bind("<Control-a>", lambda e: (self.tv_av.selection_set(self.tv_av.get_children()), "break")[1])
        self.tv_av.bind("<Control-A>", lambda e: (self.tv_av.selection_set(self.tv_av.get_children()), "break")[1])
        self.av_linhas = []   # linhas consultadas (dicts de core.sugestoes_viagem + "situacao")

    def _aba_originais(self):
        f = ttk.Frame(self.abas, padding=8)
        self.abas.add(f, text="Originais (multas)")
        ttk.Label(f, text="Primeira extração de cada dia, antes de qualquer batida. Use para gerar as multas das não batidas.").pack(fill="x")
        barra = ttk.Frame(f)
        barra.pack(fill="x", pady=6)
        ttk.Button(barra, text="Abrir selecionado", style="Primario.TButton", command=self.abrir_original).pack(side="left")
        ttk.Button(barra, text="Abrir pasta", command=lambda: self.abrir(core.PASTA_RELATORIO)).pack(side="left", padx=6)
        ttk.Button(barra, text="Atualizar", command=self.atualizar_originais).pack(side="left")
        self.tv_or = ttk.Treeview(f, columns=("arquivo", "data"), show="headings", selectmode="browse")
        self.tv_or.heading("arquivo", text="Arquivo")
        self.tv_or.heading("data", text="Salvo em")
        self.tv_or.column("arquivo", width=460)
        self.tv_or.column("data", width=170)
        self.tv_or.pack(fill="both", expand=True)
        self.tv_or.bind("<Double-1>", lambda e: self.abrir_original())

    def _aba_historico(self):
        f = ttk.Frame(self.abas, padding=8)
        self.abas.add(f, text="Histórico")
        cols = ("quando", "tarefa", "tipo", "hora", "estacao", "antes", "ok")
        self.tv_hist = ttk.Treeview(f, columns=cols, show="headings")
        for c, w, tit in zip(cols, (140, 140, 70, 140, 220, 140, 60), ("Quando", "Tarefa", "Batida", "Horário", "Base", "Antes", "OK")):
            self.tv_hist.heading(c, text=tit)
            self.tv_hist.column(c, width=w)
        self.tv_hist.pack(fill="both", expand=True)

    # ---------------------------------------------------------------- utilidades de UI
    def log(self, msg):
        self.fila_ui.put(("log", msg))

    def _token_visual(self, texto, cor):
        self.lbl_token.configure(text=texto, fg=cor)

    def _escrever_log(self, msg):
        tag = "erro" if msg.startswith(("ERRO", "NÃO", "ATENÇÃO")) else "ok" if msg.startswith("✔") else ""
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", f"{datetime.now():%H:%M:%S}  {msg}\n", tag)
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        try:   # cópia do Registro em arquivo (um por dia) para conferir depois
            with open(os.path.join(core.PASTA_ESTADO, f"registro_{datetime.now():%Y-%m-%d}.txt"), "a", encoding="utf-8") as f:
                f.write(f"{datetime.now():%H:%M:%S}  {msg}\n")
        except Exception:
            pass

    def _tick(self):
        while not self.fila_ui.empty():
            tipo, *dados = self.fila_ui.get()
            if tipo == "log":
                self._escrever_log(dados[0])
            elif tipo == "fim":
                self._fim_tarefa(*dados)
            elif tipo == "avulsa":
                self._mostrar_avulsa()
            elif tipo == "sessao":
                self._sessao_mudou(dados[0])
            elif tipo == "log_info":
                self.pt_info.configure(text=dados[0])
            elif tipo == "prog":
                modo, n, total, ok, pul, err = dados
                (self.pt_info if modo == "pont" else self.telas[modo]["info"]).configure(text=f"Lote em andamento: {n}/{total} - {ok} ok, {pul} puladas, {err} erros")
        if _sessao["deslogado"]:
            self._token_visual("● JMS DESLOGADO - faça login no Chrome", VERMELHO)
        elif _token["valor"]:
            idade = (datetime.now() - _token["quando"]).total_seconds()
            ok = idade < 180
            self._token_visual(("● JMS conectado" if ok else "● Token antigo - confira o Chrome") +
                               f"   {_token['quando']:%H:%M:%S}", VERDE if ok else LARANJA)
        else:
            self._token_visual("● Aguardando token: Chrome logado no JMS + extensão 1.8 (recarregue em chrome://extensions)", VERMELHO)
        self.raiz.after(400, self._tick)

    def rodar(self, nome, func, modo=None):
        if self.ocupado:
            messagebox.showinfo("Aguarde", "Já tem uma tarefa rodando.")
            return
        self.ocupado = True
        self.parar.clear()
        self._botoes(False, modo)

        def alvo():
            erro = None
            try:
                func()
            except Exception as ex:
                erro = str(ex)
                self.log(f"ERRO ({nome}): {ex}")
            self.fila_ui.put(("fim", modo, erro))
        threading.Thread(target=alvo, daemon=True).start()

    def _fim_tarefa(self, modo, erro):
        self.ocupado = False
        self._botoes(True, modo)
        for m in self.telas:
            self.atualizar_lista(m)
        self.atualizar_historico()
        self.atualizar_originais()
        self.atualizar_pontualidade()
        self._mostrar_avulsa()
        if erro:
            messagebox.showerror("Erro", erro)

    def _botoes(self, liberar, modo):
        estado = "normal" if liberar else "disabled"
        for m, t in self.telas.items():
            for b in ("baixar", "lote", "uma"):
                t[b].configure(state=estado)
            t["parar"].configure(state="disabled" if liberar or m != modo else "normal")
        for b in (self.btn_av_consultar, self.btn_av_lote, self.btn_av_selsem, self.btn_av_sel):
            b.configure(state=estado)
        self.btn_av_parar.configure(state="disabled" if liberar or modo != "avulsa" else "normal")
        if hasattr(self, "pt_buscar"):   # só existe se a aba Pontualidade for criada
            for b in (self.pt_buscar, self.pt_consultar, self.pt_todos, self.pt_sel):
                b.configure(state=estado)
            self.pt_parar.configure(state="disabled" if liberar or modo != "pont" else "normal")

    @staticmethod
    def abrir(caminho):
        if os.path.exists(caminho):
            os.startfile(caminho)
        else:
            messagebox.showwarning("Não encontrado", f"Não existe ainda:\n{caminho}")

    # ---------------------------------------------------------------- listas
    def atualizar_lista(self, modo):
        t = self.telas[modo]
        tv = t["tv"]
        tv.delete(*tv.get_children())
        e = core.carregar_estado()
        dados = e["pendentes"].get(modo) or {}
        itens = dados.get("itens", [])
        tipo = self._tipo(t["filtro"])
        feitas = core.chaves_feitas(e)
        na_fila = {core.chave_item(p) for p in core.fila_lote(modo, tipo)}
        cont = {"fila": 0, "feita": 0, "manual": 0, "fora": 0}
        mostradas = 0
        canc_on = True   # cancelamento é padrão (sempre no fim do Bater todas)
        canceladas = core.cancelados_ok()
        a_cancelar = {c["tarefa"] for c in core.fila_cancelar(modo)} if canc_on else set()
        for i, p in enumerate(itens):
            if tipo and p["tipo"] != tipo:
                continue
            mostradas += 1
            k = core.chave_item(p)
            if p["tarefa"] in canceladas:
                sit, tag = "✖ cancelada", "cancelada"
            elif k in feitas:
                sit, tag = "✔ batida", "feita"
            elif p["tarefa"] in a_cancelar and k not in na_fila:
                sit, tag = "cancelar", "cancelar"
            elif not core.STATUS_LOTE.match(p["status"]):
                sit, tag = "fora (Planejado)", "fora"
            elif k in na_fila:
                sit, tag = "na fila", ""
            elif p["regra"].startswith("AGUARDANDO"):
                sit, tag = "aguardando", "manual"
            else:
                sit, tag = "manual", "manual"
            if tag not in ("cancelar", "cancelada"):
                cont["feita" if tag == "feita" else "fora" if tag == "fora" else "fila" if sit == "na fila" else "manual"] += 1
            tv.insert("", "end", iid=str(i), tags=(tag, "par") if mostradas % 2 == 0 else (tag,), values=(
                p["tarefa"], p["nome"], p["status"], "Saída" if p["tipo"] == "saida" else "Chegada", p["base"],
                p["hora"] or "-", sit, p["regra"]))
        # pontualidade (batidas atrasadas dentro da janela), quando a caixa está marcada
        jan = self._janela_pont_modo(modo)
        pt = {"fila": 0, "feita": 0, "manual": 0}
        if jan:
            ajust = core.ajustadas()
            for i, p in enumerate(dados.get("pont", [])):
                if (tipo and p["tipo"] != tipo) or not core.na_janela(p, *jan):
                    continue
                if f'{p["tarefa"]}|{p["tipo"]}|{p["base"]}|{p["novo"]}' in ajust:
                    sit, tag, k = "✔ ajustada", "feita", "feita"
                elif not p["novo"]:
                    sit, tag, k = "manual (pont.)", "manual", "manual"
                else:
                    sit, tag, k = "ajustar pont.", "pont", "fila"
                pt[k] += 1
                mostradas += 1
                tv.insert("", "end", iid=f"p{i}", tags=(tag, "par") if mostradas % 2 == 0 else (tag,), values=(
                    p["tarefa"], p["nome"], "Concluído", "Saída" if p["tipo"] == "saida" else "Chegada", p["base"],
                    p["novo"] or "-", sit,
                    f'PONTUALIDADE: atraso {p["atraso"]:g} min (batida atual {p["real"]}, planejado {p["planejado"]}) - {p["obs"]}'))
        if dados:
            filtro = f" ({t['filtro'].get().lower()})" if tipo else ""
            txt_pont = ""
            if t["pont_on"].get():
                txt_pont = (f' · Pontualidade (atraso > {jan[0]} e ≤ {jan[1]} min): {pt["fila"]} para ajustar, '
                            f'{pt["feita"]} já ajustadas, {pt["manual"]} manuais.' if jan else
                            " · Pontualidade: janela inválida (o primeiro número tem que ser menor que o segundo).")
                if jan and "pont" not in dados:
                    txt_pont = " · Pontualidade: baixe o relatório de novo para calcular os atrasos."
            d1 = f'{datetime.strptime(dados["dia"], "%Y-%m-%d"):%d/%m/%Y}'
            d2 = f'{datetime.strptime(dados.get("dia_fim") or dados["dia"], "%Y-%m-%d"):%d/%m/%Y}'
            t["info"].configure(text="")   # resumo retirado a pedido do usuário
            t["lote"].configure(text=f"Bater todas ({cont['fila']}" + (f" + {pt['fila']} pont." if jan else "")
                                     + (f" + {len(a_cancelar)} cancelar)" if canc_on else ")"))
        else:
            t["info"].configure(text="")
            t["lote"].configure(text="Bater todas")

    def atualizar_historico(self):
        self.tv_hist.delete(*self.tv_hist.get_children())
        e = core.carregar_estado()
        linhas = [(h["quando"], h["tarefa"], "Saída" if h["tipo"] == "saida" else "Chegada", h["hora"], h["estacao"],
                   h.get("antes") or "", "✔" if h.get("confirmado") else "?") for h in e["historico"][:300]]
        linhas += [(c["quando"], c["tarefa"], "CANCELADA", "", c.get("nome") or "", f'estado {c.get("estado_antes")}',
                    "✔" if c.get("confirmado") else "?") for c in e.get("cancelados", [])[:300]]

        def quando(l):
            try:
                return datetime.strptime(l[0], "%d/%m/%Y %H:%M:%S")
            except ValueError:
                return datetime.min
        for l in sorted(linhas, key=quando, reverse=True)[:400]:
            self.tv_hist.insert("", "end", values=l)

    def atualizar_originais(self):
        self.tv_or.delete(*self.tv_or.get_children())
        if not os.path.isdir(core.PASTA_RELATORIO):
            return
        arqs = sorted((a for a in os.listdir(core.PASTA_RELATORIO) if a.startswith("Relatorio_ORIGINAL_") and a.endswith(".xlsx")),
                      reverse=True)
        for a in arqs:
            c = os.path.join(core.PASTA_RELATORIO, a)
            self.tv_or.insert("", "end", iid=c, values=(a, datetime.fromtimestamp(os.path.getmtime(c)).strftime("%d/%m/%Y %H:%M")))

    def abrir_original(self):
        sel = self.tv_or.selection()
        if sel:
            self.abrir(sel[0])

    # ---------------------------------------------------------------- ações
    def baixar(self, modo):
        t = self.telas[modo]
        per = t["data"].get()
        if not per:
            messagebox.showwarning("Data", "Período inválido: use DD/MM/AAAA ou o calendário, sem datas no futuro "
                                           "e com a data inicial antes da final.")
            return
        d, d_fim = per
        meses = len(core.meses_do_periodo(d.strftime("%Y-%m-%d"), d_fim.strftime("%Y-%m-%d")))
        if meses > 1 and not messagebox.askyesno("Período longo", f"O período tem {meses} meses: o relatório será baixado "
                                                                  f"mês a mês ({meses} exportações no JMS) e pode demorar.\n\nContinuar?"):
            return
        ini, fim = completar_hhmm(t["h_ini"].get()), completar_hhmm(t["h_fim"].get())
        if not ini or not fim or ini > fim:
            messagebox.showwarning("Horário", "Horário inválido. Use HH:MM (ex.: 00:00 até 10:00), com o início antes do fim.")
            return
        t["h_ini"].set(ini)
        t["h_fim"].set(fim)
        self._regional_salvar(modo)
        self.rodar("baixar", lambda: core.baixar(self.jms, d.strftime("%Y-%m-%d"), ini, fim, self.log, modo,
                                                 d_fim.strftime("%Y-%m-%d"), self.parar), modo)

    def abrir_planilha_modo(self, modo):
        dados = core.carregar_estado()["pendentes"].get(modo) or {}
        arq = dados.get("arquivo")
        if not arq:
            d, d_fim = self.telas[modo]["data"].get() or (date.today(),) * 2
            arq = core.arquivo_brdrive(d.strftime("%Y-%m-%d"), d_fim.strftime("%Y-%m-%d"))
        self.abrir(arq)

    def lote(self, modo):
        tipo = self._tipo(self.telas[modo]["filtro"])
        fila = core.fila_lote(modo, tipo)
        so = {"saida": " - SÓ SAÍDAS", "chegada": " - SÓ CHEGADAS"}.get(tipo, "")
        if self.telas[modo]["pont_on"].get() and not self._janela_pont_modo(modo):
            messagebox.showwarning("Pontualidade", "Janela de atraso inválida: o primeiro número tem que ser menor que o segundo.")
            return
        jan = self._janela_pont_modo(modo)
        fila_pt = core.fila_pont_modo(modo, *jan, tipo) if jan else []
        fila_c = core.fila_cancelar(modo)
        if not (core.carregar_estado()["pendentes"].get(modo) or {}).get("dia"):
            messagebox.showinfo("Bater todas", "Baixe o relatório primeiro.")
            return
        reg_baixada = core.texto_regional((core.carregar_estado()["pendentes"].get(modo) or {}).get("regional"))
        if reg_baixada != self._regional_salvar(modo):
            messagebox.showwarning("Regional", f"O relatório na tela foi baixado com a regional {reg_baixada}, mas os campos "
                                               f"Regional origem/destino estão {core.REGIONAL}.\n\nClique em Baixar relatório de novo.")
            return
        msg = f"Gravar {len(fila)} batidas que faltam no JMS ({core.MODOS[modo]['nome']}{so})?\n\n"
        if jan:
            msg += (f"E depois REGRAVAR {len(fila_pt)} batidas atrasadas (pontualidade: atraso > {jan[0]} e ≤ {jan[1]} min) "
                    f"com o planejado - {core.MINUTOS} min.\n\n")
        msg += (f"Por último, CONFERÊNCIA FINAL: baixa o relatório de novo (100% das viagens do período) e CANCELA todo ID "
                f"que ainda estiver Planejado ou Programado (agora são {len(fila_c)}), Franqueado inclusive. "
                f"Só não cancela quem tiver lacre no JMS.\n\n")
        msg += "Antes de cada uma o robô confere no JMS e pula se a batida mudou / se alguém já bateu / se o ID já tem lacre."
        if not messagebox.askyesno("Confirmar", msg):
            return

        def prog(n, total, ok, pul, err):
            self.fila_ui.put(("prog", modo, n, total, ok, pul, err))

        def tudo():
            if fila:
                core.bater_todas(self.jms, modo, self.parar, self.log, prog, tipo)
            if fila_pt and not self.parar.is_set():
                core.ajustar_pontualidade(self.jms, fila_pt, self.parar, self.log, prog)
            if not self.parar.is_set():
                core.conferencia_final(self.jms, modo, self.parar, self.log, jan)
        self.rodar("lote", tudo, modo)

    def bater_selecionada(self, modo):
        tv = self.telas[modo]["tv"]
        sel = tv.selection()
        if len(sel) != 1:
            messagebox.showinfo("Bater", "Selecione UMA linha.")
            return
        dados = core.carregar_estado()["pendentes"].get(modo) or {}
        if sel[0].startswith("p"):   # linha de pontualidade: regrava a batida atrasada
            p = dados.get("pont", [])[int(sel[0][1:])]
            nome = "saída" if p["tipo"] == "saida" else "chegada"
            if not p["novo"]:
                messagebox.showinfo("Pontualidade", f"Esta batida fica manual:\n{p['obs']}")
                return
            if not messagebox.askyesno("Ajustar pontualidade", f"REGRAVAR a {nome} em {p['base']} da tarefa {p['tarefa']}?\n\n"
                                                               f"Batida atual: {p['real']} (atraso {p['atraso']:g} min)\n"
                                                               f"Novo horário: {p['novo']}\n\n"
                                                               f"O robô confere no JMS e pula se a batida mudou."):
                return
            self.rodar("ajuste pontualidade", lambda: core.ajustar_pontualidade(self.jms, [p], self.parar, self.log), modo)
            return
        p = dados.get("itens", [])[int(sel[0])]
        self._bater_dialogo(p["tarefa"], p["tipo"], p["base"], p["hora"], p["regra"])

    def _pedir_horario(self, titulo, cabecalho, sugestao=""):
        """Pede um horário até ser válido. Devolve 'AAAA-MM-DD HH:MM:SS' ou None se cancelar."""
        while True:
            digitado = simpledialog.askstring(
                titulo,
                f"{cabecalho}\n\n"
                f"Horário: digite só a hora (HH:MM ou HH:MM:SS) para usar a data de HOJE ({datetime.now():%d/%m/%Y}),\n"
                f"ou a data completa (AAAA-MM-DD HH:MM:SS):",
                initialvalue=sugestao or "", parent=self.raiz)
            if not digitado:
                return None
            hora = completar_horario(digitado)
            if hora:
                return hora
            messagebox.showwarning("Horário inválido", f'"{digitado}" não é um horário válido.\n'
                                                       f"Exemplos: 14:35   ·   14:35:20   ·   2026-11-18 14:35:20")

    def _bater_dialogo(self, tarefa, tipo, base, sugestao, regra=""):
        nome = "saída" if tipo == "saida" else "chegada"
        hora = self._pedir_horario("Bater " + nome, f"{tarefa}\n{nome.capitalize()} em {base}\n{regra}", sugestao)
        if not hora:
            return
        aviso = ""
        if datetime.strptime(hora, "%Y-%m-%d %H:%M:%S") > datetime.now():
            aviso = "\n\nATENÇÃO: este horário está NO FUTURO."
        if not messagebox.askyesno("Confirmar", f"Gravar a {nome} em {base}\n\n{hora}\n\nna tarefa {tarefa}?{aviso}"):
            return

        def f():
            r = self.jms.bater(tarefa, tipo, hora, base)
            if r.get("pulada"):
                self.log(f"NÃO GRAVADA {tarefa} {nome} {hora} {base}: {r['motivo']}")
                return
            self.log(f"✔ {tarefa} {nome} {hora} {base}" if r["confirmado"] else
                     f"NÃO CONFIRMADA {tarefa} {nome}: JMS mostra {r['gravado'] or 'vazio'}")
        self.rodar("bater", f)

    # ---------------------------------------------------------------- batida avulsa em lote de IDs
    def _mostrar_avulsa(self):
        tv = self.tv_av
        tv.delete(*tv.get_children())
        cont = {"sem": 0, "com_hora": 0}
        tipo = self._tipo(self.filtro_av)
        mostradas = 0
        for i, r in enumerate(self.av_linhas):
            if tipo and r.get("tipo") and r["tipo"] != tipo:
                continue
            if self.av_so_sem.get() and (not r.get("tipo") or r["atual"]):
                continue
            mostradas += 1
            sit = r.get("situacao") or ("já batida" if r["atual"] else "sem batida" if r["hora"] else "manual")
            tag = ("feita" if sit.startswith(("✔", "já")) else "erro" if sit.startswith(("ERRO", "NÃO")) else
                   "manual" if sit == "manual" or not (r["hora"] or r["atual"]) else "")
            if not r["atual"] and r.get("tipo"):
                cont["sem"] += 1
                if r["hora"] and not sit.startswith("✔"):
                    cont["com_hora"] += 1
            tv.insert("", "end", iid=str(i), tags=(tag, "par") if mostradas % 2 == 0 else (tag,), values=(
                r["tarefa"], r.get("ordem", ""), {"saida": "Saída", "chegada": "Chegada"}.get(r.get("tipo"), "-"), r.get("base", ""),
                r["atual"] or "-", r["hora"] or "-", sit, r.get("regra", "")))
        ids = len({r["tarefa"] for r in self.av_linhas})
        self.lbl_avulsa.configure(text=f"{ids} IDs consultados · {cont['sem']} batidas sem registro no JMS · "
                                       f"{cont['com_hora']} com horário sugerido (entram em \"Bater todas sem batida\").")
        self.btn_av_lote.configure(text=f"Bater todas sem batida ({cont['com_hora']})")

    def limpar_avulso(self):
        self.txt_ids.delete("1.0", "end")
        self.av_linhas = []
        self._mostrar_avulsa()

    def consultar_lote(self):
        ids = core.separar_ids(self.txt_ids.get("1.0", "end"))
        if not ids:
            messagebox.showinfo("Consultar", "Cole pelo menos um ID (Número da tarefa).")
            return
        self.av_linhas = []
        self._mostrar_avulsa()

        def f():
            self.log(f"Consultando {len(ids)} IDs no JMS...")
            for n, t in enumerate(ids, 1):
                if self.parar.is_set():
                    self.log("Consulta parada pelo usuário.")
                    break
                try:
                    v = self.jms.consultar_viagem(t)
                    self.av_linhas.extend(core.sugestoes_viagem(v))
                except core.SessaoExpirada:
                    raise
                except Exception as ex:
                    self.av_linhas.append({"tarefa": t, "atual": "", "hora": "", "situacao": "ERRO", "regra": str(ex)})
                    self.log(f"ERRO {t}: {ex}")
                if n % 5 == 0 or n == len(ids):
                    self.fila_ui.put(("avulsa",))
            self.log(f"Consulta concluída: {len(ids)} IDs.")
        self.rodar("consultar", f, "avulsa")

    def _bater_linhas(self, linhas, so_se_vazio=True):
        def f():
            ok = pul = err = 0
            ordem = sorted(linhas, key=lambda r: (0 if r["tipo"] == "saida" else 1, r["ordem"]))   # saídas antes
            self.log(f"Batendo {len(ordem)} batidas avulsas...")
            for r in ordem:
                if self.parar.is_set():
                    self.log("Parado pelo usuário.")
                    break
                rot = f'{r["tarefa"]} {"Saída" if r["tipo"] == "saida" else "Chegada"} {r["base"]} {r["hora"]}'
                try:
                    res = self.jms.bater(r["tarefa"], r["tipo"], r["hora"], r["base"], so_se_vazio=so_se_vazio)
                    if res.get("pulada"):
                        pul += 1
                        r["situacao"] = "já batida"
                        self.log(f"PULADA {rot}: {res['motivo']}")
                    elif res["confirmado"]:
                        ok += 1
                        r["situacao"], r["atual"] = "✔ batida", res["gravado"]
                        self.log(f"✔ {rot}")
                    else:
                        err += 1
                        r["situacao"] = "NÃO CONFIRMADA"
                        self.log(f"NÃO CONFIRMADA {rot}: JMS mostra {res['gravado'] or 'vazio'}")
                except core.SessaoExpirada as ex:
                    self.log(f"ERRO {rot}: {ex} - parado.")
                    break
                except Exception as ex:
                    err += 1
                    r["situacao"] = "ERRO"
                    self.log(f"ERRO {rot}: {ex}")
                self.fila_ui.put(("avulsa",))
                time.sleep(0.8)
            self.log(f"Fim: {ok} gravadas, {pul} puladas, {err} erros.")
            self.fila_ui.put(("avulsa",))
        self.rodar("bater avulsas", f, "avulsa")

    def bater_lote_avulso(self):
        tipo = self._tipo(self.filtro_av)
        linhas = [r for r in self.av_linhas if r.get("tipo") and (not tipo or r["tipo"] == tipo)
                  and not r["atual"] and r["hora"] and not str(r.get("situacao", "")).startswith("✔")]
        if not linhas:
            messagebox.showinfo("Bater", "Nenhuma batida sem registro com horário sugerido. Consulte os IDs primeiro.")
            return
        if messagebox.askyesno("Confirmar", f"Gravar {len(linhas)} batidas no JMS?\n\nSó entram batidas SEM registro no JMS, "
                                            f"com o horário sugerido. Antes de cada uma o robô confere de novo e pula se alguém já bateu."):
            self._bater_linhas(linhas)

    def bater_selecionadas_avulso(self):
        sel = [self.av_linhas[int(i)] for i in self.tv_av.selection()]
        sel = [r for r in sel if r.get("tipo")]
        if not sel:
            messagebox.showinfo("Bater", "Selecione as linhas (Ctrl/Shift + clique).")
            return
        sem_hora = [r for r in sel if not r["hora"]]
        hora_lote = None
        if sem_hora:
            tipos = {r["tipo"] for r in sem_hora}
            nome = "saída" if tipos == {"saida"} else "chegada" if tipos == {"chegada"} else "saída/chegada"
            hora_lote = self._pedir_horario(
                f"Horário para {len(sem_hora)} batidas",
                f"{len(sem_hora)} linha(s) selecionada(s) sem horário sugerido ({nome}).\n"
                f"O MESMO horário será usado em todas elas:\n" +
                "\n".join(f"  {r['tarefa']}  {r.get('base', '')}" for r in sem_hora[:12]) +
                (f"\n  ... e mais {len(sem_hora) - 12}" if len(sem_hora) > 12 else ""))
            if not hora_lote:
                return
        regravar = [r for r in sel if r["atual"]]
        msg = f"Gravar {len(sel)} batidas selecionadas no JMS?"
        if hora_lote:
            msg += f"\n\n{len(sem_hora)} delas com o horário informado: {hora_lote}"
            if datetime.strptime(hora_lote, "%Y-%m-%d %H:%M:%S") > datetime.now():
                msg += "\nATENÇÃO: este horário está NO FUTURO."
        if regravar:
            msg += f"\n\nATENÇÃO: {len(regravar)} já têm batida no JMS e serão REGRAVADAS com o horário sugerido."
        if not messagebox.askyesno("Confirmar", msg):
            return
        for r in sem_hora:
            r["hora"] = hora_lote
        self._bater_linhas(sel, so_se_vazio=False)

    def selecionar_sem_batida(self):
        """Seleciona todas as linhas visíveis (respeita o filtro Saída/Chegada) que ainda não têm batida no JMS."""
        ids = [i for i in self.tv_av.get_children()
               if self.av_linhas[int(i)].get("tipo") and not self.av_linhas[int(i)]["atual"]
               and not str(self.av_linhas[int(i)].get("situacao", "")).startswith("✔")]
        self.tv_av.selection_set(ids)
        if ids:
            self.tv_av.see(ids[0])
        self.tv_av.focus_set()

    def bater_uma_avulso(self):
        sel = self.tv_av.selection()
        if len(sel) != 1:
            return
        r = self.av_linhas[int(sel[0])]
        if not r.get("tipo"):
            return
        self._bater_dialogo(r["tarefa"], r["tipo"], r["base"], r["hora"] or r["atual"], r.get("regra", ""))


def main():
    try:
        srv = iniciar_servidor()
    except OSError:
        messagebox.showerror("Robô de saída e chegada", f"O app já está aberto (porta {PORTA} em uso).")
        return
    raiz = tk.Tk()
    App(raiz)
    raiz.mainloop()
    srv.shutdown()


if __name__ == "__main__":
    main()
