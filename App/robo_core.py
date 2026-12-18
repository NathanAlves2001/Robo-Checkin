"""Robô de saída e chegada (JMS) - regras e chamadas à API.

Mesmas regras da extensão do Chrome (Extensao/background.js). O token do JMS chega
da extensão (Chrome logado) pelo servidor local em robo.py.
"""
import json
import os
import random
import re
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta
from io import BytesIO
from concurrent.futures import ThreadPoolExecutor, as_completed

import openpyxl
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------- pastas
if getattr(sys, "frozen", False):   # .exe (PyInstaller): a pasta do robô é a pasta do próprio .exe
    PASTA_ROBO = os.path.dirname(os.path.abspath(sys.executable))
else:
    PASTA_ROBO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PASTA_RELATORIO = os.path.join(PASTA_ROBO, "Relatorio")
PASTA_ESTADO = os.path.join(os.environ.get("LOCALAPPDATA", PASTA_ROBO), "RoboSaidaChegada")
ARQ_ESTADO = os.path.join(PASTA_ESTADO, "estado.json")

# ----------------------------------------------------------------------------- regras (iguais à extensão)
GW = "https://gw.jtjms-br.com/transportation"
# regionais da limpeza (editáveis na aba BRDrive; salvas em e["regional_origem"] / e["regional_destino"])
REG_ORIGEM = "SPS"    # "Regional de saída do carro"
REG_DESTINO = "SPS"   # "Regional de chegada do carro"
REGIONAL = "SPS->SPS"


def set_regional(origem, destino=None):
    """Define as regionais de origem e destino (ex.: SPS, SPE). Vazio = SPS. Devolve o texto 'ORIGEM->DESTINO'."""
    global REG_ORIGEM, REG_DESTINO, REGIONAL
    REG_ORIGEM = str(origem or "").strip().upper() or "SPS"
    REG_DESTINO = str(destino or "").strip().upper() or "SPS"
    REGIONAL = f"{REG_ORIGEM}->{REG_DESTINO}"
    return REGIONAL


def texto_regional(valor):
    """Normaliza o que ficou gravado no estado: 'SPS' (versão anterior) = 'SPS->SPS'."""
    v = str(valor or "SPS").strip().upper()
    return v if "->" in v else f"{v}->{v}"


ULTIMAS_REGIONAIS = {}   # contagem "SAÍDA->CHEGADA" da última limpeza (mostrada no Registro)


def filtros():
    return {"Regional de saída do carro": REG_ORIGEM, "Regional de chegada do carro": REG_DESTINO}
EXCLUIR = {
    "Status da tarefa": ["Cancelado"],
    "Tipo de transportador": ["Franqueado"],
    "Nome completo do transportador": ["SPE - JET EXPRESS", "VOGAD TRANSPORTES", "ETC CLAUDIONOR DE OLIVEIRA"],
}
COL_SAIDA = "Horário de check-out do codutor"      # (sic, nome do JMS) vazio -> falta SAÍDA
COL_CHEGADA = "Horário de check-in do motorista"   # vazio -> falta CHEGADA
COL_PEDIDO_MAE = 'Número de " Pedido mãe"'
COLS_PENDENCIA = ["Número da tarefa", "Nome da tarefa", "Status da tarefa", "Placa do veículo", "Nome completo do transportador",
                  "Motorista", "Nome de estação de partida", "Nome de estação de chegada", "Tempo de partida planejada", "hora de lacre",
                  COL_SAIDA, "Tempo real de chegada", COL_CHEGADA, "hora de deslacre"]
ABA_PENDENCIAS = "Pendencias"
MINUTOS = 20
MINUTOS_CHEGADA_SEM_REF = 30   # chegada sem referência (sem deslacre e sem Pedido mãe) = check-out + 30 (usuário, 2026-12-17)
STATUS_LOTE = re.compile(r"^(Conclu|Programado|Em Tr)", re.I)   # Planejado fica fora
HORA_LIMITE_HOJE = "10:00:00"
MODOS = {"brdrive": {"nome": "Batida BRDrive"}}   # antigas abas Ontem + Hoje juntas (data e horário escolhidos)
ORIGINAIS_A_PARTE = {"2026-11-17"}

ROTA_RELATORIO = ("transportSynthesizeReport",
                  "%E8%BF%90%E5%8A%9B%E5%B9%B3%E5%8F%B0%3E%E6%94%AF%E7%BA%BF%E8%BF%90%E8%BE%93%3E%E6%94%AF%E7%BA%BF%E6%95%B0%E6%8D%AE%E6%8A%A5%E8%A1%A8%3E%E6%94%AF%E7%BA%BF%E8%BF%90%E8%BE%93%E7%BB%BC%E5%90%88%E6%8A%A5%E8%A1%A8")
ROTA_TAREFAS = ("branchTaskNew",
                "%E8%BF%90%E5%8A%9B%E5%B9%B3%E5%8F%B0%3E%E6%94%AF%E7%BA%BF%E8%BF%90%E8%BE%93%3E%E6%94%AF%E7%BA%BF%E4%BB%BB%E5%8A%A1%E7%AE%A1%E7%90%86%3E%E6%94%AF%E7%BA%BF%E4%BB%BB%E5%8A%A1%E7%AE%A1%E7%90%86")
TRACK = {"saida": 1, "chegada": 0}   # confirmado nos HARs (saída = 1ª parada, chegada = última)
# cancelamento (HAR Cancelar.har): Gestão de tarefas > Cancelar tarefa
ROTA_CANCELAR = ("branchTaskNewCancel",
                 "%E8%BF%90%E5%8A%9B%E5%B9%B3%E5%8F%B0%3E%E6%94%AF%E7%BA%BF%E8%BF%90%E8%BE%93%3E%E6%94%AF%E7%BA%BF%E4%BB%BB%E5%8A%A1%E7%AE%A1%E7%90%86%3E%E6%94%AF%E7%BA%BF%E4%BB%BB%E5%8A%A1%E7%AE%A1%E7%90%86%3E%E4%BB%BB%E5%8A%A1%E4%BD%9C%E5%BA%9F")
# batida nova (HAR "saida e chegada.har", 2026-12-17): o jeito antigo (track/again) não existe mais.
# Agora é "Ajuste de IDs de secundária": foto -> solicitação (tmsBranchShipmentAudit/add) -> aprovação (audit).
ROTA_AJUSTE = ("branchtaskorderadjustment",
               "%E8%BF%90%E5%8A%9B%E5%B9%B3%E5%8F%B0%3E%E6%94%AF%E7%BA%BF%E8%BF%90%E8%BE%93%3E%E6%94%AF%E7%BA%BF%E4%BB%BB%E5%8A%A1%E5%8D%95%E8%B0%83%E6%95%B4%3E%E6%94%AF%E7%BA%BF%E4%BB%BB%E5%8A%A1%E5%8D%95%E8%B0%83%E6%95%B4")
NOME_IMAGEM = "saida e chegada"   # foto anexada em toda batida, na pasta Imagens do computador
EXT_IMAGEM = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png"}
AUDIT_PENDENTE, AUDIT_APROVADO = 1, 2


def pastas_imagens():
    """Pastas onde procurar a foto: Imagens do Windows (pasta conhecida, mesmo se estiver no OneDrive),
    Imagens/Pictures do usuário e dos OneDrives, e a pasta do robô."""
    pastas = []
    try:
        import ctypes
        from ctypes import wintypes

        class GUID(ctypes.Structure):
            _fields_ = [("a", wintypes.DWORD), ("b", wintypes.WORD), ("c", wintypes.WORD), ("d", ctypes.c_ubyte * 8)]
        # FOLDERID_Pictures {33E28130-4E1E-4676-835A-98395C3BC3BB}
        g = GUID(0x33E28130, 0x4E1E, 0x4676, (ctypes.c_ubyte * 8)(0x83, 0x5A, 0x98, 0x39, 0x5C, 0x3B, 0xC3, 0xBB))
        p = ctypes.c_wchar_p()
        if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(g), 0, None, ctypes.byref(p)) == 0:
            pastas.append(p.value)
            ctypes.windll.ole32.CoTaskMemFree(p)
    except Exception:
        pass
    casa = os.path.expanduser("~")
    raizes = [casa] + [os.environ[k] for k in ("OneDrive", "OneDriveCommercial", "OneDriveConsumer") if os.environ.get(k)]
    try:
        raizes += [os.path.join(casa, n) for n in os.listdir(casa) if n.lower().startswith("onedrive")]
    except OSError:
        pass
    for r in raizes:
        pastas += [os.path.join(r, "Imagens"), os.path.join(r, "Pictures")]
    pastas += [PASTA_ROBO, os.path.join(PASTA_ROBO, "Imagens")]
    vistas, saida = set(), []
    for p in pastas:
        k = os.path.normcase(os.path.abspath(p))
        if k not in vistas and os.path.isdir(p):
            vistas.add(k)
            saida.append(p)
    return saida


def achar_imagem():
    """Caminho da foto 'saida e chegada' (.jpg/.jpeg/.png). Erro claro se não achar."""
    pastas = pastas_imagens()
    for p in pastas:
        try:
            nomes = os.listdir(p)
        except OSError:
            continue
        for n in nomes:
            base, ext = os.path.splitext(n)
            if normalizar(base) == normalizar(NOME_IMAGEM) and ext.lower() in EXT_IMAGEM:
                return os.path.join(p, n)
    raise ErroJMS(f'Foto "{NOME_IMAGEM}" (.jpg ou .png) não encontrada na pasta Imagens '
                  f'(procurado em: {"; ".join(pastas) or "nenhuma pasta"}). Nada foi gravado.')


ESTADO_PLANEJADO, ESTADO_PROGRAMADO, ESTADO_CANCELADO = 0, 1, 5   # shipmentState no JMS
ESTADO_EM_TRANSITO, ESTADO_CONCLUIDO = 3, 4   # conclusão forçada (HAR conclusao.har: 3 -> 4)


class ErroJMS(Exception):
    pass


class SessaoExpirada(ErroJMS):
    pass


# ----------------------------------------------------------------------------- utilidades
def normalizar(s):
    return re.sub(r"\s+", " ", str(s if s is not None else "")).strip().upper()


def vazio(v):
    return v is None or str(v).strip() == ""


def ler_data(v):
    if isinstance(v, datetime):
        return v
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?", str(v if v is not None else "").strip())
    return datetime(int(m[1]), int(m[2]), int(m[3]), int(m[4]), int(m[5]), int(m[6] or 0)) if m else None


def em_ordem(tipo_a, base_a, tipo_b, base_b, ta, tb):
    """a vem antes de b na sequência da viagem (saída origem -> chegada B -> saída B -> chegada C ...).
    Só a chegada e a saída da MESMA base podem ter o mesmo horário; o resto tem que crescer."""
    if tb > ta:
        return True
    return tb == ta and tipo_a == "chegada" and tipo_b == "saida" and normalizar(base_a) == normalizar(base_b)


def eventos_viagem(paradas):
    """Sequência de batidas da viagem do JMS, na ordem das bases: S1, C2, S2, C3, ..., Cn."""
    ev = []
    for i, s in enumerate(paradas):
        if i > 0:
            ev.append(("chegada", i, s["nome"], s["chegada"]))
        if i < len(paradas) - 1:
            ev.append(("saida", i, s["nome"], s["saida"]))
    return ev


def incoerencia(paradas, i, tipo, hora):
    """Confere a batida contra as outras batidas da viagem no JMS (lista de consultar_viagem; i = índice da parada),
    MANTENDO A ORDEM POR BASE: a batida tem que ficar depois da batida anterior mais próxima da sequência
    (saída origem -> chegada B -> saída B -> chegada C ...) e antes da próxima. Devolve o problema ou ""."""
    h = ler_data(hora)
    ev = eventos_viagem(paradas)
    k = next(n for n, e in enumerate(ev) if e[0] == tipo and e[1] == i)
    nome = "saída" if tipo == "saida" else "chegada"
    for e in reversed(ev[:k]):
        if ler_data(e[3]):
            if not em_ordem(e[0], e[2], tipo, paradas[i]["nome"], ler_data(e[3]), h):
                onde = "nessa mesma base" if e[1] == i else f"de {e[2]}" if e[0] == "saida" else f"em {e[2]}"
                return f"{nome} {hora} ficaria antes da {'saída' if e[0] == 'saida' else 'chegada'} {onde} ({e[3]})"
            break
    for e in ev[k + 1:]:
        if ler_data(e[3]):
            if not em_ordem(tipo, paradas[i]["nome"], e[0], e[2], h, ler_data(e[3])):
                onde = "dessa mesma base" if e[1] == i else f"de {e[2]}" if e[0] == "saida" else f"em {e[2]}"
                return f"{nome} {hora} ficaria depois da {'saída' if e[0] == 'saida' else 'chegada'} {onde} ({e[3]})"
            break
    return ""


def mesmo_horario(a, b, tolerancia_s=2):
    """Mesmo horário com tolerância de segundos: o relatório consolidado arredonda os segundos e a consulta da viagem
    no JMS corta (ex.: relatório 22:02:27, JMS 22:02:26). Vazio só é igual a vazio."""
    da, db = ler_data(a), ler_data(b)
    if not da or not db:
        return not da and not db
    return abs((da - db).total_seconds()) <= tolerancia_s


def fmt(d):
    return d.strftime("%Y-%m-%d %H:%M:%S")


def tem_pedidos(v):
    try:
        return float(str(v if v is not None else "").replace(",", ".") or 0) > 0
    except ValueError:
        return False


def em_transito(status):
    return bool(re.match(r"^Em Tr", str(status or "").strip(), re.I))


def chegada_planejada_passou(v):
    d = ler_data(v)
    return bool(d) and d < datetime.now()


def status_curto(v):
    return str(v or "").split("：")[0].strip()


# ----------------------------------------------------------------------------- estado (histórico, originais)
_trava_estado = threading.Lock()


def carregar_estado():
    try:
        with open(ARQ_ESTADO, encoding="utf-8") as f:
            e = json.load(f)
    except (OSError, ValueError):
        e = {}
    e.setdefault("historico", [])
    e.setdefault("originais", {})
    e.setdefault("pendentes", {})
    return e


def salvar_estado(e):
    with _trava_estado:
        os.makedirs(PASTA_ESTADO, exist_ok=True)
        tmp = ARQ_ESTADO + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(e, f, ensure_ascii=False, indent=1)
        os.replace(tmp, ARQ_ESTADO)


# ----------------------------------------------------------------------------- API JMS
class JMS:
    def __init__(self, obter_token):
        self.obter_token = obter_token   # função que devolve o token atual (vem da extensão)

    def _headers(self, rota):
        token = self.obter_token()
        for _ in range(75):   # a extensão envia o token a cada 30 s: espera até 75 s antes de desistir
            if token:
                break
            time.sleep(1)
            token = self.obter_token()
        if not token:
            raise SessaoExpirada("Sem token do JMS: confira se o Chrome está logado no JMS e se a extensão do robô "
                                 "está na versão 1.8 ou mais nova (chrome://extensions → recarregar).")
        return {"Accept": "application/json, text/plain, */*", "Content-Type": "application/json;charset=utf-8",
                "authToken": token, "lang": "PT", "langType": "PT", "timezone": "GMT-0300",
                "routeName": rota[0], "routerNameList": rota[1]}

    def sessao_ok(self):
        """True = logado; False = deslogado/expirado; None = sem token ou sem resposta (não dá para saber)."""
        if not self.obter_token():
            return None
        try:
            return self.chamar("GET", "/authn/checkToken") is not False
        except SessaoExpirada:
            return False
        except Exception:
            return None

    def chamar(self, metodo, caminho, params=None, corpo=None, rota=ROTA_RELATORIO):
        url = GW + caminho + ("?" + urllib.parse.urlencode(params) if params else "")
        dados = json.dumps(corpo).encode("utf-8") if corpo is not None else None
        req = urllib.request.Request(url, data=dados, method=metodo, headers=self._headers(rota))
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                j = json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            if e.code == 401:
                raise SessaoExpirada("Sessão do JMS expirou: faça login no JMS no Chrome.")
            raise ErroJMS(f"HTTP {e.code} em {caminho}")
        if j.get("code") != 1:
            msg = j.get("msg") or "erro"
            if re.search(r"token|login|登录|未登录|过期", str(msg), re.I):
                raise SessaoExpirada(f"Sessão do JMS expirou ({msg}): faça login no JMS no Chrome.")
            raise ErroJMS(f"{caminho}: {msg} (code {j.get('code')})")
        return j.get("data")

    # ---- relatório
    def baixar_relatorio(self, ini, fim, log=print, parar=None):
        filtro = {"plannedDepartureStartTime": ini, "plannedDepartureEndTime": fim}
        rel = self.chamar("GET", "/tmsBranchShipmentEvent/report", {"current": 1, "size": 20, **filtro, "source": 1})
        total = (rel or {}).get("total") or 0
        if not total:
            return None, 0
        log(f"{total} viagens no JMS - pedindo exportação...")
        # o JMS aceita UMA exportação por vez por usuário: com outra em andamento responde code 1000002
        # ("已有未完成任务,请10分钟之后再导出"); espera e tenta de novo (até ~12 min) em vez de dar erro
        espera = 0
        while True:
            try:
                task_id = str(self.chamar("GET", "/tmsExportTransportReport/branchReportExport",
                                          {"current": 1, "size": 20, **filtro, "source": 2, "count": total}))
                break
            except ErroJMS as ex:
                if "1000002" not in str(ex) or espera >= 720:
                    raise
                if espera == 0:
                    log("o JMS ainda está terminando outra exportação (só aceita uma por vez) - aguardando para pedir de novo...")
                for _ in range(30):
                    if parar is not None and parar.is_set():
                        raise ErroJMS("Download parado pelo usuário (nada foi salvo).")
                    time.sleep(1)
                espera += 30
        hoje = datetime.now()
        t_ini = (hoje - timedelta(days=1)).strftime("%Y-%m-%d 00:00:00")
        t_fim = hoje.strftime("%Y-%m-%d 23:59:59")
        oss = None
        for i in range(60):
            time.sleep(3 if i < 5 else 5)
            lista = self.chamar("GET", "/tmsExportTransportReport/task",
                                {"endTime": t_fim, "startTime": t_ini, "current": 1, "size": 20, "moduleType": ""})
            t = next((r for r in (lista or {}).get("records", []) if str(r.get("id")) == task_id), None)
            if t and t.get("exportState") == 1 and t.get("ossUrl"):
                oss = t["ossUrl"]
                break
            if t and (t.get("exportState") or 0) > 1:
                raise ErroJMS(f"Exportação falhou no JMS (estado {t.get('exportState')})")
        if not oss:
            raise ErroJMS("Tempo esgotado esperando a exportação ficar pronta")
        link = self.chamar("POST", "/file/oss/getDownloadSignedUrl", None,
                           {"data": oss, "taskName": "Relatório consolidado da linha secundária", "countryId": "1"})
        with urllib.request.urlopen(link, timeout=120) as r:
            return r.read(), total

    # ---- cancelamento
    def _buscar_tarefa(self, tarefa, dia, rota):
        """Registro da tarefa na Gestão de tarefas (janela de 3 dias em volta da partida planejada)."""
        d = datetime.strptime(dia, "%Y-%m-%d")
        pag = self.chamar("POST", "/tmsnewBranchShipment/page", None, {
            "current": 1, "size": 10, "startDepartureTime": (d - timedelta(days=1)).strftime("%Y-%m-%d 00:00:00"),
            "endDepartureTime": (d + timedelta(days=1)).strftime("%Y-%m-%d 23:59:59"), "shipmentState": 0,
            "shipmentNos": [tarefa], "countryId": "1"}, rota)
        return next((r for r in (pag or {}).get("records", []) if r.get("shipmentNo") == tarefa), None)

    def _abertas_no_bloco(self, ini, fim, achados):
        """Planejado/Programado com partida planejada de ini a fim ('AAAA-MM-DD'), página a página (100 por página)."""
        for estado in (ESTADO_PLANEJADO, ESTADO_PROGRAMADO):
            pagina = 1
            while True:
                pag = self.chamar("POST", "/tmsnewBranchShipment/page", None, {
                    "current": pagina, "size": 100, "startDepartureTime": f"{ini} 00:00:00",
                    "endDepartureTime": f"{fim} 23:59:59", "shipmentState": estado,
                    "countryId": "1"}, ROTA_CANCELAR) or {}
                regs = pag.get("records") or []
                for r in regs:
                    if (r.get("shipmentState") in (ESTADO_PLANEJADO, ESTADO_PROGRAMADO) and r.get("shipmentNo")
                            and r.get("startFinancialCenterDesc") == REG_ORIGEM and r.get("endFinancialCenterDesc") == REG_DESTINO):
                        achados[r["shipmentNo"]] = {
                            "tarefa": r["shipmentNo"], "nome": r.get("shipmentSimpleName") or r.get("shipmentName") or "",
                            "status": "Planejado" if r["shipmentState"] == ESTADO_PLANEJADO else "Programado",
                            "placa": r.get("plateNumber") or "", "lacre": "Gestão de tarefas",
                            "dia": str(r.get("plannedDepartureTime") or ini)[:10]}
                if len(regs) < 100 or pagina >= int(pag.get("pages") or 1):
                    break
                pagina += 1
                time.sleep(0.3)

    def listar_abertas(self, dia_ini, dia_fim, log=print):
        """Gestão de tarefas: TODOS os IDs ainda Planejado / Programado com partida planejada no período
        (não depende do relatório consolidado). Consulta MÊS A MÊS (antes era dia a dia: 4 anos = ~2.900 consultas),
        página a página; se o JMS recusar o mês inteiro, aquele mês é consultado dia a dia."""
        achados = {}
        blocos = meses_do_periodo(dia_ini, dia_fim)
        for n, (a, b) in enumerate(blocos, 1):
            log(f"Gestão de tarefas: mês {n}/{len(blocos)} ({a[8:]}/{a[5:7]} a {b[8:]}/{b[5:7]}/{b[:4]})... "
                f"({len(achados)} em aberto até agora)")
            try:
                self._abertas_no_bloco(a, b, achados)
            except SessaoExpirada:
                raise
            except ErroJMS as ex:
                log(f"Gestão de tarefas: o JMS recusou o mês inteiro ({ex}) - consultando dia a dia.")
                d, fim = datetime.strptime(a, "%Y-%m-%d"), datetime.strptime(b, "%Y-%m-%d")
                while d <= fim:
                    self._abertas_no_bloco(d.strftime("%Y-%m-%d"), d.strftime("%Y-%m-%d"), achados)
                    d += timedelta(days=1)
        return list(achados.values())

    def cancelar(self, tarefa, dia):
        """Cancela a tarefa no JMS só se ainda estiver Planejado, ou Programado sem lacre em nenhuma parada.
        Confere no JMS antes e depois. Devolve {"pulada": True, "motivo"} ou {"confirmado": bool, ...}."""
        tarefa = str(tarefa or "").strip().upper()
        v = self._buscar_tarefa(tarefa, dia, ROTA_CANCELAR)
        if not v:
            return {"pulada": True, "motivo": "não encontrada na Gestão de tarefas"}
        st = v.get("shipmentState")
        if st == ESTADO_CANCELADO:
            return {"pulada": True, "motivo": "já estava cancelada"}
        if st not in (ESTADO_PLANEJADO, ESTADO_PROGRAMADO):
            return {"pulada": True, "motivo": f"status mudou no JMS (estado {st}) - não cancelada"}
        if st == ESTADO_PROGRAMADO:
            det = self.chamar("GET", "/tmsnewBranchShipment/detail", {"id": v["id"]}, None, ROTA_CANCELAR) or {}
            lacres = [s.get("lockTime") for s in det.get("stopDetailVOList") or [] if s.get("lockTime")]
            if lacres:
                return {"pulada": True, "motivo": f"tem lacre no JMS ({lacres[0]}) - não cancelada"}
        self.chamar("POST", "/tmsBranchShipmentOperate/shipmentZf", None,
                    {"ids": [str(v["id"])], "reason": "", "reasonType": 5, "countryId": "1"}, ROTA_CANCELAR)
        depois = self._buscar_tarefa(tarefa, dia, ROTA_CANCELAR) or {}
        reg = {"quando": datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "tarefa": tarefa,
               "nome": v.get("shipmentSimpleName") or v.get("shipmentName"), "tipo": "cancelamento",
               "estado_antes": st, "confirmado": depois.get("shipmentState") == ESTADO_CANCELADO}
        e = carregar_estado()
        e.setdefault("cancelados", []).insert(0, reg)
        e["cancelados"] = e["cancelados"][:1000]
        salvar_estado(e)
        return reg

    # ---- batida
    def consultar_viagem(self, tarefa):
        tarefa = str(tarefa or "").strip().upper()
        if not tarefa:
            raise ErroJMS("Informe o número da tarefa")
        hoje = datetime.now()
        pag = self.chamar("POST", "/tmsnewBranchShipment/page", None, {
            "current": 1, "size": 10, "startDepartureTime": (hoje - timedelta(days=7)).strftime("%Y-%m-%d 00:00:00"),
            "endDepartureTime": hoje.strftime("%Y-%m-%d 23:59:59"), "shipmentState": 0, "shipmentNos": [tarefa],
            "countryId": "1"}, ROTA_TAREFAS)
        v = next((r for r in (pag or {}).get("records", []) if r.get("shipmentNo") == tarefa), None)
        if not v:
            raise ErroJMS(f"Tarefa {tarefa} não encontrada no JMS")
        det = self.chamar("GET", "/tmsBranchTrack/shipment/point", {"shipmentId": v["id"]}, None, ROTA_TAREFAS)
        paradas = sorted(det.get("tmsShipmentStopVOList") or [], key=lambda s: s.get("sortNum") or 0)
        if len(paradas) < 2:
            raise ErroJMS(f"Tarefa {tarefa}: paradas não encontradas")
        return {
            "shipmentId": str(v["id"]), "tarefa": tarefa, "nome": v.get("shipmentSimpleName") or v.get("shipmentName"),
            "placa": v.get("plateNumber"),
            "paradas": [{"ordem": i + 1, "networkId": s.get("networkId"), "networkCode": s.get("networkCode"),
                         "nome": s.get("networkName"),
                         "saida": s.get("actualDepartureTime") or s.get("appDepartureTime"),
                         "chegada": s.get("actualArrivalTime") or s.get("appArrivalTime"),
                         "lacre": s.get("lockTime"), "deslacre": s.get("unlockTime"),
                         "partida_planejada": s.get("plannedDepartureTime"), "chegada_planejada": s.get("plannedArrivalTime")}
                        for i, s in enumerate(paradas)],
        }

    def _enviar_foto(self):
        """Sobe a foto 'saida e chegada' para o armazenamento do JMS (igual à tela de ajuste).
        Devolve (chave, link assinado) para signPicImg / signPicImgUrl."""
        caminho = achar_imagem()
        with open(caminho, "rb") as f:
            dados = f.read()
        tipo_mime = EXT_IMAGEM[os.path.splitext(caminho)[1].lower()]
        ms = int(time.time() * 1000)
        nome = f"{random.randint(10 ** 9, 10 ** 10 - 1)}{ms}{random.randint(100, 999)}{os.path.splitext(caminho)[1].lower()}"
        up = self.chamar("GET", "/file/oss/getUploadUrl", {
            "projectName": "transportPlatform", "moduleName": "branchTaskOrderAdjustment",
            "fileNames": f"branchTrackPicFileList-{ms}-1", "filename": nome, "size": len(dados)}, None, ROTA_AJUSTE) or {}
        if not up.get("url") or not up.get("key"):
            raise ErroJMS("O JMS não devolveu o endereço para enviar a foto. Nada foi gravado.")
        req = urllib.request.Request(up["url"], data=dados, method="PUT", headers={
            "Content-Type": up.get("content-type") or tipo_mime,
            "Origin": "https://jmsbr.jtjms-br.com", "Referer": "https://jmsbr.jtjms-br.com/"})
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                if r.status not in (200, 201):
                    raise ErroJMS(f"Envio da foto falhou (HTTP {r.status}). Nada foi gravado.")
        except urllib.error.HTTPError as ex:
            raise ErroJMS(f"Envio da foto falhou (HTTP {ex.code}). Nada foi gravado.")
        link = self.chamar("POST", "/file/oss/getDownloadSignedUrl", None, {"data": up["key"], "countryId": "1"}, ROTA_AJUSTE)
        return up["key"], link or ""

    def _ajustes_pendentes(self, tarefa):
        pag = self.chamar("POST", "/tmsBranchShipmentAudit/page", None, {
            "current": 1, "size": 50, "shipmentNos": [tarefa], "timeType": 1, "queryTimeStart": None,
            "queryTimeEnd": None, "countryId": "1"}, ROTA_AJUSTE) or {}
        return [r for r in pag.get("records") or [] if r.get("shipmentNo") == tarefa]

    def _solicitar_e_aprovar(self, v, p, tipo, hora):
        """Batida nova do JMS (Ajuste de IDs de secundária): foto -> solicitação de 'track' -> aprovação.
        Aprova SÓ a solicitação que o robô acabou de criar."""
        chave, link = self._enviar_foto()
        antes = {str(r.get("id")) for r in self._ajustes_pendentes(v["tarefa"])}
        self.chamar("POST", "/tmsBranchShipmentAudit/add", None, {
            "shipmentNo": v["tarefa"], "optType": "track",
            "trackAgain": [{"shipmentId": v["shipmentId"], "networkId": p["networkId"], "networkCode": p["networkCode"],
                            "trackType": TRACK[tipo], "signTime": hora, "signPicImg": chave, "signPicImgUrl": link,
                            "trackRemark": ""}],
            "countryId": "1"}, ROTA_AJUSTE)
        nova = None
        for _ in range(5):
            novas = [r for r in self._ajustes_pendentes(v["tarefa"])
                     if str(r.get("id")) not in antes and r.get("auditStatus") == AUDIT_PENDENTE]
            if novas:
                nova = max(novas, key=lambda r: str(r.get("createTime") or ""))
                break
            time.sleep(1)
        if not nova:
            raise ErroJMS("Solicitação enviada, mas não apareceu na lista de ajustes para aprovar - "
                          "confira em 'Ajuste de IDs de secundária' no JMS.")
        self.chamar("POST", "/tmsBranchShipmentAudit/audit", None,
                    {"auditStatus": 1, "remark": "", "id": str(nova["id"]), "countryId": "1"}, ROTA_AJUSTE)

    def bater(self, tarefa, tipo, hora, base, so_se_vazio=False, esperado=None):
        """Grava a batida. base = estação (saída: partida; chegada: chegada). Confere no JMS depois.
        esperado = batida atual que se espera no JMS (pontualidade): se mudou, pula sem gravar."""
        if not re.match(r"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$", hora or ""):
            raise ErroJMS("Horário inválido (use AAAA-MM-DD HH:MM:SS)")
        if vazio(base):
            raise ErroJMS("Base da batida não informada")
        v = self.consultar_viagem(tarefa)
        L = v["paradas"]
        cand = [s for s in (L[:-1] if tipo == "saida" else L[1:]) if normalizar(s["nome"]) == normalizar(base)]
        if not cand:
            raise ErroJMS(f'Base divergente: "{base}" não é parada de {"saída" if tipo == "saida" else "chegada"} desta viagem '
                          f'(paradas: {" → ".join(s["nome"] for s in L)}). Nada foi gravado.')
        if len(cand) > 1:
            raise ErroJMS(f'"{base}" aparece {len(cand)} vezes nas paradas - faça manualmente. Nada foi gravado.')
        p = cand[0]
        antes = p["saida"] if tipo == "saida" else p["chegada"]
        if so_se_vazio and antes:
            return {"pulada": True, "motivo": f"já batida no JMS ({antes})", "tarefa": v["tarefa"], "tipo": tipo, "estacao": p["nome"]}
        if esperado is not None and not mesmo_horario(antes, esperado):
            return {"pulada": True, "motivo": f"batida mudou no JMS (relatório {esperado}, agora {antes or 'vazia'})",
                    "tarefa": v["tarefa"], "tipo": tipo, "estacao": p["nome"]}
        problema = incoerencia(L, p["ordem"] - 1, tipo, hora)
        if problema:   # trava: nunca chegada antes da saída (confere o JMS AGORA, não o relatório)
            return {"pulada": True, "incoerente": True, "motivo": f"incoerente no JMS: {problema} - nada foi gravado",
                    "tarefa": v["tarefa"], "tipo": tipo, "estacao": p["nome"]}
        self._solicitar_e_aprovar(v, p, tipo, hora)
        gravado = None
        for i in range(4):   # a aprovação pode levar um instante para aparecer nas paradas
            depois = self.consultar_viagem(tarefa)
            pd = next((s for s in depois["paradas"] if s["ordem"] == p["ordem"] and s["networkId"] == p["networkId"]), {})
            gravado = pd.get("saida") if tipo == "saida" else pd.get("chegada")
            if gravado == hora:
                break
            time.sleep(1.5)
        reg = {"quando": datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "tarefa": v["tarefa"], "nome": v["nome"], "tipo": tipo,
               "hora": hora, "estacao": p["nome"], "antes": antes, "gravado": gravado, "confirmado": gravado == hora}
        e = carregar_estado()
        e["historico"].insert(0, reg)
        e["historico"] = e["historico"][:5000]
        salvar_estado(e)
        return reg


# ----------------------------------------------------------------------------- regra do horário (cascata)
def horario_batida(tipo, marco, pedido_mae, referencia, liberada, so_ultimo, base, outro, concluido=False):
    """SAÍDA: lacre -> partida planejada - 20 (Pedido mãe ou viagem liberada) -> tempo real de chegada - 20.
    CHEGADA: deslacre -> chegada prevista - 20 (idem) -> check-out + 30. Usa a 1ª opção coerente.
    concluido=True (viagem Concluído): último recurso = planejado - 20 mesmo sem Pedido mãe (nenhuma fica sem batida)."""
    S = tipo == "saida"
    M = timedelta(minutes=MINUTOS)
    opcoes = []
    if not so_ultimo:
        opcoes.append((ler_data(marco), "hora do lacre" if S else "hora do deslacre", "sem lacre" if S else "sem deslacre"))
        ref, pode = ler_data(referencia), tem_pedidos(pedido_mae) or liberada
        opcoes.append((ref - M if pode and ref else None,
                       f'{"partida planejada" if S else "chegada prevista"} - {MINUTOS} min' + (f" (Pedido mãe {pedido_mae})" if tem_pedidos(pedido_mae) else ""),
                       f'sem {"partida planejada" if S else "chegada prevista"}' if pode else "sem Pedido mãe"))
    b = ler_data(base)
    opcoes.append(((b - M if S else b + timedelta(minutes=MINUTOS_CHEGADA_SEM_REF)) if b else None,
                   f"tempo real de chegada - {MINUTOS} min" if S else f"check-out + {MINUTOS_CHEGADA_SEM_REF} min",
                   "sem Tempo real de chegada" if S else "sem check-out"))
    if concluido and ler_data(referencia):
        opcoes.append((ler_data(referencia) - M,
                       f'{"partida planejada" if S else "chegada prevista"} - {MINUTOS} min (Concluído, último recurso)', ""))
    o, agora, recusas = ler_data(outro), datetime.now(), []
    for d, regra, falta in opcoes:
        if not d:
            recusas.append(falta)
            continue
        if o and S and d >= o:
            recusas.append(f"{regra} daria {fmt(d)}, depois do check-in")
            continue
        if o and not S and d <= o:
            recusas.append(f"{regra} daria {fmt(d)}, antes da saída")
            continue
        if d > agora:
            recusas.append(f"{regra} daria {fmt(d)}, no futuro")
            continue
        return fmt(d), (f'{regra} ({"; ".join(recusas)})' if recusas else regra)
    return "", "MANUAL: " + "; ".join(recusas)


def ajuste_dia_planejado(lacre, partida, prevista):
    """Regra do usuário (2026-12-17): se o LACRE está numa data DIFERENTE (depois) da partida planejada, a saída e a
    chegada vão para o horário planejado: saída = partida planejada - 20, chegada = chegada prevista - 20.
    Lacre na MESMA data da partida planejada = segue o horário registrado no relatório (regra normal).
    Devolve (nova_saida, nova_chegada) ou None se não for o caso."""
    lc, pp, cp = ler_data(lacre), ler_data(partida), ler_data(prevista)
    if not (lc and pp and cp) or lc.date() <= pp.date():
        return None
    M = timedelta(minutes=MINUTOS)
    ns, nc = pp - M, cp - M
    if not (ns < nc) or cp > datetime.now():   # incoerente / chegada planejada ainda não passou
        return None
    return fmt(ns), fmt(nc)


def corrigir_chegada(checkout, deslacre, prevista):
    """Chegada que já está ANTES (ou igual) da saída no relatório (usuário, 2026-12-17, ex. SETR22608487831):
    mantém a saída e escolhe a 1ª chegada depois dela e não no futuro: deslacre -> chegada prevista - 20 ->
    chegada prevista exata -> saída + 30. Devolve (horario, regra) ou ("", motivo)."""
    co, agora = ler_data(checkout), datetime.now()
    prev = ler_data(prevista)
    opcoes = [(ler_data(deslacre), "hora do deslacre"),
              (prev - timedelta(minutes=MINUTOS) if prev else None, f"chegada prevista - {MINUTOS} min"),
              (prev, "chegada prevista (exata)"),
              (co + timedelta(minutes=MINUTOS_CHEGADA_SEM_REF) if co else None, f"saída + {MINUTOS_CHEGADA_SEM_REF} min")]
    for d, regra in opcoes:
        if d and co and d > co and d <= agora:
            return fmt(d), regra
    return "", "nenhuma opção fica depois da saída"


def _escolher_na_ordem(tipo, base, proposta, ref, lo, hi, agora, n_ate_hi=1):
    """Horário que fica entre a batida anterior (lo) e a próxima fixa (hi) da sequência da viagem.
    lo/hi = (tipo, base, datetime) ou None. Ordem: proposta da regra -> planejado - 20 -> planejado exato ->
    anterior + 20 (saída) / + 30 (chegada) -> próxima - 20 min x batidas até ela -> meio do intervalo.
    Devolve (datetime, regra) ou (None, motivo)."""
    S = tipo == "saida"
    cands = [(proposta, "regra normal"),
             (ref - timedelta(minutes=MINUTOS) if ref else None,
              f'{"partida planejada" if S else "chegada prevista"} - {MINUTOS} min'),
             (ref, f'{"partida planejada" if S else "chegada prevista"} (exata)')]
    if lo:
        mais = MINUTOS if S else MINUTOS_CHEGADA_SEM_REF
        cands.append((lo[2] + timedelta(minutes=mais),
                      f'{"chegada nessa base" if lo[0] == "chegada" else "saída anterior"} + {mais} min'))
    if hi:
        cands.append((hi[2] - timedelta(minutes=MINUTOS * n_ate_hi),
                      f"{MINUTOS * n_ate_hi} min antes da {'saída' if hi[0] == 'saida' else 'chegada'} em {hi[1]}"))
    if lo:
        if hi and hi[2] > lo[2]:
            meio = lo[2] + (hi[2] - lo[2]) / 2
            cands.append((meio.replace(microsecond=0), "meio entre a batida anterior e a próxima"))
    for d, regra in cands:
        if not d or d > agora:
            continue
        if lo and not em_ordem(lo[0], lo[1], tipo, base, lo[2], d):
            continue
        if hi and not em_ordem(tipo, base, hi[0], hi[1], d, hi[2]):
            continue
        return d, regra
    return None, "nenhum horário fica entre a batida anterior e a próxima"


def ordenar_por_base(trechos, fora, pendentes, linhas_pend, i_tarefa, i_nome, i_status, i_placa, i_orig, i_dest,
                     i_saida, i_cheg, i_part, i_prev, i_pend, robo=None):
    """ORDEM POR BASE (usuário, 2026-12-18): cada trecho era calculado sozinho e, em viagem com várias paradas, a
    saída de uma base do meio saía (partida planejada - 20) antes da saída da origem ou antes da chegada nessa base.
    Aqui a viagem inteira vira uma sequência (saída origem -> chegada B -> saída B -> chegada C ...) e cada batida tem
    que ficar depois da anterior:
    - pendência fora da ordem: troca o horário por um que caiba entre a anterior e a próxima batida fixa;
    - batida JÁ GRAVADA fora da ordem (ex.: robô gravou a saída do meio cedo demais): cria item de REGRAVAR
      (esperado = horário atual; o JMS.bater só regrava se não mudou e confere a trava de novo).
    Batidas REAIS (motorista/JMS, não gravadas pelo robô) mandam: nunca são regravadas e limitam as outras.
    Batidas que o PRÓPRIO ROBÔ gravou (histórico) podem ser regravadas. Pendência de lacre/deslacre também limita.
    Altera pendentes/linhas_pend (mesmo índice) no lugar."""
    agora = datetime.now()
    if robo is None:
        robo = {}
        for h in carregar_estado().get("historico", []):
            if h.get("confirmado"):
                robo.setdefault((h["tarefa"], h["tipo"], normalizar(h["estacao"])), []).append(h["hora"])
    por_chave = {}
    for j, p in enumerate(pendentes):
        por_chave.setdefault((p["tarefa"], p["tipo"], normalizar(p["base"])), []).append(j)
    rotulo = {"saida": "Saída", "chegada": "Chegada"}
    for t, rs in trechos.items():
        if not t or t in fora or not STATUS_LOTE.match(status_curto(rs[0][i_status])):
            continue
        rs = sorted(rs, key=lambda r: str(r[i_part] or ""))
        ev = []
        for r in rs:
            ev.append({"tipo": "saida", "base": str(r[i_orig] or ""), "atual": r[i_saida], "ref": ler_data(r[i_part]), "r": r})
            ev.append({"tipo": "chegada", "base": str(r[i_dest] or ""), "atual": r[i_cheg], "ref": ler_data(r[i_prev]), "r": r})
        chaves = [(e["tipo"], normalizar(e["base"])) for e in ev]
        if len(set(chaves)) != len(chaves) or any(len(por_chave.get((t, *c), [])) > 1 for c in chaves):
            continue   # base repetida na viagem: fica como está (o JMS.bater já pede para fazer manualmente)
        for e in ev:
            js = por_chave.get((t, e["tipo"], normalizar(e["base"])))
            e["j"] = js[0] if js else None
            if e["j"] is not None:
                p = pendentes[e["j"]]
                e["val"], e["tipo_b"] = ler_data(p["hora"]), "pend"
                e["ancora"] = p["regra"].startswith(("hora do lacre", "hora do deslacre"))
            else:
                e["val"] = ler_data(e["atual"])
                do_robo = any(mesmo_horario(e["atual"], h) for h in robo.get((t, e["tipo"], normalizar(e["base"])), []))
                e["tipo_b"] = "robo" if do_robo else "real"
                e["ancora"] = not do_robo
        ant = None   # (tipo, base, datetime) da última batida da sequência
        for k, e in enumerate(ev):
            if not e["val"]:
                continue
            if e["tipo_b"] == "real":   # batida real manda, mesmo se estiver estranha
                ant = (e["tipo"], e["base"], e["val"])
                continue
            # próxima batida que limita (real, ou pendência de lacre/deslacre)
            kp = next((n for n in range(k + 1, len(ev)) if ev[n]["val"] and ev[n]["ancora"]), None)
            prox = (ev[kp]["tipo"], ev[kp]["base"], ev[kp]["val"]) if kp is not None else None
            if ((not ant or em_ordem(ant[0], ant[1], e["tipo"], e["base"], ant[2], e["val"]))
                    and (not prox or em_ordem(e["tipo"], e["base"], prox[0], prox[1], e["val"], prox[2]))):
                ant = (e["tipo"], e["base"], e["val"])
                continue
            novo, regra = _escolher_na_ordem(e["tipo"], e["base"], None, e["ref"], ant, prox, agora,
                                             (kp - k) if kp is not None else 1)
            if not novo and (kp is None or ev[kp]["tipo_b"] == "pend"):   # batida real depois: não passa dela
                novo, regra = _escolher_na_ordem(e["tipo"], e["base"], None, e["ref"], ant, None, agora)
            if novo and mesmo_horario(fmt(novo), fmt(e["val"])):   # não tem horário melhor: fica como está
                ant = (e["tipo"], e["base"], e["val"])
                continue
            if e["tipo_b"] == "pend":
                p, lp = pendentes[e["j"]], linhas_pend[e["j"]]
                if not novo:
                    p["hora"], lp[2] = "", "MANUAL"
                    p["regra"] = lp[3] = f'MANUAL: ORDEM POR BASE - {regra} (regra era: {p["regra"]})'
                    continue
                p["regra"] = lp[3] = (f'ORDEM POR BASE: {p["hora"]} ficaria fora da ordem das bases -> {regra} '
                                      f'(regra era: {p["regra"]})')
                p["hora"] = lp[2] = fmt(novo)
            else:   # batida que o robô gravou fora da ordem: regrava
                if not novo:
                    ant = (e["tipo"], e["base"], e["val"])
                    continue
                r = e["r"]
                txt = (f'ORDEM POR BASE: {"saída" if e["tipo"] == "saida" else "chegada"} {e["atual"]} (gravada pelo robô) '
                       f'fora da ordem das bases -> regravada: {regra}')
                linhas_pend.append([f'{rotulo[e["tipo"]]} (regravar)', e["base"], fmt(novo), txt, *[r[i] for i in i_pend]])
                pendentes.append({"tarefa": t, "nome": str(r[i_nome] or ""), "status": status_curto(r[i_status]),
                                  "placa": r[i_placa] or "", "chegada_prevista": str(r[i_prev] or ""), "tipo": e["tipo"],
                                  "base": e["base"], "hora": fmt(novo), "regra": txt, "esperado": str(e["atual"]),
                                  "ordem_base": True})
            e["val"] = novo
            ant = (e["tipo"], e["base"], novo)


def chave_item(p):
    """Chave da pendência; a saída regravada (ajuste de dia) leva o horário, para não confundir com a saída já batida."""
    k = f'{p["tarefa"]}|{p["tipo"]}|{p["base"]}'
    return k + f'|{p["hora"]}' if p.get("esperado") else k


def chaves_feitas(e):
    feitas = set()
    for h in e["historico"]:
        if h.get("confirmado"):
            feitas.add(f'{h["tarefa"]}|{h["tipo"]}|{h["estacao"]}')
            feitas.add(f'{h["tarefa"]}|{h["tipo"]}|{h["estacao"]}|{h["hora"]}')
    return feitas


# ----------------------------------------------------------------------------- limpeza + pendências
def limpar(conteudo, com_franqueado=False):
    """Regra de limpeza (REG_ORIGEM->REG_DESTINO, padrão SPS->SPS, sem Cancelado/Franqueado/SPE/VOGAD/CLAUDIONOR, sem linhas vazias).
    conteudo = bytes do xlsx do JMS, ou {"titulo": ..., "linhas": [cabeçalho, linha, ...]} (período juntado mês a mês).
    com_franqueado=True mantém Franqueado e SPE JET / VOGAD / CLAUDIONOR (para BATER e CANCELAR); o original das multas fica sem eles.
    Devolve (workbook_limpo, cab, col, dados, filtradas)."""
    if isinstance(conteudo, dict):
        titulo, linhas = conteudo["titulo"], conteudo["linhas"]
    else:
        wb = openpyxl.load_workbook(BytesIO(conteudo))   # carga completa (read_only lê errado este arquivo)
        ws = wb.worksheets[0]
        titulo, linhas = ws.title, [list(r) for r in ws.iter_rows(values_only=True)]
    if not linhas:
        raise ErroJMS("Planilha vazia")
    cab = [str(c if c is not None else "").strip() for c in linhas[0]]

    def col(nome):
        if nome not in cab:
            raise ErroJMS(f'Coluna "{nome}" não encontrada no arquivo - planilha NÃO foi salva')
        return cab.index(nome)

    manter = [(col(c), v) for c, v in filtros().items()]
    remover = [(col(c), [normalizar(x) for x in vs]) for c, vs in EXCLUIR.items()
               if not (com_franqueado and c in ("Tipo de transportador", "Nome completo do transportador"))]
    dados = [r for r in linhas[1:] if any(not vazio(v) for v in r)]
    global ULTIMAS_REGIONAIS
    ULTIMAS_REGIONAIS = {}
    i_s, i_c = manter[0][0], manter[1][0]
    for r in dados:
        k = f'{str(r[i_s] if r[i_s] is not None else "").strip() or "(vazio)"}->{str(r[i_c] if r[i_c] is not None else "").strip() or "(vazio)"}'
        ULTIMAS_REGIONAIS[k] = ULTIMAS_REGIONAIS.get(k, 0) + 1
    filtradas = [r for r in dados
                 if all(str(r[i] if r[i] is not None else "").strip() == v for i, v in manter)
                 and not any(normalizar(r[i]).startswith(v) for i, vs in remover for v in vs)]
    novo = openpyxl.Workbook()
    wn = novo.active
    wn.title = titulo
    wn.append(linhas[0])
    for r in filtradas:
        wn.append(r)
    for i, c in enumerate(cab, 1):
        wn.column_dimensions[get_column_letter(i)].width = min(max(len(c), 12), 40)
    wn.auto_filter.ref = wn.dimensions
    return novo, cab, col, dados, filtradas


def processar(conteudo, limite=None, inicio=None, com_franqueado=False):
    """Aplica a regra de limpeza e calcula as pendências. Devolve (workbook_limpo, pendentes, info)."""
    novo, cab, col, dados, filtradas = limpar(conteudo, com_franqueado)
    i_saida, i_cheg = col(COL_SAIDA), col(COL_CHEGADA)
    i_pend = [col(c) for c in COLS_PENDENCIA]
    i_tarefa, i_nome, i_status = i_pend[0], i_pend[1], i_pend[2]
    i_orig, i_dest, i_placa = col("Nome de estação de partida"), col("Nome de estação de chegada"), col("Placa do veículo")
    i_part, i_lacre = col("Tempo de partida planejada"), col("hora de lacre")
    i_prev, i_deslacre = col("Horário previsto de chegada"), col("hora de deslacre")   # a 1ª "previsto" é a planejada
    i_ped, i_cheg_real = col(COL_PEDIDO_MAE), col("Tempo real de chegada")

    # viagens com várias paradas (1 linha por trecho, mesmo Número da tarefa)
    trechos = {}
    for r in filtradas:
        trechos.setdefault(str(r[i_tarefa] or ""), []).append(r)
    multi = {}
    for t, rs in trechos.items():
        if len(rs) < 2:
            continue
        rs.sort(key=lambda r: str(r[i_part] or ""))
        p1 = rs[0]
        lib = not vazio(p1[i_lacre]) or tem_pedidos(p1[i_ped])
        multi[t] = {"liberada": lib, "motivo": f'viagem com {len(rs) + 1} paradas; 1ª parada {p1[i_orig]} '
                                                f'{"com lacre/Pedido mãe" if lib else "SEM lacre e SEM Pedido mãe"}'}
    fora = set()
    if limite:
        for t, rs in trechos.items():
            prim = sorted(str(r[i_part]) for r in rs if not vazio(r[i_part]))
            if not prim or prim[0] > limite or (inicio and prim[0] < inicio):
                fora.add(t)

    # IDs para cancelar (fim do Bater todas, depois da conferência no JMS): TODO ID que ainda está Planejado ou
    # Programado (com ou sem Pedido mãe, Franqueado também). JMS.cancelar confere de novo e só não cancela se tiver lacre.
    cancelar, status_ids = [], {}
    for t, rs in trechos.items():
        if t in fora or not t:
            continue
        st = status_curto(rs[0][i_status])
        status_ids[t] = st
        sem_lacre = all(vazio(r[i_lacre]) for r in rs)
        if re.match(r"^(Planejado|Programado)", st, re.I):
            partidas = sorted(str(r[i_part])[:10] for r in rs if not vazio(r[i_part]))
            cancelar.append({"tarefa": t, "nome": str(rs[0][i_nome] or ""), "status": st, "placa": rs[0][i_placa] or "",
                             "lacre": "sem lacre" if sem_lacre else "com lacre", "dia": partidas[0] if partidas else ""})

    pendentes, linhas_pend = [], []
    for r in filtradas:
        t = str(r[i_tarefa] or "")
        if t in fora:
            continue
        saida, chegada = vazio(r[i_saida]), vazio(r[i_cheg])
        if not saida and not chegada:
            # as duas batidas existem: corrige a chegada que ficou antes (ou igual) da saída
            co, ci = ler_data(r[i_saida]), ler_data(r[i_cheg])
            if co and ci and ci <= co and STATUS_LOTE.match(status_curto(r[i_status])):
                hora, regra = corrigir_chegada(r[i_saida], r[i_deslacre], r[i_prev])
                regra = (f"CORREÇÃO: chegada {r[i_cheg]} antes da saída {r[i_saida]} -> {regra}" if hora
                         else f"MANUAL: chegada {r[i_cheg]} antes da saída {r[i_saida]}; {regra}")
                linhas_pend.append(["Chegada (corrigir)", r[i_dest] or "", hora or "MANUAL", regra, *[r[i] for i in i_pend]])
                pendentes.append({"tarefa": t, "nome": str(r[i_nome] or ""), "status": status_curto(r[i_status]),
                                  "placa": r[i_placa] or "", "chegada_prevista": str(r[i_prev] or ""), "tipo": "chegada",
                                  "base": r[i_dest] or "", "hora": hora, "regra": regra, "esperado": str(r[i_cheg])})
            continue
        m = multi.get(t)
        so_ult, lib = bool(m and not m["liberada"]), bool(m and m["liberada"])
        concl = status_curto(r[i_status]).startswith("Conclu")
        hs = horario_batida("saida", r[i_lacre], r[i_ped], r[i_part], lib, so_ult, r[i_cheg_real], r[i_cheg],
                            concl) if saida else None
        hc = horario_batida("chegada", r[i_deslacre], r[i_ped], r[i_prev], lib, so_ult, r[i_saida],
                            (hs[0] if saida else r[i_saida]), concl) if chegada else None
        if hc and hc[0] and em_transito(r[i_status]) and not chegada_planejada_passou(r[i_prev]):
            hc = ("", f"AGUARDANDO: Em Trânsito e a chegada planejada ({r[i_prev] or 'sem data'}) ainda não passou")
        # lacre numa data depois da partida planejada: saída e chegada vão para o horário planejado
        # (só viagem de 1 trecho, chegada ainda sem batida e sem deslacre)
        aj = (ajuste_dia_planejado(r[i_lacre], r[i_part], r[i_prev])
              if chegada and not m and vazio(r[i_deslacre]) else None)
        aj_regravar = False
        if aj:
            hc = (aj[1], f"chegada prevista - {MINUTOS} min (AJUSTE DE DIA: lacre {r[i_lacre]} em data depois da "
                         f"partida planejada {r[i_part]}; saída = {aj[0]})")
            if saida:   # saída ainda sem batida: já vai com o horário planejado
                hs = (aj[0], f"partida planejada - {MINUTOS} min (AJUSTE DE DIA: lacre {r[i_lacre]} em data depois "
                             f"da partida planejada)")
            elif ler_data(r[i_saida]) != ler_data(aj[0]):   # saída já batida em outro horário: regrava
                aj_regravar = True
        if m:
            hs = (hs[0], hs[1] + f' [{m["motivo"]}]') if hs else None
            hc = (hc[0], hc[1] + f' [{m["motivo"]}]') if hc else None
        outras = [r[i] for i in i_pend]
        base = {"tarefa": t, "nome": str(r[i_nome] or ""), "status": status_curto(r[i_status]), "placa": r[i_placa] or "",
                "chegada_prevista": str(r[i_prev] or "")}
        if saida:
            linhas_pend.append(["Saída", r[i_orig] or "", hs[0] or "MANUAL", hs[1], *outras])
            pendentes.append({**base, "tipo": "saida", "base": r[i_orig] or "", "hora": hs[0], "regra": hs[1]})
        if aj_regravar:
            rs_ = (f"AJUSTE DE DIA: saída {r[i_saida]} regravada para partida planejada - {MINUTOS} min "
                   f"(lacre {r[i_lacre]} em data depois da partida planejada)")
            linhas_pend.append(["Saída (regravar)", r[i_orig] or "", aj[0], rs_, *outras])
            pendentes.append({**base, "tipo": "saida", "base": r[i_orig] or "", "hora": aj[0], "regra": rs_,
                              "esperado": str(r[i_saida])})
        if chegada:
            linhas_pend.append(["Chegada", r[i_dest] or "", hc[0] or "MANUAL", hc[1], *outras])
            pendentes.append({**base, "tipo": "chegada", "base": r[i_dest] or "", "hora": hc[0], "regra": hc[1],
                              **({"depende_saida": True} if aj else {})})

    ordenar_por_base(trechos, fora, pendentes, linhas_pend, i_tarefa, i_nome, i_status, i_placa, i_orig, i_dest,
                     i_saida, i_cheg, i_part, i_prev, i_pend)

    wp = novo.create_sheet(ABA_PENDENCIAS)
    cab_p = ["Batida pendente", "Base que faz a batida", "Horário a bater", "Regra do horário", *COLS_PENDENCIA]
    wp.append(cab_p)
    for r in linhas_pend:
        wp.append(r)
    for i, c in enumerate(cab_p, 1):
        wp.column_dimensions[get_column_letter(i)].width = min(max(len(c), 12), 40)
    wp.auto_filter.ref = wp.dimensions
    return novo, pendentes, {"mantidas": len(filtradas), "lidas": len(dados), "ids_fora": len(fora), "cancelar": cancelar,
                             "status_ids": status_ids}


# ----------------------------------------------------------------------------- lote de IDs avulsos
def separar_ids(texto):
    """Aceita IDs colados do Excel: um por linha, ou separados por vírgula, ponto e vírgula, espaço ou tab."""
    vistos, ids = set(), []
    for t in re.split(r"[\s,;]+", str(texto or "").upper()):
        t = t.strip()
        if t and t not in vistos:
            vistos.add(t)
            ids.append(t)
    return ids


def sugestoes_viagem(v):
    """Uma linha por batida possível (chegada em cada parada menos a 1ª, saída em cada parada menos a última).
    Horário: 1º usa a pendência do relatório baixado (abas Ontem/Hoje), que tem Pedido mãe;
    senão calcula com os dados do JMS (lacre/deslacre da parada; senão chegada real - 20 / check-out + 30)."""
    e = carregar_estado()
    do_relatorio = {}
    for dados in e["pendentes"].values():
        for p in (dados or {}).get("itens", []):
            if p["tarefa"] == v["tarefa"] and p["hora"]:
                do_relatorio[(p["tipo"], normalizar(p["base"]))] = p
    L, linhas = v["paradas"], []
    saida_calc = {}
    for i, s in enumerate(L):
        if i < len(L) - 1:   # saída nesta parada
            prox = L[i + 1]
            p = do_relatorio.get(("saida", normalizar(s["nome"])))
            if s["saida"]:
                hora, regra = "", "já batida"
            elif p:
                hora, regra = p["hora"], "relatório: " + p["regra"]
            else:
                hora, regra = horario_batida("saida", s["lacre"], None, s["partida_planejada"], False, False, prox["chegada"], prox["chegada"])
                regra = "JMS: " + regra
            saida_calc[i] = s["saida"] or hora
            linhas.append({"tarefa": v["tarefa"], "ordem": s["ordem"], "tipo": "saida", "base": s["nome"],
                           "atual": s["saida"] or "", "hora": hora, "regra": regra})
    for i, s in enumerate(L):
        if i > 0:            # chegada nesta parada
            ant = L[i - 1]
            p = do_relatorio.get(("chegada", normalizar(s["nome"])))
            if s["chegada"]:
                hora, regra = "", "já batida"
            elif p:
                hora, regra = p["hora"], "relatório: " + p["regra"]
            else:
                saida_ant = saida_calc.get(i - 1) or ant["saida"]
                hora, regra = horario_batida("chegada", s["deslacre"], None, s["chegada_planejada"], False, False, saida_ant, saida_ant)
                regra = "JMS: " + regra
            linhas.append({"tarefa": v["tarefa"], "ordem": s["ordem"], "tipo": "chegada", "base": s["nome"],
                           "atual": s["chegada"] or "", "hora": hora, "regra": regra})
    linhas.sort(key=lambda r: (r["ordem"], 0 if r["tipo"] == "chegada" else 1))
    return linhas


# ----------------------------------------------------------------------------- operações completas
def chave_original(dia, hora_fim):
    """Dia passado = original do dia (como a antiga aba Ontem); dia de hoje = original parcial (como a antiga Hoje)."""
    if dia < datetime.now().strftime("%Y-%m-%d"):
        return dia
    hh, mm = hora_fim[:2], hora_fim[3:5]
    return f"{dia}_HOJE_ate_{hh}h" + ("" if mm == "00" else mm)


def sufixo_regional():
    """SPS->SPS (padrão) não muda os nomes; outra combinação ganha _<ORIGEM> (iguais) ou _<ORIGEM>-<DESTINO>."""
    if REG_ORIGEM == REG_DESTINO:
        return "" if REG_ORIGEM == "SPS" else f"_{REG_ORIGEM}"
    return f"_{REG_ORIGEM}-{REG_DESTINO}"


def arquivo_brdrive(dia, dia_fim=None):
    nome = dia if not dia_fim or dia_fim == dia else f"{dia}_a_{dia_fim}"
    return os.path.join(PASTA_RELATORIO, f"Relatorio_BRDrive_{nome}{sufixo_regional()}.xlsx")


MESES_SIMULTANEOS = 1   # o JMS só aceita UMA exportação por vez por usuário (code 1000002): não aumentar


def meses_do_periodo(dia, dia_fim):
    """Quebra o período em blocos de no máximo 1 mês: [(ini, fim), ...] com 'AAAA-MM-DD'."""
    d1, d2 = datetime.strptime(dia, "%Y-%m-%d").date(), datetime.strptime(dia_fim, "%Y-%m-%d").date()
    blocos = []
    while d1 <= d2:
        prox = (d1.replace(day=1) + timedelta(days=32)).replace(day=1)   # 1º dia do mês seguinte
        fim = min(d2, prox - timedelta(days=1))
        blocos.append((d1.strftime("%Y-%m-%d"), fim.strftime("%Y-%m-%d")))
        d1 = prox
    return blocos


def baixar_periodo(jms, dia, dia_fim, log=print, parar=None):
    """Baixa o relatório mês a mês e junta tudo. Devolve bytes (1 bloco) ou {"titulo", "linhas"} (vários), ou None."""
    blocos = meses_do_periodo(dia, dia_fim)
    if len(blocos) == 1:
        conteudo, _ = jms.baixar_relatorio(f"{dia} 00:00:00", f"{dia_fim} 23:59:59", log, parar)
        return conteudo
    # vários meses: um por vez (o JMS recusa exportações simultâneas do mesmo usuário - testado 2026-12-10)
    falhou = threading.Event()   # um mês deu erro: os que ainda não começaram nem pedem exportação

    def um_mes(n, a, b):
        if falhou.is_set() or (parar is not None and parar.is_set()):
            return None
        log(f"Mês {n}/{len(blocos)}: partida planejada de {a} a {b}...")
        conteudo, _ = jms.baixar_relatorio(f"{a} 00:00:00", f"{b} 23:59:59", lambda m: log(f"Mês {n}/{len(blocos)}: {m}"), parar)
        if not conteudo:
            log(f"Mês {n}/{len(blocos)}: nenhuma viagem.")
            return []
        ws = openpyxl.load_workbook(BytesIO(conteudo)).worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        log(f"Mês {n}/{len(blocos)}: {max(len(rows) - 1, 0)} linhas.")
        return (ws.title, rows)

    res = {}
    with ThreadPoolExecutor(max_workers=min(MESES_SIMULTANEOS, len(blocos))) as ex:
        futs = {ex.submit(um_mes, n, a, b): n for n, (a, b) in enumerate(blocos, 1)}
        try:
            for f in as_completed(futs):
                res[futs[f]] = f.result()
                feitos = len(res)
                if feitos < len(blocos) and MESES_SIMULTANEOS > 1:
                    log(f"Download: {feitos} de {len(blocos)} meses prontos.")
        except BaseException:
            falhou.set()
            for f in futs:
                f.cancel()
            raise
    if parar is not None and parar.is_set():
        raise ErroJMS("Download parado pelo usuário (nada foi salvo).")
    titulo, linhas = None, []
    for n in range(1, len(blocos) + 1):   # junta na ordem dos meses
        r = res.get(n)
        if not r:
            continue
        nome_aba, rows = r
        if not rows:
            continue
        ws_title = nome_aba
        cab = [str(c if c is not None else "").strip() for c in rows[0]]
        if titulo is None:
            titulo, cab0 = ws_title, cab
            linhas.append(rows[0])
        elif cab != cab0:   # colunas em outra ordem: reordena pelo nome
            idx = [cab.index(c) if c in cab else None for c in cab0]
            rows = [rows[0]] + [[r[i] if i is not None else None for i in idx] for r in rows[1:]]
        linhas.extend(rows[1:])
    log(f"Download concluído: {len(linhas) - 1 if linhas else 0} linhas em {len(blocos)} meses.")
    return {"titulo": titulo, "linhas": linhas} if titulo else None


def arquivo_original(chave):
    return os.path.join(PASTA_RELATORIO, f"Relatorio_ORIGINAL_{chave}.xlsx")


def salvar_xlsx(wb, caminho):
    tmp = caminho + ".tmp.xlsx"
    wb.save(tmp)
    try:
        os.replace(tmp, caminho)
    except PermissionError:
        os.remove(tmp)
        raise ErroJMS(f"Não consegui salvar {os.path.basename(caminho)}: feche a planilha no Excel e tente de novo.")


def baixar(jms, dia, hora_ini="00:00", hora_fim="23:59", log=print, modo="brdrive", dia_fim=None, parar=None):
    """dia/dia_fim = 'AAAA-MM-DD' (período de partida planejada; dia_fim vazio = só um dia); horas 'HH:MM'.
    Baixa o período inteiro (mês a mês) e cria pendências só para os IDs cuja 1ª partida planejada está entre
    dia hora_ini:00 e dia_fim hora_fim:59."""
    dia_fim = dia_fim or dia
    um_dia = dia_fim == dia
    dia_todo = hora_ini == "00:00" and hora_fim == "23:59"
    janela = f"{hora_ini} até {hora_fim}"
    periodo = dia if um_dia else f"{dia} a {dia_fim}"
    log(f"[{MODOS[modo]['nome']}] baixando relatório da partida planejada em {periodo} ({janela}) · regional {REGIONAL} (origem->destino)...")
    conteudo = baixar_periodo(jms, dia, dia_fim, log, parar)
    if not conteudo:
        log(f"Nenhuma viagem com partida planejada em {periodo}.")
        e = carregar_estado()
        e["pendentes"][modo] = {"dia": dia, "dia_fim": dia_fim, "janela": janela, "itens": [], "pont": [], "cancelar": [], "arquivo": "",
                                "regional": REGIONAL,
                                "baixado": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
        salvar_estado(e)
        return e["pendentes"][modo]
    limite, inicio = (None, None) if dia_todo else (f"{dia_fim} {hora_fim}:59", f"{dia} {hora_ini}:00")
    log("Processando o relatório...")
    wb, pendentes, info = processar(conteudo, limite, inicio, com_franqueado=True)   # Franqueado entra na batida
    # pontualidade do mesmo relatório (batidas Concluído atrasadas), só dos IDs na mesma janela de horário
    try:
        _, pont, _ = processar_pontualidade(conteudo, com_franqueado=True)
        if limite:
            pont = [p for p in pont if p["partida_id"] and inicio <= p["partida_id"] <= limite]
    except Exception as ex:
        pont = []
        log(f"ERRO ao calcular a pontualidade: {ex}")
    os.makedirs(PASTA_RELATORIO, exist_ok=True)
    arq_rel = arquivo_brdrive(dia, dia_fim)
    log(f"Salvando {os.path.basename(arq_rel)}...")
    salvar_xlsx(wb, arq_rel)
    # 1ª extração do dia = original para as multas (nunca sobrescrito); só quando é um dia só
    e = carregar_estado()
    if um_dia:
        chave = chave_original(dia, hora_fim) + sufixo_regional()
        arq = arquivo_original(chave)
        if dia not in ORIGINAIS_A_PARTE and chave not in e["originais"] and not os.path.exists(arq):
            wb_multas, _, _ = processar(conteudo, limite, inicio)   # planilha de multas SEM Franqueado
            salvar_xlsx(wb_multas, arq)
            e["originais"][chave] = {"arquivo": arq, "quando": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
            log(f"Original para multas guardado: {os.path.basename(arq)}")
    e["pendentes"][modo] = {"dia": dia, "dia_fim": dia_fim, "janela": janela, "itens": pendentes, "pont": pont,
                            "cancelar": info["cancelar"], "status_ids": info["status_ids"],
                            "hora_ini": hora_ini, "hora_fim": hora_fim, "regional": REGIONAL,
                            "arquivo": arq_rel, "baixado": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
    salvar_estado(e)
    com_hora = sum(1 for p in pendentes if p["hora"] and STATUS_LOTE.match(p["status"]))
    log(f"Regional {REGIONAL}: {info['mantidas']} de {info['lidas']} linhas mantidas. Pendências: {len(pendentes)} "
        f"({com_hora} com horário)" + (f"; {info['ids_fora']} IDs fora de {janela} ficaram de fora" if limite else "") + "."
        + f" Pontualidade: {len(pont)} batidas Concluído com atraso.")
    regs = sorted(ULTIMAS_REGIONAIS.items(), key=lambda kv: -kv[1])
    log("Regionais no relatório (saída->chegada: linhas): " + ", ".join(f"{k}: {v}" for k, v in regs[:15])
        + (f" ... (+{len(regs) - 15})" if len(regs) > 15 else ""))
    return e["pendentes"][modo]


def fila_pont_modo(modo, tolerancia, maximo, tipo=None):
    """Batidas atrasadas (pontualidade) do relatório da aba que entram no ajuste: atraso > tolerancia e <= maximo,
    com novo horário, filtro de tipo e ainda não ajustadas."""
    itens = (carregar_estado()["pendentes"].get(modo) or {}).get("pont", [])
    feitas = ajustadas()
    return [p for p in itens if p["novo"] and na_janela(p, tolerancia, maximo) and (not tipo or p["tipo"] == tipo)
            and f'{p["tarefa"]}|{p["tipo"]}|{p["base"]}|{p["novo"]}' not in feitas]


TIPOS_FILTRO = {"Todas": None, "Só saída": "saida", "Só chegada": "chegada"}


def fila_lote(modo, tipo=None):
    """tipo = None (todas), "saida" ou "chegada" (filtro de tipo de batida)."""
    e = carregar_estado()
    itens = (e["pendentes"].get(modo) or {}).get("itens", [])
    feitas = chaves_feitas(e)
    fila = [p for p in itens if p["hora"] and STATUS_LOTE.match(p["status"]) and (not tipo or p["tipo"] == tipo)
            and chave_item(p) not in feitas
            and not (p["tipo"] == "chegada" and em_transito(p["status"]) and not chegada_planejada_passou(p["chegada_prevista"]))]
    fila.sort(key=lambda p: 0 if p["tipo"] == "saida" else 1)   # saídas antes das chegadas
    return fila


def bater_todas(jms, modo, parar, log=print, progresso=None, tipo=None):
    fila = fila_lote(modo, tipo)
    cont = {"ok": 0, "puladas": 0, "erros": 0, "feitas": 0}
    sem_ajuste = set()   # tarefas cuja saída do ajuste de dia não foi regravada (a chegada dela não é batida)
    total = len(fila)
    log(f"Lote {MODOS[modo]['nome']}{' - só ' + ('saídas' if tipo == 'saida' else 'chegadas') if tipo else ''}: "
        f"{total} batidas na fila.")

    def rodar(lista, ultima_vez):
        """Bate a lista. Devolve as que a trava achou fora da ordem (para tentar de novo) ou None se parou."""
        adiadas = []
        for p in lista:
            if parar.is_set():
                log("Parado pelo usuário.")
                return None
            rotulo = f'{p["tarefa"]} {"Saída" if p["tipo"] == "saida" else "Chegada"} {p["base"]} {p["hora"]}'
            if p.get("esperado"):
                rotulo += f' (regrava {p["esperado"]} - {"ordem por base" if p.get("ordem_base") else "ajuste de dia"})'
            if p.get("depende_saida") and p["tarefa"] in sem_ajuste:
                cont["puladas"] += 1
                log(f"PULADA {rotulo}: a saída não foi gravada no horário planejado (ajuste de dia), então a chegada não é batida")
                continue
            certo = False
            try:
                if p.get("esperado"):
                    r = jms.bater(p["tarefa"], p["tipo"], p["hora"], p["base"], esperado=p["esperado"])
                else:
                    r = jms.bater(p["tarefa"], p["tipo"], p["hora"], p["base"], so_se_vazio=True)
                if r.get("pulada") and r.get("incoerente") and not ultima_vez:
                    adiadas.append(p)   # pode ficar coerente depois que as outras batidas da viagem forem gravadas
                    log(f"ADIADA {rotulo}: {r['motivo']} - tenta de novo no fim")
                elif r.get("pulada"):
                    cont["puladas"] += 1
                    log(f"PULADA {rotulo}: {r['motivo']}")
                elif r["confirmado"]:
                    cont["ok"] += 1
                    certo = True
                    log(f"✔ {rotulo}")
                else:
                    cont["erros"] += 1
                    log(f"NÃO CONFIRMADA {rotulo}: JMS mostra {r['gravado'] or 'vazio'}")
            except SessaoExpirada as ex:
                cont["erros"] += 1
                log(f"ERRO {rotulo}: {ex} - lote interrompido.")
                return None
            except Exception as ex:   # segue para a próxima
                cont["erros"] += 1
                log(f"ERRO {rotulo}: {ex}")
            if p["tipo"] == "saida" and not certo and p not in adiadas:   # chegada do ajuste de dia depende desta saída
                sem_ajuste.add(p["tarefa"])
            if p not in adiadas:
                cont["feitas"] += 1
            if progresso:
                progresso(min(cont["feitas"], total), total, cont["ok"], cont["puladas"], cont["erros"])
            time.sleep(0.8)
        return adiadas

    adiadas = rodar(fila, False)
    if adiadas:
        if cont["ok"]:
            log(f"Repetindo {len(adiadas)} batida(s) que estavam fora da ordem antes das outras serem gravadas...")
            rodar(adiadas, True)
        else:
            cont["puladas"] += len(adiadas)
            log(f"{len(adiadas)} batida(s) continuam fora da ordem no JMS - nada foi gravado nelas.")
    log(f"Fim do lote: {cont['ok']} gravadas, {cont['puladas']} puladas, {cont['erros']} erros (de {total}).")
    return cont["ok"], cont["puladas"], cont["erros"]


def cancelados_ok():
    """IDs já cancelados e confirmados pelo robô."""
    return {c["tarefa"] for c in carregar_estado().get("cancelados", []) if c.get("confirmado")}


def fila_cancelar(modo):
    """IDs do relatório da aba ainda Planejado / Programado e não cancelados pelo robô.
    (O JMS é conferido antes de cada cancelamento.)"""
    ja = cancelados_ok()
    d = carregar_estado()["pendentes"].get(modo) or {}
    lista = d.get("cancelar")
    if lista is None:   # relatório baixado antes desta versão: monta pelos status das pendências
        lista, vistos = [], set()
        for p in d.get("itens", []):
            if p["tarefa"] not in vistos and re.match(r"^(Planejado|Programado)", p.get("status") or "", re.I):
                vistos.add(p["tarefa"])
                lista.append({"tarefa": p["tarefa"], "nome": p.get("nome", ""), "status": p["status"],
                              "placa": p.get("placa", ""), "lacre": "", "dia": d.get("dia", "")})
    return [c for c in lista if c["tarefa"] not in ja]


def rodada_automatica(jms, modo, dia, parar, log=print, pont_jan=None):
    """Modo automático: dia inteiro (00:00-23:59) -> baixar, bater todas, pontualidade (se pont_jan) e conferência
    final (bate o que faltar + cancela Planejado/Programado). Sem confirmação."""
    log(f"AUTOMÁTICO: início da rodada (partida planejada em {dia}).")
    baixar(jms, dia, "00:00", "23:59", log, modo, dia, parar)
    if fila_lote(modo) and not parar.is_set():
        bater_todas(jms, modo, parar, log)
    if pont_jan and not parar.is_set():
        fila = fila_pont_modo(modo, *pont_jan)
        if fila:
            ajustar_pontualidade(jms, fila, parar, log)
    if not parar.is_set():
        conferencia_final(jms, modo, parar, log, pont_jan)
    log("AUTOMÁTICO: fim da rodada.")


def conferencia_final(jms, modo, parar, log=print, pont_jan=None):
    """Fim do Bater todas: baixa o relatório DE NOVO (estado real do JMS agora, mesmo período e horário), cancela todo
    ID que continua Planejado / Programado e avisa no registro quem não ficou Concluído nem Cancelado."""
    d = carregar_estado()["pendentes"].get(modo) or {}
    if not d.get("dia"):
        return
    ini, fim = d.get("hora_ini"), d.get("hora_fim")
    if not ini or not fim:
        jan = re.findall(r"\d{2}:\d{2}", d.get("janela") or "")
        ini, fim = (jan + ["00:00", "23:59"])[:2] if len(jan) == 2 else ("00:00", "23:59")
    log("Conferência final: consultando 100% das viagens no JMS de novo...")
    baixar(jms, d["dia"], ini, fim, log, modo, d.get("dia_fim") or d["dia"], parar)
    # 1º bate o que apareceu no relatório novo (Em Trânsito fecha com a batida de chegada; nunca conclusão forçada)
    ok = 0
    if fila_lote(modo) and not parar.is_set():
        log("Conferência final: batendo o que ainda falta no relatório novo...")
        ok, _, _ = bater_todas(jms, modo, parar, log)
        if ok and pont_jan and not parar.is_set():   # as batidas que acabaram de entrar também passam pela pontualidade
            log("Conferência final: baixando de novo para a pontualidade ver as batidas que acabaram de entrar...")
            baixar(jms, d["dia"], ini, fim, log, modo, d.get("dia_fim") or d["dia"], parar)
    # pontualidade de novo no relatório novo (pega as batidas atrasadas gravadas neste lote)
    if pont_jan and not parar.is_set():
        fila_pt = fila_pont_modo(modo, *pont_jan)
        if fila_pt:
            log("Conferência final: ajustando a pontualidade do relatório novo...")
            ok_pt, _, _ = ajustar_pontualidade(jms, fila_pt, parar, log)
            ok += ok_pt
    lista = fila_cancelar(modo)
    # 100%: também a Gestão de tarefas do JMS (pega Planejado/Programado que o relatório consolidado não traz)
    gestao = []
    if not parar.is_set():
        try:
            log("Conferência final: consultando a Gestão de tarefas (Planejado e Programado) do período...")
            ja_c = cancelados_ok() | {c["tarefa"] for c in lista}
            gestao = [g for g in jms.listar_abertas(d["dia"], d.get("dia_fim") or d["dia"], log) if g["tarefa"] not in ja_c]
            log(f"Gestão de tarefas: {len(gestao)} IDs Planejado/Programado a mais que o relatório não trouxe."
                + (" " + "; ".join(g["tarefa"] for g in gestao) if gestao else ""))
        except SessaoExpirada:
            raise
        except Exception as ex:
            log(f"ERRO ao consultar a Gestão de tarefas: {ex}")
    lista = lista + gestao
    if lista and not parar.is_set():
        cancelar_todas(jms, d["dia"], lista, parar, log)
    if ok and not parar.is_set():   # houve batida agora: consulta de novo para o resumo refletir o JMS
        log("Conferência final: consultando de novo para o resumo...")
        baixar(jms, d["dia"], ini, fim, log, modo, d.get("dia_fim") or d["dia"], parar)
    ja = cancelados_ok()
    e = carregar_estado()
    dd = e["pendentes"].get(modo) or {}
    feitas = {f'{h["tarefa"]}|{h["tipo"]}|{h["estacao"]}' for h in e["historico"] if h.get("confirmado")}
    manuais = sorted({p["tarefa"] for p in dd.get("itens", []) if not p["hora"] and p["tarefa"] not in ja
                      and STATUS_LOTE.match(p["status"]) and f'{p["tarefa"]}|{p["tipo"]}|{p["base"]}' not in feitas})
    if manuais:
        log(f"ATENÇÃO: {len(manuais)} IDs ainda com batida faltando sem regra de horário (bater manual): " + "; ".join(manuais))
    if pont_jan:
        resto = sorted({p["tarefa"] for p in fila_pont_modo(modo, *pont_jan)})
        manual_pt = sorted({p["tarefa"] for p in dd.get("pont", []) if not p["novo"] and na_janela(p, *pont_jan)})
        if resto or manual_pt:
            log(f"ATENÇÃO: pontualidade - {len(resto)} IDs não ajustados e {len(manual_pt)} manuais: "
                + "; ".join(resto + manual_pt) + " (veja as linhas PULADA/ERRO acima)")
    st = dd.get("status_ids", {})
    sobra = {t: s for t, s in st.items() if t not in ja and not re.match(r"^(Conclu|Cancel)", s, re.I)}
    sobra.update({g["tarefa"]: g["status"] + " - Gestão de tarefas" for g in gestao if g["tarefa"] not in ja})
    if sobra:
        log(f"ATENÇÃO: {len(sobra)} IDs NÃO ficaram Concluído nem Cancelado: "
            + "; ".join(f"{t} ({s})" for t, s in sorted(sobra.items())))
    else:
        log(f"Conferência final OK: todos os {len(st)} IDs do período estão Concluído ou Cancelado.")


def cancelar_todas(jms, dia, lista, parar, log=print):
    """Cancela no JMS os IDs Planejado / Programado sem lacre do relatório do dia (confere cada um antes)."""
    ok = puladas = erros = 0
    log(f"Cancelamento {dia}: {len(lista)} IDs ainda Planejado ou Programado.")
    for p in lista:
        if parar.is_set():
            log("Parado pelo usuário.")
            break
        rotulo = f'{p["tarefa"]} {p["nome"]} ({p["status"]}, {p["lacre"]})'
        try:
            r = jms.cancelar(p["tarefa"], p["dia"] if re.match(r"^\d{4}-\d{2}-\d{2}$", p.get("dia") or "") else dia)
            if r.get("pulada"):
                puladas += 1
                log(f"PULADA (cancelar) {rotulo}: {r['motivo']}")
            elif r["confirmado"]:
                ok += 1
                log(f"✔ CANCELADA {rotulo}")
            else:
                erros += 1
                log(f"NÃO CONFIRMADA (cancelar) {rotulo}: o JMS não mostra como Cancelado")
        except SessaoExpirada as ex:
            erros += 1
            log(f"ERRO (cancelar) {rotulo}: {ex} - cancelamento interrompido.")
            break
        except Exception as ex:
            erros += 1
            log(f"ERRO (cancelar) {rotulo}: {ex}")
        time.sleep(0.8)
    log(f"Fim do cancelamento {dia}: {ok} canceladas, {puladas} puladas, {erros} erros (de {len(lista)}).")
    return ok, puladas, erros


# ----------------------------------------------------------------------------- pontualidade (ajuste de batidas atrasadas)
TOLERANCIA_MIN = 15    # até 15 min depois do planejado = pontual (não mexe)
ATRASO_MAX_MIN = 20    # passou da tolerância e até 20 min de atraso = ajusta para planejado - 20


def processar_pontualidade(conteudo, com_franqueado=False):
    """Viagens Concluído: uma linha por batida (saída e chegada) com planejado, batida atual, atraso e o novo
    horário (planejado - 20 min). A janela de tolerância/atraso máximo é aplicada depois (na tela e no lote)."""
    novo, cab, col, dados, filtradas = limpar(conteudo, com_franqueado)
    i_tarefa, i_nome, i_status = col("Número da tarefa"), col("Nome da tarefa"), col("Status da tarefa")
    i_placa, i_transp = col("Placa do veículo"), col("Nome completo do transportador")
    i_orig, i_dest = col("Nome de estação de partida"), col("Nome de estação de chegada")
    i_part, i_prev = col("Tempo de partida planejada"), col("Horário previsto de chegada")   # 1ª "previsto" = planejada
    i_saida, i_cheg = col(COL_SAIDA), col(COL_CHEGADA)
    M = timedelta(minutes=MINUTOS)
    agora = datetime.now()
    primeira = {}   # 1ª partida planejada de cada ID (viagem com várias paradas = 1 linha por trecho)
    for r in filtradas:
        d, t = ler_data(r[i_part]), str(r[i_tarefa] or "")
        if d and (t not in primeira or d < primeira[t]):
            primeira[t] = d
    itens, concluidas = [], 0
    for r in filtradas:
        if not status_curto(r[i_status]).startswith("Conclu"):
            continue
        concluidas += 1
        s_real, c_real = ler_data(r[i_saida]), ler_data(r[i_cheg])
        s_plan, c_plan = ler_data(r[i_part]), ler_data(r[i_prev])
        s_novo = s_plan - M if s_plan else None
        c_novo = c_plan - M if c_plan else None
        base = {"tarefa": str(r[i_tarefa] or ""), "nome": str(r[i_nome] or ""), "placa": r[i_placa] or "",
                "transportador": r[i_transp] or "",
                "partida_id": fmt(primeira[str(r[i_tarefa] or "")]) if str(r[i_tarefa] or "") in primeira else ""}
        for tipo, real, plan, nv, est in (("saida", s_real, s_plan, s_novo, r[i_orig]), ("chegada", c_real, c_plan, c_novo, r[i_dest])):
            if not real or not plan:
                continue
            atraso = round((real - plan).total_seconds() / 60, 1)
            if atraso <= 0:
                continue
            obs = f'{"partida" if tipo == "saida" else "chegada"} planejada - {MINUTOS} min'
            ruim = lambda d: (tipo == "saida" and c_real and d >= c_real) or (tipo == "chegada" and s_real and d <= s_real)
            if nv > agora:
                nv, obs = None, f"MANUAL: novo horário ficaria no futuro"
            elif ruim(nv) and not ruim(plan) and plan <= agora:
                nv, obs = plan, (f'{"partida" if tipo == "saida" else "chegada"} planejada (exata; planejado - {MINUTOS} '
                                 f'ficaria {"depois da chegada" if tipo == "saida" else "antes da saída"})')
            elif tipo == "saida" and c_real and nv >= c_real:
                nv, obs = None, f"MANUAL: novo horário {fmt(s_novo)} ficaria depois da chegada ({fmt(c_real)})"
            elif tipo == "chegada" and s_real and nv <= s_real:
                nv, obs = None, f"MANUAL: novo horário {fmt(c_novo)} ficaria antes da saída ({fmt(s_real)})"
            itens.append({**base, "tipo": tipo, "base": est or "", "planejado": fmt(plan), "real": fmt(real),
                          "atraso": atraso, "novo": fmt(nv) if nv else "", "obs": obs})
    itens.sort(key=lambda p: (p["tarefa"], 0 if p["tipo"] == "saida" else 1))
    return novo, itens, {"mantidas": len(filtradas), "lidas": len(dados), "concluidas": concluidas}


def na_janela(p, tolerancia=TOLERANCIA_MIN, maximo=ATRASO_MAX_MIN):
    return tolerancia < p["atraso"] <= maximo


def aba_atrasos(wb, itens, titulo="Atrasos"):
    wa = wb.create_sheet(titulo)
    cab = ["Número da tarefa", "Nome da tarefa", "Placa do veículo", "Nome completo do transportador", "Batida", "Base",
           "Planejado", "Batida atual", "Atraso (min)", f"Novo horário (planejado - {MINUTOS})", "Observação"]
    wa.append(cab)
    for p in itens:
        wa.append([p["tarefa"], p["nome"], p["placa"], p["transportador"], "Saída" if p["tipo"] == "saida" else "Chegada",
                   p["base"], p["planejado"], p["real"], p["atraso"], p["novo"] or "MANUAL", p["obs"]])
    for i, c in enumerate(cab, 1):
        wa.column_dimensions[get_column_letter(i)].width = min(max(len(c), 12), 40)
    wa.auto_filter.ref = wa.dimensions
    return wa


def pontualidade_viagem(v):
    """Itens de pontualidade de UMA viagem consultada no JMS (lote de IDs): saída em cada parada menos a última
    (vs partida planejada da parada), chegada em cada parada menos a 1ª (vs chegada planejada). Mesma regra do relatório."""
    M = timedelta(minutes=MINUTOS)
    agora = datetime.now()
    L = v["paradas"]
    base = {"tarefa": v["tarefa"], "nome": v.get("nome") or "", "placa": v.get("placa") or "", "transportador": "",
            "partida_id": fmt(ler_data(L[0]["partida_planejada"])) if ler_data(L[0]["partida_planejada"]) else ""}
    itens = []
    for i, s in enumerate(L):
        for tipo in ("saida", "chegada"):
            if (tipo == "saida" and i == len(L) - 1) or (tipo == "chegada" and i == 0):
                continue
            real = ler_data(s["saida"] if tipo == "saida" else s["chegada"])
            plan = ler_data(s["partida_planejada"] if tipo == "saida" else s["chegada_planejada"])
            if not real or not plan:
                continue
            atraso = round((real - plan).total_seconds() / 60, 1)
            if atraso <= 0:
                continue
            nv = plan - M
            obs = f'{"partida" if tipo == "saida" else "chegada"} planejada - {MINUTOS} min'
            lim_cheg = ler_data(L[i + 1]["chegada"]) if tipo == "saida" else None     # chegada na próxima parada
            lim_saida = ler_data(L[i - 1]["saida"]) if tipo == "chegada" else None    # saída da parada anterior
            if nv > agora:
                nv, obs = None, "MANUAL: novo horário ficaria no futuro"
            elif lim_cheg and nv >= lim_cheg:
                nv, obs = None, f"MANUAL: novo horário {fmt(plan - M)} ficaria depois da chegada ({fmt(lim_cheg)})"
            elif lim_saida and nv <= lim_saida:
                nv, obs = None, f"MANUAL: novo horário {fmt(plan - M)} ficaria antes da saída ({fmt(lim_saida)})"
            elif tipo == "saida" and i > 0 and ler_data(s["chegada"]) and nv <= ler_data(s["chegada"]):
                nv, obs = None, f"MANUAL: novo horário {fmt(plan - M)} ficaria antes da chegada nesta parada ({fmt(ler_data(s['chegada']))})"
            itens.append({**base, "tipo": tipo, "base": s["nome"] or "", "planejado": fmt(plan), "real": fmt(real),
                          "atraso": atraso, "novo": fmt(nv) if nv else "", "obs": obs})
    return itens


def consultar_pontualidade_ids(jms, ids, parar=None, log=print, progresso=None):
    """Lote de IDs colados: consulta cada um no JMS e monta a lista da pontualidade (substitui a busca por data).
    Salva Relatorio/Pontualidade_lote_<data hora>.xlsx (aba Atrasos)."""
    log(f"[Pontualidade] consultando {len(ids)} IDs no JMS...")
    itens, erros = [], []
    for n, t in enumerate(ids, 1):
        if parar is not None and parar.is_set():
            log("Consulta parada pelo usuário.")
            break
        try:
            itens.extend(pontualidade_viagem(jms.consultar_viagem(t)))
        except SessaoExpirada:
            raise
        except Exception as ex:
            erros.append(t)
            log(f"ERRO {t}: {ex}")
        if progresso:
            progresso(n, len(ids))
    itens.sort(key=lambda p: (ids.index(p["tarefa"]) if p["tarefa"] in ids else 0, 0 if p["tipo"] == "saida" else 1))
    agora = datetime.now()
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    aba_atrasos(wb, itens)
    os.makedirs(PASTA_RELATORIO, exist_ok=True)
    arq = os.path.join(PASTA_RELATORIO, f"Pontualidade_lote_{agora:%Y-%m-%d_%H%M%S}.xlsx")
    salvar_xlsx(wb, arq)
    e = carregar_estado()
    e["pontualidade"] = {"dia": "", "lote": len(ids), "ids_erro": erros, "itens": itens, "arquivo": arq,
                         "baixado": agora.strftime("%d/%m/%Y %H:%M:%S")}
    salvar_estado(e)
    log(f"Consulta concluída: {len(ids)} IDs, {len(itens)} batidas com atraso"
        + (f", {len(erros)} IDs com erro" if erros else "") + f". Planilha: {os.path.basename(arq)}")
    return e["pontualidade"]


def baixar_pontualidade(jms, dia, log=print):
    """dia = 'AAAA-MM-DD' (partida planejada). Salva Relatorio/Pontualidade_<dia>.xlsx (+ aba Atrasos)."""
    log(f"[Pontualidade] baixando relatório da partida planejada em {dia}...")
    conteudo, total = jms.baixar_relatorio(f"{dia} 00:00:00", f"{dia} 23:59:59", log)
    e = carregar_estado()
    if not conteudo:
        log(f"Nenhuma viagem com partida planejada em {dia}.")
        e["pontualidade"] = {"dia": dia, "itens": [], "baixado": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
        salvar_estado(e)
        return e["pontualidade"]
    wb, itens, info = processar_pontualidade(conteudo)
    aba_atrasos(wb, itens)
    os.makedirs(PASTA_RELATORIO, exist_ok=True)
    salvar_xlsx(wb, os.path.join(PASTA_RELATORIO, f"Pontualidade_{dia}.xlsx"))
    # 1ª extração do dia na pontualidade = original (antes de qualquer ajuste), nunca sobrescrito
    chave = f"{dia}_PONTUALIDADE"
    arq = arquivo_original(chave)
    if chave not in e["originais"] and not os.path.exists(arq):
        salvar_xlsx(wb, arq)
        e["originais"][chave] = {"arquivo": arq, "quando": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
        log(f"Original da pontualidade guardado: {os.path.basename(arq)}")
    e["pontualidade"] = {"dia": dia, "itens": itens, "baixado": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
    salvar_estado(e)
    janela = sum(1 for p in itens if na_janela(p))
    log(f"{info['concluidas']} trechos Concluído; {len(itens)} batidas com atraso; "
        f"{janela} entre {TOLERANCIA_MIN} e {ATRASO_MAX_MIN} min (janela padrão).")
    return e["pontualidade"]


def ajustadas():
    """Chaves tarefa|tipo|estacao|hora já gravadas e confirmadas (para marcar ✔ na lista)."""
    return {f'{h["tarefa"]}|{h["tipo"]}|{h["estacao"]}|{h["hora"]}' for h in carregar_estado()["historico"] if h.get("confirmado")}


def ajustar_pontualidade(jms, itens, parar, log=print, progresso=None):
    """Regrava as batidas atrasadas com o novo horário. Só grava se a batida no JMS ainda é a do relatório."""
    fila = sorted([p for p in itens if p["novo"]], key=lambda p: 0 if p["tipo"] == "saida" else 1)
    ok = puladas = erros = 0
    log(f"Ajuste de pontualidade: {len(fila)} batidas na fila.")
    for n, p in enumerate(fila, 1):
        if parar.is_set():
            log("Parado pelo usuário.")
            break
        rotulo = f'{p["tarefa"]} {"Saída" if p["tipo"] == "saida" else "Chegada"} {p["base"]} {p["real"]} → {p["novo"]}'
        try:
            r = jms.bater(p["tarefa"], p["tipo"], p["novo"], p["base"], esperado=p["real"])
            # incoerente com a outra batida no JMS: tenta o planejado EXATO (se ainda for antes da batida atual)
            if r.get("incoerente") and p.get("planejado") and p["planejado"] != p["novo"] \
                    and ler_data(p["planejado"]) < ler_data(p["real"]):
                log(f"{rotulo}: {r['motivo']} - tentando o planejado exato {p['planejado']}")
                rotulo = f'{p["tarefa"]} {"Saída" if p["tipo"] == "saida" else "Chegada"} {p["base"]} {p["real"]} → {p["planejado"]}'
                r = jms.bater(p["tarefa"], p["tipo"], p["planejado"], p["base"], esperado=p["real"])
            if r.get("pulada"):
                puladas += 1
                log(f"PULADA {rotulo}: {r['motivo']}")
            elif r["confirmado"]:
                ok += 1
                log(f"✔ {rotulo}")
            else:
                erros += 1
                log(f"NÃO CONFIRMADA {rotulo}: JMS mostra {r['gravado'] or 'vazio'}")
        except SessaoExpirada as ex:
            erros += 1
            log(f"ERRO {rotulo}: {ex} - ajuste interrompido.")
            break
        except Exception as ex:
            erros += 1
            log(f"ERRO {rotulo}: {ex}")
        if progresso:
            progresso(n, len(fila), ok, puladas, erros)
        time.sleep(0.8)
    log(f"Fim do ajuste: {ok} gravadas, {puladas} puladas, {erros} erros (de {len(fila)}).")
    return ok, puladas, erros
