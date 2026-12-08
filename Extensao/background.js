// Robô de saída e chegada: baixa o "Relatório consolidado da linha secundária" (dia anterior),
// limpa, lista as batidas pendentes e faz a batida manual confirmada pelo usuário no popup.
// Usa a sessão já logada no Chrome (token YL_TOKEN do localStorage da aba do JMS).
// Salva sempre com o mesmo nome em Downloads\JMS_Robo_saida_chegada
// (junção -> OneDrive\Documentos\Robo de saida e chegada\Relatorio).

importScripts("xlsx.full.min.js");

const GW = "https://gw.jtjms-br.com/transportation";
// LIMPEZA 1: mantém só linhas em que TODAS estas colunas têm exatamente o valor (ignora espaços nas pontas)
const FILTROS = {
  "Regional de saída do carro": "SPS",
  "Regional de chegada do carro": "SPS",
};
// LIMPEZA 2: remove a linha se a coluna COMEÇA com algum destes textos
// (ignora maiúsculas/minúsculas e espaços duplicados)
const EXCLUIR = {
  "Status da tarefa": ["Cancelado"],
  "Tipo de transportador": ["Franqueado"],
  "Nome completo do transportador": ["SPE - JET EXPRESS", "VOGAD TRANSPORTES", "ETC CLAUDIONOR DE OLIVEIRA"],
};
// BATIDAS PENDENTES: célula vazia = falta a batida
const COL_SAIDA = "Horário de check-out do codutor";      // (sic, nome do JMS) vazio -> falta batida de SAÍDA
const COL_CHEGADA = "Horário de check-in do motorista";  // vazio -> falta batida de CHEGADA
// colunas copiadas para a aba Pendencias
const COLS_PENDENCIA = ["Número da tarefa", "Nome da tarefa", "Status da tarefa", "Placa do veículo", "Nome completo do transportador",
  "Motorista", "Nome de estação de partida", "Nome de estação de chegada", "Tempo de partida planejada", "hora de lacre",
  COL_SAIDA, "Tempo real de chegada", COL_CHEGADA, "hora de deslacre"];
const ABA_PENDENCIAS = "Pendencias";
// HORÁRIO DA BATIDA (regra do usuário, 18/11/2026)
//  Saída:   hora de lacre; sem lacre e com Pedido mãe > 0 -> partida planejada - 20 min; senão manual
//  Chegada: hora de deslacre; sem deslacre e com Pedido mãe > 0 -> chegada prevista - 20 min; senão manual
// ("Horário previsto de chegada" aparece 2x no arquivo: a 1ª é a planejada, a 2ª é estimativa - usamos a 1ª)
const COL_PEDIDO_MAE = 'Número de " Pedido mãe"';
const MINUTOS_ANTES = 20;
const normalizar = (s) => String(s ?? "").replace(/\s+/g, " ").trim().toUpperCase();
const PASTA = "JMS_Robo_saida_chegada";
const ARQUIVO = "Relatorio_consolidado_linha_secundaria.xlsx";
const DIAS_ATRAS = 1;          // partida planejada: somente o dia (hoje - DIAS_ATRAS), 00:00:00 a 23:59:59 (1 = ontem)
// Dois modos (abas do popup). Cada um tem arquivo, pendências, lote e original próprios.
//  ontem: dia anterior inteiro.
//  hoje:  dia de hoje, mas só batidas dos IDs (Número da tarefa) cuja 1ª partida planejada é até HORA_LIMITE_HOJE.
const HORA_LIMITE_HOJE = "10:00:00";
const MODOS = {
  ontem: { diasAtras: 1, arquivo: ARQUIVO, sufixo: "", limite: null, nome: "ontem" },
  hoje: { diasAtras: 0, arquivo: "Relatorio_HOJE_linha_secundaria.xlsx", sufixo: "Hoje", limite: HORA_LIMITE_HOJE,
          nome: `hoje até ${HORA_LIMITE_HOJE.slice(0, 5)}` },
};
const modoCfg = (m) => MODOS[m] || MODOS.ontem;
const ROUTE_NAME = "transportSynthesizeReport";
const ROUTER_LIST = "%E8%BF%90%E5%8A%9B%E5%B9%B3%E5%8F%B0%3E%E6%94%AF%E7%BA%BF%E8%BF%90%E8%BE%93%3E%E6%94%AF%E7%BA%BF%E6%95%B0%E6%8D%AE%E6%8A%A5%E8%A1%A8%3E%E6%94%AF%E7%BA%BF%E8%BF%90%E8%BE%93%E7%BB%BC%E5%90%88%E6%8A%A5%E8%A1%A8";

// Tela "Gerenciamento de tarefas da linha secundária" (onde se faz a batida manual)
const ROUTE_TAREFAS = "branchTaskNew";
const ROUTER_TAREFAS = "%E8%BF%90%E5%8A%9B%E5%B9%B3%E5%8F%B0%3E%E6%94%AF%E7%BA%BF%E8%BF%90%E8%BE%93%3E%E6%94%AF%E7%BA%BF%E4%BB%BB%E5%8A%A1%E7%AE%A1%E7%90%86%3E%E6%94%AF%E7%BA%BF%E4%BB%BB%E5%8A%A1%E7%AE%A1%E7%90%86";
const TRACK_SAIDA = 1;     // confirmado em batidas.har (parada 1 = origem)
const TRACK_CHEGADA = 0;   // confirmado em "batidas chegada.har" (última parada = destino)
const CHEGADA_LIBERADA = true;

// ---------------------------------------------------------------------------
// APP DE DESKTOP (App\robo.py): a extensão só repassa o token da sessão do JMS para o app,
// e SOMENTE para este PC (127.0.0.1). Se o app estiver fechado, a falha é ignorada.
// 8765 = Robo de saida e chegada (App\robo.py) | 8766 = Robo de SM's (gerar SM pelo JMS)
const APP_TOKEN_URLS = ["http://127.0.0.1:8765/token", "http://127.0.0.1:8766/token"];
async function enviarTokenApp() {
  let token;
  try { token = await obterToken(); } catch (e) { return; }
  if (!token) return;
  for (const url of APP_TOKEN_URLS) {
    try {
      await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ token }) });
    } catch (e) { /* esse app esta fechado */ }
  }
}
chrome.alarms.create("tokenApp", { periodInMinutes: 0.5 });
chrome.alarms.onAlarm.addListener((a) => { if (a.name === "tokenApp") { enviarTokenApp(); verificarLogin(); } });

// ---------------------------------------------------------------------------
// SESSÃO DO JMS
// (1) Aba do JMS só do robô (fixada): recarregada a cada 20 min para manter a sessão em uso (não mexe nas abas do usuário).
// (2) Se o app diz que o JMS DESLOGOU (checkToken), mostra essa aba no login, PREENCHE usuário e senha (guardados só neste
//     PC, no popup da extensão) e clica em Entrar. O captcha que o JMS mostra fica para o usuário resolver.
const URL_JMS = "https://jmsbr.jtjms-br.com/";
chrome.alarms.create("manterJMS", { periodInMinutes: 20 });
chrome.alarms.onAlarm.addListener((a) => { if (a.name === "manterJMS") manterSessao(); });

async function appDeslogado() {
  try {
    const r = await fetch("http://127.0.0.1:8765/status");
    if (!r.ok) return null;
    return !!(await r.json()).deslogado;
  } catch (e) { return null; }   // app fechado
}

async function abaRobo(criar = true) {
  const { abaRoboId } = await chrome.storage.local.get("abaRoboId");
  if (abaRoboId) {
    try {
      const aba = await chrome.tabs.get(abaRoboId);
      if (/^https:\/\/jmsbr\.jtjms-br\.com\//.test(aba.url || aba.pendingUrl || "")) return aba;
    } catch (e) { /* aba fechada */ }
  }
  if (!criar) return null;
  const aba = await chrome.tabs.create({ url: URL_JMS, active: false, pinned: true });
  await chrome.storage.local.set({ abaRoboId: aba.id });
  return aba;
}

async function manterSessao() {
  if ((await appDeslogado()) !== false) return;   // app fechado ou JMS deslogado: nada a manter
  try {
    const aba = await abaRobo(true);
    const jan = await chrome.windows.get(aba.windowId);
    if (aba.active && jan.focused) return;           // o usuário está olhando esta aba: não recarrega
    await chrome.tabs.reload(aba.id);
  } catch (e) { console.log("manterSessao:", e); }
}

async function verificarLogin() {
  const deslogado = await appDeslogado();
  if (deslogado === null) return;
  if (!deslogado) {
    const { avisoLogin } = await chrome.storage.local.get("avisoLogin");
    if (avisoLogin) {   // logou de novo: limpa o aviso do ícone
      await chrome.storage.local.set({ avisoLogin: false });
      status("", "#1E8E3E", "JMS conectado de novo.");
    }
    return;
  }
  const { ultimaAberturaLogin = 0 } = await chrome.storage.local.get("ultimaAberturaLogin");
  if (Date.now() - ultimaAberturaLogin < 5 * 60 * 1000) return;   // no máximo 1 vez a cada 5 min
  await chrome.storage.local.set({ ultimaAberturaLogin: Date.now(), avisoLogin: true });
  try {
    const aba = await abaRobo(true);
    await chrome.tabs.update(aba.id, { active: true });
    await chrome.tabs.reload(aba.id);
    await chrome.windows.update(aba.windowId, { focused: true });
    status("OFF", "#E60012", "JMS deslogado: preenchendo o login; resolva o captcha.");
    await preencherLogin(aba.id);
  } catch (e) { console.log("verificarLogin:", e); }
}

async function esperarCarregar(tabId, ms = 30000) {
  const fim = Date.now() + ms;
  while (Date.now() < fim) {
    try { if ((await chrome.tabs.get(tabId)).status === "complete") return true; } catch (e) { return false; }
    await esperar(500);
  }
  return false;
}

async function preencherLogin(tabId) {
  const { loginJms } = await chrome.storage.local.get("loginJms");
  if (!loginJms || !loginJms.usuario || !loginJms.senha) {
    status("OFF", "#E60012", "JMS deslogado: faça login (usuário/senha não cadastrados no popup da extensão).");
    return;
  }
  await esperarCarregar(tabId);
  for (let tentativa = 0; tentativa < 10; tentativa++) {   // a tela de login é montada pelo JS da página
    await esperar(1500);
    let r;
    try {
      [r] = await chrome.scripting.executeScript({ target: { tabId }, args: [loginJms.usuario, loginJms.senha], func: (usuario, senha) => {
        const visivel = (el) => !!(el.offsetWidth || el.offsetHeight || el.getClientRects().length);
        const pwd = [...document.querySelectorAll('input[type="password"]')].find(visivel);
        if (!pwd) return "sem-tela";
        const campos = [...document.querySelectorAll("input")].filter((el) => visivel(el) && !el.disabled &&
          !["password", "hidden", "checkbox", "radio", "submit", "button"].includes((el.type || "").toLowerCase()));
        // usuário = o 1º campo de texto antes da senha
        const user = campos.find((el) => el.compareDocumentPosition(pwd) & Node.DOCUMENT_POSITION_FOLLOWING);
        if (!user) return "sem-usuario";
        const definir = (el, v) => {
          Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value").set.call(el, v);
          el.dispatchEvent(new Event("input", { bubbles: true }));
          el.dispatchEvent(new Event("change", { bubbles: true }));
        };
        definir(user, usuario);
        definir(pwd, senha);
        const botoes = [...document.querySelectorAll('button, input[type="submit"], [role="button"]')].filter(visivel);
        const entrar = botoes.find((b) => /entrar|login|acessar|登录|sign in/i.test((b.innerText || b.value || "").trim())) ||
                       botoes.find((b) => (b.type || "").toLowerCase() === "submit");
        if (!entrar) return "preenchido-sem-botao";
        setTimeout(() => entrar.click(), 400);
        return "ok";
      } });
    } catch (e) { continue; }   // página ainda carregando
    const res = r && r.result;
    if (res === "sem-tela") continue;
    status("OFF", "#E60012", res === "ok" ? "Login preenchido e Entrar clicado: resolva o captcha no JMS."
      : `Login: não consegui preencher (${res}). Faça o login manual.`);
    return;
  }
  status("OFF", "#E60012", "JMS deslogado: não achei a tela de login. Faça o login manual.");
}

// popup: salvar / consultar o login guardado (a senha nunca volta para o popup)
chrome.runtime.onMessage.addListener((msg, _de, responder) => {
  if (msg.acao === "salvarLogin") {
    chrome.storage.local.set({ loginJms: { usuario: String(msg.usuario || "").trim(), senha: String(msg.senha || "") } })
      .then(() => responder({ ok: true }));
    return true;
  }
  if (msg.acao === "apagarLogin") { chrome.storage.local.remove("loginJms").then(() => responder({ ok: true })); return true; }
  if (msg.acao === "infoLogin") {
    chrome.storage.local.get("loginJms").then(({ loginJms }) =>
      responder({ ok: true, usuario: loginJms ? loginJms.usuario : "", temSenha: !!(loginJms && loginJms.senha) }));
    return true;
  }
});
chrome.runtime.onStartup.addListener(enviarTokenApp);
chrome.runtime.onInstalled.addListener(enviarTokenApp);
chrome.tabs.onUpdated.addListener((_id, info, tab) => {
  if (info.status === "complete" && /^https:\/\/jmsbr\.jtjms-br\.com\//.test(tab.url || "")) enviarTokenApp();
});

let rodando = false;
// o clique no ícone abre o popup.html; ele conversa com este service worker por mensagens
chrome.runtime.onMessage.addListener((msg, _de, responder) => {
  if (msg.acao === "baixar") { baixarRelatorio(msg.modo).then(() => responder({ ok: true })); return true; }
  if (msg.acao === "bater") {
    baterPonto(msg.tarefa, msg.tipo, msg.hora, msg.base)
      .then((r) => responder({ ok: true, ...r }))
      .catch((e) => responder({ ok: false, erro: String(e.message || e) }));
    return true;
  }
  if (msg.acao === "original") {
    entregarOriginal(msg.dia)
      .then((r) => responder({ ok: true, ...r }))
      .catch((e) => responder({ ok: false, erro: String(e.message || e) }));
    return true;
  }
  if (msg.acao === "listarOriginais") {
    chrome.storage.local.get("originais").then(({ originais = {} }) =>
      responder({ ok: true, dias: [...new Set([...Object.keys(originais), ...ORIGINAIS_A_PARTE])].sort().reverse()
        .map((d) => ({ dia: d, quando: originais[d] ? originais[d].quando : "gerado à parte" })) }));
    return true;
  }
  if (msg.acao === "lote") { baterTodas(msg.modo); responder({ ok: true }); return false; }
  if (msg.acao === "pararLote") { pararLote = true; responder({ ok: true }); return false; }
  if (msg.acao === "consultar") {
    consultarViagem(msg.tarefa)
      .then((r) => responder({ ok: true, ...r }))
      .catch((e) => responder({ ok: false, erro: String(e.message || e) }));
    return true;
  }
});

function status(badge, cor, msg) {
  const hora = new Date().toLocaleTimeString("pt-BR");
  chrome.action.setBadgeText({ text: badge });
  chrome.action.setBadgeBackgroundColor({ color: cor });
  chrome.action.setTitle({ title: `Robô saída/chegada [${hora}]: ${msg}` });
  chrome.storage.local.set({ ultimo: `${hora} ${msg}` });
  console.log(`[${hora}] ${msg}`);
}

const pad = (n) => String(n).padStart(2, "0");
const dataStr = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
function periodo(diasAtras = DIAS_ATRAS) {
  const dia = new Date(); dia.setDate(dia.getDate() - diasAtras);
  return [`${dataStr(dia)} 00:00:00`, `${dataStr(dia)} 23:59:59`];
}
// janela de criação das tarefas de exportação (a tarefa é criada hoje)
function janelaTarefas() {
  const hoje = new Date(); const ini = new Date(hoje); ini.setDate(ini.getDate() - 1);
  return [`${dataStr(ini)} 00:00:00`, `${dataStr(hoje)} 23:59:59`];
}
function fuso() {
  const s = new Date().toString(); const i = s.indexOf(" GMT");
  return i === -1 ? "GMT-0300" : s.substring(i + 1, i + 9);
}
const esperar = (ms) => new Promise((r) => setTimeout(r, ms));

async function obterToken() {
  const abas = await chrome.tabs.query({ url: "https://jmsbr.jtjms-br.com/*" });
  for (const aba of abas) {
    try {
      const [r] = await chrome.scripting.executeScript({ target: { tabId: aba.id }, func: () => localStorage.getItem("YL_TOKEN") });
      if (r && r.result) return r.result;
    } catch (e) { /* aba descarregada ou sem acesso */ }
  }
  return null;
}

async function api(token, metodo, caminho, params, corpo, tela) {
  const qs = params ? "?" + new URLSearchParams(params).toString() : "";
  const [rota, lista] = tela === "tarefas" ? [ROUTE_TAREFAS, ROUTER_TAREFAS] : [ROUTE_NAME, ROUTER_LIST];
  const resp = await fetch(GW + caminho + qs, {
    method: metodo,
    headers: {
      "Accept": "application/json, text/plain, */*",
      "Content-Type": "application/json;charset=utf-8",
      "authToken": token, "lang": "PT", "langType": "PT",
      "routeName": rota, "routerNameList": lista, "timezone": fuso(),
    },
    body: corpo ? JSON.stringify(corpo) : undefined,
  });
  if (!resp.ok) throw new Error(`HTTP ${resp.status} em ${caminho}`);
  const j = await resp.json();
  if (j.code !== 1) throw new Error(`${caminho}: ${j.msg || "erro"} (code ${j.code})`);
  return j.data;
}

async function baixarRelatorio(modo) {
  if (rodando) return;
  rodando = true;
  const cfg = modoCfg(modo);
  try {
    status("...", "#888", `Baixando relatório (${cfg.nome})...`);
    const token = await obterToken();
    if (!token) { status("LOGIN", "#d00", "Abra o JMS (jmsbr.jtjms-br.com) logado em uma aba do Chrome."); return; }
    const [ini, fim] = periodo(cfg.diasAtras);
    const filtro = { plannedDepartureStartTime: ini, plannedDepartureEndTime: fim };

    // 1) total de registros (o site manda esse número no pedido de exportação)
    const rel = await api(token, "GET", "/tmsBranchShipmentEvent/report", { current: 1, size: 20, ...filtro, source: 1 });
    const total = rel && rel.total != null ? rel.total : 0;
    if (!total) { status("0", "#d97706", `Nenhuma viagem com partida planejada em ${ini.slice(0, 10)}.`); return; }

    // 2) pede a exportação -> id da tarefa
    const taskId = String(await api(token, "GET", "/tmsExportTransportReport/branchReportExport",
      { current: 1, size: 20, ...filtro, source: 2, count: total }));

    // 3) espera a tarefa ficar pronta (até ~4 min)
    let ossUrl = null;
    const [tIni, tFim] = janelaTarefas();
    for (let i = 0; i < 48 && !ossUrl; i++) {
      await esperar(5000);
      const lista = await api(token, "GET", "/tmsExportTransportReport/task",
        { endTime: tFim, startTime: tIni, current: 1, size: 20, moduleType: "" });
      const t = (lista.records || []).find((r) => String(r.id) === taskId);
      if (t && t.exportState === 1 && t.ossUrl) ossUrl = t.ossUrl;
      else if (t && t.exportState > 1) throw new Error(`Exportação falhou no JMS (estado ${t.exportState})`);
    }
    if (!ossUrl) throw new Error("Tempo esgotado esperando a exportação ficar pronta");

    // 4) link assinado -> baixa na memória -> limpa -> salva (sobrescreve o anterior)
    const link = await api(token, "POST", "/file/oss/getDownloadSignedUrl", null,
      { data: ossUrl, taskName: "Relatório consolidado da linha secundária", countryId: "1" });
    const bruto = await fetch(link);
    if (!bruto.ok) throw new Error(`HTTP ${bruto.status} ao baixar o arquivo`);
    const limite = cfg.limite ? `${ini.slice(0, 10)} ${cfg.limite}` : null;
    const { dataUrl, b64, mantidas, lidas, pendentes, idsFora } = limpar(await bruto.arrayBuffer(), limite);   // coluna faltando = erro, nada é salvo
    const dlId = await chrome.downloads.download({ url: dataUrl, filename: `${PASTA}/${cfg.arquivo}`, conflictAction: "overwrite", saveAs: false });
    await aguardarDownload(dlId);
    chrome.downloads.erase({ id: dlId });   // limpa só o histórico; o arquivo fica
    await guardarOriginal(ini.slice(0, 10) + (cfg.limite ? `_HOJE_ate_${cfg.limite.slice(0, 2)}h` : ""), b64);
    const ps = pendentes.filter((p) => p.saida).length, pc = pendentes.filter((p) => p.chegada).length;
    // quantas batidas cada base tem que fazer
    const porBase = {};
    pendentes.forEach((p) => {
      if (p.saida) porBase[p.origem] = (porBase[p.origem] || 0) + 1;
      if (p.chegada) porBase[p.destino] = (porBase[p.destino] || 0) + 1;
    });
    const resumoBases = Object.entries(porBase).sort((a, b) => b[1] - a[1]).map(([b, n]) => `${b}: ${n}`).join(", ");
    await chrome.storage.local.set({ ["pendentes" + cfg.sufixo]: pendentes, ["dia" + cfg.sufixo]: ini.slice(0, 10) });
    status(pendentes.length ? String(pendentes.length) : "OK", pendentes.length ? "#d97706" : "#0a0",
      `[${cfg.nome}] ${mantidas} de ${lidas} linhas mantidas (partida planejada em ${ini.slice(0, 10)}). ` +
      (limite ? `Só IDs com 1ª partida até ${cfg.limite.slice(0, 5)} (${idsFora} IDs depois disso ficam fora). ` : "") +
      `Pendentes: ${ps} saída(s), ${pc} chegada(s)${resumoBases ? " - por base: " + resumoBases : ""}. Veja a aba ${ABA_PENDENCIAS}.`);
  } catch (e) {
    const msg = String(e.message || e);
    if (/401|token|login|登录/i.test(msg)) status("LOGIN", "#d00", "Sessão expirada: faça login no JMS. " + msg);
    else status("ERRO", "#d00", msg);
  } finally {
    rodando = false;
  }
}

// Regra de limpeza (primeira aba; linha 1 = cabeçalho, mantido como está)
// limite = "AAAA-MM-DD HH:MM:SS" (modo hoje): só gera pendências dos IDs cuja 1ª partida planejada é <= limite
function limpar(buffer, limite) {
  const wb = XLSX.read(new Uint8Array(buffer), { type: "array" });
  const nomeAba = wb.SheetNames[0];
  const linhas = XLSX.utils.sheet_to_json(wb.Sheets[nomeAba], { header: 1, raw: true, defval: null });
  if (!linhas.length) throw new Error("Planilha vazia");
  const cab = linhas[0].map((c) => String(c ?? "").trim());
  const coluna = (nome) => {
    const i = cab.indexOf(nome);
    if (i < 0) throw new Error(`Coluna "${nome}" não encontrada no arquivo - planilha NÃO foi salva`);
    return i;
  };
  const iSaida = coluna(COL_SAIDA), iChegada = coluna(COL_CHEGADA);
  const iPend = COLS_PENDENCIA.map(coluna);
  const iOrigem = coluna("Nome de estação de partida"), iDestino = coluna("Nome de estação de chegada"), iPlaca = coluna("Placa do veículo");
  const iPartPlan = coluna("Tempo de partida planejada"), iLacre = coluna("hora de lacre");
  const iChegPrev = coluna("Horário previsto de chegada"), iDeslacre = coluna("hora de deslacre");
  const iPedidoMae = coluna(COL_PEDIDO_MAE), iChegReal = coluna("Tempo real de chegada");
  const manter = Object.entries(FILTROS).map(([col, val]) => [coluna(col), val]);
  const remover = Object.entries(EXCLUIR).map(([col, vals]) => [coluna(col), vals.map(normalizar)]);

  const dados = linhas.slice(1).filter((r) => r.some((v) => v !== null && String(v).trim() !== ""));   // sem linhas vazias
  const filtradas = dados.filter((r) =>
    manter.every(([i, val]) => String(r[i] ?? "").trim() === val) &&
    !remover.some(([i, vals]) => vals.some((v) => normalizar(r[i]).startsWith(v))));

  const ws = XLSX.utils.aoa_to_sheet([linhas[0], ...filtradas]);
  ws["!cols"] = cab.map((c) => ({ wch: Math.min(Math.max(c.length, 12), 40) }));
  ws["!autofilter"] = { ref: ws["!ref"] };
  const novo = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(novo, ws, nomeAba);

  // aba Pendencias: linhas com check-out e/ou check-in vazio
  const vazio = (v) => v === null || v === undefined || String(v).trim() === "";
  // Viagens com várias paradas: o relatório traz 1 linha por trecho, com o mesmo Número da tarefa.
  // Regra do usuário: só bate se a 1ª parada (trecho com a partida planejada mais cedo) tiver lacre ou Pedido mãe > 0;
  // aí qualquer trecho sem batida recebe saída/chegada mesmo sem Pedido mãe próprio.
  const trechos = {};
  filtradas.forEach((r) => { const t = String(r[iPend[0]] ?? ""); (trechos[t] = trechos[t] || []).push(r); });
  const multi = {};
  for (const [t, rs] of Object.entries(trechos)) {
    if (rs.length < 2) continue;
    rs.sort((a, b) => String(a[iPartPlan] ?? "").localeCompare(String(b[iPartPlan] ?? "")));
    const p1 = rs[0];
    const liberada = !vazio(p1[iLacre]) || temPedidos(p1[iPedidoMae]);
    multi[t] = { liberada, paradas: rs.length + 1,
      motivo: `viagem com ${rs.length + 1} paradas; 1ª parada ${p1[iOrigem]} ${liberada ? "com lacre/Pedido mãe" : "SEM lacre e SEM Pedido mãe"}` };
  }

  // modo hoje: IDs cuja 1ª partida planejada passa do limite ficam fora das pendências
  const fora = new Set();
  if (limite) for (const [t, rs] of Object.entries(trechos)) {
    const primeira = rs.map((r) => String(r[iPartPlan] ?? "")).filter(Boolean).sort()[0] || "";
    if (!primeira || primeira > limite) fora.add(t);
  }
  const pendentes = [], linhasPend = [];
  for (const r of filtradas) {
    if (fora.has(String(r[iPend[0]] ?? ""))) continue;
    const saida = vazio(r[iSaida]), chegada = vazio(r[iChegada]);
    if (!saida && !chegada) continue;
    const m = multi[String(r[iPend[0]] ?? "")];
    // viagem com paradas cuja 1ª parada NÃO tem lacre/Pedido mãe: só o último recurso vale
    const soUltimo = !!(m && !m.liberada), liberada = !!(m && m.liberada);
    const hs = saida ? horarioBatida("saida", { marco: r[iLacre], pedidoMae: r[iPedidoMae], referencia: r[iPartPlan],
      liberada, soUltimo, base: r[iChegReal], outro: r[iChegada] }) : null;
    let hc = chegada ? horarioBatida("chegada", { marco: r[iDeslacre], pedidoMae: r[iPedidoMae], referencia: r[iChegPrev],
      liberada, soUltimo, base: r[iSaida], outro: saida ? (hs && hs.hora) : r[iSaida] }) : null;
    // Em Trânsito: só dá chegada se a chegada planejada já passou (regra do usuário, 18/11/2026)
    if (hc && hc.hora && emTransito(r[iPend[2]]) && !chegadaPlanejadaPassou(r[iChegPrev]))
      hc = { hora: "", regra: `AGUARDANDO: Em Trânsito e a chegada planejada (${r[iChegPrev] || "sem data"}) ainda não passou` };
    if (m) for (const h of [hs, hc]) if (h) h.regra += ` [${m.motivo}]`;
    // uma linha por batida: a SAÍDA é feita pela estação de partida, a CHEGADA pela estação de chegada
    const outras = iPend.map((i) => r[i]);
    if (saida) linhasPend.push(["Saída", r[iOrigem] ?? "", hs.hora || "MANUAL", hs.regra, ...outras]);
    if (chegada) linhasPend.push(["Chegada", r[iDestino] ?? "", hc.hora || "MANUAL", hc.regra, ...outras]);
    pendentes.push({ tarefa: String(r[iPend[0]] ?? ""), nome: String(r[iPend[1]] ?? ""), saida, chegada,
      status: String(r[iPend[2]] ?? "").split("：")[0].trim(),
      horaSaida: hs ? hs.hora : "", regraSaida: hs ? hs.regra : "", horaChegada: hc ? hc.hora : "", regraChegada: hc ? hc.regra : "",
      origem: r[iOrigem] ?? "", destino: r[iDestino] ?? "", placa: r[iPlaca] ?? "",
      partidaPlanejada: r[iPartPlan] ?? "", lacre: r[iLacre] ?? "", chegadaPrevista: r[iChegPrev] ?? "", deslacre: r[iDeslacre] ?? "" });
  }
  const cabPend = ["Batida pendente", "Base que faz a batida", "Horário a bater", "Regra do horário", ...COLS_PENDENCIA];
  const wsP = XLSX.utils.aoa_to_sheet([cabPend, ...linhasPend]);
  wsP["!cols"] = cabPend.map((c) => ({ wch: Math.min(Math.max(c.length, 12), 40) }));
  wsP["!autofilter"] = { ref: wsP["!ref"] };
  XLSX.utils.book_append_sheet(novo, wsP, ABA_PENDENCIAS);
  const b64 = XLSX.write(novo, { type: "base64", bookType: "xlsx" });
  return {
    dataUrl: "data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64," + b64, b64,
    mantidas: filtradas.length, lidas: dados.length, pendentes, idsFora: fora.size,
  };
}

// "AAAA-MM-DD HH:MM:SS" <-> Date (hora local)
function lerData(v) {
  const m = /^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/.exec(String(v ?? "").trim());
  return m ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0)) : null;
}
const fmtData = (d) => `${dataStr(d)} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;

// Regra do horário. tipo "saida": marco = lacre, referência = partida planejada, outro = check-in já existente (a saída tem que ser antes).
// tipo "chegada": marco = deslacre, referência = chegada prevista, outro = saída (existente ou calculada; a chegada tem que ser depois).
// Retorna {hora, regra}; hora "" = sem regra ou incoerente -> manual.
const emTransito = (status) => /^Em Tr/i.test(String(status ?? "").trim());
const chegadaPlanejadaPassou = (v) => { const d = lerData(v); return !!d && d < new Date(); };
const temPedidos = (v) => (parseFloat(String(v ?? "").replace(",", ".")) || 0) > 0;
// Regra do usuário (18/11/2026) em cascata - usa a 1ª opção que existir E for coerente:
//   SAÍDA:   1) hora do lacre
//            2) partida planejada - 20 min (se Pedido mãe > 0, ou viagem com paradas liberada pela 1ª parada)
//            3) Tempo real de chegada - 20 min
//   CHEGADA: 1) hora do deslacre
//            2) chegada prevista - 20 min (se Pedido mãe > 0, ou viagem liberada pela 1ª parada)
//            3) Horário de check-out do condutor + 20 min
// Coerente = saída antes do check-in; chegada depois da saída; nada no futuro.
// soUltimo = viagem com paradas cuja 1ª parada não tem lacre/Pedido mãe -> só a opção 3.
function horarioBatida(tipo, o) {
  const S = tipo === "saida", MIN = MINUTOS_ANTES * 60000;
  const opcoes = [];
  if (!o.soUltimo) {
    opcoes.push([lerData(o.marco), S ? "hora do lacre" : "hora do deslacre", S ? "sem lacre" : "sem deslacre"]);
    const ref = lerData(o.referencia), pode = temPedidos(o.pedidoMae) || o.liberada;
    opcoes.push([pode && ref ? new Date(ref.getTime() - MIN) : null,
      `${S ? "partida planejada" : "chegada prevista"} - ${MINUTOS_ANTES} min` + (temPedidos(o.pedidoMae) ? ` (Pedido mãe ${o.pedidoMae})` : ""),
      pode ? `sem ${S ? "partida planejada" : "chegada prevista"}` : "sem Pedido mãe"]);
  }
  const b = lerData(o.base);
  opcoes.push([b ? new Date(b.getTime() + (S ? -MIN : MIN)) : null,
    S ? `tempo real de chegada - ${MINUTOS_ANTES} min` : `check-out + ${MINUTOS_ANTES} min`,
    S ? "sem Tempo real de chegada" : "sem check-out"]);

  const outro = lerData(o.outro), agora = new Date(), recusas = [];
  for (const [d, regra, falta] of opcoes) {
    if (!d) { recusas.push(falta); continue; }
    if (outro && S && d >= outro) { recusas.push(`${regra} daria ${fmtData(d)}, depois do check-in`); continue; }
    if (outro && !S && d <= outro) { recusas.push(`${regra} daria ${fmtData(d)}, antes da saída`); continue; }
    if (d > agora) { recusas.push(`${regra} daria ${fmtData(d)}, no futuro`); continue; }
    return { hora: fmtData(d), regra: recusas.length ? `${regra} (${recusas.join("; ")})` : regra };
  }
  return { hora: "", regra: "MANUAL: " + recusas.join("; ") };
}

// ---------------------------------------------------------------------------
// BATIDA MANUAL (fluxo capturado em batidas.har, tela branchTaskNew)
//  1) POST /tmsnewBranchShipment/page {shipmentNos:[tarefa]}       -> id interno (shipmentId)
//  2) GET  /tmsBranchTrack/shipment/point?shipmentId=               -> paradas (1ª = origem, última = destino)
//  3) POST /tmsBranchTrack/track/again {shipmentId, trackType, networkId, networkCode, signTime}
//  4) consulta de novo as paradas para confirmar que gravou
async function consultarViagem(tarefa, token) {
  tarefa = String(tarefa || "").trim().toUpperCase();
  if (!tarefa) throw new Error("Informe o número da tarefa");
  token = token || await obterToken();
  if (!token) throw new Error("Abra o JMS logado em uma aba do Chrome");
  const hoje = new Date(), ini = new Date(hoje); ini.setDate(ini.getDate() - 7);
  const pag = await api(token, "POST", "/tmsnewBranchShipment/page", null, {
    current: 1, size: 10, startDepartureTime: `${dataStr(ini)} 00:00:00`, endDepartureTime: `${dataStr(hoje)} 23:59:59`,
    shipmentState: 0, shipmentNos: [tarefa], countryId: "1" }, "tarefas");
  const v = (pag.records || []).find((r) => r.shipmentNo === tarefa);
  if (!v) throw new Error(`Tarefa ${tarefa} não encontrada no JMS`);
  const det = await api(token, "GET", "/tmsBranchTrack/shipment/point", { shipmentId: v.id }, null, "tarefas");
  const paradas = (det.tmsShipmentStopVOList || []).slice().sort((a, b) => a.sortNum - b.sortNum);
  if (paradas.length < 2) throw new Error(`Tarefa ${tarefa}: paradas não encontradas`);
  const o = paradas[0], d = paradas[paradas.length - 1];
  return {
    token, shipmentId: String(v.id), tarefa, nome: v.shipmentSimpleName || v.shipmentName, placa: v.plateNumber,
    listaParadas: paradas.map((s, i) => ({ ordem: i + 1, networkId: s.networkId, networkCode: s.networkCode, nome: s.networkName,
      saida: s.actualDepartureTime || s.appDepartureTime || null, chegada: s.actualArrivalTime || s.appArrivalTime || null })),
    origem: { networkId: o.networkId, networkCode: o.networkCode, nome: o.networkName,
              planejada: o.plannedDepartureTime, batida: o.actualDepartureTime || o.appDepartureTime, lacre: o.lockTime },
    destino: { networkId: d.networkId, networkCode: d.networkCode, nome: d.networkName,
               planejada: d.plannedArrivalTime, batida: d.actualArrivalTime || d.appArrivalTime, deslacre: d.unlockTime },
    paradas: paradas.length,
  };
}

// base = estação que faz a batida segundo o relatório (saída: estação de partida; chegada: estação de chegada).
// Se não bater com a parada do JMS, nada é gravado.
async function baterPonto(tarefa, tipo, hora, base, soSeVazio) {
  if (!String(base || "").trim()) throw new Error("Base da batida não informada");
  if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(hora || "")) throw new Error("Horário inválido (use AAAA-MM-DD HH:MM:SS)");
  if (tipo === "chegada" && !CHEGADA_LIBERADA) throw new Error("Batida de chegada ainda não liberada (falta capturar o HAR de uma chegada)");
  const v = await consultarViagem(tarefa);
  // parada da batida = a parada do JMS com o nome da base (saída: não pode ser a última; chegada: não pode ser a primeira)
  const L = v.listaParadas;
  const candidatas = (tipo === "saida" ? L.slice(0, -1) : L.slice(1)).filter((s) => normalizar(s.nome) === normalizar(base));
  if (!candidatas.length)
    throw new Error(`Base divergente: "${base}" não é uma parada de ${tipo === "saida" ? "saída" : "chegada"} desta viagem no JMS ` +
      `(paradas: ${L.map((s) => s.nome).join(" → ")}). Nada foi gravado.`);
  if (candidatas.length > 1) throw new Error(`"${base}" aparece ${candidatas.length} vezes nas paradas desta viagem - faça manualmente. Nada foi gravado.`);
  const p = candidatas[0];
  p.batida = tipo === "saida" ? p.saida : p.chegada;
  if (soSeVazio && p.batida) return { pulada: true, motivo: `já batida no JMS (${p.batida})`, tarefa: v.tarefa, tipo, estacao: p.nome };
  await api(v.token, "POST", "/tmsBranchTrack/track/again", null, {
    shipmentId: v.shipmentId, trackType: tipo === "saida" ? TRACK_SAIDA : TRACK_CHEGADA,
    networkId: p.networkId, signTime: hora, networkCode: p.networkCode, countryId: "1" }, "tarefas");
  // confere no JMS
  const depois = await consultarViagem(tarefa, v.token);
  const pd = depois.listaParadas.find((s) => s.networkId === p.networkId && s.ordem === p.ordem) || {};
  const gravado = tipo === "saida" ? pd.saida : pd.chegada;
  const registro = { quando: new Date().toLocaleString("pt-BR"), tarefa: v.tarefa, nome: v.nome, tipo, hora, estacao: p.nome,
                     antes: p.batida || null, gravado: gravado || null, confirmado: gravado === hora };
  const { historico = [] } = await chrome.storage.local.get("historico");
  historico.unshift(registro);
  await chrome.storage.local.set({ historico: historico.slice(0, 200) });
  return registro;
}

// ---------------------------------------------------------------------------
// RELATÓRIO ORIGINAL: a 1ª extração de cada dia (antes de qualquer batida) fica guardada para gerar as multas.
// Nunca é sobrescrita pelas extrações seguintes do mesmo dia. Guarda os últimos DIAS_ORIGINAIS dias.
const DIAS_ORIGINAIS = 15;
// dias em que já houve batida antes desta função existir: o original foi gerado à parte (extração das 10:53 de 18/11)
const ORIGINAIS_A_PARTE = ["2026-11-17"];
const arqOriginal = (dia) => `${PASTA}/Relatorio_ORIGINAL_${dia}.xlsx`;
async function guardarOriginal(dia, b64) {
  if (ORIGINAIS_A_PARTE.includes(dia)) return;
  const { originais = {} } = await chrome.storage.local.get("originais");
  if (originais[dia]) return;   // já existe a 1ª extração deste dia
  originais[dia] = { b64, quando: new Date().toLocaleString("pt-BR") };
  for (const d of Object.keys(originais).sort().slice(0, -DIAS_ORIGINAIS)) delete originais[d];
  await chrome.storage.local.set({ originais });
  const id = await chrome.downloads.download({ url: "data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64," + b64,
    filename: arqOriginal(dia), conflictAction: "overwrite", saveAs: false });
  await aguardarDownload(id);
  chrome.downloads.erase({ id });
}
// botão "Relatório original": salva de novo o arquivo guardado e abre a pasta com ele selecionado
async function entregarOriginal(dia) {
  const { originais = {} } = await chrome.storage.local.get("originais");
  dia = dia || Object.keys(originais).sort().pop();
  if (dia && ORIGINAIS_A_PARTE.includes(dia) && !originais[dia]) {
    const [d] = await chrome.downloads.search({ filenameRegex: `Relatorio_ORIGINAL_${dia}\\.xlsx$`, exists: true });
    if (d) { chrome.downloads.show(d.id); return { dia, quando: "gerado à parte" }; }
    throw new Error(`O original de ${dia} está na pasta Relatorio como Relatorio_ORIGINAL_${dia}.xlsx`);
  }
  if (!dia || !originais[dia]) throw new Error("Nenhum relatório original guardado ainda (baixe o relatório primeiro).");
  const id = await chrome.downloads.download({ url: "data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64," + originais[dia].b64,
    filename: arqOriginal(dia), conflictAction: "overwrite", saveAs: false });
  await aguardarDownload(id);
  chrome.downloads.show(id);
  return { dia, quando: originais[dia].quando };
}

// ---------------------------------------------------------------------------
// LOTE: bate todas as pendências que têm horário calculado (pula MANUAL, já feitas e as que alguém bateu no JMS)
let loteRodando = false, pararLote = false;
// Regra do usuário (18/11/2026): recebem batida as viagens Concluído, Programado e Em Trânsito
// (mesmas condições de horário; sem nenhuma condição = MANUAL, nada é feito). Planejado fica fora.
const STATUS_LOTE = /^(Conclu|Programado|Em Tr)/i;
const doLote = (p) => STATUS_LOTE.test(p.status || "");
async function baterTodas(modo) {
  if (loteRodando) return;
  loteRodando = true; pararLote = false;
  const cfg = modoCfg(modo), chaveLote = "lote" + cfg.sufixo;
  const got = await chrome.storage.local.get(["pendentes" + cfg.sufixo, "historico"]);
  const todas = got["pendentes" + cfg.sufixo] || [], historico = got.historico || [];
  const pendentes = todas.filter(doLote);
  const feitas = new Set(historico.filter((h) => h.confirmado).map((h) => h.tarefa + "|" + h.tipo + "|" + (h.estacao || "")));
  const fila = [];
  // saída antes da chegada; trechos na ordem do relatório
  for (const p of pendentes) {
    if (p.saida && p.horaSaida && !feitas.has(p.tarefa + "|saida|" + p.origem)) fila.push({ tarefa: p.tarefa, tipo: "saida", hora: p.horaSaida, base: p.origem });
  }
  for (const p of pendentes) {
    if (p.chegada && p.horaChegada && !feitas.has(p.tarefa + "|chegada|" + p.destino)) fila.push({ tarefa: p.tarefa, tipo: "chegada", hora: p.horaChegada, base: p.destino });
  }
  // confere de novo na hora do lote: Em Trânsito só recebe chegada se a chegada planejada já passou
  for (let i = fila.length - 1; i >= 0; i--) {
    const it = fila[i], p = pendentes.find((x) => x.tarefa === it.tarefa && x.destino === it.base);
    if (it.tipo === "chegada" && p && emTransito(p.status) && !chegadaPlanejadaPassou(p.chegadaPrevista)) fila.splice(i, 1);
  }
  const lote = { inicio: new Date().toLocaleString("pt-BR"), total: fila.length, feitas: 0, ok: 0, puladas: 0, erros: 0, atual: "", log: [], fim: null };
  const salvar = () => chrome.storage.local.set({ [chaveLote]: lote });
  await salvar();
  try {
    for (const item of fila) {
      if (pararLote) { lote.log.unshift("Parado pelo usuário"); break; }
      lote.atual = `${item.tarefa} ${item.tipo} ${item.base}`;
      try {
        const r = await baterPonto(item.tarefa, item.tipo, item.hora, item.base, true);
        if (r.pulada) { lote.puladas++; lote.log.unshift(`PULADA ${item.tarefa} ${item.tipo} ${item.base}: ${r.motivo}`); }
        else if (r.confirmado) lote.ok++;
        else { lote.erros++; lote.log.unshift(`NÃO CONFIRMADA ${item.tarefa} ${item.tipo} ${item.base}: JMS mostra ${r.gravado || "vazio"}`); }
      } catch (e) {
        const msg = String(e.message || e);
        lote.erros++; lote.log.unshift(`ERRO ${item.tarefa} ${item.tipo} ${item.base}: ${msg}`);
        if (/401|token|login|登录|Abra o JMS/i.test(msg)) { lote.log.unshift("Sessão do JMS caiu - lote interrompido"); break; }
      }
      lote.feitas++; lote.log = lote.log.slice(0, 100);
      await salvar();
      await esperar(800);   // não sobrecarregar o JMS
    }
  } finally {
    lote.fim = new Date().toLocaleString("pt-BR"); lote.atual = "";
    await salvar();
    status(lote.erros ? "ERRO" : "OK", lote.erros ? "#d00" : "#0a0",
      `Lote: ${lote.ok} batidas gravadas, ${lote.puladas} puladas, ${lote.erros} erros (de ${lote.total}).`);
    loteRodando = false;
  }
}

function aguardarDownload(id) {
  return new Promise((ok, falha) => {
    const ouvir = (d) => {
      if (d.id !== id || !d.state) return;
      if (d.state.current === "complete") { chrome.downloads.onChanged.removeListener(ouvir); ok(); }
      if (d.state.current === "interrupted") {
        chrome.downloads.onChanged.removeListener(ouvir);
        chrome.downloads.search({ id }).then(([x]) => falha(new Error("Download interrompido: " + (x && x.error) + " (planilha aberta no Excel?)")));
      }
    };
    chrome.downloads.onChanged.addListener(ouvir);
  });
}
