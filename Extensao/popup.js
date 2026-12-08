const $ = (id) => document.getElementById(id);
const enviar = (msg) => new Promise((ok) => chrome.runtime.sendMessage(msg, ok));
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const CHEGADA_LIBERADA = true;   // manter igual ao background.js
const STATUS_LOTE = /^(Conclu|Programado|Em Tr)/i;   // manter igual ao background.js

// linha "Saída/Chegada  [hora]  [Bater]" - o botão pede confirmação (2 cliques)
// base = estação que faz a batida (saída: estação de partida; chegada: estação de chegada)
function linhaBatida(tarefa, tipo, horaSugerida, info, base) {
  const div = document.createElement("div");
  div.className = "linha";
  const travada = tipo === "chegada" && !CHEGADA_LIBERADA;
  div.innerHTML = `<span class="tipo">${tipo === "saida" ? "Saída" : "Chegada"}</span>
    <span class="base" title="Base que faz a batida">${esc(base)}</span>
    <input class="hora" value="${esc(horaSugerida)}" placeholder="AAAA-MM-DD HH:MM:SS">
    <button class="bater">Bater</button>
    <span class="res sub"></span>`;
  const inp = div.querySelector("input"), btn = div.querySelector("button"), res = div.querySelector(".res");
  const normal = () => {
    res.textContent = info || "";
    if (/^(MANUAL|AGUARDANDO)/.test(info || "")) res.innerHTML = `<span class="aviso">${esc(info)}</span>`;
    if (travada) res.innerHTML = `<span class="aviso">chegada ainda não liberada</span> ${esc(info || "")}`; };
  normal();
  if (travada) { btn.disabled = true; btn.title = "Falta capturar o HAR de uma chegada"; }
  let armado = false;
  btn.onclick = async () => {
    const hora = inp.value.trim();
    if (!armado) {
      armado = true; btn.className = "confirmar"; btn.textContent = "Confirmar?";
      res.innerHTML = `<span class="aviso">Clique de novo para gravar a ${tipo === "saida" ? "saída" : "chegada"} ${esc(hora)} em ${esc(base)}</span>`;
      setTimeout(() => { if (armado) { armado = false; btn.className = "bater"; btn.textContent = "Bater"; normal(); } }, 6000);
      return;
    }
    armado = false; btn.disabled = true; btn.textContent = "..."; res.textContent = "gravando...";
    const r = await enviar({ acao: "bater", tarefa, tipo, hora, base });
    btn.disabled = false; btn.className = "bater"; btn.textContent = "Bater";
    if (!r || !r.ok) res.innerHTML = `<span class="erro">ERRO: ${esc(r ? r.erro : "sem resposta")}</span>`;
    else if (r.confirmado) res.innerHTML = `<span class="ok">✔ gravado ${esc(r.gravado)}</span>`;
    else res.innerHTML = `<span class="aviso">JMS aceitou, mas agora mostra: ${esc(r.gravado || "vazio")}</span>`;
  };
  return div;
}

function feito(texto) {
  const d = document.createElement("div"); d.className = "linha ok"; d.textContent = texto; return d;
}

// abas: "ontem" (dia anterior) e "hoje" (só IDs com 1ª partida até 10:00) - cada uma com suas chaves no storage
let modo = "ontem";
try { modo = localStorage.getItem("abaRobo") || "ontem"; } catch (e) { /* sem storage */ }
const SUF = { ontem: "", hoje: "Hoje" };
function trocarAba(m) {
  modo = m;
  try { localStorage.setItem("abaRobo", m); } catch (e) { /* sem storage */ }
  document.querySelectorAll("nav.abas .aba").forEach((b) => b.classList.toggle("ativa", b.dataset.modo === m));
  $("baixar").textContent = m === "hoje" ? "Baixar relatório (hoje até 10h)" : "Baixar relatório (ontem)";
  desenhar();
}
document.querySelectorAll("nav.abas .aba").forEach((b) => (b.onclick = () => trocarAba(b.dataset.modo)));

async function desenhar() {
  const s = SUF[modo];
  const got = await chrome.storage.local.get(["ultimo", "pendentes" + s, "dia" + s, "historico", "lote" + s]);
  const ultimo = got.ultimo || "", pendentes = got["pendentes" + s] || [], dia = got["dia" + s] || "",
        historico = got.historico || [], lote = got["lote" + s] || null;
  $("status").textContent = ultimo || "Nenhum relatório baixado ainda.";
  $("tituloPend").textContent = `Batidas pendentes${dia ? " - partida planejada em " + dia : ""}` +
    (modo === "hoje" ? " (IDs até 10:00)" : "") + ` (${pendentes.length})`;
  const feitasEst = new Set(historico.filter((h) => h.confirmado).map((h) => h.tarefa + "|" + h.tipo + "|" + h.estacao));
  // botão do lote
  let comHora = 0, manuais = 0, foraStatus = 0;
  pendentes.forEach((p) => {
    if (!STATUS_LOTE.test(p.status || "")) { foraStatus += (p.saida ? 1 : 0) + (p.chegada ? 1 : 0); return; }
    if (p.saida) { if (!p.horaSaida) manuais++; else if (!feitasEst.has(p.tarefa + "|saida|" + p.origem)) comHora++; }
    if (p.chegada) { if (!p.horaChegada) manuais++; else if (!feitasEst.has(p.tarefa + "|chegada|" + p.destino)) comHora++; }
  });
  const rodando = lote && !lote.fim;
  if (!loteArmado) $("lote").textContent = `Bater todas (${comHora})`;
  $("lote").disabled = rodando || !comHora;
  $("parar").style.display = rodando ? "" : "none";
  $("loteInfo").textContent = rodando
    ? `Em andamento: ${lote.feitas}/${lote.total} - ${lote.ok} ok, ${lote.puladas} puladas, ${lote.erros} erros. Agora: ${lote.atual}`
    : lote ? `Último lote (${lote.fim}): ${lote.ok} ok, ${lote.puladas} puladas, ${lote.erros} erros de ${lote.total}. ${manuais} manuais ficam para você.`
    : `${comHora} com horário calculado; ${manuais} manuais ficam para você` +
      (foraStatus ? `; ${foraStatus} de viagens Planejado (fora).` : ".");
  $("loteLog").innerHTML = lote ? lote.log.map((l) => `<div class="${/^ERRO|NÃO/.test(l) ? "erro" : "aviso"}">${esc(l)}</div>`).join("") : "";
  const lista = $("lista"); lista.innerHTML = "";
  if (!pendentes.length) lista.innerHTML = `<div class="vazio">Nenhuma pendência: check-out e check-in preenchidos em todas as viagens.</div>`;
  for (const p of pendentes) {
    if (!STATUS_LOTE.test(p.status || "")) continue;   // Planejado fora da lista
    const card = document.createElement("div"); card.className = "card";
    card.innerHTML = `<div class="tit">${esc(p.tarefa)} · ${esc(p.nome)} · ${esc(p.placa)}</div>
      <div class="sub">${esc(p.origem)} → ${esc(p.destino)}</div>`;
    if (p.saida) card.appendChild(feitasEst.has(p.tarefa + "|saida|" + p.origem) ? feito(`✔ Saída batida (${p.origem})`)
      : linhaBatida(p.tarefa, "saida", p.horaSaida, p.regraSaida, p.origem));
    if (p.chegada) card.appendChild(feitasEst.has(p.tarefa + "|chegada|" + p.destino) ? feito(`✔ Chegada batida (${p.destino})`)
      : linhaBatida(p.tarefa, "chegada", p.horaChegada, p.regraChegada, p.destino));
    lista.appendChild(card);
  }
  $("historico").innerHTML = historico.slice(0, 10).map((h) =>
    `<div><span class="${h.confirmado ? "ok" : "aviso"}">${h.confirmado ? "✔" : "?"}</span> ${esc(h.quando)} · ${esc(h.tarefa)} · ${h.tipo === "saida" ? "Saída" : "Chegada"} ${esc(h.hora)} · ${esc(h.estacao)}${h.antes ? " (antes: " + esc(h.antes) + ")" : ""}</div>`).join("")
    || `<div class="vazio">Nenhuma batida feita pelo robô.</div>`;
}

let loteArmado = false;
$("lote").onclick = async () => {
  if (!loteArmado) {
    loteArmado = true; $("lote").className = "confirmar"; $("lote").textContent = "Confirmar? Grava no JMS";
    setTimeout(() => { if (loteArmado) { loteArmado = false; $("lote").className = "bater"; desenhar(); } }, 6000);
    return;
  }
  loteArmado = false; $("lote").className = "bater"; $("lote").disabled = true;
  await enviar({ acao: "lote", modo });
};
$("parar").onclick = () => enviar({ acao: "pararLote" });

// relatório original (1ª extração do dia, antes das batidas)
async function carregarOriginais() {
  const r = await enviar({ acao: "listarOriginais" });
  const dias = (r && r.dias) || [];
  const atual = $("diaOriginal").value;
  $("diaOriginal").innerHTML = dias.map((d) => `<option value="${esc(d.dia)}">${esc(d.dia)} (extraído ${esc(d.quando)})</option>`).join("")
    || `<option value="">nenhum ainda</option>`;
  if (atual && dias.some((d) => d.dia === atual)) $("diaOriginal").value = atual;
  $("original").disabled = !dias.length;
}
$("original").onclick = async () => {
  $("originalInfo").textContent = "abrindo...";
  const r = await enviar({ acao: "original", dia: $("diaOriginal").value });
  $("originalInfo").innerHTML = r && r.ok ? `<span class="ok">✔ Relatorio_ORIGINAL_${esc(r.dia)}.xlsx (pasta aberta)</span>`
    : `<span class="erro">${esc(r ? r.erro : "sem resposta")}</span>`;
};
carregarOriginais();

$("baixar").onclick = async () => {
  $("baixar").disabled = true; $("status").textContent = "Baixando relatório... (pode levar até 1 min)";
  await enviar({ acao: "baixar", modo });
  $("baixar").disabled = false; desenhar(); carregarOriginais();
};

$("consultar").onclick = async () => {
  const box = $("avulsa"); box.innerHTML = `<div class="sub">consultando...</div>`;
  const r = await enviar({ acao: "consultar", tarefa: $("tarefa").value });
  if (!r || !r.ok) { box.innerHTML = `<div class="erro">${esc(r ? r.erro : "sem resposta")}</div>`; return; }
  box.innerHTML = `<div class="card"><div class="tit">${esc(r.tarefa)} · ${esc(r.nome)} · ${esc(r.placa)}${r.paradas > 2 ? ` <span class="aviso">(${r.paradas} paradas)</span>` : ""}</div>
    <div class="sub">${(r.listaParadas || []).map((s) => esc(s.nome)).join(" → ")}</div></div>`;
  const card = box.firstChild;
  // cada parada: chegada (menos a 1ª) e saída (menos a última)
  const L = r.listaParadas || [];
  L.forEach((s, i) => {
    if (i > 0) card.appendChild(linhaBatida(r.tarefa, "chegada", s.chegada || (i === L.length - 1 ? r.destino.deslacre || r.destino.planejada : ""),
      s.chegada ? "já batida: " + s.chegada : "sem batida", s.nome));
    if (i < L.length - 1) card.appendChild(linhaBatida(r.tarefa, "saida", s.saida || (i === 0 ? r.origem.lacre || r.origem.planejada : ""),
      s.saida ? "já batida: " + s.saida : "sem batida", s.nome));
  });
};
$("tarefa").addEventListener("keydown", (e) => { if (e.key === "Enter") $("consultar").click(); });

chrome.storage.onChanged.addListener(() => desenhar());
trocarAba(modo);
