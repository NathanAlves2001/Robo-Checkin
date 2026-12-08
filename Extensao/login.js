// Popup: guarda o login do JMS (só neste PC). A senha nunca é mostrada de volta.
(function () {
  const el = (id) => document.getElementById(id);
  const info = (t, cls) => { el("loginInfo").textContent = t; el("loginInfo").className = "sub " + (cls || ""); };
  function atualizar() {
    chrome.runtime.sendMessage({ acao: "infoLogin" }, (r) => {
      if (!r || !r.ok) return;
      el("loginUsuario").value = r.usuario || "";
      el("loginSenha").value = "";
      el("loginSenha").placeholder = r.temSenha ? "senha salva (digite para trocar)" : "Senha";
      info(r.temSenha ? `Login salvo para ${r.usuario}. Fica guardado só neste computador.`
                      : "Nenhum login salvo. A senha fica guardada só neste computador, dentro da extensão.", r.temSenha ? "ok" : "");
    });
  }
  el("loginSalvar").addEventListener("click", () => {
    const usuario = el("loginUsuario").value.trim(), senha = el("loginSenha").value;
    if (!usuario || !senha) { info("Preencha usuário e senha.", "erro"); return; }
    chrome.runtime.sendMessage({ acao: "salvarLogin", usuario, senha }, () => atualizar());
  });
  el("loginApagar").addEventListener("click", () => chrome.runtime.sendMessage({ acao: "apagarLogin" }, () => atualizar()));
  atualizar();
})();
