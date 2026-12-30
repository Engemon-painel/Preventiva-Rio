// =====================================================================
// Preventiva Rio — painel de planejamento x execução das preventivas
// Dados: fluxo "Preventiva Rio - API" (Power Automate) → Office Script → Preventiva-Rio.xlsx
// =====================================================================
(function () {
  "use strict";
  const CFG = window.PREV_CONFIG || {};
  const $ = s => document.querySelector(s);
  const $$ = s => Array.from(document.querySelectorAll(s));
  const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const semAc = s => String(s == null ? "" : s).normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().trim();
  const MESES = ["janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
  const MESES_ROT = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
  const SEMANA = ["Dom", "Seg", "Ter", "Qua", "Qui", "Sex", "Sáb"];
  const hojeIso = () => { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); };
  const dataBr = iso => /^\d{4}-\d{2}-\d{2}/.test(iso || "") ? iso.slice(8, 10) + "/" + iso.slice(5, 7) + "/" + iso.slice(0, 4) : (iso || "");
  const mesRot = m => /^\d{4}-\d{2}$/.test(m) ? MESES_ROT[+m.slice(5) - 1] + "/" + m.slice(0, 4) : m;
  const pct = (a, b) => b ? Math.round(a / b * 1000) / 10 : 0;
  const fmtPct = v => String(v).replace(".", ",") + "%";

  // ---------------------------------------------------------------- sessão e API
  const CHAVE = "prevrio_sessao";
  let SESSAO = null;
  try { SESSAO = JSON.parse(localStorage.getItem(CHAVE) || "null"); } catch (e) { SESSAO = null; }
  function guardarSessao(s) { SESSAO = s; try { s ? localStorage.setItem(CHAVE, JSON.stringify(s)) : localStorage.removeItem(CHAVE); } catch (e) { } }
  function carregando(on) { $("#carregando").hidden = !on; }

  async function api(acao, extra) {
    if (!CFG.API_URL || /COLE_AQUI/.test(CFG.API_URL)) throw new Error("Falta colar o endereço do fluxo no arquivo config.js.");
    const corpo = Object.assign({ acao }, SESSAO && acao !== "login" && acao !== "primeiro_acesso" ? { email: SESSAO.email, token: SESSAO.token } : {}, extra || {});
    carregando(true);
    try {
      const resp = await fetch(CFG.API_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=UTF-8" }, body: JSON.stringify(corpo) });
      const txt = await resp.text();
      let r; try { r = JSON.parse(txt); } catch (e) { throw new Error("O fluxo respondeu " + resp.status + (txt ? ": " + txt.slice(0, 160) : "")); }
      if (typeof r === "string") { try { r = JSON.parse(r); } catch (e) { } }
      if (r && r.result && typeof r.result === "string") { try { r = JSON.parse(r.result); } catch (e) { } }
      if (!r || !r.ok) {
        if (r && r.codigo === "SESSAO") { guardarSessao(null); mostrarLogin(r.erro, "erro"); }
        const pa = r && r.error ? (r.error.message || r.error.code || "") : "";
        throw new Error((r && r.erro) || (pa ? "o fluxo falhou (" + resp.status + "): " + String(pa).slice(0, 200) : "o fluxo respondeu " + resp.status + " sem dados: " + txt.slice(0, 160)));
      }
      if (r.dados) aplicar(r.dados);
      return r;
    } finally { carregando(false); }
  }

  // ---------------------------------------------------------------- estado
  let EU = null, PREV = [], USUARIOS = [], REPLAN = [], PODE_VALIDAR = false, FORA_CARGA = [];
  const F = { mes: "", folha: "", ciclo: "", tec: "", site: "", uf: "", sit: "", val: "", busca: "" };
  let TELA = "painel", DIA_SEL = "", CICLO_AUTO = null, FOLHA_AUTO = false;
  const ORD = {};   // ordenação de cada tabela { col, dir }

  // situação da preventiva: Finalizada · Parcial · Em andamento · Atrasada (data já passou) · A fazer
  // Com a coluna Execução (inventário x validação, por site): só é Finalizada quando o site foi 100% executado;
  // Parcial/Divergente = "Parcial". Sem a coluna (ciclo seguinte ou base antiga): usa o Status da validação.
  // ALTERADO (28/12/2026): passou a ÚLTIMA data planejada e não está 100% = Atrasada (mesmo Parcial ou Em andamento)
  function situacao(r) {
    const ex = semAc(r.execucao);
    if (ex === "100%") return "Finalizada";
    const s = semAc(r.status);
    if (!ex && (s.indexOf("finaliz") >= 0 || s.indexOf("conclu") >= 0 || s.indexOf("execut") >= 0)) return "Finalizada";
    const ult = r.ultData || r.data;
    if (ult && ult < hojeIso()) return "Atrasada";
    if (ex.indexOf("parcial") === 0 || ex.indexOf("divergente") === 0) return "Parcial";
    if (s.indexOf("andamento") >= 0) return "Em andamento";
    return "A fazer";
  }
  const CLS_SIT = { "Finalizada": "s-fin", "Parcial": "s-par", "Em andamento": "s-and", "A fazer": "s-fazer", "Atrasada": "s-atr" };
  const ROT_VAL = { V: "V · Validada", VCR: "VCR · Validada c/ ressalva", NV: "NV · Não validada", "": "Sem validação" };
  const pillSit = s => `<span class="sit ${CLS_SIT[s] || ""}">${esc(s)}</span>`;
  const pillVal = v => v ? `<span class="val v-${esc(v)}" title="${esc(ROT_VAL[v] || v)}">${esc(v)}</span>` : "";

  function aplicar(d) {
    if (d.usuario) { EU = d.usuario; $$('.aba[data-tela="faturamento"]').forEach(b => { b.hidden = !podeFat(); }); }
    if (d.preventivas) {
      PREV = d.preventivas.map(r => {
        const o = Object.assign({}, r);
        ["uf", "site", "tecnico", "status", "validacao", "data", "inicio", "fim", "execucao"].forEach(k => { o[k] = String(o[k] == null ? "" : o[k]).trim(); });
        // datas que chegaram como número do Excel (ex.: "46374" = 18/12/2026)
        ["data", "inicio", "fim", "data_conclusao"].forEach(k => { const v = String(o[k] == null ? "" : o[k]).trim(); o[k] = /^\d{5}(\.\d+)?$/.test(v) && +v > 20000 && +v < 80000 ? new Date(Math.round((+v - 25569) * 86400000)).toISOString().slice(0, 10) : v; });
        o.validacao = o.validacao.toUpperCase();
        o.sit = situacao(o);
        return o;
      });
      // NOVO (28/12/2026): CARGA = só sites que estão no cronograma E têm equipamento no inventário
      //   (Quantidade / Tipo de equipamento). Site sem equipamento no inventário não conta em nada.
      const comInv = new Set(PREV.filter(r => +r.equip_cad > 0).map(r => kSite(r.site)));
      FORA_CARGA = Array.from(new Set(PREV.filter(r => !comInv.has(kSite(r.site))).map(r => r.site))).sort();
      PREV = PREV.filter(r => comInv.has(kSite(r.site)));
    }
    if (d.usuarios) USUARIOS = d.usuarios;
    if (d.replan) REPLAN = d.replan;
    if (d.pode_validar !== undefined) PODE_VALIDAR = !!d.pode_validar;
  }

  // ---------------------------------------------------------------- login
  function mostrarLogin(msg, tipo) {
    $("#app").hidden = true; $("#tela-login").hidden = false;
    const m = $("#msg-login"); m.textContent = msg || ""; m.className = "msg " + (tipo || "");
  }
  async function entrar(acao) {
    const email = $("#l-email").value.trim(), senha = $("#l-senha").value;
    if (!email || senha.length < 6) { mostrarLogin("Digite o e-mail e uma senha com pelo menos 6 caracteres.", "erro"); return; }
    try {
      const r = await api(acao, { email, senha });
      guardarSessao({ email, token: r.token });
      EU = r.usuario;
      await api("dados");
      abrirApp();
    } catch (e) { mostrarLogin(e.message, "erro"); }
  }
  $("#form-login").addEventListener("submit", e => { e.preventDefault(); entrar("login"); });
  $("#bt-primeiro").addEventListener("click", () => entrar("primeiro_acesso"));
  $("#bt-sair").addEventListener("click", async () => {
    try { await api("sair"); } catch (e) { }
    guardarSessao(null); EU = null; mostrarLogin("Você saiu.", "ok");
  });

  function abrirApp() {
    $("#tela-login").hidden = true; $("#app").hidden = false;
    $("#eu-nome").textContent = EU ? (EU.nome || EU.email) : "";
    document.body.classList.toggle("admin", !!EU && EU.perfil === "admin");
    const bl = (EU && EU.bloqueios || "").split(",");
    $$('.aba[data-tela="base"]').forEach(b => { b.hidden = bl.indexOf("bases") >= 0; });
    $$('.aba[data-tela="usuarios"]').forEach(b => { b.hidden = bl.indexOf("usuarios") >= 0; });
    $$('.aba[data-tela="faturamento"]').forEach(b => { b.hidden = !podeFat(); });
    montarFiltros();
    irPara(TELA);
  }

  // ---------------------------------------------------------------- navegação
  $("#abas").addEventListener("click", e => { const b = e.target.closest(".aba"); if (b) irPara(b.dataset.tela); });
  function irPara(t) {
    if (document.body.classList.contains("admin") === false && (t === "base" || t === "usuarios")) t = "painel";
    if (t === "faturamento" && !podeFat()) t = "painel";
    TELA = t;
    $$(".aba").forEach(b => b.classList.toggle("on", b.dataset.tela === t));
    $$("section.tela").forEach(s => { s.hidden = s.dataset.tela !== t; });
    document.body.classList.toggle("so-lista-base", t === "base" || t === "usuarios");
    desenhar();
  }

  // ---------------------------------------------------------------- filtros
  const SEL = { ciclo: "#f-ciclo", tec: "#f-tec", site: "#f-site", uf: "#f-uf", sit: "#f-sit", val: "#f-val" };
  function opcoes(sel, valores, todos, rotulo) {
    const el = $(sel), atual = el.value;
    el.innerHTML = `<option value="">${todos}</option>` + valores.map(v => `<option value="${esc(v)}">${esc(rotulo ? rotulo(v) : v)}</option>`).join("");
    if (valores.indexOf(atual) >= 0) el.value = atual;
  }
  function montarFiltros() {
    const meses = Array.from(new Set(PREV.map(r => r.mes))).filter(Boolean).sort().reverse();
    const elM = $("#f-mes");
    elM.innerHTML = meses.map(m => `<option value="${m}">${esc(mesRot(m))}</option>`).join("") || `<option value="">(nenhuma base)</option>`;
    if (meses.indexOf(F.mes) < 0) {
      const atual = hojeIso().slice(0, 7);
      F.mes = meses.indexOf(atual) >= 0 ? atual : (meses[0] || "");
    }
    elM.value = F.mes;
    // FOLHA (16 a 15): sites que chegaram a 100% dentro da folha, pela data de conclusão
    const fols = Array.from(new Set(sitesFinalizados().map(x => folhaDe(x.dt)).concat(PREV.map(r => folhaDe(r.data))).filter(Boolean))).sort().reverse();
    // abre na folha atual (a de ontem); se ela ainda não tem nada, na folha mais recente que não é futura
    if (!FOLHA_AUTO && fols.length) {
      FOLHA_AUTO = true; const fa = folhaDe(addDia(hojeIso(), -1));
      F.folha = fols.indexOf(fa) >= 0 ? fa : (fols.filter(f => f <= fa)[0] || fols[fols.length - 1]);
    }
    if (F.folha && fols.indexOf(F.folha) < 0) F.folha = "";
    $("#f-folha").innerHTML = `<option value="">Todas (usa o Mês)</option>` + fols.map(f => `<option value="${f}">${esc(folhaRot(f))}</option>`).join("");
    $("#f-folha").value = F.folha;
    elM.disabled = !!F.folha; $("#f-ciclo").disabled = !!F.folha;
    // com folha escolhida, o Mês mostra o mês da folha (a que termina no dia 15): 16/12 a 15/01 = Janeiro
    if (F.folha) { elM.innerHTML = `<option value="">${esc(mesRot(folhaMes(F.folha)))}</option>`; elM.value = ""; }
    const doMes = PREV.filter(r => r.mes === F.mes);
    const uniq = k => Array.from(new Set(doMes.map(r => r[k]).filter(Boolean))).sort((a, b) => a.localeCompare(b, "pt-BR"));
    opcoes("#f-ciclo", uniq("ciclo"), "Todos");
    // tudo pela DATA: não escolhe ciclo sozinho (o filtro Ciclo continua disponível)
    opcoes("#f-tec", uniq("tecnico"), "Todos");
    opcoes("#f-site", uniq("site"), "Todos");
    opcoes("#f-uf", uniq("uf"), "Todas");
    opcoes("#f-sit", ["Finalizada", "Parcial", "Em andamento", "A fazer", "Atrasada", "Pendente (não finalizada)"], "Todas");
    opcoes("#f-val", ["V", "VCR", "NV", "(sem validação)"], "Todas", v => ROT_VAL[v] || v);
    Object.keys(SEL).forEach(k => { $(SEL[k]).value = F[k]; if ($(SEL[k]).value !== F[k]) F[k] = ""; });
    // última base enviada
    const ult = doMes.reduce((a, r) => (String(r.enviado_em) > String(a.enviado_em || "") ? r : a), {});
    if (F.folha) { $("#info-base").textContent = `Folha ${folhaRot(F.folha)}: sites do ciclo ${cicloDaFolha(F.folha)} (a ida que termina depois do dia 15 já é do ciclo novo). Realizado = sites 100%, no dia da conclusão.` + (FORA_CARGA.length ? ` · ${FORA_CARGA.length} site(s) sem equipamento no inventário fora da carga.` : ""); $("#info-base").title = FORA_CARGA.length ? "Fora da carga: " + FORA_CARGA.join(", ") : ""; return; }
    $("#info-base").textContent = ult.enviado_em ? `Base de ${mesRot(F.mes)} enviada por ${ult.enviado_por || "?"} em ${new Date(ult.enviado_em).toLocaleString("pt-BR")} · ciclo ${ult.ciclo || "—"}` :
      (PREV.length ? "" : (EU && EU.perfil === "admin" ? "Nenhuma base enviada ainda. Use ⬆️ Subir base." : "Nenhuma base enviada ainda."));
  }
  $("#f-folha").addEventListener("change", e => { F.folha = e.target.value; DIA_SEL = ""; montarFiltros(); desenhar(); });
  $("#f-mes").addEventListener("change", e => { F.mes = e.target.value; DIA_SEL = ""; montarFiltros(); desenhar(); });
  Object.keys(SEL).forEach(k => $(SEL[k]).addEventListener("change", e => { F[k] = e.target.value; desenhar(); }));
  $("#f-busca").addEventListener("input", e => { F.busca = e.target.value; desenhar(); });
  $("#bt-limpar").addEventListener("click", () => {
    Object.keys(SEL).forEach(k => { F[k] = ""; $(SEL[k]).value = ""; });
    F.busca = ""; $("#f-busca").value = ""; F.folha = ""; DIA_SEL = ""; montarFiltros(); desenhar();
  });

  // ALTERADO (28/12/2026): folha de 16 a 15 — "2026-12-16" = 16/12/2026 a 15/01/2027 (igual ao ciclo)
  function folhaDe(iso) {
    if (!/^\d{4}-\d{2}-\d{2}/.test(iso || "")) return "";
    let y = +iso.slice(0, 4), m = +iso.slice(5, 7);
    if (+iso.slice(8, 10) < 16) { m--; if (!m) { m = 12; y--; } }
    return y + "-" + String(m).padStart(2, "0") + "-16";
  }
  const normCiclo = c => semAc(c).toUpperCase().replace(/\s+/g, " ").trim();
  // ciclo da folha: folha 16/12 a 15/01 = ciclo 16-DEZ À 15-JAN
  function cicloDaFolha(f) { const m = +f.slice(5, 7); return "16-" + SIG[m - 1] + " À 15-" + SIG[m % 12]; }
  // mês da folha = mês em que ela termina (16/12 a 15/01 = Janeiro)
  function folhaMes(f) { let y = +f.slice(0, 4), m = +f.slice(5, 7) + 1; if (m > 12) { m = 1; y++; } return y + "-" + String(m).padStart(2, "0"); }
  function folhaRot(f) {
    const fm = folhaMes(f);
    return `${mesRot(fm)} · 16/${f.slice(5, 7)}/${f.slice(0, 4)} a 15/${fm.slice(5, 7)}/${fm.slice(0, 4)}`;
  }
  function janelaFolha(f) {
    let y = +f.slice(0, 4), m = +f.slice(5, 7) + 1; if (m > 12) { m = 1; y++; }
    return { ini: f, fim: y + "-" + String(m).padStart(2, "0") + "-15" };
  }
  // sites da folha: planejados na folha (1º dia) OU que chegaram a 100% na folha (mesmo começando antes)
  function sitesDaFolha(f) {
    const j = janelaFolha(f), set = new Set();
    Array.from(new Set(PREV.map(r => r.mes))).forEach(m => {
      porIda(PREV.filter(r => r.mes === m)).forEach(u => {
        const d = dataExec(u);
        const up = u.ultData || u.data;
        if ((up && up >= j.ini && up <= j.fim) || (u.sit === "Finalizada" && d >= j.ini && d <= j.fim)) set.add(m + "|" + chaveU(u));
      });
    });
    return set;
  }
  // um item por site finalizado (por mês de base): { chave: "mes|SITE", dt: dia em que ficou 100% }
  function sitesFinalizados() {
    const out = [];
    Array.from(new Set(PREV.map(r => r.mes))).forEach(m => {
      porIda(PREV.filter(r => r.mes === m)).forEach(u => {
        if (u.sit === "Finalizada") out.push({ chave: m + "|" + chaveU(u), dt: dataExec(u) });
      });
    });
    return out;
  }
  function filtradas() {
    const b = semAc(F.busca);
    let naFolha = null;
    // ALTERADO (24/12/2026): a FOLHA mostra os sites do CICLO dela, igual à base (folha Janeiro = ciclo 16-DEZ À 15-JAN)
    const cf = F.folha ? normCiclo(cicloDaFolha(F.folha)) : "";
    const lista = PREV.filter(r => (cf ? normCiclo(r.ciclo) === cf : r.mes === F.mes && (!F.ciclo || r.ciclo === F.ciclo)) &&
      (!F.tec || r.tecnico === F.tec) && (!F.site || r.site === F.site) && (!F.uf || r.uf === F.uf) &&
      (!F.sit || (F.sit === "Pendente (não finalizada)" ? r.sit !== "Finalizada" : r.sit === F.sit)) &&
      (!F.val || (F.val === "(sem validação)" ? !r.validacao : r.validacao === F.val)) &&
      (!b || semAc([r.site, r.tecnico, r.equipamento, r.executor, r.uf, r.pop, r.justificativas, r.acao_tecnico].join(" ")).indexOf(b) >= 0));
    if (!cf) return lista;
    // NOVO (28/12/2026): a mesma linha (site + data + ciclo) pode estar na base de Dezembro E na de Janeiro.
    //   Na folha fica só a da base enviada por último (não duplica na agenda, cards e tabelas).
    const mais = {};
    lista.forEach(r => {
      const k = kSite(r.site) + "|" + r.data + "|" + normCiclo(r.ciclo), o = mais[k];
      if (!o || String(r.enviado_em || "") > String(o.enviado_em || "") || (String(r.enviado_em || "") === String(o.enviado_em || "") && r.mes > o.mes)) mais[k] = r;
    });
    const usados = new Set(Object.values(mais));
    return lista.filter(r => usados.has(r));
  }

  // ---------------------------------------------------------------- desenho
  function desenhar() {
    if (!EU) return;
    if (TELA === "painel") desenharPainel();
    else if (TELA === "agenda") desenharAgenda();
    else if (TELA === "lista") desenharLista();
    else if (TELA === "usuarios") desenharUsuarios();
    else if (TELA === "faturamento") desenharFaturamento();
  }

  // ALTERADO: o painel conta por SITE (um site com vários dias planejados conta 1 vez).
  // Data do site = 1º dia planejado; Data Fim = maior Fim; situação = a do site (Execução 100% = Finalizada).
  const kSite = s => semAc(s).toUpperCase().replace(/[\s-]/g, "");
  // NOVO (24/12/2026): uma "ida ao site" = site + CICLO. A base nova traz o mesmo site em 2 ciclos
  //   (ex.: RJOGS 16/11 = 16-NOV À 15-DEZ e 14 a 16/12 = 16-DEZ À 15-JAN) — cada ciclo conta separado.
  // ALTERADO (28/12/2026): ida = site + ciclo + BLOCO de datas (datas com até 5 dias de intervalo = mesma ida,
  //   igual à consulta do Excel). Ex.: VTA JM 15–18/12 (atrasada) e 10/01 (replanejada no planejamento) = 2 idas.
  const chaveU = r => r._ida || ((kSite(r.site) || "?") + "|" + String(r.ciclo || ""));
  // NOVO (24/12/2026): com FOLHA escolhida, TODO o painel conta 1 por SITE:
  //   o site é Finalizado se alguma ida dele chegou a 100% dentro da folha (pela Data conclusão);
  //   senão vale a ida mais recente. Sem folha, conta por ida (site + ciclo), como antes.
  const chaveV = r => F.folha ? (kSite(r.site) || "?") : chaveU(r);
  function porSite(rows) {
    const idas = porIda(rows);
    if (!F.folha) return idas;
    const j = janelaFolha(F.folha), g = {};
    idas.forEach(u => { const k = kSite(u.site) || "?"; (g[k] = g[k] || []).push(u); });
    return Object.keys(g).map(k => {
      const us = g[k];
      const fin = us.filter(u => u.sit === "Finalizada" && dataExec(u) >= j.ini && dataExec(u) <= j.fim).sort((a, b) => dataExec(b).localeCompare(dataExec(a)));
      // sem 100% na folha: se alguma ida já passou da data e não fechou, o site está ATRASADO
      const atr = us.filter(u => u.sit === "Atrasada").sort((a, b) => String(a.ultData).localeCompare(String(b.ultData)));
      const rep = fin[0] || atr[0] || us.slice().sort((a, b) => String(b.ultData).localeCompare(String(a.ultData)))[0];
      return Object.assign({}, rep, { linhas: us.reduce((t, u) => t.concat(u.linhas), []).sort((a, b) => String(a.data).localeCompare(String(b.data))) });
    });
  }
  function porIda(rows) {
    const g0 = {}, g = {};
    rows.forEach(r => { const k = (kSite(r.site) || "?") + "|" + String(r.ciclo || ""); (g0[k] = g0[k] || []).push(r); });
    Object.keys(g0).forEach(k => {
      const rs = g0[k].slice().sort((a, b) => String(a.data).localeCompare(String(b.data)));
      let ini = "", ant = "";
      rs.forEach(r => {
        const d = /^\d{4}-\d{2}-\d{2}$/.test(r.data) ? r.data : "";
        if (d && (!ant || addDia(ant, 5) < d)) ini = d;
        if (d) ant = d;
        r._ida = k + "|" + (ini || "?");
        (g[r._ida] = g[r._ida] || []).push(r);
      });
    });
    return Object.keys(g).map(k => {
      const rs = g[k].slice().sort((a, b) => String(a.data).localeCompare(String(b.data)));
      const comData = rs.filter(r => r.data);
      const u = Object.assign({}, rs[0], {
        linhas: rs, data: comData.length ? comData[0].data : "", ultData: comData.length ? comData[comData.length - 1].data : "",
        fim: rs.map(r => r.fim).filter(Boolean).sort().pop() || "",
        validacao: (rs.find(r => r.validacao) || {}).validacao || "",
        execucao: (rs.find(r => r.execucao) || {}).execucao || "",
        executores: (rs.find(r => r.executores) || {}).executores || "",
        data_conclusao: (rs.find(r => r.data_conclusao) || {}).data_conclusao || "",
        executores_pend: (rs.find(r => r.executores_pend) || {}).executores_pend || "",
        equip_cad: +((rs.find(r => +r.equip_cad > 0) || {}).equip_cad || 0),
        equip_fin: +((rs.find(r => +r.equip_cad > 0) || {}).equip_fin || 0),
        status: (rs.find(r => r.status) || {}).status || ""
      });
      u.sit = situacao(u);
      return u;
    });
  }
  function contar(rows) {
    const us = porSite(rows);
    const c = { total: us.length, fin: 0, par: 0, and: 0, fazer: 0, atr: 0, V: 0, VCR: 0, NV: 0, semVal: 0, eqCad: 0, eqFin: 0 };
    us.forEach(r => {
      // equipamentos do inventário: feitos / cadastrados (site sem inventário: 1/1 se finalizado, 0/1 se não)
      if (r.equip_cad > 0) { c.eqCad += r.equip_cad; c.eqFin += Math.min(r.equip_fin, r.equip_cad); }
      else if (r.execucao) { c.eqCad += 1; c.eqFin += r.sit === "Finalizada" ? 1 : 0; }
      if (r.sit === "Finalizada") c.fin++; else if (r.sit === "Parcial") c.par++; else if (r.sit === "Em andamento") c.and++; else if (r.sit === "Atrasada") c.atr++; else c.fazer++;
      if (r.validacao === "V") c.V++; else if (r.validacao === "VCR") c.VCR++; else if (r.validacao === "NV") c.NV++; else c.semVal++;
    });
    c.pctSites = pct(c.fin, c.total);
    // % exec. = equipamentos feitos ÷ equipamentos do inventário (ex.: site parcial com 5 de 6 = 83,3%);
    // sem a coluna Execução na base, volta a ser sites finalizados ÷ sites
    c.pct = c.eqCad ? pct(c.eqFin, c.eqCad) : c.pctSites;
    return c;
  }
  const barra = v => `<div class="barra"><div class="fundo"><i style="width:${Math.min(100, v)}%;background:${v >= 90 ? "var(--fin)" : v >= 60 ? "#f59e0b" : "var(--atr)"}"></i></div><b>${fmtPct(v)}</b></div>`;

  // ---------------------------------------------------------------- Realizado x Meta acumulado (D-1)
  // Planejado acumulado = preventivas com DATA planejada até o dia.
  // Realizado acumulado = Finalizadas pela DATA FIM da validação (sem Data Fim: usa a DATA planejada).
  // D-1 = até ontem: Meta D-1 = planejado até ontem; Realizado D-1 = finalizadas com Data Fim até ontem.
  let GRAF_ACUM = null, GRAF_DIA = null;
  // dia em que o site ficou 100%: Data conclusão do inventário; senão a Data Fim; senão a DATA planejada
  // regra: o site conta como finalizado na ÚLTIMA data (começou hoje e terminou amanhã = conta amanhã)
  const dataExec = r => (/^\d{4}-\d{2}-\d{2}/.test(r.data_conclusao) ? r.data_conclusao : /^\d{4}-\d{2}-\d{2}/.test(r.fim) ? r.fim : r.ultData || r.data || "").slice(0, 10);
  function addDia(iso, n) { const d = new Date(iso + "T12:00:00"); d.setDate(d.getDate() + n); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }
  // "16-NOV À 15-DEZ" -> { ini: "2026-11-16", fim: "2026-12-15" } (o ano vem das datas das linhas do ciclo)
  const SIG = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"];
  function janelaCiclo(ciclo, rows) {
    const m = semAc(ciclo).toUpperCase().match(/(\d{1,2})-([A-Z]{3}).*?(\d{1,2})-([A-Z]{3})/);
    if (!m) return null;
    const mi = SIG.indexOf(m[2]), mf = SIG.indexOf(m[4]);
    if (mi < 0 || mf < 0) return null;
    const ds = rows.filter(r => r.ciclo === ciclo && /^\d{4}-\d{2}/.test(r.data)).map(r => r.data).sort();
    let ano = ds.length ? +ds[ds.length - 1].slice(0, 4) : new Date().getFullYear();
    if (ds.length && +ds[ds.length - 1].slice(5, 7) - 1 !== mf) ano = +ds[ds.length - 1].slice(0, 4) + (mf < mi ? 1 : 0);
    const anoIni = mf < mi ? ano - 1 : ano;
    const z = n => String(n).padStart(2, "0");
    return { ini: anoIni + "-" + z(mi + 1) + "-" + z(+m[1]), fim: ano + "-" + z(mf + 1) + "-" + z(+m[3]) };
  }
  // ciclo de ontem (D-1) entre os ciclos da base: é o que o painel abre selecionado
  function cicloAtual(rows) {
    const ontem = addDia(hojeIso(), -1);
    const cs = Array.from(new Set(rows.map(r => r.ciclo).filter(Boolean)));
    return cs.find(c => { const j = janelaCiclo(c, rows); return j && j.ini <= ontem && ontem <= j.fim; }) || "";
  }

  // Feriados que não contam como dia útil (mesma lista do painel do ESER — edite conforme o calendário)
  const FERIADOS = [
    "2026-01-01", "2026-02-16", "2026-02-17", "2026-04-03", "2026-04-21", "2026-05-01",
    "2026-06-04", "2026-09-07", "2026-10-12", "2026-11-02", "2026-11-15", "2026-11-20", "2026-12-25",
    "2027-01-01", "2027-02-08", "2027-02-09", "2027-03-26", "2027-04-21", "2027-05-01",
    "2027-05-27", "2027-09-07", "2027-10-12", "2027-11-02", "2027-11-15", "2027-11-20", "2027-12-25"
  ];
  const diaUtil = d => { const w = new Date(d + "T12:00:00").getDay(); return w !== 0 && w !== 6 && FERIADOS.indexOf(d) < 0; };

  function desenharAcumulado(linhas) {
    const ontem = addDia(hojeIso(), -1);
    const rows = porSite(linhas);   // 1 por site
    // ALTERADO (24/12/2026): o planejado conta na ÚLTIMA data planejada do site (começou dia 14 e vai até 16 = conta dia 16)
    const dPlan = r => r.ultData || r.data;
    const datas = rows.map(dPlan).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d)).sort();
    const fmtN = n => Number(n).toLocaleString("pt-BR");
    // FOLHA: planejado = 1º dia dentro da folha; realizado = chegou a 100% dentro da folha (mesmo que tenha começado antes)
    const jf = F.folha ? janelaFolha(F.folha) : null;
    const naJan = d => !jf || (d >= jf.ini && d <= jf.fim);
    const planRows = rows;   // com folha: todos os sites do ciclo da folha
    const planejado = planRows.length;
    const metaD1 = planRows.filter(r => dPlan(r) && dPlan(r) <= ontem).length;
    // mesma conclusão (site + data) em 2 idas/ciclos conta 1 vez só
    const vistos = new Set();
    const fins = rows.filter(r => r.sit === "Finalizada").filter(r => { const k = kSite(r.site) + "|" + dataExec(r); if (vistos.has(k)) return false; vistos.add(k); return true; });
    // ALTERADO (28/12/2026): o que foi concluído HOJE já conta como executado (meta continua D-1)
    const realD1 = fins.filter(r => dataExec(r) && dataExec(r) <= hojeIso()).length;
    const realHoje = fins.length - realD1;   // Data Fim hoje (entra amanhã)
    // ALTERADO (28/12/2026): Pendentes = TUDO que não está 100% (atrasados + os que ainda vão fazer)
    const pendL = planRows.filter(r => r.sit !== "Finalizada").sort((a, b) => String(dPlan(a)).localeCompare(String(dPlan(b))));
    const pendD1 = pendL.length;
    const pendAtr = pendL.filter(r => r.sit === "Atrasada").length, pendFaz = pendD1 - pendAtr;
    const hojeL = fins.filter(r => !(dataExec(r) && dataExec(r) <= ontem));   // NOVO (28/12/2026): nomes para conferir
    const ader = metaD1 ? realD1 / metaD1 * 100 : 0, entrega = planejado ? realD1 / planejado * 100 : 0;
    const saldo = realD1 - metaD1;
    // com um ciclo escolhido, o eixo vai do 1º ao último dia do ciclo (ex.: 16/11 a 15/12)
    const jan = jf || (F.ciclo ? janelaCiclo(F.ciclo, PREV.filter(r => r.mes === F.mes)) : null);
    const ini = jf ? jf.ini : jan ? (datas[0] && datas[0] < jan.ini ? datas[0] : jan.ini) : (datas[0] || (F.mes + "-01"));
    const fim = jf ? jf.fim : jan ? (datas.length && datas[datas.length - 1] > jan.fim ? datas[datas.length - 1] : jan.fim) : (datas[datas.length - 1] || ini);
    const dias = []; for (let d = ini; d <= fim && dias.length < 400; d = addDia(d, 1)) dias.push(d);
    // dias úteis (seg a sex) da janela: decorridos até ontem / restantes
    const uteis = dias.filter(diaUtil);
    const decorridos = uteis.filter(d => d <= ontem).length, restantes = uteis.length - decorridos;
    const cor = p => p >= 100 ? "var(--fin)" : p >= 95 ? "#d97706" : "var(--atr)";
    const p2 = v => v.toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + "%";
    $("#kpis-d1").innerHTML = `
      <div class="kpi"><div class="k-rot">📋 Sites planejados</div><div class="k-val">${fmtN(planejado)}</div>
        <div class="k-sub">${jf ? "folha" : F.ciclo ? "ciclo " + esc(F.ciclo) : "todos os ciclos"} · ${dataBr(ini).slice(0, 5)} a ${dataBr(fim).slice(0, 5)}</div></div>
      <div class="kpi fin"><div class="k-rot">✅ Sites 100% / Meta D-1</div>
        <div class="k-val"><span style="color:var(--fin)">${fmtN(realD1)}</span> <span style="color:#cbd5e1">|</span> ${fmtN(metaD1)}</div>
        <div class="k-sub">Entrega D-1 <b style="color:${cor(ader)}">${p2(entrega)}</b> · Planejado D-1 <b>${p2(planejado ? metaD1 / planejado * 100 : 0)}</b></div></div>
      <div class="kpi"><div class="k-rot">📅 Dias úteis (D-1)</div>
        <div class="k-val">${decorridos} <small class="k-sub">decorridos</small> / ${restantes} <small class="k-sub">${restantes === 1 ? "restante" : "restantes"}</small></div>
        <div class="k-sub">${uteis.length} dias úteis ${jf ? "na folha" : jan ? "no ciclo" : ""} (seg a sex, sem feriados) · ${p2(uteis.length ? decorridos / uteis.length * 100 : 0)} decorridos</div></div>
      <div class="kpi" style="border-left-color:${cor(ader)}"><div class="k-rot">📈 Aderência</div>
        <div class="k-val" style="color:${cor(ader)}">${p2(ader)}</div>
        <div class="k-sub" style="color:${cor(ader)}">${ader >= 100 ? "▲ meta batida" : ader >= 95 ? "● 2º patamar (≥95%)" : "▼ abaixo de 95%"} · saldo ${(saldo > 0 ? "+" : "") + fmtN(saldo)}</div>
        <div class="k-sub">Meta 100% · 2º patamar 95%</div></div>
      <div class="kpi atr"><div class="k-rot">⚠️ Pendentes</div>
        <div class="k-val" style="color:var(--atr)">${fmtN(pendD1)}</div>
        <div class="k-sub"><b style="color:var(--atr)">${fmtN(pendAtr)} atrasados</b> · <b>${fmtN(pendFaz)} a fazer</b></div>
</div>`;

    const cv = $("#graf-acum");
    if (!window.Chart) { cv.parentNode.innerHTML = '<p class="nota">Não consegui carregar o gráfico (Chart.js). Atualize a página.</p>'; return; }
    const planDia = {}, realDia = {};
    planRows.forEach(r => { const d = dPlan(r); if (d) planDia[d] = (planDia[d] || 0) + 1; });
    let antes = 0;   // Data Fim antes do 1º dia do gráfico entra no ponto inicial
    fins.forEach(r => { const d = dataExec(r); if (!d) return; if (d < ini) antes++; else realDia[d] = (realDia[d] || 0) + 1; });
    let ap = 0, ar = antes;
    const plan = [], real = [];
    dias.forEach(d => { ap += planDia[d] || 0; ar += realDia[d] || 0; plan.push(ap); real.push(d <= hojeIso() ? ar : null); });
    const rot = dias.map(d => d.slice(8, 10) + "/" + d.slice(5, 7));
    // rótulos dos valores (a cada 3 dias + o último), sem plugin extra
    const rotulos = {
      id: "rotulos",
      afterDatasetsDraw(ch) {
        const g = ch.ctx; g.save(); g.font = "700 10px Inter, sans-serif"; g.textAlign = "center";
        ch.data.datasets.forEach((ds, i) => {
          const meta = ch.getDatasetMeta(i); if (meta.hidden) return;
          let ult = ds.data.length - 1; while (ult > 0 && ds.data[ult] == null) ult--;
          meta.data.forEach((pt, j) => {
            const v = ds.data[j]; if (v == null) return;
            if (!(j === ult || (j < ult - 2 && j % 3 === 0 && (j === 0 || v !== ds.data[j - 1])))) return;
            g.fillStyle = i === 0 ? "#64748b" : "#0f172a";
            g.fillText(fmtN(v), pt.x, i === 0 ? pt.y - 9 : pt.y + 16);
          });
        });
        g.restore();
      }
    };
    if (GRAF_ACUM) GRAF_ACUM.destroy();
    GRAF_ACUM = new Chart(cv, {
      type: "line",
      data: { labels: rot, datasets: [
        { label: "Planejado Acumulado", data: plan, borderColor: "#64748b", backgroundColor: "#64748b", borderDash: [3, 4], borderWidth: 2, pointStyle: "rect", pointRadius: 3, tension: 0 },
        { label: "Realizado Acumulado", data: real, borderColor: "#0e7c86", backgroundColor: "#0e7c86", borderWidth: 3, pointRadius: 4, tension: 0.25, spanGaps: false }
      ] },
      options: {
        responsive: true, maintainAspectRatio: false, animation: false,
        layout: { padding: { top: 18, right: 20 } },
        interaction: { mode: "index", intersect: false },
        plugins: { legend: { position: "top", align: "start", labels: { usePointStyle: true, boxWidth: 8, boxHeight: 8, font: { weight: "600" } } },
          tooltip: { callbacks: { label: c => `${c.dataset.label}: ${fmtN(c.parsed.y)}` } } },
        scales: { y: { beginAtZero: true, grid: { display: false }, ticks: { callback: v => fmtN(v) } }, x: { grid: { display: false }, ticks: { font: { size: 10 } } } }
      },
      plugins: [rotulos]
    });
  }

  function desenharPainel() {
    const rows = filtradas(), c = contar(rows);
    desenharAcumulado(rows);
    const k = (cls, rot, val, sub, sit) => `<div class="kpi ${cls}" ${sit ? `data-sit="${sit}" title="Clique para filtrar"` : ""}><div class="k-rot">${rot}</div><div class="k-val">${val}</div><div class="k-sub">${sub || ""}</div></div>`;
    $("#kpis").innerHTML =
      k("fin", "Sites 100%", c.fin, fmtPct(c.pctSites) + " dos sites · todos os equipamentos", "Finalizada") +
      k("", "Equipamentos", c.eqCad ? c.eqFin + " / " + c.eqCad : "—", c.eqCad ? fmtPct(c.pct) + " do inventário executado" : "base sem a coluna Execução") +
      k("par", "Parcial", c.par, "faltam equipamentos · última data ainda não passou", "Parcial") +
      k("and", "Em andamento", c.and, fmtPct(pct(c.and, c.total)), "Em andamento") +
      k("fazer", "A fazer", c.fazer, "data ainda não chegou", "A fazer") +
      k("atr", "Atrasadas", c.atr, "última data passou e não está 100% (inclui parciais)", "Atrasada") +
      k("val", "Validação", (c.V + c.VCR) + " / " + c.NV, `V ${c.V} · VCR ${c.VCR} · <b style="color:var(--erro)">NV ${c.NV}</b>`);
    $$("#kpis .kpi[data-sit]").forEach(el => el.addEventListener("click", () => { F.sit = F.sit === el.dataset.sit ? "" : el.dataset.sit; $("#f-sit").value = F.sit; desenhar(); }));

    if ($("#tab-tec")) resumoPor("#tab-tec", rows, "tecnico", "Técnico", v => { F.tec = F.tec === v ? "" : v; $("#f-tec").value = F.tec; desenhar(); });
    desenharExecutores(rows);
    desenharParciais(rows);
    resumoPor("#tab-site", rows, "site", "Site", v => { F.site = F.site === v ? "" : v; $("#f-site").value = F.site; desenhar(); }, true);

    // ALTERADO: GRÁFICO por dia (data da base): barras empilhadas de equipamentos do inventário dos sites planejados no dia
    //   verde = executados · cinza = faltam. Tooltip mostra cada site: executados/inventário.
    const sitesUn = {};
    porSite(rows).forEach(u => { sitesUn[chaveV(u)] = u; });
    // ALTERADO (24/12/2026): cada site entra UMA vez, na data da ÚLTIMA execução
    //   (100% = Data conclusão; senão = última data planejada)
    const porDia = {};
    Object.keys(sitesUn).forEach(k => { const u = sitesUn[k], d = dataExec(u); if (!d) return; (porDia[d] = porDia[d] || {})[k] = u; });
    const dias = Object.keys(porDia).sort();
    const cv = $("#graf-dia");
    if (GRAF_DIA) { GRAF_DIA.destroy(); GRAF_DIA = null; }
    if (!cv || !window.Chart || !dias.length) return;
    const info = dias.map(d => {
      const us = Object.values(porDia[d]).sort((a, b) => String(a.site).localeCompare(String(b.site)));
      const cad = us.reduce((t, u) => t + (u.equip_cad || 0), 0), fin = us.reduce((t, u) => t + Math.min(u.equip_fin || 0, u.equip_cad || 0), 0);
      return { d, us, cad, fin };
    });
    const fmtN = n => Number(n).toLocaleString("pt-BR");
    const topo = {
      id: "topo",
      afterDatasetsDraw(ch) {
        const g = ch.ctx, meta = ch.getDatasetMeta(1); g.save(); g.font = "700 10px Inter, sans-serif"; g.textAlign = "center"; g.fillStyle = "#334155";
        meta.data.forEach((b, j) => {
          const x = info[j];
          g.font = "700 10px Inter, sans-serif"; g.fillStyle = "#334155"; g.fillText(`${x.fin}/${x.cad}`, b.x, b.y - 5);
          g.font = "600 9px Inter, sans-serif"; g.fillStyle = "#64748b"; g.fillText(`${x.us.length} site${x.us.length > 1 ? "s" : ""}`, b.x, b.y - 16);
        });
        g.restore();
      }
    };
    GRAF_DIA = new Chart(cv, {
      type: "bar",
      data: {
        labels: info.map(x => x.d.slice(8, 10) + "/" + x.d.slice(5, 7)),
        datasets: [
          { label: "Equipamentos executados", data: info.map(x => x.fin), backgroundColor: "#16a34a", stack: "e", borderRadius: 3 },
          { label: "Equipamentos que faltam", data: info.map(x => x.cad - x.fin), backgroundColor: "#cbd5e1", stack: "e", borderRadius: 3 }
        ]
      },
      options: {
        responsive: true, maintainAspectRatio: false, animation: false,
        layout: { padding: { top: 26 } },
        interaction: { mode: "index", intersect: false },
        plugins: {
          legend: { position: "top", align: "start", labels: { usePointStyle: true, boxWidth: 8, boxHeight: 8, font: { weight: "600" } } },
          tooltip: {
            callbacks: {
              title: it => { const x = info[it[0].dataIndex]; return `${dataBr(x.d)} (${SEMANA[new Date(x.d + "T12:00:00").getDay()]}) — ${x.us.length} site(s) · ${x.fin}/${x.cad} equipamentos`; },
              label: () => null,
              afterBody: it => info[it[0].dataIndex].us.map(u => `${u.site}: ${u.equip_cad ? (u.equip_fin || 0) + "/" + u.equip_cad + " equip." : "sem inventário"} · ${u.sit}`)
            }
          }
        },
        scales: {
          x: { stacked: true, grid: { display: false }, ticks: { font: { size: 10 } } },
          y: { stacked: true, beginAtZero: true, title: { display: true, text: "equipamentos" }, ticks: { callback: v => fmtN(v) } }
        },
        onClick: (e, els) => { if (els.length) { DIA_SEL = info[els[0].index].d; irPara("agenda"); } }
      },
      plugins: [topo]
    });
  }

  function resumoPor(sel, rows, campo, rotulo, aoClicar, comUf) {
    const g = {};
    rows.forEach(r => { const k = r[campo] || "(vazio)"; (g[k] = g[k] || []).push(r); });
    let lin = Object.keys(g).map(k => { const c = contar(g[k]); return { k, uf: comUf ? Array.from(new Set(g[k].map(r => r.uf).filter(Boolean))).join("/") : "", c }; });
    const o = ORD[sel] || { col: "total", dir: -1 };
    const val = l => o.col === "k" ? l.k : o.col === "pct" ? l.c.pct : o.col === "eq" ? l.c.eqFin : l.c[o.col];
    const eqTxt = c => c.eqCad ? `<span title="equipamentos feitos / do inventário">${c.eqFin}/${c.eqCad}</span>` : "";
    lin.sort((a, b) => { const x = val(a), y = val(b); return (typeof x === "string" ? x.localeCompare(y, "pt-BR") : x - y) * o.dir || a.k.localeCompare(b.k, "pt-BR"); });
    const cols = [["k", rotulo], ["total", "Sites"], ["fin", "100%"], ["par", "Parcial"], ["and", "Andam."], ["atr", "Atras."], ["fazer", "A fazer"], ["NV", "NV"], ["eq", "Equip."], ["pct", "% exec."]];
    const tot = contar(rows);
    const el = $(sel);
    el.innerHTML = `<thead><tr>${cols.map(c => `<th data-col="${c[0]}" class="${c[0] === "k" ? "" : "n"}">${c[1]}${o.col === c[0] ? (o.dir > 0 ? " ▲" : " ▼") : ""}</th>`).join("")}</tr></thead><tbody>` +
      lin.map(l => `<tr class="clic" data-k="${esc(l.k)}"><td>${esc(l.k)}${l.uf ? ` <span class="tag">${esc(l.uf)}</span>` : ""}</td><td class="n">${l.c.total}</td><td class="n">${l.c.fin}</td><td class="n" style="color:#b45309">${l.c.par || ""}</td><td class="n">${l.c.and || ""}</td><td class="n" style="color:var(--atr);font-weight:700">${l.c.atr || ""}</td><td class="n">${l.c.fazer || ""}</td><td class="n" style="color:var(--erro)">${l.c.NV || ""}</td><td class="n">${eqTxt(l.c)}</td><td>${barra(l.c.pct)}</td></tr>`).join("") +
      `</tbody><tfoot><tr><td>Total (${lin.length})</td><td class="n">${tot.total}</td><td class="n">${tot.fin}</td><td class="n">${tot.par}</td><td class="n">${tot.and}</td><td class="n">${tot.atr}</td><td class="n">${tot.fazer}</td><td class="n">${tot.NV}</td><td class="n">${eqTxt(tot)}</td><td>${barra(tot.pct)}</td></tr></tfoot>`;
    el.querySelectorAll("th").forEach(th => th.addEventListener("click", () => {
      const col = th.dataset.col; ORD[sel] = { col, dir: o.col === col ? -o.dir : (col === "k" ? 1 : -1) }; desenhar();
    }));
    el.querySelectorAll("tbody tr").forEach(tr => tr.addEventListener("click", () => aoClicar(tr.dataset.k)));
  }

  // ---------------------------------------------------------------- por executor (quem executou na validação)
  // "JOAO DA SILVA (5) ; MARIA (3)" -> [["JOAO DA SILVA", 5], ["MARIA", 3]]
  const lerExec = t => String(t || "").split(";").map(x => x.trim()).filter(Boolean).map(x => {
    const m = x.match(/^(.*?)\s*\((\d+)\)$/); return m ? [m[1].trim(), +m[2]] : [x, 0];
  });
  const nomeBonito = n => n.toLowerCase().replace(/(^|\s)\S/g, c => c.toUpperCase());
  function desenharExecutores(rows) {
    const el = $("#tab-exec"); if (!el) return;
    const us = porSite(rows), g = {};
    const pega = n => (g[n] = g[n] || { n, sites: new Set(), eq: 0, s100: new Set(), falta: new Set(), faltaEq: 0 });
    us.forEach(u => {
      lerExec(u.executores).forEach(([n, q]) => {
        const x = pega(n); x.sites.add(u.site); x.eq += q;
        if (u.sit === "Finalizada") x.s100.add(u.site);
        // visitou o site (finalizou algum equipamento) mas o site ainda não está 100% pelo inventário
        else if (u.equip_cad > 0 && u.equip_fin < u.equip_cad) { x.falta.add(u.site); x.faltaEq += u.equip_cad - u.equip_fin; }
      });
    });
    let lin = Object.values(g);
    const semDados = !us.some(u => u.executores || u.executores_pend);
    $("#nota-exec").textContent = semDados ? "A base ainda não tem a coluna Executores — atualize as consultas no Excel e suba a base de novo." :
      "Equipamentos do inventário finalizados na validação no ciclo, pela coluna Executor. Passe o mouse em \"Falta equip.\" para ver os sites.";
    const o = ORD["#tab-exec"] || { col: "eq", dir: -1 };
    const media = x => x.sites.size ? x.eq / x.sites.size : 0;
    const v = x => o.col === "n" ? x.n : o.col === "sites" ? x.sites.size : o.col === "s100" ? x.s100.size : o.col === "med" ? media(x) : o.col === "falta" ? x.falta.size : x.eq;
    if (o.col === "part") o.col = "eq";
    lin.sort((a, b) => { const p = v(a), q = v(b); return (typeof p === "string" ? p.localeCompare(q, "pt-BR") : p - q) * o.dir || a.n.localeCompare(b.n, "pt-BR"); });
    // só o que JÁ FOI EXECUTADO (finalizado na validação no ciclo)
    const cols = [["n", "Executor"], ["sites", "Sites"], ["eq", "Equip."], ["s100", "100%"], ["falta", "Falta equip."], ["part", "% total"]];
    const tot = { sites: new Set(), eq: 0, s100: new Set(), falta: new Set() };
    lin.forEach(x => { x.sites.forEach(s => tot.sites.add(s)); tot.eq += x.eq; x.s100.forEach(s => tot.s100.add(s)); x.falta.forEach(s => tot.falta.add(s)); });
    const f1 = n => n.toLocaleString("pt-BR", { maximumFractionDigits: 1 });
    el.innerHTML = `<thead><tr>${cols.map(c => `<th data-col="${c[0]}" class="${c[0] === "n" ? "" : "n"}">${c[1]}${o.col === c[0] ? (o.dir > 0 ? " ▲" : " ▼") : ""}</th>`).join("")}</tr></thead><tbody>` +
      (lin.length ? lin.map(x => `<tr title="${esc(Array.from(x.sites).join(", "))}"><td>${esc(nomeBonito(x.n))}</td><td class="n">${x.sites.size}</td><td class="n"><b>${x.eq}</b></td><td class="n" style="color:var(--fin)">${x.s100.size || ""}</td><td class="n" style="color:#b45309" title="${esc(Array.from(x.falta).join(", "))}">${x.falta.size ? `${x.falta.size} site(s) · ${x.faltaEq} eq.` : ""}</td><td class="n">${fmtPct(pct(x.eq, tot.eq))}</td></tr>`).join("")
        : `<tr><td colspan="6" class="nota">Nenhum executor com esses filtros.</td></tr>`) +
      `</tbody><tfoot><tr><td>Total (${lin.length})</td><td class="n">${tot.sites.size}</td><td class="n">${tot.eq}</td><td class="n">${tot.s100.size}</td><td class="n">${tot.falta.size} site(s)</td><td></td></tr></tfoot>`;
    el.querySelectorAll("th").forEach(th => th.addEventListener("click", () => {
      const col = th.dataset.col; ORD["#tab-exec"] = { col, dir: o.col === col ? -o.dir : (col === "n" ? 1 : -1) }; desenhar();
    }));
  }

  // ---------------------------------------------------------------- sites PARCIAIS: data programada (no mês) · feitos · faltam
  function desenharParciais(rows) {
    const el = $("#tab-parc"); if (!el) return;
    const ini = F.mes + "-01";
    const us = porSite(rows).filter(u => u.sit === "Parcial");
    const lin = us.map(u => {
      const ds = Array.from(new Set(u.linhas.map(r => r.data).filter(Boolean))).sort();
      const doMes = ds.filter(d => d >= ini), antes = ds.filter(d => d < ini);
      const prox = doMes.find(d => d >= hojeIso()) || "";
      return { u, doMes, antes, prox, falta: Math.max(0, (u.equip_cad || 0) - (u.equip_fin || 0)) };
    }).sort((a, b) => (a.doMes.length ? 1 : 0) - (b.doMes.length ? 1 : 0) || String(a.prox || "9").localeCompare(String(b.prox || "9")) || b.falta - a.falta);
    const dd = d => d.slice(8, 10) + "/" + d.slice(5, 7);
    const semData = lin.filter(l => !l.doMes.length).length;
    $("#nota-parc").innerHTML = lin.length ? `${lin.length} site(s) parcial(is)` + (semData ? ` · <b style="color:var(--atr)">${semData} sem data em ${esc(mesRot(F.mes).split("/")[0].toLowerCase())}</b> — precisam ser reprogramados` : "") : "";
    el.innerHTML = `<thead><tr><th>Site</th><th>Data programada</th><th class="n" title="equipamentos do inventário do site">Equip. no inventário</th><th class="n">Equip. executados</th><th class="n">Equip. faltando</th></tr></thead><tbody>` +
      (lin.length ? lin.map(l => `<tr title="${esc(l.u.equip_faltando ? "Faltam: " + l.u.equip_faltando : "")}">
        <td><b>${esc(l.u.site)}</b>${/^divergente/i.test(l.u.execucao) ? ' <span class="tag alerta" title="equipamentos da validação diferentes do inventário">diverg.</span>' : ""}</td>
        <td>${l.doMes.length ? l.doMes.map(d => `<span class="${d === l.prox ? "dt-prox" : d < hojeIso() ? "dt-pass" : ""}">${dd(d)}</span>`).join(" ") : `<span class="sit s-atr">sem data em ${esc(mesRot(F.mes).split("/")[0].toLowerCase())}</span>`}
          ${l.antes.length ? `<br><small class="nota">começou ${l.antes.map(dd).join(", ")}</small>` : ""}</td>
        <td class="n">${l.u.equip_cad || 0}</td>
        <td class="n" style="color:var(--fin);font-weight:700">${l.u.equip_fin || 0}</td>
        <td class="n" style="color:var(--atr);font-weight:700">${l.falta}</td></tr>`).join("")
        : `<tr><td colspan="5" class="nota">Nenhum site parcial com esses filtros.</td></tr>`) +
      (lin.length ? `</tbody><tfoot><tr><td>Total (${lin.length})</td><td></td><td class="n">${lin.reduce((t, l) => t + (l.u.equip_cad || 0), 0)}</td><td class="n">${lin.reduce((t, l) => t + (l.u.equip_fin || 0), 0)}</td><td class="n">${lin.reduce((t, l) => t + l.falta, 0)}</td></tr></tfoot>` : "</tbody>");
  }

  function diasDoMes(mes) {
    if (!/^\d{4}-\d{2}$/.test(mes)) return [];
    const [a, m] = mes.split("-").map(Number), n = new Date(a, m, 0).getDate();
    return Array.from({ length: n }, (_, i) => mes + "-" + String(i + 1).padStart(2, "0"));
  }

  // ---------------------------------------------------------------- agenda
  // ---------------------------------------------------------------- agenda
  // NOVO (24/12/2026): na agenda só 4 situações — Atrasado, A fazer, Em andamento, Finalizado.
  //   Site com 2+ dias que passou da ÚLTIMA data e não está 100%: os dias anteriores ficam CONGELADOS (cinza)
  //   e a última data fica ATRASADO (vermelho) com o botão Replanejar (nova data + técnico).
  //   Depois de replanejado: todos os dias antigos ficam cinza e o site aparece na nova data.
  // NOVO (24/12/2026): validação do replanejamento (Damares, Jean, Lívia) — Pendente / Validado / Recusado
  const stVal = rp => { const v = String(rp && rp.validacao || "").trim(); return v === "Validado" || v === "Recusado" ? v : "Pendente"; };
  // NOVO (24/12/2026): "troca de técnico" = editado na MESMA data (não é replanejamento: não fica azul e não precisa validar)
  const ehTroca = rp => !!rp && String(rp.nova_data || "") === String(rp.data_original || "");
  const ehRepValido = x => /^\d{4}-\d{2}-\d{2}$/.test(String(x.nova_data || "")) && !ehTroca(x);
  const ICO_VAL = { Pendente: "⏳", Validado: "✅", Recusado: "❌" };
  const ROT_VREP = { Pendente: "Aguardando validação", Validado: "Validado", Recusado: "Recusado" };
  const textoVal = rp => ROT_VREP[stVal(rp)] + (rp && rp.validado_por ? " por " + rp.validado_por + (rp.validado_em ? " em " + dataBr(String(rp.validado_em).slice(0, 10)) : "") : "") + (rp && rp.obs_validacao ? " — " + rp.obs_validacao : "");
  const CLS_AG = { "Finalizado": "s-fin", "Em andamento": "s-and", "A fazer": "s-fazer", "Atrasado": "s-atr", "Congelado": "s-cong" };
  const ehAdmin = () => !!EU && EU.perfil === "admin";
  const replanDe = (mes, site, ciclo) => REPLAN.find(x => String(x.mes) === mes && kSite(x.site) === kSite(site) && String(x.ciclo || "") === String(ciclo || "") && /^\d{4}-\d{2}-\d{2}$/.test(String(x.nova_data || ""))) || null;
  // situação do SITE na agenda
  function sitAgenda(u, hoje) {
    if (u.sit === "Finalizada") return "Finalizado";
    let rp = replanDe(u.mes, u.site, u.ciclo);
    if (rp && rp.data_original && u.linhas && !u.linhas.some(l => l.data === rp.data_original)) rp = null;   // é da outra ida
    const ult = rp ? rp.nova_data : u.ultData;
    if (ult && ult < hoje) return "Atrasado";
    if (u.sit === "Parcial" || u.sit === "Em andamento" || +u.equip_fin > 0) return "Em andamento";
    return "A fazer";
  }
  function desenharAgenda() {
    const rows = filtradas();
    // ALTERADO (28/12/2026): com folha, a agenda mostra a folha inteira (16/12 a 15/01), não só um mês
    // ALTERADO (28/12/2026): a agenda é SEMPRE de 16 a 15 (sem folha escolhida: a folha que termina no mês escolhido)
    const FA = F.folha || folhaDe(F.mes + "-15");
    $("#agenda-titulo").textContent = "Agenda — Folha " + folhaRot(FA);
    const hoje = hojeIso(), dd = d => d.slice(8, 10) + "/" + d.slice(5, 7);
    const sites = {};
    porIda(rows).forEach(u => { u.ag = sitAgenda(u, hoje); u.rp = replanDe(u.mes, u.site, u.ciclo);
      if (u.rp && u.rp.data_original && !u.linhas.some(l => l.data === u.rp.data_original)) u.rp = null;   // replanejamento é da OUTRA ida do site
      if (ehTroca(u.rp)) { u.troca = u.rp; u.rp = null; } sites[chaveU(u) + (F.folha ? "" : "|" + u.mes)] = u; });
    const uDe = r => sites[chaveU(r) + (F.folha ? "" : "|" + r.mes)] || { ag: "A fazer", ultData: r.data };
    // situação de cada item (linha planejada) no dia
    const sitItem = r => {
      const u = uDe(r);
      if (u.ag === "Finalizado") return r._fin ? "Finalizado" : "Congelado";
      if (r._replan) return u.ag;                       // o item na NOVA data
      if (u.rp) return "Congelado";                       // replanejado: dias antigos ficam cinza
      if (u.ag === "Atrasado") return r.data === u.ultData ? "Atrasado" : "Congelado";
      return u.ag;
    };
    const porDia = {};
    // finalizado: os dias planejados ficam cinza (menos o dia em que concluiu, que já entra verde abaixo)
    rows.forEach(r => { const u = uDe(r); if (u.ag !== "Finalizado" || r.data !== dataExec(u)) (porDia[r.data] = porDia[r.data] || []).push(r); });
    // itens replanejados: o site aparece na nova data, com o técnico novo
    Object.values(sites).forEach(u => {
      if (u.ag === "Finalizado") {   // finalizado: verde no dia em que CONCLUIU; os dias planejados antes ficam cinza
        const d = dataExec(u) || u.ultData; if (!d) return;
        if ((porDia[d] || []).some(x => x._fin && kSite(x.site) === kSite(u.site))) return;   // mesma conclusão de 2 idas: mostra 1 vez
        const r = Object.assign({}, u.linhas[u.linhas.length - 1], { data: d, _fin: true });
        (porDia[d] = porDia[d] || []).push(r); return;
      }
      if (!u.rp) return;
      const nd = u.rp.nova_data, r = Object.assign({}, u.linhas[u.linhas.length - 1], { data: nd, tecnico: u.rp.tecnico || u.tecnico, _replan: u.rp });
      (porDia[nd] = porDia[nd] || []).push(r);
    });
    const dias = FA ? (() => { const j = janelaFolha(FA), l = []; for (let d = j.ini; d <= j.fim && l.length < 40; d = addDia(d, 1)) l.push(d); return l; })() : diasDoMes(F.mes);
    if (!dias.length) { $("#calendario").innerHTML = `<p class="nota">Nenhuma base.</p>`; $("#dia-detalhe").hidden = true; return; }
    const ini = new Date(dias[0] + "T12:00:00").getDay();
    let h = SEMANA.map(s => `<div class="cal-cab">${s}</div>`).join("");
    for (let i = 0; i < ini; i++) h += `<div class="cal-dia fora"></div>`;
    const ordem = { "Atrasado": 0, "Em andamento": 1, "A fazer": 2, "Finalizado": 3, "Congelado": 4 };
    const atrasados = Object.values(sites).filter(u => u.ag === "Atrasado").sort((a, b) => String(a.rp ? a.rp.nova_data : a.ultData).localeCompare(String(b.rp ? b.rp.nova_data : b.ultData)) || a.site.localeCompare(b.site));
    const replanejados = Object.values(sites).filter(u => u.rp && u.ag !== "Finalizado" && u.ag !== "Atrasado").sort((a, b) => a.rp.nova_data.localeCompare(b.rp.nova_data));
    const btRep = u => ehAdmin() ? `<button class="bt-rep bt-rep-cal" data-rep="${esc(u.mes + "|" + u.ciclo + "|" + u.site)}" title="Escolher nova data e técnico">Replanejar</button>` : "";
    const pend = REPLAN.filter(x => ehRepValido(x) && stVal(x) === "Pendente").length;
    const bv = $("#bt-validar");
    if (bv) { bv.hidden = !PODE_VALIDAR; bv.textContent = "🛂 Validar replanejamentos" + (pend ? " (" + pend + " pendente" + (pend > 1 ? "s" : "") + ")" : ""); bv.classList.toggle("tem-pend", pend > 0); bv.onclick = abrirValidacao; }
    const boxA = $("#agenda-atr");
    if (false) {   // ALTERADO (24/12/2026): quadro de atrasados lá em cima saiu — os atrasados aparecem nos dias, com o botão Replanejar
      boxA.hidden = false;
      boxA.innerHTML = (atrasados.length ? `<div class="atr-tit">⚠️ Atrasados — ${atrasados.length} site(s) com a última data já vencida e não 100%</div><div class="atr-lista">` +
        atrasados.map(u => { const ul = u.rp ? u.rp.nova_data : u.ultData; return `<span class="atr-grupo"><button class="atr-it" data-dia="${ul}" title="${esc(u.site + " — " + u.tecnico + (u.equip_faltando ? "\nFalta: " + u.equip_faltando : ""))}"><b>${esc(u.site)}</b> · ${esc(primeiroNome(u.rp && u.rp.tecnico || u.tecnico))} <small>· ${u.rp ? "replanejado p/ " : ""}${dd(ul)}${u.equip_cad ? " · " + (u.equip_fin || 0) + "/" + u.equip_cad + " equip." : ""}</small></button></span>`; }).join("") + `</div>` : "") +
        (replanejados.length ? `<div class="atr-tit rep-tit">🔁 Replanejados — ${replanejados.length} site(s)</div><div class="atr-lista">` +
        replanejados.map(u => `<span class="atr-grupo"><button class="atr-it rep-it" data-dia="${u.rp.nova_data}" title="${esc("Antes: " + dataBr(u.rp.data_original) + (u.rp.obs ? "\n" + u.rp.obs : "") + "\nPor " + (u.rp.por || ""))}"><b>${esc(u.site)}</b> · ${esc(primeiroNome(u.rp.tecnico || u.tecnico))} <small>· ${dd(u.rp.nova_data)}</small></button></span>`).join("") + `</div>` : "");
    } else { boxA.hidden = true; boxA.innerHTML = ""; }
    dias.forEach(d => {
      const rs = (porDia[d] || []).slice().sort((a, b) => ordem[sitItem(a)] - ordem[sitItem(b)] || a.site.localeCompare(b.site));
      const fin = rs.filter(r => sitItem(r) === "Finalizado").length, wd = SEMANA[new Date(d + "T12:00:00").getDay()];
      const itens = rs.slice(0, 4).map(r => { const st = sitItem(r), u = uDe(r);
        // ALTERADO (24/12/2026): replanejado fica AZUL — na nova data (🔁 + validação) e na data antiga ("SITE → nova data")
        const rpI = st !== "Finalizado" ? (r._replan || u.rp) : null, novo = !!r._replan;
        const tit = r.site + " — " + (rpI ? "replanejado por " + (rpI.por || "—") + " de " + dataBr(rpI.data_original) + " para " + dataBr(rpI.nova_data) + " · técnico " + (rpI.tecnico || "—") + " · " + textoVal(rpI) : r.tecnico + " — " + st);
        const tr = !rpI && st !== "Finalizado" && st !== "Congelado" && u.troca && r.data === u.ultData ? u.troca : null;   // técnico que vai (editado)
        const edit = ehAdmin() && !rpI && (st === "A fazer" || st === "Em andamento") && u.mes && r.data === u.ultData
          ? `<button class="bt-edit" data-rep="${esc(u.mes + "|" + u.ciclo + "|" + u.site)}" title="Editar: técnico que vai / data">✏️</button>` : "";
        // NOVO (30/12/2026): parte feita NESTE dia (equipamentos com Data Fim = dia do agendamento)
        const fd = +r.feitos_dia || 0, fdTxt = fd && st !== "Finalizado" ? `<small class="feito-dia">✓ ${fd} feito${fd > 1 ? "s" : ""} no dia</small>` : "";
        return `<div class="cal-it ${rpI ? (novo ? "s-rep" : "s-rep-ant") : CLS_AG[st]}${edit ? " com-edit" : ""}${fdTxt ? " tem-feito" : ""}" title="${esc((tr ? tit + " · técnico que vai: " + tr.tecnico + " (por " + (tr.por || "—") + ")" : tit) + (fd ? " · " + fd + " equipamento(s) feito(s) neste dia" : ""))}">${edit}${rpI ? (novo ? "🔁" + ICO_VAL[stVal(rpI)] + " " + esc(r.site) : esc(r.site) + " → " + dd(rpI.nova_data)) + (novo ? `<small class="rep-por">por ${esc(nomeCurto(rpI.por))}</small>` : "") : esc(r.site) + (tr ? `<small class="rep-por">👷 ${esc(nomeCurto(tr.tecnico))}</small>` : "")}${fdTxt}</div>` +
          (st === "Atrasado" && !r._replan && u.mes ? btRep(u) : ""); }).join("");
      h += `<div class="cal-dia${d === hoje ? " hoje" : ""}${d === DIA_SEL ? " sel" : ""}" data-dia="${d}"><div class="cal-num"><span>${+d.slice(8)}${(d === dias[0] || d.slice(8) === "01") ? `<em class="cal-mes">${MESES_ROT[+d.slice(5, 7) - 1].slice(0, 3)}</em>` : ""} <small class="so-cel">${wd}</small></span>${rs.length ? `<small>${fin}/${rs.length}</small>` : ""}</div>${itens}${rs.length > 4 ? `<div class="cal-mais">+${rs.length - 4}</div>` : ""}</div>`;
    });
    const fora = rows.filter(r => dias.indexOf(r.data) < 0);
    $("#calendario").innerHTML = h;
    $$("#calendario .cal-dia[data-dia]").forEach(el => el.addEventListener("click", () => { DIA_SEL = DIA_SEL === el.dataset.dia ? "" : el.dataset.dia; desenharAgenda(); }));
    $$("#agenda-atr .atr-it").forEach(el => el.addEventListener("click", () => {
      if (dias.indexOf(el.dataset.dia) >= 0) { DIA_SEL = el.dataset.dia; desenharAgenda(); }
      else { const f = $("#fora-mes"); if (!f.hidden) f.scrollIntoView({ behavior: "smooth", block: "start" }); }
    }));
    const det = $("#dia-detalhe");
    if (DIA_SEL && dias.indexOf(DIA_SEL) >= 0) {
      const rs = (porDia[DIA_SEL] || []).map(r => { const u = uDe(r); return Object.assign({}, r, { ag: sitItem(r), _u: u }, u.troca && r.data === u.ultData ? { tecnico: u.troca.tecnico + " (era " + r.tecnico + ")" } : {}); });
      det.hidden = false;
      det.innerHTML = `<div class="linha-titulo"><h2>${SEMANA[new Date(DIA_SEL + "T12:00:00").getDay()]}, ${dataBr(DIA_SEL)} — ${rs.length} preventiva(s)</h2><button class="bt bt-mini" id="bt-fecha-dia">Fechar</button></div>` +
        (rs.length ? tabelaLinhas(rs, ["site", "uf", "tecnico", "pop", "acao", "ag", "execucao", "equip_faltando", "executores", "validacao", "rep"]) : `<p class="nota">Nada planejado neste dia.</p>`);
      $("#bt-fecha-dia").addEventListener("click", () => { DIA_SEL = ""; desenharAgenda(); });
      det.scrollIntoView({ behavior: "smooth", block: "nearest" });
    } else det.hidden = true;
    const cf = $("#fora-mes");
    if (fora.length) {
      const cc = contar(fora);
      cf.hidden = false;
      cf.innerHTML = `<h2>Fora do calendário de ${esc("16/" + FA.slice(5, 7) + " a 15/" + folhaMes(FA).slice(5, 7))} — ${fora.length} preventiva(s) <small class="nota">(${cc.fin} finalizada(s) · ${fora.length - cc.fin} pendente(s))</small></h2>` +
        `<p class="nota">Linhas da base com data de outro mês (ex.: pendentes do planejamento anterior que são do mesmo ciclo) ou sem data.</p>` +
        tabelaLinhas(fora.map(r => Object.assign({}, r, { ag: sitItem(r), _u: uDe(r) })), ["data", "site", "uf", "tecnico", "pop", "ag", "execucao", "equip_faltando", "executores", "validacao", "rep"]);
    } else cf.hidden = true;
    $$(".bt-rep, .bt-edit").forEach(b => b.addEventListener("click", ev => { ev.stopPropagation(); abrirReplan(b.dataset.rep); }));
  }

  // ---------- janela Replanejar (nova data + técnico) ----------
  function abrirReplan(chave) {
    const p = chave.split("|"), mes = p[0], ciclo = p[1], site = p.slice(2).join("|");
    // com 2 idas no mesmo ciclo: a atrasada primeiro; senão a última que não está finalizada
    const idas = porIda(PREV.filter(r => r.mes === mes && kSite(r.site) === kSite(site) && String(r.ciclo || "") === ciclo));
    const u = idas.find(x => x.sit === "Atrasada") || idas.filter(x => x.sit !== "Finalizada").pop() || idas[idas.length - 1];
    if (!u) return;
    const rp = replanDe(mes, site, ciclo), editar = u.sit !== "Finalizada" && u.ultData >= hojeIso() && (!rp || ehTroca(rp)), tecs = Array.from(new Set(PREV.map(r => r.tecnico).filter(Boolean))).sort();
    let m = $("#modal-rep");
    if (!m) { m = document.createElement("div"); m.id = "modal-rep"; m.className = "modal-rep"; document.body.appendChild(m); }
    m.innerHTML = `<form class="modal-caixa" id="form-rep">
      <h2>${editar ? "✏️ Editar" : "Replanejar"} <b>${esc(u.site)}</b></h2>
      <p class="nota">Planejado: ${u.linhas.map(r => dataBr(r.data)).filter(Boolean).join(", ")} · ${esc(u.tecnico)}${u.equip_cad ? ` · ${u.equip_fin || 0}/${u.equip_cad} equip.` : ""}${u.equip_faltando ? `<br>Falta: ${esc(u.equip_faltando)}` : ""}</p>
      ${editar ? `<p class="nota">Deixe a <b>mesma data</b> (${dataBr(u.ultData)}) para só trocar o <b>técnico que vai</b> — não precisa validar.<br>Se mudar a data, vira <b>replanejamento</b> (azul) e vai para validação (Damares, Jean, Lívia ou Vitor).</p>` : rp ? `<p class="val-rep val-${stVal(rp)}">${ICO_VAL[stVal(rp)]} ${esc(textoVal(rp))}<br><small>Ao salvar uma alteração, volta para "Aguardando validação".</small></p>` : `<p class="nota">Depois de salvo, o replanejamento fica <b>⏳ Aguardando validação</b> (Damares, Jean, Lívia ou Vitor).</p>`}
      <label class="campo">${editar ? "Data" : "Nova data"}<input type="date" id="rep-data" required value="${rp ? rp.nova_data : (editar ? u.ultData : "")}" min="${editar && u.ultData < hojeIso() ? u.ultData : hojeIso()}"></label>
      <label class="campo">Técnico que vai<input id="rep-tec" list="rep-tecs" required placeholder="Escolha ou digite o técnico" value="${esc(rp ? rp.tecnico : "")}"><datalist id="rep-tecs">${tecs.map(t => `<option value="${esc(t)}">`).join("")}</datalist></label>
      <label class="campo">Observação<input id="rep-obs" value="${esc(rp ? rp.obs : "")}" placeholder="ex.: falta condensadora, acesso liberado dia 26"></label>
      <div class="botoes"><button class="bt bt-rep-sal" type="submit">💾 Salvar</button>${rp ? `<button class="bt" type="button" id="rep-desfaz">${ehTroca(rp) ? "Desfazer edição" : "Desfazer replanejamento"}</button>` : ""}<button class="bt" type="button" id="rep-cancela">Cancelar</button></div>
      <div class="msg" id="rep-msg"></div></form>`;
    m.hidden = false;
    const fecha = () => { m.hidden = true; };
    $("#rep-cancela").onclick = fecha;
    m.onclick = ev => { if (ev.target === m) fecha(); };
    const enviar = async (nova) => {
      const msg = $("#rep-msg");
      try {
        await api("replanejar", { mes, ciclo, site: u.site, data_original: u.ultData, nova_data: nova, tecnico: $("#rep-tec").value.trim(), obs: $("#rep-obs").value.trim() });
        fecha(); desenhar();
      } catch (e) { msg.textContent = e.message; msg.className = "msg erro"; }
    };
    if (rp) $("#rep-desfaz").onclick = () => enviar("");
    $("#form-rep").onsubmit = ev => { ev.preventDefault(); const d = $("#rep-data").value; if (!d) return; enviar(d); };
  }
  const nomeCurto = n => { const p = String(n || "").trim().split(/\s+/).filter(Boolean); return p.length ? p[0] + (p.length > 1 ? " " + p[p.length - 1] : "") : "—"; };
  const primeiroNome = n => String(n || "").trim().split(/\s+/)[0] || "—";

  // ---------- NOVO (24/12/2026): janela Validar replanejamentos (só Damares, Jean, Lívia e Vitor) ----------
  //   Mostra todos os replanejamentos: quem validou confere (ex.: e-mail para a Claro) e clica Validar ou Recusar.
  function abrirValidacao() {
    if (!PODE_VALIDAR) return;
    let m = $("#modal-val");
    if (!m) { m = document.createElement("div"); m.id = "modal-val"; m.className = "modal-rep"; document.body.appendChild(m); }
    const ordemV = { Pendente: 0, Recusado: 1, Validado: 2 };
    let filtro = "Pendente";
    const fecha = () => { m.hidden = true; };
    const montar = () => {
      const lista = REPLAN.filter(ehRepValido)
        .filter(x => !filtro || stVal(x) === filtro)
        .sort((a, b) => ordemV[stVal(a)] - ordemV[stVal(b)] || String(a.nova_data).localeCompare(String(b.nova_data)) || String(a.site).localeCompare(String(b.site)));
      const conta = st => REPLAN.filter(x => ehRepValido(x) && stVal(x) === st).length;
      m.innerHTML = `<div class="modal-caixa modal-larga">
        <div class="linha-titulo"><h2>🛂 Validar replanejamentos</h2><button class="bt bt-mini" type="button" id="val-fecha">Fechar</button></div>
        <p class="nota">Confira se a Claro foi avisada da reprogramação (ex.: e-mail) e clique em <b>Validar</b>. Para <b>Recusar</b>, escreva o motivo.</p>
        <div class="val-filtros">${["Pendente", "Validado", "Recusado", ""].map(f => `<button type="button" class="bt bt-mini${f === filtro ? " ativo" : ""}" data-f="${f}">${f ? ICO_VAL[f] + " " + ROT_VREP[f] + " (" + conta(f) + ")" : "Todos"}</button>`).join("")}</div>
        ${lista.length ? `<div class="val-lista">${lista.map((x, i) => `<div class="val-card val-${stVal(x)}">
          <div class="val-top"><b>${esc(x.site)}</b> <small>${esc(x.ciclo || "")}</small><span class="val-st">${ICO_VAL[stVal(x)]} ${esc(ROT_VREP[stVal(x)])}</span></div>
          <div>📅 ${dataBr(x.data_original) || "—"} → <b>${dataBr(x.nova_data)}</b> · 👷 <b>${esc(x.tecnico || "—")}</b></div>
          ${x.obs ? `<div class="nota">Obs.: ${esc(x.obs)}</div>` : ""}
          <div class="nota">Replanejado por ${esc(x.por || "—")}${x.em ? " em " + dataBr(String(x.em).slice(0, 10)) : ""}</div>
          ${stVal(x) !== "Pendente" ? `<div class="nota">${esc(textoVal(x))}</div>` : ""}
          <div class="val-acoes"><input class="val-obs" data-i="${i}" placeholder="Observação (ex.: e-mail para a Claro enviado 23/12)" value="${esc(stVal(x) === "Pendente" ? "" : x.obs_validacao || "")}">
            <button type="button" class="bt bt-ok" data-i="${i}" data-d="Validado">✅ Validar</button>
            <button type="button" class="bt bt-nao" data-i="${i}" data-d="Recusado">❌ Recusar</button>
            ${stVal(x) !== "Pendente" ? `<button type="button" class="bt bt-mini" data-i="${i}" data-d="Pendente">Voltar p/ pendente</button>` : ""}</div>
          <div class="msg" id="val-msg-${i}"></div></div>`).join("")}</div>` : `<p class="nota">Nenhum replanejamento ${filtro ? ROT_VREP[filtro].toLowerCase() : ""}.</p>`}
      </div>`;
      $("#val-fecha").onclick = fecha;
      m.querySelectorAll(".val-filtros button").forEach(b => { b.onclick = () => { filtro = b.dataset.f; montar(); }; });
      m.querySelectorAll("button[data-d]").forEach(b => {
        b.onclick = async () => {
          const x = lista[+b.dataset.i], obs = m.querySelector(`.val-obs[data-i="${b.dataset.i}"]`).value.trim(), msg = $("#val-msg-" + b.dataset.i);
          if (b.dataset.d === "Recusado" && !obs) { msg.textContent = "Escreva o motivo da recusa na observação."; msg.className = "msg erro"; return; }
          b.disabled = true; msg.textContent = "Salvando…"; msg.className = "msg";
          try { await api("validar_replan", { mes: x.mes, ciclo: x.ciclo, site: x.site, decisao: b.dataset.d, obs }); montar(); desenhar(); }
          catch (e) { b.disabled = false; msg.textContent = e.message; msg.className = "msg erro"; }
        };
      });
    };
    montar();
    m.hidden = false;
    m.onclick = ev => { if (ev.target === m) fecha(); };
  }

  // ---------------------------------------------------------------- faturamento
  // NOVO (24/12/2026): valor do contrato de cada site (aba Planta da base). Site 100% = valor inteiro a faturar.
  //   Só aparece para quem tem "💰 Pode ver Faturamento" marcado em Usuários (o valor nem chega para os outros).
  const podeFat = () => !!EU && !!EU.faturamento;
  const brl = v => (+v || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
  let ORD_FAT = { col: "sit", dir: 1 }, FILT_FAT = "";
  function desenharFaturamento() {
    const us = porSite(filtradas()).map(u => {
      const v = u.valor === "" || u.valor == null ? null : +String(u.valor).replace(",", ".");
      const fin = u.sit === "Finalizada", de = fin ? dataExec(u) : "";
      return Object.assign(u, { _v: isNaN(v) ? null : v, _fat: fin && v ? v : 0, _pend: !fin && v ? v : 0, _folha: de ? mesRot(folhaMes(folhaDe(de))) : "" });
    });
    const soma = (l, k) => l.reduce((t, u) => t + (u[k] || 0), 0);
    const tot = soma(us, "_v"), fat = soma(us, "_fat"), pend = soma(us, "_pend");
    const nFin = us.filter(u => u.sit === "Finalizada").length, semV = us.filter(u => u._v == null);
    const per = F.folha ? "folha " + folhaRot(F.folha) : mesRot(F.mes);
    const pc = v => tot ? (v / tot * 100).toLocaleString("pt-BR", { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + "%" : "—";
    $("#fat-kpis").innerHTML =
      `<div class="kpi"><div class="k-rot">💼 Total Esperado</div><div class="k-val">${brl(tot)}</div><div class="k-sub">${us.length} site(s) · ${esc(per)}${semV.length ? ` · ${semV.length} sem valor na Planta` : ""}</div></div>` +
      `<div class="kpi fin"><div class="k-rot">✅ Para medição (100%)</div><div class="k-val">${brl(fat)}</div><div class="k-sub"><b>${pc(fat)}</b> do Total Esperado · ${nFin} site(s) 100%</div></div>` +
      `<div class="kpi atr"><div class="k-rot">⏳ Pendente</div><div class="k-val">${brl(pend)}</div><div class="k-sub"><b>${pc(pend)}</b> do Total Esperado · ${us.length - nFin} site(s) não 100%</div></div>`;
    // por UF
    const ufs = {};
    us.forEach(u => { const k = u.uf || "—"; const o = ufs[k] = ufs[k] || { n: 0, fin: 0, v: 0, fat: 0 }; o.n++; if (u.sit === "Finalizada") o.fin++; o.v += u._v || 0; o.fat += u._fat; });
    $("#fat-uf").innerHTML = `<thead><tr><th>UF</th><th>Sites</th><th>100%</th><th>Total Esperado</th><th>Para medição</th><th>% medição</th><th>Pendente</th></tr></thead><tbody>` +
      Object.keys(ufs).sort().map(k => { const o = ufs[k]; return `<tr><td><b>${esc(k)}</b></td><td>${o.n}</td><td>${o.fin}</td><td class="num">${brl(o.v)}</td><td class="num">${brl(o.fat)}</td><td>${o.v ? (o.fat / o.v * 100).toFixed(1).replace(".", ",") + "%" : "—"}</td><td class="num">${brl(o.v - o.fat)}</td></tr>`; }).join("") +
      `<tr class="total"><td>Total</td><td>${us.length}</td><td>${nFin}</td><td class="num">${brl(tot)}</td><td class="num">${brl(fat)}</td><td>${tot ? (fat / tot * 100).toFixed(1).replace(".", ",") + "%" : "—"}</td><td class="num">${brl(tot - fat)}</td></tr></tbody>`;
    // por site
    const ordSit = { "Finalizada": 0, "Parcial": 1, "Em andamento": 2, "Atrasada": 3, "A fazer": 4 };
    const val = { site: u => u.site, uf: u => u.uf, sit: u => ordSit[u.sit] ?? 9, conc: u => dataExec(u), v: u => u._v || 0, fat: u => u._fat, pend: u => u._pend };
    const o = ORD_FAT, f = val[o.col] || val.sit;
    // NOVO (28/12/2026): filtro da tabela Por site — não localizados na Planta / com valor
    const sel = $("#fat-filtro");
    if (sel) {
      sel.innerHTML = [["", "Todos os sites (" + us.length + ")"], ["sem", "🔍 Não localizados na Planta (" + semV.length + ")"], ["com", "Com valor na Planta (" + (us.length - semV.length) + ")"]]
        .map(([v, t]) => `<option value="${v}"${v === FILT_FAT ? " selected" : ""}>${t}</option>`).join("");
      sel.onchange = () => { FILT_FAT = sel.value; desenharFaturamento(); };
    }
    const usT = FILT_FAT === "sem" ? us.filter(u => u._v == null) : FILT_FAT === "com" ? us.filter(u => u._v != null) : us;
    usT.sort((a, b) => { const x = f(a), y = f(b); return (typeof x === "number" ? x - y : String(x).localeCompare(String(y))) * o.dir || String(a.site).localeCompare(String(b.site)); });
    const th = (c, t) => `<th data-col="${c}" class="ord">${t}${o.col === c ? (o.dir > 0 ? " ▲" : " ▼") : ""}</th>`;
    $("#fat-site").innerHTML = `<thead><tr>${th("site", "Site")}${th("uf", "UF")}<th>Ciclo</th><th>Datas planejadas</th>${th("sit", "Situação")}<th>Equip.</th>${th("conc", "Conclusão")}<th>Folha</th>${th("v", "Total Esperado")}${th("fat", "Para medição")}${th("pend", "Pendente")}</tr></thead><tbody>` +
      usT.map(u => `<tr><td><b>${esc(u.site)}</b></td><td>${esc(u.uf)}</td><td><small>${esc(u.ciclo || "")}</small></td><td><small>${u.linhas.map(r => dataBr(r.data).slice(0, 5)).filter(Boolean).join(", ")}</small></td>` +
        `<td>${pillSit(u.sit)}</td><td>${u.equip_cad ? (u.equip_fin || 0) + "/" + u.equip_cad : "—"}</td><td>${u.sit === "Finalizada" ? dataBr(dataExec(u)) : ""}</td><td>${esc(u._folha)}</td>` +
        `<td class="num">${u._v == null ? `<span class="tag alerta">sem valor na Planta</span>` : brl(u._v)}</td><td class="num"><b>${u._fat ? brl(u._fat) : ""}</b></td><td class="num">${u._pend ? brl(u._pend) : ""}</td></tr>`).join("") +
      `<tr class="total"><td colspan="8">Total (${usT.length} sites · ${usT.filter(u => u._fat).length} para medição)</td><td class="num">${brl(soma(usT, "_v"))}</td><td class="num">${brl(soma(usT, "_fat"))}</td><td class="num">${brl(soma(usT, "_pend"))}</td></tr></tbody>`;
    $$("#fat-site th.ord").forEach(t => t.addEventListener("click", () => { const c = t.dataset.col; ORD_FAT = { col: c, dir: ORD_FAT.col === c ? -ORD_FAT.dir : (c === "v" || c === "fat" || c === "pend" ? -1 : 1) }; desenharFaturamento(); }));
    $("#fat-nota").textContent = (F.folha ? "Folha " + folhaRot(F.folha) + ": um site conta 1 vez; para medição = 100% com conclusão dentro da folha." : "Período: " + mesRot(F.mes) + ".") +
      " Valor = soma do Total Esperado da aba Planta. Parcial não entra na medição." + (semV.length ? " Sem valor na Planta: " + semV.map(u => u.site).join(", ") + "." : "");
    $("#bt-fat-xlsx").onclick = () => {
      if (!window.XLSX || !XLSX.utils) return;
      const dados = usT.map(u => ({ Site: u.site, UF: u.uf, Ciclo: u.ciclo || "", "Datas planejadas": u.linhas.map(r => dataBr(r.data)).filter(Boolean).join(", "), "Situação": u.sit,
        "Equip. feitos": +u.equip_fin || 0, "Equip. inventário": +u.equip_cad || 0, "Conclusão": u.sit === "Finalizada" ? dataBr(dataExec(u)) : "", Folha: u._folha,
        "Total Esperado": u._v, "Para medição": u._fat, Pendente: u._pend }));
      const wb = XLSX.utils.book_new(), ws = XLSX.utils.json_to_sheet(dados);
      XLSX.utils.book_append_sheet(wb, ws, "Faturamento");
      XLSX.writeFile(wb, `Faturamento_Claro_Arcon_${F.folha ? "folha_" + F.folha : F.mes}.xlsx`);
    };
  }

  // ---------------------------------------------------------------- lista
  const COLS = {
    data: ["Data", r => dataBr(r.data)], uf: ["UF", r => esc(r.uf)], site: ["Site", r => `<b>${esc(r.site)}</b>`], pop: ["POP", r => esc(r.pop)],
    atividade: ["Atividade", r => esc(r.atividade)], tecnico: ["Técnico", r => esc(r.tecnico)], acao: ["Ação", r => esc(r.acao)],
    periodo: ["Período", r => esc(r.periodo)], empresa: ["Empresa", r => esc(r.empresa)], tipo: ["Tipo", r => esc(r.tipo)], condicao: ["Condição", r => esc(r.condicao)],
    ciclo: ["Ciclo", r => esc(r.ciclo)], sit: ["Situação", r => pillSit(r.sit)], status: ["Status", r => esc(r.status)],
    ag: ["Situação", r => `<span class="sit ${CLS_AG[r.ag] || ""}">${esc(r.ag === "Congelado" ? "Congelado" : r.ag)}</span>${r._replan ? " 🔁" : ""}`],
    rep: ["", r => !(r._u && ehAdmin() && r._u.ag !== "Finalizado" && r._u.mes) ? "" : (r._u.ag === "Atrasado" || r._u.rp)
      ? `<button class="bt-rep" data-rep="${esc(r._u.mes + "|" + r._u.ciclo + "|" + r._u.site)}">Replanejar</button>`
      : `<button class="bt-edit bt-edit-tab" data-rep="${esc(r._u.mes + "|" + r._u.ciclo + "|" + r._u.site)}">✏️ Editar</button>`],
    inicio: ["Início (execução)", r => dataBr(r.inicio)], fim: ["Fim", r => dataBr(r.fim)], equipamento: ["Equipamento", r => esc(r.equipamento)],
    executor: ["Executor", r => esc(r.executor)], validacao: ["Validação", r => pillVal(r.validacao)],
    execucao: ["Execução (equip.)", r => r.execucao ? `<span class="sit ${CLS_SIT[situacao({ execucao: r.execucao })] || ""}">${esc(r.execucao.replace("Divergente (equipamentos da validação diferentes do inventário)", "Divergente"))}</span>` + (r.equip_cad ? ` <small>${esc(r.equip_fin || 0)}/${esc(r.equip_cad)}</small>` : "") : ""],
    equip_faltando: ["Equip. faltando", r => esc(r.equip_faltando)],
    data_conclusao: ["Concluído em (inventário 100%)", r => dataBr(r.data_conclusao)],
    // quem executou no site (todos os equipamentos finalizados no ciclo), ex.: "Josenildo (20) ; Ronaldo (12)"
    // compacto: "5 executores · 32 equip." — passe o mouse para ver todos
    executores: ["Todos os executores", r => {
      const l = lerExec(r.executores); if (!l.length) return "";
      const tot = l.reduce((t, x) => t + x[1], 0);
      return `<span title="${esc(l.map(([n, q]) => nomeBonito(n) + " (" + q + ")").join("\n"))}" style="cursor:help;border-bottom:1px dotted #94a3b8">${l.length} executor${l.length > 1 ? "es" : ""} · ${tot} equip.</span>`;
    }],
    justificativas: ["Justificativas", r => esc(r.justificativas === "N/A" ? "" : r.justificativas)], acao_tecnico: ["Ação técnico", r => esc(r.acao_tecnico === "N/A" ? "" : r.acao_tecnico)]
  };
  const COLS_LISTA = ["data", "uf", "site", "pop", "atividade", "tecnico", "acao", "periodo", "ciclo", "sit", "execucao", "data_conclusao", "equip_faltando", "inicio", "fim", "equipamento", "executor", "executores", "validacao", "justificativas", "acao_tecnico"];
  function tabelaLinhas(rows, cols, idTab) {
    const o = ORD[idTab || "_"] || { col: "data", dir: 1 };
    const v = r => o.col === "sit" ? r.sit : String(r[o.col] == null ? "" : r[o.col]);
    rows = rows.slice().sort((a, b) => v(a).localeCompare(v(b), "pt-BR") * o.dir || String(a.data).localeCompare(String(b.data)) || a.site.localeCompare(b.site));
    return `<div class="tabela-rolagem"><table class="tab"${idTab ? ` data-ord="${idTab}"` : ""}><thead><tr>${cols.map(c => `<th data-col="${c}">${COLS[c][0]}${idTab && o.col === c ? (o.dir > 0 ? " ▲" : " ▼") : ""}</th>`).join("")}</tr></thead><tbody>` +
      rows.map(r => `<tr>${cols.map(c => `<td class="${c === "justificativas" || c === "acao_tecnico" ? "quebra" : c === "equipamento" || c === "executor" || c === "equip_faltando" ? "medio" : "nw"}">${COLS[c][1](r)}</td>`).join("")}</tr>`).join("") + `</tbody></table></div>`;
  }
  function desenharLista() {
    const rows = filtradas();
    $("#lista-titulo").textContent = `Lista — ${F.folha ? "Folha " + folhaRot(F.folha) : mesRot(F.mes)} (${rows.length})`;
    const el = $("#tab-lista");
    const html = tabelaLinhas(rows, COLS_LISTA, "lista");
    const tmp = document.createElement("div"); tmp.innerHTML = html;
    el.innerHTML = tmp.querySelector("table").innerHTML;
    el.querySelectorAll("th").forEach(th => th.addEventListener("click", () => {
      const o = ORD.lista || { col: "data", dir: 1 }, col = th.dataset.col;
      ORD.lista = { col, dir: o.col === col ? -o.dir : 1 }; desenharLista();
    }));
  }
  $("#bt-excel").addEventListener("click", () => {
    if (!window.XLSX) { alert("Não consegui carregar o leitor de Excel. Atualize a página."); return; }
    const cab = ["UF", "DATA", "SITE", "POP", "ATIVIDADE", "TÉCNICO", "AÇÃO", "PERIODO", "EMPRESA", "TIPO", "Condição", "CICLO", "Situação", "Início", "Fim", "Equipamento", "Status", "Executor", "Validação", "Justificativas", "Ação Técnico"];
    const ks = ["uf", "data", "site", "pop", "atividade", "tecnico", "acao", "periodo", "empresa", "tipo", "condicao", "ciclo", "sit", "inicio", "fim", "equipamento", "status", "executor", "validacao", "justificativas", "acao_tecnico"];
    const rows = filtradas().sort((a, b) => String(a.data).localeCompare(String(b.data)));
    // data vira número de série do Excel (sem fuso horário), formatada dd/mm/aaaa
    const dt = s => /^\d{4}-\d{2}-\d{2}$/.test(s || "") ? { t: "n", v: Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10)) / 86400000 + 25569, z: "dd/mm/yyyy" } : (s || "");
    const aoa = [cab].concat(rows.map(r => ks.map(k => (k === "data" || k === "inicio" || k === "fim") ? dt(r[k]) : (r[k] == null ? "" : r[k]))));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = cab.map((c, i) => ({ wch: [5, 11, 12, 10, 10, 20, 15, 9, 15, 11, 11, 16, 13, 11, 11, 30, 13, 26, 9, 40, 40][i] }));
    ws["!autofilter"] = { ref: "A1:U" + aoa.length };
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, MESES_ROT[+F.mes.slice(5) - 1] || "Base");
    XLSX.writeFile(wb, `Claro_Arcon_RJ-ES_${F.folha ? "folha_" + F.folha : F.mes}.xlsx`);
  });

  // ---------------------------------------------------------------- subir base
  let LIDO = null;   // { wb, regs }
  const MAPA = [   // cabeçalho da planilha (sem acento, minúsculo) → campo
    ["uf", h => h === "uf"], ["data", h => h === "data"], ["site", h => h === "site"], ["pop", h => h === "pop"],
    ["atividade", h => h === "atividade"], ["tecnico", h => h === "tecnico"], ["acao_tecnico", h => h === "acao tecnico"],
    ["acao", h => h === "acao"], ["periodo", h => h === "periodo"], ["empresa", h => h === "empresa"], ["tipo", h => h === "tipo"],
    ["condicao", h => h === "condicao"], ["ciclo", h => h === "ciclo"], ["inicio", h => h === "inicio"], ["fim", h => h === "fim"],
    ["equipamento", h => h === "equipamento"], ["status", h => h === "status"], ["executor", h => h === "executor"],
    ["validacao", h => h === "validacao"], ["justificativas", h => h === "justificativas" || h === "justificativa"],
    ["execucao", h => h === "execucao"], ["equip_cad", h => h === "equip. cadastrados" || h === "equip. inventario"], ["equip_fin", h => h === "equip. finalizados"],
    ["pct_equip", h => h === "% equipamentos"], ["equip_faltando", h => h === "equipamentos faltando"],
    ["data_conclusao", h => h === "data conclusao"],
    ["executores", h => h === "executores"], ["executores_pend", h => h === "executores pendentes"],
    ["valor", h => h === "valor (planta)" || h === "valor contrato (planta)" || h === "valor"],
    ["feitos_dia", h => h === "feitos no dia"]
  ];
  const DATAS = ["data", "inicio", "fim", "data_conclusao"];
  function paraIso(v) {
    if (v === null || v === undefined || v === "") return "";
    if (typeof v === "string" && /^\d{5}(\.\d+)?$/.test(v.trim())) v = +v.trim();
    if (typeof v === "number" && v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
    if (m) { const a = m[3].length === 2 ? "20" + m[3] : m[3]; return a + "-" + m[2].padStart(2, "0") + "-" + m[1].padStart(2, "0"); }
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? m[0] : s;
  }
  function lerAba(nome) {
    const ws = LIDO.wb.Sheets[nome];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
    let ic = aoa.findIndex(l => { const hs = l.map(semAc); return hs.indexOf("site") >= 0 && hs.indexOf("data") >= 0; });
    if (ic < 0) return { erro: `A aba "${nome}" não tem as colunas DATA e SITE.` };
    const cab = aoa[ic].map(semAc), idx = {};
    MAPA.forEach(([k, t]) => { const j = cab.findIndex((h, jj) => t(h) && Object.values(idx).indexOf(jj) < 0); if (j >= 0) idx[k] = j; });
    const regs = [];
    aoa.slice(ic + 1).forEach(l => {
      const r = {};
      Object.keys(idx).forEach(k => { const v = l[idx[k]]; r[k] = DATAS.indexOf(k) >= 0 ? paraIso(v) : String(v == null ? "" : v).trim(); });
      if (!r.site && !r.data) return;
      regs.push(r);
    });
    // NOVO (24/12/2026): valor de cada site lido direto da aba "Planta" (ou "Valores") da mesma planilha
    const vb = valoresDaBase();
    let comValor = 0;
    if (vb) regs.forEach(r => { if (r.valor === undefined || r.valor === "") { const v = vb.mapa[kSiteV(r.site)]; r.valor = v == null ? "" : String(Math.round(v * 100) / 100); } if (r.valor !== "") comValor++; });
    // NOVO (28/12/2026): site que NÃO está na Planta não é da carga — não sobe para o painel
    let fora = [];
    {   // ALTERADO (28/12/2026): fora da carga = site SEM equipamento no inventário (Quantidade / Tipo de equipamento)
      const comInv = new Set(regs.filter(r => +String(r.equip_cad || 0).replace(",", ".") > 0).map(r => kSite(r.site)));
      if (comInv.size) {
        fora = Array.from(new Set(regs.filter(r => !comInv.has(kSite(r.site))).map(r => r.site))).sort();
        for (let i = regs.length - 1; i >= 0; i--) if (!comInv.has(kSite(regs[i].site))) regs.splice(i, 1);
      }
    }
    const faltam = MAPA.map(x => x[0]).filter(k => !(k in idx) && !(k === "valor" && vb));
    return { regs, faltam, fora, valores: vb ? { aba: vb.aba, comValor: regs.filter(r => r.valor !== "").length } : null };
  }
  const APELIDOS_SITE = { MCECV: "MCEBC" };   // site com nome diferente no planejamento e na Planta
  const kSiteV = s => { const k = String(s || "").toUpperCase().replace(/[\s-]/g, ""); return APELIDOS_SITE[k] || k; };
  function valoresDaBase() {
    const nomes = LIDO.wb.SheetNames;
    const achar = n => nomes.find(x => semAc(x) === n);
    // 1) aba Planta: Local / local SCM / Total Esperado (soma por site)
    const ap = achar("planta");
    if (ap) {
      const aoa = XLSX.utils.sheet_to_json(LIDO.wb.Sheets[ap], { header: 1, raw: true, defval: "" });
      const ic = aoa.findIndex(l => { const hs = l.map(semAc); return hs.indexOf("local") >= 0 && hs.indexOf("total esperado") >= 0; });
      if (ic >= 0) {
        const cab = aoa[ic].map(semAc), jL = cab.indexOf("local"), jS = cab.indexOf("local scm"), jT = cab.indexOf("total esperado"), mapa = {};
        aoa.slice(ic + 1).forEach(l => {
          const loc = String(l[jL] || "").trim(); if (!loc) return;
          const v = +String(l[jT] === "" ? 0 : l[jT]).replace(",", ".") || 0;
          const ks = new Set([kSiteV(loc), jS >= 0 ? kSiteV(l[jS]) : ""].concat(loc.split(" - ").map(kSiteV)));
          ks.forEach(k => { if (k) mapa[k] = (mapa[k] || 0) + v; });
        });
        return { aba: ap, mapa };
      }
    }
    // 2) aba da consulta Valores (qualquer nome, ex.: "Consulta" ou "Valores"): Site / Valor contrato (Planta)
    for (const av of nomes) {
      const aoa = XLSX.utils.sheet_to_json(LIDO.wb.Sheets[av], { header: 1, raw: true, defval: "" });
      const ic = aoa.slice(0, 15).findIndex(l => { const hs = l.map(semAc); return hs.indexOf("site") >= 0 && hs.indexOf("valor contrato (planta)") >= 0; });
      if (ic >= 0) {
        const cab = aoa[ic].map(semAc), jS = cab.indexOf("site"), jV = cab.indexOf("valor contrato (planta)"), mapa = {};
        aoa.slice(ic + 1).forEach(l => { const k = kSiteV(l[jS]); if (k && l[jV] !== "") mapa[k] = +l[jV] || 0; });
        return { aba: av, mapa };
      }
    }
    return null;
  }
  function mesProvavel(nome, regs) {
    const cont = {};
    regs.forEach(r => { if (/^\d{4}-\d{2}/.test(r.data)) { const m = r.data.slice(0, 7); cont[m] = (cont[m] || 0) + 1; } });
    const top = Object.keys(cont).sort((a, b) => cont[b] - cont[a])[0];
    if (top) return top;
    const i = MESES.findIndex(m => semAc(nome).indexOf(m) >= 0);
    return i >= 0 ? new Date().getFullYear() + "-" + String(i + 1).padStart(2, "0") : hojeIso().slice(0, 7);
  }
  $("#arq-base").addEventListener("change", async e => {
    const f = e.target.files[0]; const msg = $("#msg-base"); msg.textContent = ""; msg.className = "msg";
    $("#base-opcoes").hidden = true; LIDO = null;
    if (!f) return;
    if (!window.XLSX) { msg.textContent = "Não consegui carregar o leitor de Excel. Atualize a página."; msg.className = "msg erro"; return; }
    try {
      const wb = XLSX.read(await f.arrayBuffer(), { type: "array" });
      LIDO = { wb, nome: f.name };
      const abas = wb.SheetNames;
      const mesAtual = MESES[new Date().getMonth()], mesSeg = MESES[(new Date().getMonth() + 1) % 12];
      // prefere a aba "Dezembro"; senão a do mês que vem / do mês atual; senão a primeira com DATA e SITE
      // ALTERADO (24/12/2026): primeiro a aba "Planejamento"; senão uma aba com as colunas DATA e SITE
      const temDataSite = a => { try { return XLSX.utils.sheet_to_json(wb.Sheets[a], { header: 1, raw: true, defval: "" }).slice(0, 15).some(l => { const hs = l.map(semAc); return hs.indexOf("site") >= 0 && hs.indexOf("data") >= 0; }); } catch (e) { return false; } };
      let pref = abas.find(a => semAc(a) === "planejamento") || abas.find(a => semAc(a) === "dezembro") || abas.find(temDataSite) || abas.find(a => semAc(a).indexOf(mesSeg) === 0) || abas.find(a => semAc(a).indexOf(mesAtual) === 0) || abas[0];
      $("#base-aba").innerHTML = abas.map(a => `<option${a === pref ? " selected" : ""}>${esc(a)}</option>`).join("");
      previa(true);
    } catch (err) { msg.textContent = "Não consegui ler a planilha: " + err.message; msg.className = "msg erro"; }
  });
  $("#base-aba").addEventListener("change", () => previa(true));
  $("#base-mes").addEventListener("change", () => previa(false));
  function previa(acharMes) {
    const nome = $("#base-aba").value, r = lerAba(nome), pv = $("#base-previa");
    $("#base-opcoes").hidden = false;
    if (r.erro) { pv.innerHTML = `<b style="color:var(--erro)">${esc(r.erro)}</b>`; LIDO.regs = null; $("#bt-subir").disabled = true; return; }
    LIDO.regs = r.regs;
    if (acharMes) $("#base-mes").value = mesProvavel(nome, r.regs);
    const mes = $("#base-mes").value;
    const tecs = new Set(r.regs.map(x => x.tecnico).filter(Boolean)).size, sites = new Set(r.regs.map(x => x.site).filter(Boolean)).size;
    const fin = r.regs.filter(x => /finaliz/i.test(x.status)).length;
    const datas = r.regs.map(x => x.data).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d)).sort();
    const foraMes = datas.filter(d => d.slice(0, 7) !== mes).length;
    const ufsEstranhas = Array.from(new Set(r.regs.map(x => x.uf).filter(u => u && !/^[A-Z]{2}$/.test(u))));
    const jaTem = PREV.filter(x => x.mes === mes).length;
    pv.innerHTML = `<b>${r.regs.length}</b> preventivas · ${sites} sites · ${tecs} técnicos · ${fin} já finalizadas<br>` +
      (datas.length ? `Datas de ${dataBr(datas[0])} a ${dataBr(datas[datas.length - 1])}<br>` : "") +
      `Vai substituir as <b>${jaTem}</b> linhas de <b>${esc(mesRot(mes))}</b> que já estão no sistema.` +
      (foraMes ? `<br><span class="tag">fora do mês</span>${foraMes} linha(s) com data fora de ${esc(mesRot(mes))} (ex.: pendentes do ciclo) — entram na base e aparecem na Agenda em "Fora do calendário".` : "") +
      (ufsEstranhas.length ? `<br><span class="tag alerta">atenção</span>UF estranha: ${ufsEstranhas.map(u => `"${esc(u)}"`).join(", ")} (vai como está).` : "") +
      (r.faltam.length ? `<br><span class="tag">faltam colunas</span>${r.faltam.join(", ")}` : "") +
      (r.fora.length ? `<br><span class="tag alerta">fora da carga</span><b>${r.fora.length} site(s) sem equipamento no inventário NÃO sobem</b>: ${esc(r.fora.join(", "))}` : "") +
      (r.valores ? `<br>💰 Valores da aba <b>${esc(r.valores.aba)}</b>: ${r.valores.comValor} de ${r.regs.length} linhas com valor` : `<br><span class="tag">sem valores</span>a planilha não tem a aba Planta — o Faturamento fica sem R$.`) +
      // conferência da coluna Execução (inventário x validação)
      (() => {
        if (r.faltam.indexOf("execucao") >= 0) return `<br><span class="tag alerta">sem coluna Execução</span>a aba não tem a coluna "Execução" — o painel não vai saber quais sites estão 100%.`;
        const comEx = r.regs.filter(x => x.execucao).length;
        const cont = {}; r.regs.forEach(x => { if (x.execucao) { const k = x.execucao.indexOf("Divergente") === 0 ? "Divergente" : x.execucao; cont[k] = (cont[k] || 0) + 1; } });
        return `<br>Execução preenchida em <b>${comEx}</b> de ${r.regs.length} linhas` + (comEx ? ": " + Object.keys(cont).map(k => `${esc(k)} ${cont[k]}`).join(" · ") : ` <span class="tag alerta">vazia</span> — atualize a aba Dezembro no Excel (Dados → Atualizar tudo) e salve antes de subir.`);
      })();
    $("#bt-subir").disabled = !r.regs.length;
  }
  $("#bt-subir").addEventListener("click", async () => {
    const msg = $("#msg-base"), mes = $("#base-mes").value;
    if (!LIDO || !LIDO.regs || !LIDO.regs.length) return;
    if (!/^\d{4}-\d{2}$/.test(mes)) { msg.textContent = "Escolha o mês da base."; msg.className = "msg erro"; return; }
    msg.textContent = ""; msg.className = "msg";
    try {
      const r = await api("subir_base", { mes, regs: LIDO.regs });
      F.mes = mes; F.folha = ""; FOLHA_AUTO = false;   // base nova: volta para a folha atual
      montarFiltros(); desenhar();
      msg.textContent = `✅ ${r.r.linhas} preventivas de ${mesRot(mes)} gravadas.`; msg.className = "msg ok";
      $("#arq-base").value = ""; $("#base-opcoes").hidden = true; LIDO = null;
    } catch (e) { msg.textContent = (LIDO && LIDO.nome ? LIDO.nome + ": " : "") + "erro ao subir: " + e.message; msg.className = "msg erro"; }
  });

  // ---------------------------------------------------------------- usuários
  function desenharUsuarios() {
    const el = $("#tab-usu");
    const us = USUARIOS.slice().sort((a, b) => String(a.nome).localeCompare(String(b.nome), "pt-BR"));
    el.innerHTML = `<thead><tr><th>Nome</th><th>E-mail</th><th>Perfil</th><th>Situação</th><th></th></tr></thead><tbody>` +
      us.map(u => {
        const eu = String(u.email).toLowerCase() === String(EU.email).toLowerCase();
        const bl = String(u.bloqueios || "").split(",").filter(Boolean).map(b => `<span class="tag alerta">sem ${b === "bases" ? "subir base" : "usuários"}</span>`).join("");
        return `<tr><td><b>${esc(u.nome)}</b> ${bl}${u.faturamento ? ` <span class="tag fat">💰 faturamento</span>` : ""}</td><td>${esc(u.email)}</td><td>${u.perfil === "admin" ? "Administrador" : "Usuário"}</td>` +
          `<td>${u.ativo ? (u.tem_senha ? "Ativo" : "Ativo · sem senha ainda") : "<span style='color:var(--erro)'>Desativado</span>"}</td>` +
          `<td style="white-space:nowrap"><button class="bt bt-mini" data-ed="${esc(u.email)}">Editar</button>` +
          (eu ? "" : ` <button class="bt bt-mini" data-at="${esc(u.email)}" data-v="${u.ativo ? "" : "1"}">${u.ativo ? "Desativar" : "Ativar"}</button> <button class="bt bt-mini" data-zs="${esc(u.email)}">Zerar senha</button>`) + `</td></tr>`;
      }).join("") + `</tbody>`;
    el.querySelectorAll("[data-ed]").forEach(b => b.addEventListener("click", () => {
      const u = USUARIOS.find(x => x.email === b.dataset.ed); if (!u) return;
      $("#u-email").value = u.email; $("#u-nome").value = u.nome || ""; $("#u-perfil").value = u.perfil === "admin" ? "admin" : "usuario";
      const bl = String(u.bloqueios || "").split(",");
      $$("#u-bloq input").forEach(i => { i.checked = bl.indexOf(i.value) >= 0; });
      $("#u-fat").checked = !!u.faturamento;
      const eu = String(u.email).toLowerCase() === String(EU.email).toLowerCase();
      $("#u-bloq").disabled = eu; $("#u-bloq").title = eu ? "Você não pode bloquear a si mesma." : "";
      $("#u-email").focus();
    }));
    el.querySelectorAll("[data-at]").forEach(b => b.addEventListener("click", () => acaoUsu("ativar_usuario", { dados: { email: b.dataset.at }, ativo: !!b.dataset.v })));
    el.querySelectorAll("[data-zs]").forEach(b => b.addEventListener("click", () => {
      if (confirm("Zerar a senha de " + b.dataset.zs + "? A pessoa vai criar outra em 'Primeiro acesso'.")) acaoUsu("zerar_senha", { dados: { email: b.dataset.zs } });
    }));
  }
  async function acaoUsu(acao, extra) {
    const m = $("#msg-usu");
    try { await api(acao, extra); m.textContent = "✅ Salvo."; m.className = "msg ok"; desenharUsuarios(); }
    catch (e) { m.textContent = e.message; m.className = "msg erro"; }
  }
  $("#form-usu").addEventListener("submit", e => {
    e.preventDefault();
    const bloqueios = $$("#u-bloq input").filter(i => i.checked).map(i => i.value).join(",");
    acaoUsu("salvar_usuario", { dados: { email: $("#u-email").value.trim(), nome: $("#u-nome").value.trim(), perfil: $("#u-perfil").value, bloqueios, faturamento: $("#u-fat").checked } });
  });
  $("#form-usu").addEventListener("reset", () => { $("#u-bloq").disabled = false; $("#msg-usu").textContent = ""; });

  // ---------------------------------------------------------------- início
  (async function iniciar() {
    if (!SESSAO) { mostrarLogin(); return; }
    try { await api("dados"); abrirApp(); }
    catch (e) { if (SESSAO) mostrarLogin(e.message, "erro"); }
  })();
})();
