/* KPI Armazém — app web instalável.
 * Inicia sessão com a conta Microsoft 365 da empresa e lê, só para mostrar, os ficheiros
 * que o Painel de Pendentes e o Painel Proatividade gravam na pasta do OneDrive.
 * Não guarda nem envia dados para nenhum outro sítio. */
"use strict";
const C = window.KPI_CONFIG || {};
const $ = id => document.getElementById(id);
const GRAPH = "https://graph.microsoft.com/v1.0";
const DEMO = new URLSearchParams(location.search).has("demo");
// Só Files.Read: na Armasul, Files.Read.All precisa de aprovação do administrador.
const SCOPES = ["Files.Read"];
const base = location.href.replace(/[?#].*$/, "").replace(/[^/]*$/, "");

let msalApp = null, conta = null, aba = "resumo", ultimo = null, aCarregar = false;
const imgCache = {}; // nome -> {eTag, src}

/* ---------- arranque ---------- */
async function arrancar() {
  if ("serviceWorker" in navigator && !DEMO) navigator.serviceWorker.register("sw.js").catch(() => {});
  ligarUI();
  if (DEMO) { conta = { username: "demo" }; return carregar(); }
  if (!C.clientId || /COLE_AQUI/.test(C.clientId) || !C.tenantId || /COLE_AQUI/.test(C.tenantId)) {
    return ecra(`<div class="center"><h2>Falta configurar a app</h2><p>Preencha o ID da aplicação e o ID do diretório no ficheiro <b>config.js</b> (ver o guia de instalação).</p></div>`);
  }
  try {
    msalApp = new msal.PublicClientApplication({
      auth: {
        clientId: C.clientId,
        authority: "https://login.microsoftonline.com/" + C.tenantId,
        redirectUri: base + "redirect.html",
        postLogoutRedirectUri: base
      },
      cache: { cacheLocation: "localStorage" }
    });
    await msalApp.initialize();
    const r = await msalApp.handleRedirectPromise();
    if (r && r.account) msalApp.setActiveAccount(r.account);
    conta = msalApp.getActiveAccount() || msalApp.getAllAccounts()[0] || null;
    if (conta) { msalApp.setActiveAccount(conta); carregar(); }
    else ecraEntrar();
  } catch (e) { erro(e); }
}

function ecraEntrar(msg) {
  $("tabs").classList.add("hide");
  ecra(`<div class="center">
    <h2>KPI do armazém</h2>
    <p>Entre com a sua conta Microsoft da empresa para ver os números ao vivo.</p>
    ${msg ? `<p class="err">${esc(msg)}</p>` : ""}
    <button class="btn" id="btnEntrar">Entrar com a conta da empresa</button></div>`);
  $("btnEntrar").onclick = () => msalApp.loginRedirect({ scopes: SCOPES, prompt: "select_account" }).catch(erro);
}

async function token() {
  try {
    const r = await msalApp.acquireTokenSilent({ scopes: SCOPES, account: conta });
    return r.accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|consent_required/.test(e.errorCode || "")) {
      await msalApp.acquireTokenRedirect({ scopes: SCOPES, account: conta });
      return new Promise(() => {}); // a página vai sair para o início de sessão
    }
    throw e;
  }
}

async function graph(caminho) {
  const r = await fetch(GRAPH + caminho, { headers: { Authorization: "Bearer " + await token() } });
  if (r.status === 404) throw new Error(`Não encontrei a pasta «${C.pasta}» no OneDrive desta conta.`);
  if (!r.ok) throw new Error(`Microsoft respondeu ${r.status}: ${(await r.text()).slice(0, 200)}`);
  return r.json();
}

/* ---------- leitura dos ficheiros ---------- */
function partilhaId(url) { // https://learn.microsoft.com/graph/api/shares-get
  const b = btoa(unescape(encodeURIComponent(url))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
  return "u!" + b;
}
async function listar() {
  if (DEMO) return (await fetch("demo/lista.json", { cache: "no-store" })).json();
  // Primeiro a pasta no OneDrive da própria pessoa; se não existir e houver link de partilha,
  // lê a pasta partilhada (colegas que não têm a pasta no seu OneDrive).
  let itens;
  try {
    itens = (await graph(`/me/drive/root:/${C.pasta.split("/").map(encodeURIComponent).join("/")}:/children?$top=200`)).value || [];
  } catch (e) {
    if (!(C.linkPartilha || C.donoPasta) || !/Não encontrei/.test(e.message)) throw e;
    // 1) pelo link de partilha; 2) pela pasta no OneDrive do dono (precisa de estar partilhada com a pessoa)
    const caminhos = [];
    if (C.linkPartilha) caminhos.push(`/shares/${partilhaId(C.linkPartilha)}/driveItem/children?$top=200`);
    if (C.donoPasta) caminhos.push(`/users/${encodeURIComponent(C.donoPasta)}/drive/root:/${C.pasta.split("/").map(encodeURIComponent).join("/")}:/children?$top=200`);
    let ult = null;
    for (const c of caminhos) { try { itens = (await graph(c)).value || []; break; } catch (x) { ult = x; } }
    if (!itens) throw new Error("Esta conta não tem a pasta «" + C.pasta + "» no seu OneDrive. Para já, veja os KPI na app OneDrive, em Partilhados.\n(" + (ult && ult.message) + ")");
  }
  const dados = itens.find(i => i.folder && i.name.toLowerCase() === "dados");
  let sub = [];
  if (dados) sub = (await graph(`/drives/${dados.parentReference.driveId}/items/${dados.id}/children?$top=200`)).value || [];
  return { itens, dados: sub };
}
const url = i => i["@microsoft.graph.downloadUrl"];

async function carregar(manual) {
  if (aCarregar) return; aCarregar = true; $("btnAtual").classList.add("spin");
  try {
    $("quem").textContent = conta ? conta.username : "";
    const L = await listar();
    const imgs = L.itens.filter(i => i.file && /^KPI_.*\.png$/i.test(i.name)).sort((a, b) => a.name.localeCompare(b.name, "pt", { numeric: true }));
    const fj = L.dados.find(i => i.name === "pendentes_resumo.json");
    let pend = null;
    if (fj) { const r = await fetch(url(fj), { cache: "no-store" }); if (r.ok) pend = await r.json(); }
    ultimo = { imgs, pend, fj, quando: new Date() };
    $("tabs").classList.remove("hide");
    desenhar();
  } catch (e) { erro(e); }
  finally { aCarregar = false; $("btnAtual").classList.remove("spin"); }
}

/* ---------- desenho ---------- */
function desenhar() {
  if (!ultimo) return;
  const { pend, imgs } = ultimo;
  const ref = pend ? new Date(pend.gerado) : (imgs[0] ? new Date(imgs[0].lastModifiedDateTime) : null);
  const min = ref ? Math.round((Date.now() - ref) / 60000) : null;
  const e = $("estado");
  e.textContent = ref ? (min < 1 ? "agora mesmo" : `há ${fmtDur(min)}`) : "";
  e.className = "chip" + (min != null && min >= 5 ? " warn" : "");
  e.title = ref ? "Última gravação dos Pendentes: " + hm(ref) : "";
  document.querySelectorAll("#tabs button").forEach(b => b.classList.toggle("on", b.dataset.t === aba));
  aba === "resumo" ? desenharResumo(pend, min) : desenharEcras(imgs);
}

function desenharResumo(P, min) {
  if (!P) return ecra(`<div class="center"><p>Ainda não há resumo dos Pendentes nesta pasta (dados/pendentes_resumo.json). Veja o separador «Ecrãs KPI».</p></div>`);
  const trio = o => `<span class="trio"><b class="cB">${o.B}</b> backlog · <b class="cI">${o.I}</b> dentro · <b class="cO">${o.O}</b> fora</span>`;
  let h = "";
  if (min != null && min >= 5) h += `<div class="alert">Os Pendentes não são gravados há ${fmtDur(min)} (última vez às ${hm(new Date(P.gerado))}). Confirme se o portátil e o painel estão ligados.</div>`;
  if (!P.ao_vivo) h += `<div class="alert">O painel não estava ligado ao Exxis ao vivo quando gravou estes números.</div>`;
  if (P.etq && P.etq.al && P.etq.al.length)
    h += `<div class="alert red"><b>Etiquetas paradas:</b> ${P.etq.al.map(a => `${esc(a.p)} há ${fmtDur(a.min)}`).join(" · ")}<div class="sub">Sem etiquetas impressas há ${P.etq.min} min ou mais.</div></div>`;
  h += `<div class="tiles">
    <div class="tile"><div class="t">Linhas por aviar</div><div class="v">${n(P.lin.t)}</div>${trio(P.lin)}</div>
    <div class="tile"><div class="t">Documentos</div><div class="v">${n(P.docs.t)}</div>${trio(P.docs)}</div>
    <div class="tile"><div class="t">Faturação autom.</div><div class="v">${n(P.fa.t)} <small>enc.</small></div>${trio(P.fa)}${P.fa.esc ? `<div class="trio">${P.fa.esc} escondidas</div>` : ""}</div>
    <div class="tile${P.espera.mais2h > 0 ? " warn" : ""}"><div class="t">Linha mais antiga</div><div class="v" style="font-size:22px">${esc(P.espera.max)}</div><div class="trio">${P.espera.mais2h} linhas há +2 h · média ${esc(P.espera.media)}</div></div>
  </div>`;
  if (P.prox) h += `<div class="card"><div class="prox"><div><h2>Próximo cut-off: ${esc(P.prox.nome)}</h2><div class="sub">às ${esc(P.prox.t)} · ${n(P.prox.lin)} linhas · ${n(P.prox.fa)} enc. por faturar</div></div><div class="big">${esc(P.prox.falta)}</div></div></div>`;
  if (P.pisos && P.pisos.length) h += `<div class="card"><h2>Por piso</h2><table><tr><th>Piso</th><th>Total</th><th>Backlog</th><th>Dentro</th><th>Fora</th><th>Mais antiga</th></tr>${
    P.pisos.map(p => `<tr><td>${esc(p.p)}</td><td class="n">${n(p.t)}</td><td class="cB">${n(p.B)}</td><td class="cI">${n(p.I)}</td><td>${n(p.O)}</td><td>${esc(p.max)}</td></tr>`).join("")}</table></div>`;
  if (P.pes && P.pes.length) h += `<div class="card"><h2>Pessoas sugeridas agora</h2><div class="sub">para tratar em ${String(P.pesH).replace(".", ",")} h${P.pesUrg ? " · só backlog e dentro do cut-off" : ""}</div><div class="pes">${
    P.pes.map(p => `<div><div class="lab">${esc(p.lab)}</div><div class="num">${p.n == null ? "—" : p.n}</div><div class="q">${n(p.q)} ${esc(p.un)}</div></div>`).join("")}</div></div>`;
  h += `<p class="sub" style="text-align:center">Exxis às ${esc(String(P.ref).slice(11))} · gravado às ${hm(new Date(P.gerado))}</p>`;
  ecra(h);
}

const TIT = { Expedicao: "Expedição", Producao: "Produção", Rececao: "Receção" };
function titulo(nome) {
  return nome.replace(/\.png$/i, "").replace(/^KPI_\d+_?/i, "").split("_").map(p => TIT[p] || p).join(" ") || nome;
}
function desenharEcras(imgs) {
  if (!imgs.length) return ecra(`<div class="center"><p>Ainda não há imagens KPI nesta pasta.</p></div>`);
  ecra(imgs.map(i => {
    const d = new Date(i.lastModifiedDateTime), m = Math.round((Date.now() - d) / 60000);
    const lim = /pendentes/i.test(i.name) ? 5 : 20;
    const c = imgCache[i.name];
    const src = c && c.eTag === i.eTag ? c.src : url(i);
    imgCache[i.name] = { eTag: i.eTag, src };
    return `<div class="shot"><div class="hd"><b>${esc(titulo(i.name))}</b><span class="chip${m >= lim ? " warn" : ""}">${hm(d)}${m >= lim ? ` · há ${fmtDur(m)}` : ""}</span></div><img loading="lazy" alt="${esc(titulo(i.name))}" src="${esc(src)}"></div>`;
  }).join(""));
  document.querySelectorAll(".shot img").forEach(im => im.onclick = () => { $("zoom").querySelector("img").src = im.src; $("zoom").style.display = "block"; });
}

/* ---------- utilitários ---------- */
function ecra(h) { $("main").innerHTML = h; }
function erro(e) {
  console.error(e);
  const m = (e && (e.errorMessage || e.message)) || String(e);
  if (msalApp && !conta) return ecraEntrar(m);
  ecra(`<div class="center"><p class="err">${esc(m)}</p><button class="btn" onclick="location.reload()">Tentar de novo</button></div>`);
}
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const n = x => x == null ? "—" : Number(x).toLocaleString("pt-PT");
const hm = d => d.toLocaleTimeString("pt-PT", { hour: "2-digit", minute: "2-digit" });
const fmtDur = m => m < 60 ? `${m} min` : m < 1440 ? `${Math.floor(m / 60)} h ${String(m % 60).padStart(2, "0")}` : `${Math.floor(m / 1440)} d`;

function ligarUI() {
  $("btnAtual").onclick = () => conta && carregar(true);
  $("btnMenu").onclick = e => { e.stopPropagation(); const m = $("menu"); m.style.display = m.style.display === "block" ? "none" : "block"; };
  document.addEventListener("click", () => $("menu").style.display = "none");
  $("btnSair").onclick = () => msalApp ? msalApp.logoutRedirect({ account: conta }) : location.reload();
  document.querySelectorAll("#tabs button").forEach(b => b.onclick = () => { aba = b.dataset.t; desenhar(); scrollTo(0, 0); });
  $("zoom").onclick = () => $("zoom").style.display = "none";
  // Atualiza sozinha enquanto a app está à vista; ao voltar à app atualiza logo.
  setInterval(() => { if (conta && document.visibilityState === "visible") carregar(); }, (C.atualizarSeg || 60) * 1000);
  setInterval(() => { if (ultimo) desenharEstado(); }, 30000);
  document.addEventListener("visibilitychange", () => { if (conta && document.visibilityState === "visible") carregar(); });
}
function desenharEstado() { // só refresca o «há X min» sem redesenhar tudo
  const { pend, imgs } = ultimo, ref = pend ? new Date(pend.gerado) : (imgs[0] ? new Date(imgs[0].lastModifiedDateTime) : null);
  if (!ref) return; const m = Math.round((Date.now() - ref) / 60000);
  $("estado").textContent = m < 1 ? "agora mesmo" : `há ${fmtDur(m)}`; $("estado").className = "chip" + (m >= 5 ? " warn" : "");
}

arrancar();
