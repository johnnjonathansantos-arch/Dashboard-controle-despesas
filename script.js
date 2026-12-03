"use strict";

/* ==========================================================================
   CONTROLE DE DESPESAS — script principal
   Google Sheets via Apps Script como banco de dados
   ========================================================================== */

// ---------- Utilitário: seleciona elemento por id com segurança ----------
function $(id) { return document.getElementById(id); }
function on(id, ev, fn) { const el = $(id); if (el) el.addEventListener(ev, fn); }

// ---------- URL do Apps Script ----------
const SHEETS_URL = "https://script.google.com/macros/s/AKfycbwqJSlUZnqkZAm2Q4I5rYgU8K7QMRirw80OchJoqXqU-jsV4V7XwDLgvOIdsPCuNia8/exec";
const CHAVE_UID  = "fin_uid";
const CHAVE_TEMA = "fin_tema";

// ---------- Estado global ----------
let atual           = null;   // usuário logado
let usuarios        = [];
let despesas        = [];
let config          = {};
let donosCadastrados = [];
let visao           = "despesas";
let editandoId      = null;
let ultimaLista     = [];
let planilhaTemUsuarios = true;
const selecionadas  = new Set();

// ---------- Modal de compartilhamento ----------
let _modalDespesaId    = null;
let _modalSelecionados = new Set();

// ---------- Constantes ----------
const PAGAMENTOS = {
  debito: "Cartão de débito", credito: "Cartão de crédito",
  pix: "Pix", dinheiro: "Dinheiro", depois: "Pagar depois",
};
const CAMPOS = {
  valor: "Valor", dono: "Dono da despesa", data: "Data da compra",
  pagamento: "Forma de pagamento", motivo: "Motivo", notas: "Anotações",
};
const OBRIG_PADRAO = { valor: true, dono: true, data: true, pagamento: true, motivo: true, notas: false };
const PERMISSOES = [
  ["ver","Ver despesas de todos"], ["despesas","Aba Despesas"], ["pagas","Aba Pagas"],
  ["adicionar","Adicionar"], ["editar","Editar"], ["remover","Remover"], ["admin","Administrar"],
];
const moeda = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" });

// ---------- Helpers ----------
function hojeISO() {
  const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0, 10);
}
function formatarData(v) {
  if (!v || v === "undefined" || v === "") return "—";
  if (typeof v === "string") {
    const m = v.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return `${m[3]}/${m[2]}/${m[1]}`;
    const d = new Date(v);
    if (!isNaN(d.getTime())) return `${String(d.getUTCDate()).padStart(2,"0")}/${String(d.getUTCMonth()+1).padStart(2,"0")}/${d.getUTCFullYear()}`;
  }
  if (v instanceof Date && !isNaN(v)) return `${String(v.getUTCDate()).padStart(2,"0")}/${String(v.getUTCMonth()+1).padStart(2,"0")}/${v.getUTCFullYear()}`;
  return "—";
}
function normalizarData(v) {
  if (!v || v === "undefined" || v === "") return "";
  if (typeof v === "string" && /^\d{4}-\d{2}-\d{2}$/.test(v)) return v;
  const d = new Date(v);
  if (isNaN(d.getTime())) return "";
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth()+1).padStart(2,"0")}-${String(d.getUTCDate()).padStart(2,"0")}`;
}
function parseJSON(v, fb) { try { const r = JSON.parse(String(v||"")); return r ?? fb; } catch { return fb; } }
function pode(p) {
  if (!atual) return false;
  if (atual.perm.admin) return true;
  if ((p==="despesas"||p==="pagas") && atual.perm[p] === undefined) return true;
  return !!atual.perm[p];
}

// ---------- SHA-256 puro (modo offline) ----------
const K256=[0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
function sha256Puro(txt){const b=new TextEncoder().encode(txt),l=b.length,t=(((l+8)>>6)+1)<<6,u=new Uint8Array(t);u.set(b);u[l]=0x80;const v=new DataView(u.buffer);v.setUint32(t-8,Math.floor(l*8/0x100000000));v.setUint32(t-4,(l*8)>>>0);const H=[0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19],w=new Array(64),r=(x,n)=>(x>>>n)|(x<<(32-n));for(let i=0;i<t;i+=64){for(let j=0;j<16;j++)w[j]=v.getUint32(i+j*4);for(let j=16;j<64;j++){const s0=r(w[j-15],7)^r(w[j-15],18)^(w[j-15]>>>3),s1=r(w[j-2],17)^r(w[j-2],19)^(w[j-2]>>>10);w[j]=(w[j-16]+s0+w[j-7]+s1)|0}let[a,b,c,d,e,f,g,h]=H;for(let j=0;j<64;j++){const S1=r(e,6)^r(e,11)^r(e,25),ch=(e&f)^(~e&g),t1=(h+S1+ch+K256[j]+w[j])|0,S0=r(a,2)^r(a,13)^r(a,22),maj=(a&b)^(a&c)^(b&c),t2=(S0+maj)|0;h=g;g=f;f=e;e=(d+t1)|0;d=c;c=b;b=a;a=(t1+t2)|0}H[0]=(H[0]+a)|0;H[1]=(H[1]+b)|0;H[2]=(H[2]+c)|0;H[3]=(H[3]+d)|0;H[4]=(H[4]+e)|0;H[5]=(H[5]+f)|0;H[6]=(H[6]+g)|0;H[7]=(H[7]+h)|0}return H.map(x=>(x>>>0).toString(16).padStart(8,"0")).join("")}
async function hashSenha(t){if(window.crypto?.subtle){try{const b=await crypto.subtle.digest("SHA-256",new TextEncoder().encode(t));return Array.from(new Uint8Array(b)).map(x=>x.toString(16).padStart(2,"0")).join("")}catch{}}return sha256Puro(t)}

// ==========================================================================
// COMUNICAÇÃO COM O APPS SCRIPT
// ==========================================================================
async function apiGET(params) {
  const url = new URL(SHEETS_URL);
  Object.entries(params).forEach(([k,v]) => url.searchParams.set(k, v));
  const ctrl = new AbortController();
  const tmr  = setTimeout(() => ctrl.abort(), 15000);
  try {
    const res  = await fetch(url.toString(), { redirect: "follow", signal: ctrl.signal });
    const json = await res.json();
    if (json.erro) throw new Error(json.erro);
    return json;
  } finally { clearTimeout(tmr); }
}
async function apiPOST(corpo) {
  const ctrl = new AbortController();
  const tmr  = setTimeout(() => ctrl.abort(), 15000);
  try {
    const res  = await fetch(SHEETS_URL, {
      method: "POST", redirect: "follow",
      headers: { "Content-Type": "text/plain" },
      body: JSON.stringify(corpo), signal: ctrl.signal,
    });
    const json = await res.json();
    if (json.erro) throw new Error(json.erro);
    return json;
  } finally { clearTimeout(tmr); }
}
async function carregarDados() {
  const uid = localStorage.getItem(CHAVE_UID) || (atual?.id) || "";
  const res = await apiGET({ acao: "dados", uid });
  despesas = (res.despesas || []).map(d => ({
    ...d,
    data:             normalizarData(d.data),
    pagoEm:           normalizarData(d.pagoEm),
    compartilhadoCom: Array.isArray(d.compartilhadoCom) ? d.compartilhadoCom : [],
  }));
  config          = { ...OBRIG_PADRAO, ...(res.config || {}), valor: true };
  donosCadastrados = Array.isArray(res.config?.donos) ? res.config.donos : [];
  if (res.usuarios) usuarios = res.usuarios;
}

// ==========================================================================
// OVERLAY DE CARREGAMENTO
// ==========================================================================
function overlay(ativo, txt) {
  const el = $("overlay-carregando");
  if (!el) return;
  if (ativo) { const p = el.querySelector("p"); if (p) p.textContent = txt || "Carregando…"; el.hidden = false; }
  else el.hidden = true;
}

// ==========================================================================
// TEMA
// ==========================================================================
function aplicarTema(escuro) {
  document.documentElement.setAttribute("data-tema", escuro ? "escuro" : "claro");
  const btn = $("btn-tema"); if (btn) btn.textContent = escuro ? "☀️" : "🌙";
  localStorage.setItem(CHAVE_TEMA, escuro ? "escuro" : "claro");
}
(function() {
  const s = localStorage.getItem(CHAVE_TEMA);
  const esc = window.matchMedia("(prefers-color-scheme: dark)").matches;
  aplicarTema(s ? s === "escuro" : esc);
})();
on("btn-tema", "click", () => aplicarTema(document.documentElement.getAttribute("data-tema") !== "escuro"));

// ==========================================================================
// LOGIN / SESSÃO
// ==========================================================================
function mostrarLogin(primeiro) {
  atual = null;
  $("tela-carregando").hidden = true;
  $("tela-app").hidden        = true;
  $("tela-url").hidden        = true;
  $("tela-login").hidden      = false;
  $("login-titulo").textContent = primeiro ? "Criar acesso" : "Entrar";
  $("login-botao").textContent  = primeiro ? "Criar acesso" : "Entrar";
  $("login-dica").textContent   = primeiro ? "Primeiro acesso: este usuário será o administrador." : "";
  $("login-importar").hidden    = !primeiro;
  $("login-erro").textContent   = "";
  $("form-login").reset();
  $("login-usuario").focus();
}

async function entrar(usuario) {
  atual = usuario;
  localStorage.setItem(CHAVE_UID, usuario.id);
  overlay(true, "Carregando dados…");
  try { await carregarDados(); }
  catch {
    overlay(false);
    $("login-erro").textContent = "Não foi possível carregar os dados. Verifique a conexão.";
    return;
  }
  overlay(false);
  $("tela-login").hidden = true;
  $("tela-app").hidden   = false;
  $("usuario-logado").textContent = usuario.usuario;
  atualizarVisibilidadeAbas();
  trocarAba(primeiraAbaPermitida());
  prepararFormulario();
  renderizar();
}

on("form-login", "submit", async (e) => {
  e.preventDefault();
  const nome  = $("login-usuario").value.trim();
  const senha = $("login-senha").value;
  $("login-erro").textContent = "";
  overlay(true, "Entrando…");
  try {
    let res;
    if (!planilhaTemUsuarios) {
      res = await apiPOST({ acao: "primeiro-acesso", usuario: nome, senha });
      planilhaTemUsuarios = true;
    } else {
      res = await apiPOST({ acao: "login", usuario: nome, senha });
    }
    overlay(false);
    await entrar(res.usuario);
  } catch (err) {
    overlay(false);
    $("login-erro").textContent = err.message || "Erro ao entrar.";
  }
});

on("btn-sair", "click", () => {
  localStorage.removeItem(CHAVE_UID);
  atual = null;
  mostrarLogin(usuarios.length === 0);
});

// ==========================================================================
// URL (tela secundária para trocar o Apps Script)
// ==========================================================================
on("form-url", "submit", async (e) => {
  e.preventDefault();
  // Funcionalidade removida da tela principal — mantido por compatibilidade
  $("tela-url").hidden = true;
  mostrarLogin(usuarios.length === 0);
});
on("btn-url-pular", "click", () => {
  $("tela-url").hidden = true;
  mostrarLogin(usuarios.length === 0);
});

// ==========================================================================
// ABAS
// ==========================================================================
function primeiraAbaPermitida() {
  if (pode("despesas")) return "despesas";
  if (pode("pagas"))    return "pagas";
  if (pode("admin"))    return "config";
  return "despesas";
}
function atualizarVisibilidadeAbas() {
  const bd = document.querySelector(".aba[data-aba='despesas']");
  const bp = document.querySelector(".aba[data-aba='pagas']");
  if (bd) bd.hidden = !pode("despesas");
  if (bp) bp.hidden = !pode("pagas");
  const bc = $("aba-config-btn"); if (bc) bc.hidden = !pode("admin");
}
function trocarAba(nome) {
  if (nome === "config"   && !pode("admin"))    nome = primeiraAbaPermitida();
  if (nome === "despesas" && !pode("despesas")) nome = primeiraAbaPermitida();
  if (nome === "pagas"    && !pode("pagas"))    nome = primeiraAbaPermitida();
  const lista = nome === "despesas" || nome === "pagas";
  $("aba-despesas").hidden = !lista;
  $("aba-config").hidden   = nome !== "config";
  document.querySelectorAll(".aba").forEach(b => b.classList.toggle("ativa", b.dataset.aba === nome));
  if (lista) {
    visao = nome;
    limparFiltros(); selecionadas.clear(); editandoId = null;
    $("form-despesa").reset();
    $("bloco-parcelas").hidden = true;
    atualizarTextosDaVisao();
    prepararFormulario();
    renderizar();
  }
  if (nome === "config") {
    // Se usuários não foram carregados ainda (admin abrindo config pela primeira vez), recarrega
    if (pode("admin") && usuarios.length <= 1) {
      carregarDados().then(() => renderizarConfig()).catch(() => renderizarConfig());
    } else {
      renderizarConfig();
    }
  }
}
function atualizarTextosDaVisao() {
  const p = visao === "pagas";
  $("t-resumo").textContent  = p ? "Total pago" : "Total";
  $("t-lista").textContent   = p ? "Despesas pagas" : "Despesas";
  $("th-pago-em").hidden     = !p;
  $("btn-pagas").hidden      = p;
  $("btn-nao-pagas").hidden  = !p;
}
document.querySelectorAll(".aba").forEach(b => b.addEventListener("click", () => trocarAba(b.dataset.aba)));

// ==========================================================================
// FORMULÁRIO DE DESPESA
// ==========================================================================
function prepararFormulario() {
  if (!atual) return;
  Object.entries({ valor:"d-valor",dono:"d-dono",data:"d-data",pagamento:"d-pagamento",motivo:"d-motivo",notas:"d-notas" })
    .forEach(([campo, id]) => { const el = $(id); if (el) el.required = !!config[campo]; });
  document.querySelectorAll("label[data-campo]").forEach(l => l.classList.toggle("obrig", !!config[l.dataset.campo]));

  const mostrar = editandoId !== null || (visao === "despesas" && pode("adicionar"));
  $("painel-nova").hidden = !mostrar;
  $("colunas").classList.toggle("sem-form", !mostrar);

  // Popula select de donos
  const sel = $("d-dono");
  if (sel) {
    const anterior = sel.value;
    sel.replaceChildren(new Option("Selecione o dono", ""));
    donosCadastrados.forEach(n => sel.append(new Option(n, n)));
    const donoFixo = !pode("ver");
    if (donoFixo) { sel.value = atual.usuario; sel.disabled = true; }
    else { sel.disabled = false; if (donosCadastrados.includes(anterior)) sel.value = anterior; }
  }
  const dat = $("d-data"); if (dat) dat.value = hojeISO();
  const err = $("despesa-erro"); if (err) err.textContent = "";

  const ed = editandoId !== null;
  const bs = $("btn-salvar"); if (bs) bs.textContent = ed ? "Salvar alterações" : "Adicionar despesa";
  const tn = $("t-nova"); if (tn) tn.textContent = ed ? "Editar despesa" : "Nova despesa";
  const bc = $("btn-cancelar-edicao"); if (bc) bc.hidden = !ed;
}
on("btn-cancelar-edicao", "click", () => { editandoId = null; $("form-despesa").reset(); $("bloco-parcelas").hidden = true; prepararFormulario(); });

// Parcelas
on("d-pagamento", "change", () => {
  const credito = $("d-pagamento")?.value === "credito";
  $("bloco-parcelas").hidden = !credito;
  if (credito) atualizarPreviewParcela();
  else { const pp = $("parcela-preview"); if (pp) pp.textContent = ""; }
});
function atualizarPreviewParcela() {
  const v = parseFloat($("d-valor")?.value);
  const p = parseInt($("d-parcelas")?.value, 10);
  const pp = $("parcela-preview"); if (!pp) return;
  if (!v || v <= 0 || p <= 1) { pp.textContent = ""; return; }
  pp.textContent = `${p}x de ${moeda.format(Math.round(v/p*100)/100)} · Total: ${moeda.format(v)}`;
}
on("d-valor",    "input",  () => { if (!$("bloco-parcelas")?.hidden) atualizarPreviewParcela(); });
on("d-parcelas", "change", atualizarPreviewParcela);

function gerarDatasParcelas(base, n) {
  const [ano, mes, dia] = base.split("-").map(Number);
  return Array.from({length: n}, (_, i) => {
    let m = mes - 1 + i, a = ano + Math.floor(m/12); m %= 12;
    const d = Math.min(dia, new Date(a, m+1, 0).getDate());
    return `${a}-${String(m+1).padStart(2,"0")}-${String(d).padStart(2,"0")}`;
  });
}

on("form-despesa", "submit", async (e) => {
  e.preventDefault();
  const ed = editandoId !== null;
  if (ed ? !pode("editar") : !pode("adicionar")) return;
  const valor = parseFloat($("d-valor").value);
  if (!(valor > 0)) { $("despesa-erro").textContent = "Informe um valor maior que zero."; return; }

  const dono = pode("ver") ? $("d-dono").value.trim() : atual.usuario;
  const pag  = $("d-pagamento").value;
  const parc = pag === "credito" ? (parseInt($("d-parcelas")?.value, 10) || 1) : 1;
  const dados = {
    valor: Math.round(valor*100)/100, dono: dono || "Sem dono",
    data: $("d-data").value, pagamento: pag,
    motivo: $("d-motivo").value.trim(), notas: $("d-notas").value.trim(),
  };

  overlay(true, ed ? "Salvando…" : parc > 1 ? `Salvando ${parc} parcelas…` : "Salvando…");
  try {
    if (ed) {
      await apiPOST({ acao: "despesa-editar", id: editandoId, ...dados });
    } else if (parc > 1) {
      const vp  = Math.round(valor/parc*100)/100;
      const ult = Math.round((valor - vp*(parc-1))*100)/100;
      const dts = gerarDatasParcelas(dados.data, parc);
      const mot = dados.motivo || "Despesa";
      for (let i = 0; i < parc; i++) {
        overlay(true, `Salvando parcela ${i+1} de ${parc}…`);
        await apiPOST({ acao: "despesa-adicionar", ...dados, valor: i===parc-1?ult:vp, data: dts[i], motivo: `${mot} (${i+1}/${parc})` });
      }
    } else {
      await apiPOST({ acao: "despesa-adicionar", ...dados });
    }
    await carregarDados();
    editandoId = null;
    e.target.reset();
    $("bloco-parcelas").hidden = true;
    prepararFormulario();
    renderizar();
  } catch (err) {
    const ep = $("despesa-erro"); if (ep) ep.textContent = err.message || "Erro ao salvar.";
  } finally { overlay(false); }
});

// Cliques na tabela (editar, remover, compartilhar)
on("corpo-tabela", "click", async (e) => {
  const btnEd = e.target.closest("[data-editar]");
  if (btnEd) {
    const d = despesas.find(x => x.id === btnEd.dataset.editar);
    if (!d || !pode("editar")) return;
    editandoId = d.id;
    prepararFormulario();
    $("d-valor").value     = d.valor;
    $("d-dono").value      = d.dono;
    $("d-data").value      = d.data || "";
    $("d-pagamento").value = d.pagamento || "";
    $("d-motivo").value    = d.motivo || "";
    $("d-notas").value     = d.notas || "";
    $("painel-nova").scrollIntoView({ behavior: "smooth", block: "start" });
    return;
  }
  const btnRm = e.target.closest("[data-remover]");
  if (btnRm && pode("remover")) {
    if (!confirm("Remover esta despesa?")) return;
    overlay(true, "Removendo…");
    try {
      await apiPOST({ acao: "despesa-remover", id: btnRm.dataset.remover });
      selecionadas.delete(btnRm.dataset.remover);
      if (editandoId === btnRm.dataset.remover) { editandoId = null; prepararFormulario(); }
      await carregarDados(); renderizar();
    } catch (err) { alert(err.message || "Erro ao remover."); }
    finally { overlay(false); }
    return;
  }
  const btnCo = e.target.closest("[data-compartilhar]");
  if (btnCo) {
    const d = despesas.find(x => x.id === btnCo.dataset.compartilhar);
    if (d) abrirModalCompartilhar(d);
  }
});

// Seleção de linhas
on("corpo-tabela", "change", (e) => {
  const cb = e.target.closest(".sel-linha");
  if (!cb || !pode("editar")) return;
  if (cb.checked) selecionadas.add(cb.dataset.id);
  else selecionadas.delete(cb.dataset.id);
  cb.closest("tr").classList.toggle("selecionada", cb.checked);
  atualizarBarraSelecao();
});
on("sel-todas", "change", (e) => {
  if (!pode("editar")) return;
  selecionadas.clear();
  if (e.target.checked) ultimaLista.forEach(d => selecionadas.add(d.id));
  renderizar();
});

async function marcarPagas(pago) {
  if (!pode("editar") || selecionadas.size === 0) return;
  overlay(true, pago ? "Marcando como pagas…" : "Desfazendo…");
  try {
    await apiPOST({ acao: "despesa-pagar", ids: [...selecionadas], pago, pagoEm: pago ? hojeISO() : "" });
    selecionadas.clear();
    await carregarDados(); renderizar();
  } catch (err) { alert(err.message || "Erro."); }
  finally { overlay(false); }
}
on("btn-pagas",     "click", () => marcarPagas(true));
on("btn-nao-pagas", "click", () => marcarPagas(false));

on("btn-apagar-selecionadas", "click", async () => {
  if (selecionadas.size === 0) return;
  const n = selecionadas.size;
  if (!confirm(`Apagar ${n} despesa${n===1?"":"s"} selecionada${n===1?"":"s"}?\n\nEsta ação não pode ser desfeita.`)) return;

  const ids = [...selecionadas];
  overlay(true, `Apagando ${n} despesa${n===1?"":"s"}…`);
  let removidas = 0;
  let erros = 0;
  try {
    // Remove uma por uma — compatível com qualquer versão do Apps Script
    for (let i = 0; i < ids.length; i++) {
      overlay(true, `Apagando ${i+1} de ${ids.length}…`);
      try {
        await apiPOST({ acao: "despesa-remover", id: ids[i] });
        removidas++;
      } catch { erros++; }
    }
    selecionadas.clear();
    await carregarDados();
    renderizar();
    if (erros > 0) alert(`${removidas} despesa(s) apagada(s). ${erros} não puderam ser removidas.`);
  } catch (err) {
    alert("Erro ao apagar despesas: " + (err.message || "Tente novamente."));
  } finally {
    overlay(false);
  }
});

function atualizarBarraSelecao() {
  const pe = pode("editar");
  const bs = $("barra-selecao"); if (bs) bs.hidden = !pe;
  const ts = $("th-sel"); if (ts) ts.hidden = !pe;
  const n  = selecionadas.size;
  const cs = $("contagem-selecao");
  if (cs) cs.textContent = n === 0 ? "Nenhuma despesa selecionada" : n === 1 ? "1 despesa selecionada" : `${n} despesas selecionadas`;
  const bp  = $("btn-pagas");     if (bp)  bp.disabled  = n === 0;
  const bnp = $("btn-nao-pagas"); if (bnp) bnp.disabled = n === 0;
  const bas = $("btn-apagar-selecionadas"); if (bas) bas.disabled = n === 0;
  const st  = $("sel-todas");
  if (st) { st.checked = ultimaLista.length > 0 && n === ultimaLista.length; st.indeterminate = n > 0 && n < ultimaLista.length; st.disabled = ultimaLista.length === 0; }
}

// ==========================================================================
// FILTROS
// ==========================================================================
function limparFiltros() {
  ["f-dono","f-pagamento","f-motivo","f-de","f-ate"].forEach(id => { const el = $(id); if (el) el.value = ""; });
}
["f-dono","f-pagamento","f-motivo","f-de","f-ate"].forEach(id => on(id, "input", renderizar));
on("f-limpar", "click", () => { limparFiltros(); renderizar(); });

function despesasVisiveis() {
  const pagas = visao === "pagas";
  let base = despesas;
  if (!pode("ver")) {
    const meuId   = atual.id;
    const meuNome = atual.usuario.toLowerCase();
    const verIds  = Array.isArray(atual.perm.verUsuarios) ? atual.perm.verUsuarios : [];
    base = despesas.filter(d => {
      if (d.dono.toLowerCase() === meuNome) return true;
      if (Array.isArray(d.compartilhadoCom) && d.compartilhadoCom.includes(meuId)) return true;
      if (verIds.length) {
        const du = usuarios.find(u => u.usuario.toLowerCase() === d.dono.toLowerCase());
        if (du && verIds.includes(du.id)) return true;
      }
      return false;
    });
  }
  return base.filter(d => !!d.pago === pagas);
}
function despesasFiltradas(base) {
  const dono   = $("f-dono")?.value || "";
  const pag    = $("f-pagamento")?.value || "";
  const motivo = ($("f-motivo")?.value || "").trim().toLowerCase();
  const de     = $("f-de")?.value || "";
  const ate    = $("f-ate")?.value || "";
  return base.filter(d =>
    (!dono   || d.dono === dono) &&
    (!pag    || d.pagamento === pag) &&
    (!motivo || (d.motivo||"").toLowerCase().includes(motivo)) &&
    (!de     || (d.data && d.data >= de)) &&
    (!ate    || (d.data && d.data <= ate))
  );
}

// ==========================================================================
// RENDERIZAÇÃO
// ==========================================================================
function td(txt, cls, lbl) {
  const el = document.createElement("td");
  if (cls) el.className = cls;
  if (lbl) el.dataset.label = lbl;
  el.textContent = txt;
  return el;
}
function renderizarResumo(lista, total) {
  const soma = lista.reduce((s,d) => s+d.valor, 0);
  $("total-geral").textContent = moeda.format(soma);
  $("total-info").textContent  = lista.length === total
    ? `${lista.length} despesa${lista.length===1?"":"s"}`
    : `${lista.length} de ${total} despesas (filtro ativo)`;
  const pd = {};
  lista.forEach(d => { pd[d.dono] = (pd[d.dono]||0) + d.valor; });
  const linhas = Object.entries(pd).sort((a,b) => b[1]-a[1]);
  const maior  = linhas[0]?.[1] || 0;
  $("lista-donos").replaceChildren(...linhas.map(([dono, s]) => {
    const li = document.createElement("li"); li.className = "dono-linha";
    const nm = document.createElement("span"); nm.className = "dono-nome"; nm.textContent = dono; nm.title = dono;
    const br = document.createElement("div");  br.className = "barra";
    const sp = document.createElement("span"); sp.style.width = (maior ? s/maior*100 : 0)+"%"; br.append(sp);
    const vl = document.createElement("span"); vl.className = "dono-valor"; vl.textContent = moeda.format(s);
    li.append(nm, br, vl); return li;
  }));
}
function renderizarTabela(lista) {
  const ord  = [...lista].sort((a,b) => (b.data||"").localeCompare(a.data||""));
  const pEd  = pode("editar"), pRm = pode("remover"), pagas = visao === "pagas";
  $("corpo-tabela").replaceChildren(...ord.map(d => {
    const tr = document.createElement("tr");
    tr.classList.toggle("selecionada", selecionadas.has(d.id));
    if (pEd) {
      const tc = document.createElement("td"); tc.className = "col-sel"; tc.dataset.label = "Selecionar";
      const cb = document.createElement("input"); cb.type = "checkbox"; cb.className = "sel-linha";
      cb.dataset.id = d.id; cb.checked = selecionadas.has(d.id);
      cb.setAttribute("aria-label", `Selecionar: ${d.motivo||d.dono}`);
      tc.append(cb); tr.append(tc);
    }
    tr.append(
      td(formatarData(d.data), "data", "Data"),
      td(d.dono, "", "Dono"),
      td(d.motivo||"—", "", "Motivo"),
      td(PAGAMENTOS[d.pagamento]||"—", "", "Pagamento"),
      td(d.notas, "notas", "Anotações")
    );
    if (pagas) tr.append(td(formatarData(d.pagoEm), "data", "Pago em"));
    tr.append(td(moeda.format(d.valor), "num", "Valor"));
    const ac = document.createElement("td"); ac.className = "acoes-linha";
    if (pEd) {
      const b = document.createElement("button"); b.type="button"; b.className="btn-editar"; b.textContent="Editar"; b.dataset.editar=d.id; ac.append(b);
    }
    if (pRm) {
      const b = document.createElement("button"); b.type="button"; b.className="btn-remover"; b.textContent="Remover"; b.dataset.remover=d.id; ac.append(b);
    }
    const euDono = d.dono.toLowerCase() === atual.usuario.toLowerCase();
    if ((euDono || pode("admin")) && pEd) {
      const b = document.createElement("button"); b.type="button"; b.className="btn-compartilhar";
      b.textContent="Compartilhar"; b.dataset.compartilhar=d.id;
      if (d.compartilhadoCom?.length) {
        const bg = document.createElement("span"); bg.className="badge-comp"; bg.textContent=`+${d.compartilhadoCom.length}`; b.append(bg);
      }
      ac.append(b);
    }
    tr.append(ac); return tr;
  }));
  const vz = $("vazio"); if (!vz) return;
  vz.hidden = lista.length > 0;
  if (lista.length === 0) vz.textContent = pagas ? "Nenhuma despesa paga ainda." : "Nenhuma despesa em aberto.";
}
function atualizarFiltrosDono(base) {
  const todos  = [...new Set([...donosCadastrados, ...base.map(d=>d.dono)])].sort((a,b)=>a.localeCompare(b,"pt-BR"));
  const sel    = $("f-dono"); if (!sel) return;
  const antes  = sel.value;
  sel.replaceChildren(new Option("Todos",""));
  todos.forEach(n => sel.append(new Option(n,n)));
  sel.value = todos.includes(antes) ? antes : "";
}
function renderizar() {
  if (!atual) return;
  const base  = despesasVisiveis();
  atualizarFiltrosDono(base);
  const lista = despesasFiltradas(base);
  ultimaLista = lista;
  const ids   = new Set(lista.map(d=>d.id));
  [...selecionadas].forEach(id => { if (!ids.has(id)) selecionadas.delete(id); });
  renderizarResumo(lista, base.length);
  renderizarTabela(lista);
  atualizarBarraSelecao();
}

// ==========================================================================
// MODAL DE COMPARTILHAMENTO
// ==========================================================================
function abrirModalCompartilhar(d) {
  _modalDespesaId    = d.id;
  _modalSelecionados = new Set(d.compartilhadoCom || []);
  const lista  = $("modal-lista-usuarios"); if (!lista) return;
  const outros = usuarios.filter(u => u.usuario.toLowerCase() !== d.dono.toLowerCase() && u.id !== atual.id);
  if (!outros.length) {
    lista.innerHTML = "<li style='padding:12px;color:var(--suave)'>Não há outros usuários cadastrados.</li>";
  } else {
    lista.replaceChildren(...outros.map(u => {
      const li = document.createElement("li"); li.classList.toggle("selecionado", _modalSelecionados.has(u.id));
      const cb = document.createElement("input"); cb.type="checkbox"; cb.checked=_modalSelecionados.has(u.id);
      const nm = document.createElement("span"); nm.textContent = u.usuario;
      li.append(cb, nm);
      li.addEventListener("click", () => {
        if (_modalSelecionados.has(u.id)) _modalSelecionados.delete(u.id);
        else _modalSelecionados.add(u.id);
        cb.checked = _modalSelecionados.has(u.id);
        li.classList.toggle("selecionado", cb.checked);
      });
      return li;
    }));
  }
  $("modal-compartilhar").hidden = false;
}
function fecharModal() {
  const m = $("modal-compartilhar"); if (m) m.hidden = true;
  _modalDespesaId = null; _modalSelecionados = new Set();
}
on("modal-cancelar",    "click", fecharModal);
on("modal-compartilhar","click", e => { if (e.target === $("modal-compartilhar")) fecharModal(); });
on("modal-salvar", "click", async () => {
  if (!_modalDespesaId) return;
  overlay(true, "Compartilhando…");
  try {
    await apiPOST({ acao: "despesa-compartilhar", id: _modalDespesaId, compartilhadoCom: [..._modalSelecionados] });
    await carregarDados(); fecharModal(); renderizar();
  } catch (err) { alert(err.message||"Erro ao compartilhar."); }
  finally { overlay(false); }
});

// ==========================================================================
// CONFIGURAÇÕES
// ==========================================================================
function renderizarConfig() {
  // Campos obrigatórios
  const caixa = $("lista-obrigatorios"); if (!caixa) return;
  caixa.replaceChildren(...Object.entries(CAMPOS).map(([campo, rotulo]) => {
    const lbl = document.createElement("label");
    const cb  = document.createElement("input"); cb.type="checkbox"; cb.checked=!!config[campo];
    if (campo==="valor") cb.disabled=true;
    cb.addEventListener("change", async () => {
      config[campo] = cb.checked;
      try {
        const uid = localStorage.getItem(CHAVE_UID)||"";
        const res = await apiPOST({ acao:"config-salvar", uid, config });
        config = { ...OBRIG_PADRAO, ...res.config, valor:true };
        donosCadastrados = Array.isArray(res.config?.donos) ? res.config.donos : donosCadastrados;
      } catch { cb.checked = !cb.checked; config[campo] = cb.checked; }
      prepararFormulario();
    });
    lbl.append(cb, document.createTextNode(rotulo+(campo==="valor"?" (sempre obrigatório)":"")));
    return lbl;
  }));

  // Donos cadastrados
  renderizarListaDonos();

  // Lista de usuários em cards
  const lista = $("lista-usuarios-config"); if (!lista) return;

  // Garante que o usuário atual sempre aparece na lista
  const listaExibida = usuarios.length > 0 ? usuarios : (atual ? [atual] : []);

  if (!listaExibida.length) {
    lista.replaceChildren(Object.assign(document.createElement("p"), { className:"dica", textContent:"Nenhum usuário encontrado." }));
    return;
  }

  lista.replaceChildren(...listaExibida.map(u => {
    const eu = u.id === atual.id;
    const li = document.createElement("li");
    li.className = "usuario-card" + (eu ? " usuario-card-eu" : "");
    li.title = eu ? "Você" : "Clique duplo para editar permissões";

    // Avatar inicial
    const av = document.createElement("span");
    av.className = "usuario-avatar";
    av.textContent = u.usuario.charAt(0).toUpperCase();

    // Info
    const info = document.createElement("div"); info.className = "usuario-info";
    const nm   = document.createElement("strong"); nm.textContent = u.usuario;
    if (eu) { const sp=document.createElement("span"); sp.className="voce"; sp.textContent=" (você)"; nm.append(sp); }

    // Badges de permissões ativas
    const badges = document.createElement("div"); badges.className = "usuario-badges";
    const permsAtivas = [];
    if (u.perm.admin)     permsAtivas.push("Admin");
    else {
      if (u.perm.ver)       permsAtivas.push("Ver todos");
      if (u.perm.despesas)  permsAtivas.push("Despesas");
      if (u.perm.pagas)     permsAtivas.push("Pagas");
      if (u.perm.adicionar) permsAtivas.push("Adicionar");
      if (u.perm.editar)    permsAtivas.push("Editar");
      if (u.perm.remover)   permsAtivas.push("Remover");
    }
    permsAtivas.forEach(p => {
      const b = document.createElement("span");
      b.className = "perm-badge" + (p === "Admin" ? " perm-badge-admin" : "");
      b.textContent = p;
      badges.append(b);
    });

    info.append(nm, badges);

    // Ações
    const acoes = document.createElement("div"); acoes.className = "usuario-acoes";
    if (!eu) {
      const btnExc = document.createElement("button");
      btnExc.type = "button"; btnExc.className = "btn-remover"; btnExc.textContent = "Excluir";
      btnExc.addEventListener("click", async (e) => {
        e.stopPropagation();
        if (!confirm(`Excluir o usuário "${u.usuario}"?`)) return;
        overlay(true,"Excluindo usuário…");
        try {
          await apiPOST({ acao:"usuario-remover", id:u.id });
          const res = await apiGET({ acao:"dados", uid:atual.id });
          if (res.usuarios) usuarios=res.usuarios;
          renderizarConfig();
        } catch (err) { alert(err.message||"Erro ao excluir."); }
        finally { overlay(false); }
      });
      acoes.append(btnExc);
    }

    li.append(av, info, acoes);

    // Duplo clique abre modal de permissões (apenas para outros usuários)
    if (!eu) {
      li.style.cursor = "pointer";
      li.addEventListener("dblclick", () => abrirModalPermissoes(u));
    }

    return li;
  }));

  // Status URL
  const su = $("secao-alterar-url"); if (su) su.hidden=false;
  const uc = $("url-configurada"); if (uc) uc.textContent="✅ Conectado ao Google Sheets";
}

// Modal de permissões
let _permUsuario = null; // usuário sendo editado no modal

function abrirModalPermissoes(u) {
  _permUsuario = JSON.parse(JSON.stringify(u)); // cópia profunda
  const nm = $("modal-perm-nome"); if (nm) nm.textContent = u.usuario;
  // Limpa campos de nome/senha
  const nn = $("modal-perm-novo-nome");  if (nn) nn.value = "";
  const ns = $("modal-perm-nova-senha"); if (ns) ns.value = "";

  const lista = $("modal-perm-lista"); if (!lista) return;
  lista.replaceChildren(...PERMISSOES.map(([chave, label]) => {
    const item = document.createElement("label"); item.className = "modal-perm-item";
    const cb   = document.createElement("input"); cb.type="checkbox";
    cb.checked = !!_permUsuario.perm[chave];
    cb.dataset.chave = chave;
    cb.addEventListener("change", () => {
      _permUsuario.perm[chave] = cb.checked;
      atualizarSecaoVerUsuarios();
    });
    const info = document.createElement("div"); info.className = "modal-perm-info";
    const titulo = document.createElement("span"); titulo.className = "modal-perm-titulo"; titulo.textContent = label;
    const desc = { ver:"Vê despesas de todos os usuários", despesas:"Acessa a aba Despesas", pagas:"Acessa a aba Pagas", adicionar:"Pode registrar novas despesas", editar:"Pode editar e marcar como pagas", remover:"Pode excluir despesas", admin:"Acesso total e às configurações" };
    const sub = document.createElement("span"); sub.className = "modal-perm-desc"; sub.textContent = desc[chave]||"";
    info.append(titulo, sub);
    item.append(cb, info);
    return item;
  }));

  atualizarSecaoVerUsuarios();
  const m = $("modal-permissoes"); if (m) m.hidden = false;
}

function atualizarSecaoVerUsuarios() {
  const secao = $("modal-perm-ver-usuarios"); if (!secao || !_permUsuario) return;
  // Só mostra se não tem "ver todos" nem "admin"
  const mostrar = !_permUsuario.perm.admin && !_permUsuario.perm.ver;
  secao.hidden = !mostrar;
  if (!mostrar) return;

  const vlista = $("modal-perm-ver-lista"); if (!vlista) return;
  const verAtual = Array.isArray(_permUsuario.perm.verUsuarios) ? _permUsuario.perm.verUsuarios : [];
  const outros   = usuarios.filter(x => x.id !== _permUsuario.id);
  vlista.replaceChildren(...outros.map(outro => {
    const item = document.createElement("label"); item.className = "modal-perm-item modal-perm-item-sm";
    const cb   = document.createElement("input"); cb.type="checkbox"; cb.checked=verAtual.includes(outro.id);
    cb.addEventListener("change", () => {
      if (!Array.isArray(_permUsuario.perm.verUsuarios)) _permUsuario.perm.verUsuarios = [];
      if (cb.checked) { if (!_permUsuario.perm.verUsuarios.includes(outro.id)) _permUsuario.perm.verUsuarios.push(outro.id); }
      else _permUsuario.perm.verUsuarios = _permUsuario.perm.verUsuarios.filter(id=>id!==outro.id);
    });
    const sp = document.createElement("span"); sp.textContent = outro.usuario;
    item.append(cb, sp); return item;
  }));
  if (!outros.length) vlista.innerHTML = "<p class='dica'>Não há outros usuários.</p>";
}

function fecharModalPermissoes() {
  const m = $("modal-permissoes"); if (m) m.hidden = true;
  _permUsuario = null;
}

on("modal-perm-cancelar", "click", fecharModalPermissoes);
on("modal-permissoes", "click", e => { if (e.target === $("modal-permissoes")) fecharModalPermissoes(); });
on("modal-perm-salvar", "click", async () => {
  if (!_permUsuario) return;
  const novoNome  = $("modal-perm-novo-nome")?.value.trim() || "";
  const novaSenha = $("modal-perm-nova-senha")?.value || "";

  if (novoNome && novoNome.length < 2) {
    alert("O nome de usuário precisa ter ao menos 2 caracteres."); return;
  }
  if (novaSenha && novaSenha.length < 4) {
    alert("A senha precisa ter ao menos 4 caracteres."); return;
  }

  overlay(true, "Salvando…");
  try {
    const corpo = { acao:"usuario-editar", id:_permUsuario.id, perm:_permUsuario.perm };
    if (novoNome)  corpo.novoNome  = novoNome;
    if (novaSenha) corpo.novaSenha = novaSenha;

    await apiPOST(corpo);
    // Atualiza no array local
    const idx = usuarios.findIndex(x => x.id === _permUsuario.id);
    if (idx >= 0) {
      usuarios[idx].perm = _permUsuario.perm;
      if (novoNome) usuarios[idx].usuario = novoNome;
    }
    fecharModalPermissoes();
    renderizarConfig();
  } catch (err) { alert(err.message||"Erro ao salvar."); }
  finally { overlay(false); }
});

// Donos
async function salvarDonos() {
  config.donos = donosCadastrados;
  const uid = localStorage.getItem(CHAVE_UID)||"";
  const res = await apiPOST({ acao:"config-salvar", uid, config });
  config = { ...OBRIG_PADRAO, ...res.config, valor:true };
  donosCadastrados = Array.isArray(res.config?.donos) ? res.config.donos : donosCadastrados;
  prepararFormulario(); renderizarListaDonos();
}
function renderizarListaDonos() {
  const lst = $("lista-donos-config"); if (!lst) return;
  if (!donosCadastrados.length) {
    lst.replaceChildren(Object.assign(document.createElement("p"),{className:"dica",textContent:"Nenhum dono cadastrado ainda."}));
    return;
  }
  lst.replaceChildren(...donosCadastrados.map(nome => {
    const li = document.createElement("li"); li.className="dono-config-item";
    const sp = document.createElement("span"); sp.textContent=nome;
    const bt = document.createElement("button"); bt.type="button"; bt.className="btn-remover-dono"; bt.title=`Remover ${nome}`; bt.textContent="✕";
    bt.addEventListener("click", async () => {
      if (!confirm(`Remover "${nome}" da lista?`)) return;
      overlay(true,"Removendo dono…");
      try { donosCadastrados=donosCadastrados.filter(d=>d!==nome); await salvarDonos(); }
      catch (err) { alert(err.message||"Erro ao remover dono."); }
      finally { overlay(false); }
    });
    li.append(sp,bt); return li;
  }));
}
on("form-dono","submit", async e => {
  e.preventDefault();
  const nome = $("novo-dono")?.value.trim(); if (!nome) return;
  const err  = $("dono-erro"); if (err) err.textContent="";
  if (donosCadastrados.some(d=>d.toLowerCase()===nome.toLowerCase())) {
    if (err) err.textContent="Já existe um dono com esse nome."; return;
  }
  overlay(true,"Salvando dono…");
  try {
    donosCadastrados=[...donosCadastrados,nome].sort((a,b)=>a.localeCompare(b,"pt-BR"));
    await salvarDonos();
    if ($("novo-dono")) $("novo-dono").value="";
  } catch (er) {
    donosCadastrados=donosCadastrados.filter(d=>d!==nome);
    if (err) err.textContent="Erro ao salvar: "+(er.message||"Tente novamente.");
  } finally { overlay(false); }
});

// Novo usuário
on("form-usuario","submit", async e => {
  e.preventDefault();
  if (!pode("admin")) return;
  const nome = $("u-nome")?.value.trim();
  const senha = $("u-senha")?.value;
  const err  = $("usuario-erro"); if (err) err.textContent="";
  overlay(true,"Criando usuário…");
  try {
    await apiPOST({ acao:"usuario-criar", usuario:nome, senha, perm:{
      ver:       $("u-ver")?.checked,
      despesas:  $("u-despesas")?.checked,
      pagas:     $("u-pagas")?.checked,
      adicionar: $("u-adicionar")?.checked,
      editar:    $("u-editar")?.checked,
      remover:   $("u-remover")?.checked,
      admin:     $("u-admin")?.checked,
    }});
    const res = await apiGET({ acao:"dados", uid:atual.id });
    if (res.usuarios) usuarios=res.usuarios;
    e.target.reset();
    const ui = $("u-adicionar"); if (ui) ui.checked=true;
    renderizarConfig();
  } catch (er) { if (err) err.textContent=er.message||"Erro ao criar usuário."; }
  finally { overlay(false); }
});

// Alterar URL nas configurações
on("btn-alterar-url","click", () => {
  $("tela-url").hidden=false;
  $("tela-app").hidden=true;
});

// ==========================================================================
// BACKUP
// ==========================================================================
on("btn-exportar","click", async () => {
  if (!pode("admin")) return;
  overlay(true,"Exportando backup…");
  try {
    const dados = await apiGET({ acao:"backup" });
    const blob  = new Blob([JSON.stringify({...dados, versao:1, exportadoEm:new Date().toISOString()},null,2)],{type:"application/json"});
    const a     = document.createElement("a"); a.href=URL.createObjectURL(blob);
    a.download=`backup-${hojeISO()}.json`; document.body.append(a); a.click(); a.remove();
    setTimeout(()=>URL.revokeObjectURL(a.href),1000);
  } catch (err) { alert(err.message||"Erro ao exportar."); }
  finally { overlay(false); }
});
function escolherBackup() { const f=$("arquivo-backup"); if(f){f.value="";f.click();} }
on("btn-importar","click", escolherBackup);
on("btn-importar-login","click", escolherBackup);
on("arquivo-backup","change", async e => {
  const arq = e.target.files?.[0]; if (!arq) return;
  let dados; try { dados=JSON.parse(await arq.text()); } catch { dados=null; }
  if (!dados?.usuarios?.length || !Array.isArray(dados.despesas)) { alert("Arquivo de backup inválido."); return; }
  if (!confirm("Importar substitui todos os dados atuais. Continuar?")) return;
  overlay(true,"Importando backup…");
  try {
    await apiPOST({ acao:"importar", ...dados });
    localStorage.removeItem(CHAVE_UID);
    overlay(false);
    mostrarLogin(false);
    $("login-dica").textContent="Backup importado. Faça login para continuar.";
  } catch (err) { overlay(false); alert(err.message||"Erro ao importar."); }
});

// ==========================================================================
// INICIALIZAÇÃO
// ==========================================================================
(async function iniciar() {
  $("tela-carregando").hidden = false;
  $("tela-login").hidden      = true;
  $("tela-url").hidden        = true;
  $("tela-app").hidden        = true;
  const msgEl = $("msg-carregando");
  const btnEl = $("btn-tentar-novamente");
  if (btnEl) btnEl.hidden = true;
  if (msgEl) msgEl.textContent = "Conectando ao Google Sheets…";

  try {
    const status = await apiGET({ acao:"status" });
    planilhaTemUsuarios = !!status.temUsuarios;
    $("tela-carregando").hidden = true;
    const uid = localStorage.getItem(CHAVE_UID);
    if (uid && status.temUsuarios) {
      try {
        const res = await apiGET({ acao:"dados", uid });
        despesas = (res.despesas||[]).map(d=>({
          ...d, data:normalizarData(d.data), pagoEm:normalizarData(d.pagoEm),
          compartilhadoCom:Array.isArray(d.compartilhadoCom)?d.compartilhadoCom:[],
        }));
        config = { ...OBRIG_PADRAO, ...(res.config||{}), valor:true };
        donosCadastrados = Array.isArray(res.config?.donos) ? res.config.donos : [];
        if (res.usuarios) usuarios=res.usuarios;
        atual = res.usuario;
        $("tela-login").hidden=true; $("tela-app").hidden=false;
        $("usuario-logado").textContent=atual.usuario;
        atualizarVisibilidadeAbas();
        trocarAba(primeiraAbaPermitida());
        prepararFormulario(); renderizar(); return;
      } catch { localStorage.removeItem(CHAVE_UID); }
    }
    mostrarLogin(!status.temUsuarios);
  } catch (err) {
    $("tela-carregando").hidden = true;
    planilhaTemUsuarios = false;
    const ab = err?.name === "AbortError";
    if (msgEl) msgEl.textContent = ab ? "⏱ Tempo limite. Verifique sua conexão." : "⚠️ Não foi possível conectar ao Google Sheets.";
    if (btnEl) btnEl.hidden = false;
    $("tela-carregando").hidden = false;
  }
})();

on("btn-tentar-novamente","click", () => location.reload());
