"use strict";

/* ==========================================================================
   CONTROLE DE DESPESAS — script principal
   Google Sheets via Apps Script como banco de dados
   ========================================================================== */

// ---------- Utilitário: seleciona elemento por id com segurança ----------
function $(id) { return document.getElementById(id); }
function on(id, ev, fn) { const el = $(id); if (el) el.addEventListener(ev, fn); }

// ---------- URL do Apps Script ----------
// A URL fica só neste navegador (localStorage), nunca no código-fonte.
const CHAVE_URL   = "fin_sheets_url";
const CHAVE_TOKEN = "fin_token";
const CHAVE_TEMA  = "fin_tema";
let SHEETS_URL = localStorage.getItem(CHAVE_URL) || "";

function urlSheetsValida(url) {
  try {
    const u = new URL(url);
    return u.protocol === "https:" && u.hostname === "script.google.com" &&
      /^\/macros\/s\/[\w-]+\/exec$/.test(u.pathname);
  } catch { return false; }
}
if (SHEETS_URL && !urlSheetsValida(SHEETS_URL)) SHEETS_URL = "";

// ---------- Estado global ----------
let atual           = null;   // usuário logado
let usuarios        = [];
let despesas        = [];
let lixeira         = [];
let recorrentes     = [];
let receitas        = [];
let modelos         = [];
let cartoes         = [];
let historico       = [];
let editandoReceitaId = null;
let categoriaManual = false; // true quando o usuário escolhe a categoria na mão
let config          = {};
let donosCadastrados = [];
let categoriasCadastradas = [];
let mesResumo       = ""; // "AAAA-MM" do resumo mensal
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
  categoria: "Categoria", vencimento: "Vencimento",
};
const OBRIG_PADRAO = { valor: true, dono: true, data: true, pagamento: true, motivo: true, notas: false, categoria: false, vencimento: false };
const CATEGORIAS_PADRAO = ["Moradia","Mercado","Transporte","Saúde","Lazer","Educação","Assinaturas","Outros"];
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

// ==========================================================================
// COMUNICAÇÃO COM O APPS SCRIPT
// ==========================================================================
async function apiGET(params) {
  if (!SHEETS_URL) throw new Error("URL do Google Sheets não configurada.");
  const url = new URL(SHEETS_URL);
  Object.entries(params).forEach(([k,v]) => url.searchParams.set(k, v));
  const ctrl = new AbortController();
  const tmr  = setTimeout(() => ctrl.abort(), 60000);
  try {
    const res  = await fetch(url.toString(), { redirect: "follow", signal: ctrl.signal });
    const json = await res.json();
    if (json.erro) throw new Error(json.erro);
    return json;
  } catch (err) {
    if (err?.name === "AbortError") throw new Error("Tempo limite ao conectar ao Google Sheets. Tente entrar novamente.");
    throw err;
  } finally { clearTimeout(tmr); }
}
async function apiPOST(corpo) {
  if (!SHEETS_URL) throw new Error("URL do Google Sheets não configurada.");
  const token = localStorage.getItem(CHAVE_TOKEN) || "";
  const ctrl = new AbortController();
  const tmr  = setTimeout(() => ctrl.abort(), 60000);
  try {
    const res  = await fetch(SHEETS_URL, {
      method: "POST", redirect: "follow",
      headers: { "Content-Type": "text/plain" },
      body: JSON.stringify({ ...corpo, token }), signal: ctrl.signal,
    });
    const json = await res.json();
    if (json.erro) throw new Error(json.erro);
    return json;
  } catch (err) {
    if (err?.name === "AbortError") throw new Error("Tempo limite ao conectar ao Google Sheets. Tente entrar novamente.");
    throw err;
  } finally { clearTimeout(tmr); }
}
function normalizarDespesa(d) {
  return {
    ...d,
    data:             normalizarData(d.data),
    pagoEm:           normalizarData(d.pagoEm),
    vencimento:       normalizarData(d.vencimento),
    categoria:        d.categoria || "",
    cartaoId:         d.cartaoId || "",
    comprovanteUrl:   d.comprovanteUrl || "",
    comprovanteNome:  d.comprovanteNome || "",
    divisao:          Array.isArray(d.divisao) ? d.divisao : [],
    compartilhadoCom: Array.isArray(d.compartilhadoCom) ? d.compartilhadoCom : [],
  };
}
function aplicarDados(res) {
  despesas    = (res.despesas || []).map(normalizarDespesa);
  lixeira     = (res.lixeira || []).map(normalizarDespesa);
  recorrentes = Array.isArray(res.recorrentes) ? res.recorrentes : [];
  receitas    = Array.isArray(res.receitas) ? res.receitas.map(r => ({ ...r, data: normalizarData(r.data) })) : [];
  modelos     = Array.isArray(res.modelos) ? res.modelos : [];
  cartoes     = Array.isArray(res.cartoes) ? res.cartoes : [];
  historico   = Array.isArray(res.historico) ? res.historico : [];
  config      = { ...OBRIG_PADRAO, ...(res.config || {}), valor: true };
  donosCadastrados      = Array.isArray(res.config?.donos) ? res.config.donos : [];
  categoriasCadastradas = Array.isArray(res.config?.categorias) ? res.config.categorias : CATEGORIAS_PADRAO.slice();
  if (res.usuarios) usuarios = res.usuarios;
}
async function carregarDados() {
  aplicarDados(await apiPOST({ acao: "dados" }));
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
  $("login-dica").textContent   = primeiro ? "Primeiro acesso: este usuário será o administrador. A senha precisa ter ao menos 8 caracteres." : "";
  $("login-importar").hidden    = !primeiro;
  $("login-erro").textContent   = "";
  $("form-login").reset();
  $("login-usuario").focus();
}

async function entrar(usuario, token) {
  atual = usuario;
  if (token) localStorage.setItem(CHAVE_TOKEN, token);
  overlay(true, "Carregando dados…");
  try { await carregarDados(); }
  catch {
    overlay(false);
    localStorage.removeItem(CHAVE_TOKEN);
    atual = null;
    mostrarLogin(!planilhaTemUsuarios);
    $("login-erro").textContent = "Não foi possível carregar os dados. Faça login novamente.";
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
    await entrar(res.usuario, res.token);
  } catch (err) {
    overlay(false);
    $("login-erro").textContent = err.message || "Erro ao entrar.";
  }
});

on("btn-sair", "click", async () => {
  try { await apiPOST({ acao: "logout" }); } catch { /* sessão expira sozinha */ }
  localStorage.removeItem(CHAVE_TOKEN);
  localStorage.removeItem("fin_uid");
  atual = null;
  usuarios = [];
  mostrarLogin(!planilhaTemUsuarios);
});

// ==========================================================================
// URL do Apps Script (configurada neste navegador)
// ==========================================================================
function mostrarTelaUrl() {
  $("tela-carregando").hidden = true;
  $("tela-login").hidden = true;
  $("tela-app").hidden = true;
  $("tela-url").hidden = false;
  $("url-atual").value = SHEETS_URL;
  $("url-erro").textContent = "";
  $("btn-url-pular").hidden = !SHEETS_URL;
  $("url-atual").focus();
}
on("form-url", "submit", (e) => {
  e.preventDefault();
  const url = $("url-atual").value.trim();
  if (!urlSheetsValida(url)) {
    $("url-erro").textContent = "URL inválida. Cole a URL do Web App, terminada em /exec.";
    return;
  }
  localStorage.setItem(CHAVE_URL, url);
  localStorage.removeItem(CHAVE_TOKEN);
  localStorage.removeItem("fin_uid");
  location.reload();
});
on("btn-url-pular", "click", () => {
  $("tela-url").hidden = true;
  if (atual) $("tela-app").hidden = false;
  else mostrarLogin(!planilhaTemUsuarios);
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
  const bl = $("aba-lixeira-btn"); if (bl) bl.hidden = !pode("remover");
}
function trocarAba(nome) {
  if (nome === "config"   && !pode("admin"))    nome = primeiraAbaPermitida();
  if (nome === "lixeira"  && !pode("remover"))  nome = primeiraAbaPermitida();
  if (nome === "despesas" && !pode("despesas")) nome = primeiraAbaPermitida();
  if (nome === "pagas"    && !pode("pagas"))    nome = primeiraAbaPermitida();
  const lista = nome === "despesas" || nome === "pagas";
  $("aba-despesas").hidden = !lista;
  $("aba-estatisticas").hidden = nome !== "estatisticas";
  $("aba-receitas").hidden = nome !== "receitas";
  $("aba-historico").hidden = nome !== "historico";
  $("aba-lixeira").hidden  = nome !== "lixeira";
  $("aba-config").hidden   = nome !== "config";
  // Estatísticas: renderizar() atualiza total por dono, resumo mensal e
  // gráficos com os dados atuais (mesma base/filtro da lista de despesas).
  if (nome === "estatisticas") renderizar();
  if (nome === "lixeira") renderizarLixeira();
  if (nome === "receitas") { prepararFormularioReceita(); renderizarReceitas(); }
  if (nome === "historico") renderizarHistorico();
  document.querySelectorAll(".aba").forEach(b => b.classList.toggle("ativa", b.dataset.aba === nome));
  if (lista) {
    visao = nome;
    limparFiltros(); selecionadas.clear(); editandoId = null;
    categoriaManual = false;
    $("form-despesa").reset();
    limparDivisaoFormulario();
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
  Object.entries({ valor:"d-valor",dono:"d-dono",data:"d-data",pagamento:"d-pagamento",motivo:"d-motivo",notas:"d-notas",categoria:"d-categoria",vencimento:"d-vencimento" })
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
  const selCat = $("d-categoria");
  if (selCat) {
    const anteriorCat = selCat.value;
    selCat.replaceChildren(new Option("Sem categoria", ""));
    categoriasCadastradas.forEach(n => selCat.append(new Option(n, n)));
    if (categoriasCadastradas.includes(anteriorCat)) selCat.value = anteriorCat;
  }
  const selCartao = $("d-cartao");
  if (selCartao) {
    const anteriorCartao = selCartao.value;
    selCartao.replaceChildren(new Option("Sem cartão cadastrado", ""));
    cartoes.forEach(c => selCartao.append(new Option(`${c.nome} (fecha dia ${c.fechamento}, vence dia ${c.vencimento})`, c.id)));
    if (cartoes.some(c => c.id === anteriorCartao)) selCartao.value = anteriorCartao;
  }
  renderizarModelosRapidos();
  const painelExtrato = $("painel-extrato");
  if (painelExtrato) painelExtrato.hidden = !(visao === "despesas" && pode("adicionar"));
  const blocoRec = $("bloco-recorrente");
  if (blocoRec) blocoRec.hidden = editandoId !== null;
  const dat = $("d-data"); if (dat && !dat.value) dat.value = hojeISO();
  const err = $("despesa-erro"); if (err) err.textContent = "";

  const ed = editandoId !== null;
  const bs = $("btn-salvar"); if (bs) bs.textContent = ed ? "Salvar alterações" : "Adicionar despesa";
  const tn = $("t-nova"); if (tn) tn.textContent = ed ? "Editar despesa" : "Nova despesa";
  const bc = $("btn-cancelar-edicao"); if (bc) bc.hidden = !ed;
}
on("btn-cancelar-edicao", "click", () => { editandoId = null; categoriaManual = false; $("form-despesa").reset(); limparDivisaoFormulario(); $("bloco-parcelas").hidden = true; prepararFormulario(); });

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
    categoria: $("d-categoria")?.value || "",
    vencimento: $("d-vencimento")?.value || "",
    cartaoId: pag === "credito" ? ($("d-cartao")?.value || "") : "",
  };
  const divisao = lerDivisaoFormulario();
  if (divisao.erro) { $("despesa-erro").textContent = divisao.erro; return; }
  if (divisao.partes.length && parc > 1) {
    $("despesa-erro").textContent = "Divisão não funciona com parcelamento. Salve à vista ou sem divisão.";
    return;
  }
  dados.divisao = divisao.partes;

  if (!ed) {
    const duplicada = despesas.some(d =>
      d.valor === dados.valor && d.data === dados.data &&
      (d.motivo||"").toLowerCase() === dados.motivo.toLowerCase() &&
      d.dono.toLowerCase() === dados.dono.toLowerCase());
    if (duplicada && !confirm("Já existe uma despesa igual (mesmo valor, data, motivo e dono). Salvar mesmo assim?")) return;
  }

  overlay(true, ed ? "Salvando…" : parc > 1 ? `Salvando ${parc} parcelas…` : "Salvando…");
  try {
    let idParaComprovante = ed ? editandoId : null;
    if (ed) {
      await apiPOST({ acao: "despesa-editar", id: editandoId, ...dados });
    } else if (parc > 1) {
      const vp  = Math.round(valor/parc*100)/100;
      const ult = Math.round((valor - vp*(parc-1))*100)/100;
      const dts = gerarDatasParcelas(dados.data, parc);
      const vens = dados.vencimento ? gerarDatasParcelas(dados.vencimento, parc) : dts;
      const mot = dados.motivo || "Despesa";
      const resParc = await apiPOST({ acao: "despesa-adicionar-varias", despesas: dts.map((data, i) => ({
        ...dados, divisao: [], valor: i===parc-1?ult:vp, data, vencimento: vens[i],
        motivo: `${mot} (${i+1}/${parc})`,
      }))});
      idParaComprovante = resParc.ids?.[0] || null;
    } else {
      const resNova = await apiPOST({ acao: "despesa-adicionar", ...dados, recorrente: !!$("d-recorrente")?.checked });
      idParaComprovante = resNova.id || null;
    }
    const arquivoComp = $("d-comprovante")?.files?.[0];
    if (arquivoComp && idParaComprovante) {
      overlay(true, "Enviando comprovante…");
      await enviarComprovante(idParaComprovante, arquivoComp);
    }
    await carregarDados();
    editandoId = null;
    categoriaManual = false;
    e.target.reset();
    limparDivisaoFormulario();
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
    if ($("d-categoria")) {
      if (d.categoria && !categoriasCadastradas.includes(d.categoria)) {
        $("d-categoria").append(new Option(d.categoria, d.categoria));
      }
      $("d-categoria").value = d.categoria || "";
    }
    if ($("d-vencimento")) $("d-vencimento").value = d.vencimento || "";
    categoriaManual = !!d.categoria;
    $("bloco-parcelas").hidden = d.pagamento !== "credito";
    if ($("d-cartao")) $("d-cartao").value = d.cartaoId || "";
    carregarDivisaoFormulario(d.divisao || []);
    const compAtual = $("comprovante-atual");
    if (compAtual) {
      compAtual.hidden = !d.comprovanteUrl;
      compAtual.replaceChildren();
      if (d.comprovanteUrl) {
        const a = document.createElement("a");
        a.href = d.comprovanteUrl; a.target = "_blank"; a.rel = "noopener";
        a.textContent = `Comprovante atual: ${d.comprovanteNome || "abrir"}`;
        compAtual.append(a, document.createTextNode(" (enviar outro substitui)"));
      }
    }
    $("painel-nova").scrollIntoView({ behavior: "smooth", block: "start" });
    return;
  }
  const btnRm = e.target.closest("[data-remover]");
  if (btnRm && pode("remover")) {
    if (!confirm("Remover esta despesa?")) return;
    overlay(true, "Removendo…");
    try {
      const idRemovida = btnRm.dataset.remover;
      await apiPOST({ acao: "despesa-remover", id: idRemovida });
      selecionadas.delete(idRemovida);
      if (editandoId === idRemovida) { editandoId = null; prepararFormulario(); }
      await carregarDados(); renderizar();
      mostrarDesfazer([idRemovida], "Despesa movida para a lixeira.");
    } catch (err) { alert(err.message || "Erro ao remover."); }
    finally { overlay(false); }
    return;
  }
  const btnCo = e.target.closest("[data-compartilhar]");
  if (btnCo) {
    const d = despesas.find(x => x.id === btnCo.dataset.compartilhar);
    if (d) abrirModalCompartilhar(d);
    return;
  }
  const btnDiv = e.target.closest("[data-divisao]");
  if (btnDiv) {
    const d = despesas.find(x => x.id === btnDiv.dataset.divisao);
    if (d) abrirModalDivisao(d);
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
  if (!confirm(`Mover ${n} despesa${n===1?"":"s"} selecionada${n===1?"":"s"} para a lixeira?`)) return;
  const ids = [...selecionadas];
  overlay(true, "Movendo para a lixeira…");
  try {
    await apiPOST({ acao: "despesa-remover-varios", ids });
    selecionadas.clear();
    await carregarDados();
    renderizar();
    mostrarDesfazer(ids, n === 1 ? "Despesa movida para a lixeira." : `${n} despesas movidas para a lixeira.`);
  } catch (err) {
    alert("Erro ao apagar despesas: " + (err.message || "Tente novamente."));
  } finally {
    overlay(false);
  }
});

// Toast com desfazer (restaura da lixeira)
let _desfazerIds = [];
let _desfazerTimer = null;
function mostrarDesfazer(ids, texto) {
  _desfazerIds = ids;
  const toast = $("toast-desfazer");
  if (!toast) return;
  $("toast-texto").textContent = texto;
  toast.hidden = false;
  clearTimeout(_desfazerTimer);
  _desfazerTimer = setTimeout(() => { toast.hidden = true; _desfazerIds = []; }, 10000);
}
on("btn-desfazer", "click", async () => {
  if (!_desfazerIds.length) return;
  const ids = _desfazerIds;
  _desfazerIds = [];
  $("toast-desfazer").hidden = true;
  overlay(true, "Restaurando…");
  try {
    await apiPOST({ acao: "despesa-restaurar", ids });
    await carregarDados();
    renderizar();
    if (!$("aba-lixeira").hidden) renderizarLixeira();
  } catch (err) { alert(err.message || "Erro ao restaurar."); }
  finally { overlay(false); }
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
  ["f-dono","f-pagamento","f-categoria","f-motivo","f-de","f-ate"].forEach(id => { const el = $(id); if (el) el.value = ""; });
}
["f-dono","f-pagamento","f-categoria","f-motivo","f-de","f-ate"].forEach(id => on(id, "input", renderizar));
on("f-limpar", "click", () => { limparFiltros(); renderizar(); });

function despesasPermitidas() {
  if (pode("ver")) return despesas;
  const meuId   = atual.id;
  const meuNome = atual.usuario.toLowerCase();
  const verIds  = Array.isArray(atual.perm.verUsuarios) ? atual.perm.verUsuarios : [];
  return despesas.filter(d => {
    if (d.donoId && d.donoId === meuId) return true;
    if (d.dono.toLowerCase() === meuNome) return true;
    if (Array.isArray(d.compartilhadoCom) && d.compartilhadoCom.includes(meuId)) return true;
    if (verIds.length) {
      if (d.donoId && verIds.includes(d.donoId)) return true;
      const du = usuarios.find(u => u.usuario.toLowerCase() === d.dono.toLowerCase());
      if (du && verIds.includes(du.id)) return true;
    }
    return false;
  });
}
function despesasVisiveis() {
  const pagas = visao === "pagas";
  return despesasPermitidas().filter(d => !!d.pago === pagas);
}
function despesasFiltradas(base) {
  const dono   = $("f-dono")?.value || "";
  const pag    = $("f-pagamento")?.value || "";
  const cat    = $("f-categoria")?.value || "";
  const motivo = ($("f-motivo")?.value || "").trim().toLowerCase();
  const de     = $("f-de")?.value || "";
  const ate    = $("f-ate")?.value || "";
  return base.filter(d =>
    (!dono   || d.dono === dono) &&
    (!pag    || d.pagamento === pag) &&
    (!cat    || (d.categoria||"") === cat) &&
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
    const tdVenc = td(formatarData(d.vencimento), "data", "Vencimento");
    if (!d.pago && d.vencimento) {
      const hoje = hojeISO();
      const selo = document.createElement("span");
      if (d.vencimento < hoje) { selo.className = "badge-vencida"; selo.textContent = "vencida"; tdVenc.append(selo); }
      else if (d.vencimento <= somarDiasISO(hoje, 7)) { selo.className = "badge-vencendo"; selo.textContent = d.vencimento === hoje ? "hoje" : "em breve"; tdVenc.append(selo); }
    }
    tr.append(
      td(formatarData(d.data), "data", "Data"),
      td(d.dono, "", "Dono"),
      td(d.categoria||"—", "", "Categoria"),
      td(d.motivo||"—", "", "Motivo"),
      tdVenc,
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
    if (d.comprovanteUrl) {
      const a = document.createElement("a");
      a.href = d.comprovanteUrl; a.target = "_blank"; a.rel = "noopener";
      a.className = "btn-comprovante"; a.textContent = "Comprovante";
      ac.append(a);
    }
    if (d.divisao?.length) {
      const pagasDiv = d.divisao.filter(x => x.pago).length;
      const b = document.createElement("button"); b.type="button"; b.className="btn-compartilhar";
      b.textContent = `Divisão ${pagasDiv}/${d.divisao.length}`;
      b.dataset.divisao = d.id;
      ac.append(b);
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
function somarDiasISO(iso, dias) {
  const [a, m, d] = iso.split("-").map(Number);
  const dt = new Date(Date.UTC(a, m - 1, d + dias));
  return dt.toISOString().slice(0, 10);
}
function atualizarFiltroCategorias() {
  const sel = $("f-categoria"); if (!sel) return;
  const antes = sel.value;
  const todas = [...new Set([...categoriasCadastradas, ...despesas.map(d => d.categoria).filter(Boolean)])]
    .sort((a, b) => a.localeCompare(b, "pt-BR"));
  sel.replaceChildren(new Option("Todas", ""));
  todas.forEach(n => sel.append(new Option(n, n)));
  sel.value = todas.includes(antes) ? antes : "";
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
  atualizarFiltroCategorias();
  const lista = despesasFiltradas(base);
  ultimaLista = lista;
  const ids   = new Set(lista.map(d=>d.id));
  [...selecionadas].forEach(id => { if (!ids.has(id)) selecionadas.delete(id); });
  renderizarResumo(lista, base.length);
  renderizarTabela(lista);
  atualizarBarraSelecao();
  renderizarResumoMensal();
  renderizarRecorrentes();
}

// ==========================================================================
// RESUMO MENSAL / FATURA / VENCIMENTOS
// ==========================================================================
function mesDe(iso) { return (iso || "").slice(0, 7); }
function somarMesesFront(mes, n) {
  const [a, m] = mes.split("-").map(Number);
  const total = a * 12 + (m - 1) + n;
  return `${Math.floor(total / 12)}-${String((total % 12) + 1).padStart(2, "0")}`;
}
function faturaDe(d) {
  const cartao = d.cartaoId ? cartoes.find(c => c.id === d.cartaoId) : null;
  if (cartao && d.data) {
    // Compra depois do fechamento entra na fatura do mês seguinte.
    const dia = parseInt(d.data.slice(8, 10), 10);
    return dia <= cartao.fechamento ? mesDe(d.data) : somarMesesFront(mesDe(d.data), 1);
  }
  return mesDe(d.vencimento || d.data);
}
function vencimentoFatura(mesFatura, cartao) {
  // Vencimento depois do fechamento cai no mesmo mês da fatura;
  // vencimento antes do fechamento cai no mês seguinte.
  const mesVenc = cartao.vencimento > cartao.fechamento ? mesFatura : somarMesesFront(mesFatura, 1);
  const [a, m] = mesVenc.split("-").map(Number);
  const dia = Math.min(cartao.vencimento, new Date(a, m, 0).getDate());
  return `${mesVenc}-${String(dia).padStart(2, "0")}`;
}
function renderizarResumoMensal() {
  const caixa = $("mes-atual-rotulo"); if (!caixa || !atual) return;
  if (!mesResumo) mesResumo = mesDe(hojeISO());
  const [ano, mes] = mesResumo.split("-").map(Number);
  caixa.textContent = new Date(ano, mes - 1, 1)
    .toLocaleDateString("pt-BR", { month: "long", year: "numeric" });
  const permitidas = despesasPermitidas();
  const doMes = permitidas.filter(d => mesDe(d.data) === mesResumo);
  const total = doMes.reduce((s, d) => s + d.valor, 0);
  const mesAnterior = somarMesesFront(mesResumo, -1);
  const totalAnterior = permitidas
    .filter(d => mesDe(d.data) === mesAnterior)
    .reduce((s, d) => s + d.valor, 0);
  $("mensal-total").textContent = moeda.format(total);
  $("mensal-variacao").textContent = totalAnterior > 0
    ? `${total >= totalAnterior ? "▲" : "▼"} ${Math.abs(Math.round((total / totalAnterior - 1) * 100))}% vs. mês anterior`
    : "sem dados do mês anterior";
  const fatura = permitidas
    .filter(d => d.pagamento === "credito" && !d.pago && faturaDe(d) === mesResumo)
    .reduce((s, d) => s + d.valor, 0);
  $("mensal-fatura").textContent = moeda.format(fatura);
  // Faturas agrupadas por cartão (ciclo de fechamento/vencimento)
  const porCartao = {};
  permitidas.filter(d => d.pagamento === "credito" && !d.pago && faturaDe(d) === mesResumo)
    .forEach(d => {
      const cartao = d.cartaoId ? cartoes.find(c => c.id === d.cartaoId) : null;
      const chave = cartao ? cartao.nome : "Crédito sem cartão";
      if (!porCartao[chave]) porCartao[chave] = { total: 0, cartao };
      porCartao[chave].total += d.valor;
    });
  $("lista-faturas").replaceChildren(...Object.entries(porCartao)
    .sort((a, b) => b[1].total - a[1].total)
    .map(([nome, info]) => {
      const li = document.createElement("li"); li.className = "dono-linha";
      const nm = document.createElement("span"); nm.className = "dono-nome";
      nm.textContent = info.cartao
        ? `Fatura ${nome} (fecha dia ${info.cartao.fechamento}, vence ${formatarData(vencimentoFatura(mesResumo, info.cartao))})`
        : nome;
      nm.title = nm.textContent;
      const vl = document.createElement("span"); vl.className = "dono-valor"; vl.textContent = moeda.format(info.total);
      li.append(nm, vl); return li;
    }));
  // Receitas, saldo e previsão
  const receitasMes = receitas.filter(r => mesDe(r.data) === mesResumo);
  const totalReceitas = receitasMes.reduce((s, r) => s + r.valor, 0);
  $("mensal-receitas").textContent = moeda.format(totalReceitas);
  $("mensal-receitas-info").textContent = receitasMes.length ? `${receitasMes.length} receita(s)` : "nenhuma receita no mês";
  const saldo = totalReceitas - total;
  const elSaldo = $("mensal-saldo");
  elSaldo.textContent = moeda.format(saldo);
  elSaldo.classList.toggle("saldo-negativo", saldo < 0);
  const hojeMes = mesDe(hojeISO());
  if (mesResumo === hojeMes) {
    const diaHoje = parseInt(hojeISO().slice(8, 10), 10);
    const [aP, mP] = mesResumo.split("-").map(Number);
    const diasMes = new Date(aP, mP, 0).getDate();
    const projecaoDespesas = diaHoje > 0 ? total / diaHoje * diasMes : total;
    const previsao = totalReceitas - projecaoDespesas;
    const elPrev = $("mensal-previsao");
    elPrev.textContent = moeda.format(previsao);
    elPrev.classList.toggle("saldo-negativo", previsao < 0);
    $("mensal-previsao-info").textContent = `despesas projetadas: ${moeda.format(projecaoDespesas)}`;
  } else {
    $("mensal-previsao").textContent = moeda.format(saldo);
    $("mensal-previsao-info").textContent = mesResumo < hojeMes ? "mês fechado" : "mês futuro";
  }
  const hoje = hojeISO();
  const em7 = somarDiasISO(hoje, 7);
  const vencendo = permitidas.filter(d => !d.pago && d.vencimento && d.vencimento >= hoje && d.vencimento <= em7);
  const vencidas = permitidas.filter(d => !d.pago && d.vencimento && d.vencimento < hoje);
  $("mensal-vencendo").textContent = moeda.format(vencendo.reduce((s, d) => s + d.valor, 0));
  $("mensal-vencendo-info").textContent = vencendo.length ? `${vencendo.length} despesa(s)` : "nada vencendo";
  $("mensal-vencidas").textContent = moeda.format(vencidas.reduce((s, d) => s + d.valor, 0));
  $("mensal-vencidas-info").textContent = vencidas.length ? `${vencidas.length} despesa(s) em atraso` : "nenhuma em atraso";
  const porCategoria = {};
  doMes.forEach(d => { const c = d.categoria || "Sem categoria"; porCategoria[c] = (porCategoria[c] || 0) + d.valor; });
  const linhas = Object.entries(porCategoria).sort((a, b) => b[1] - a[1]);
  const maior = linhas[0]?.[1] || 0;
  const orcamentos = config.orcamentos || {};
  // Categorias com orçamento aparecem mesmo sem gasto no mês.
  Object.keys(orcamentos).forEach(cat => {
    if (!linhas.some(([c]) => c === cat)) linhas.push([cat, 0]);
  });
  $("lista-categorias").replaceChildren(...linhas.map(([categoria, soma]) => {
    const limite = parseFloat(orcamentos[categoria]) || 0;
    const li = document.createElement("li"); li.className = "dono-linha";
    const nm = document.createElement("span"); nm.className = "dono-nome"; nm.textContent = categoria; nm.title = categoria;
    const br = document.createElement("div"); br.className = "barra";
    const sp = document.createElement("span");
    if (limite > 0) {
      const pct = soma / limite * 100;
      sp.style.width = Math.min(pct, 100) + "%";
      if (pct >= 100) sp.className = "barra-estourada";
      else if (pct >= 80) sp.className = "barra-alerta";
    } else {
      sp.style.width = (maior ? soma / maior * 100 : 0) + "%";
    }
    br.append(sp);
    const vl = document.createElement("span"); vl.className = "dono-valor";
    vl.textContent = limite > 0
      ? `${moeda.format(soma)} de ${moeda.format(limite)} (${Math.round(soma / limite * 100)}%)`
      : moeda.format(soma);
    if (limite > 0 && soma >= limite) vl.classList.add("saldo-negativo");
    li.append(nm, br, vl); return li;
  }));
  renderizarGraficos(permitidas, porCategoria, total);
}
on("mes-anterior", "click", () => { mesResumo = somarMesesFront(mesResumo || mesDe(hojeISO()), -1); renderizarResumoMensal(); });
on("mes-seguinte", "click", () => { mesResumo = somarMesesFront(mesResumo || mesDe(hojeISO()), 1); renderizarResumoMensal(); });

// ==========================================================================
// RECORRENTES E LIXEIRA
// ==========================================================================
function renderizarRecorrentes() {
  const secao = $("secao-recorrentes"); if (!secao) return;
  secao.hidden = recorrentes.length === 0;
  if (!recorrentes.length) return;
  $("lista-recorrentes").replaceChildren(...recorrentes.map(r => {
    const li = document.createElement("li"); li.className = "recorrente-item";
    const info = document.createElement("span"); info.className = "recorrente-info";
    info.textContent = `${r.motivo || "Despesa"} · ${moeda.format(r.valor)} · dia ${r.diaVencimento}${r.ativa ? "" : " (pausada)"}`;
    const btnPausar = document.createElement("button");
    btnPausar.type = "button"; btnPausar.className = "btn-editar";
    btnPausar.textContent = r.ativa ? "Pausar" : "Ativar";
    btnPausar.dataset.recorrenteAlternar = r.id;
    btnPausar.dataset.ativa = r.ativa ? "0" : "1";
    const btnExcluir = document.createElement("button");
    btnExcluir.type = "button"; btnExcluir.className = "btn-remover";
    btnExcluir.textContent = "Excluir";
    btnExcluir.dataset.recorrenteRemover = r.id;
    li.append(info, btnPausar, btnExcluir);
    return li;
  }));
}
on("lista-recorrentes", "click", async (e) => {
  const btnAlt = e.target.closest("[data-recorrente-alternar]");
  const btnRem = e.target.closest("[data-recorrente-remover]");
  try {
    if (btnAlt) {
      overlay(true, "Salvando…");
      await apiPOST({ acao: "recorrente-alternar", id: btnAlt.dataset.recorrenteAlternar, ativa: btnAlt.dataset.ativa === "1" });
    } else if (btnRem) {
      if (!confirm("Excluir esta despesa recorrente? As despesas já geradas continuam.")) return;
      overlay(true, "Excluindo…");
      await apiPOST({ acao: "recorrente-remover", id: btnRem.dataset.recorrenteRemover });
    } else return;
    await carregarDados();
    renderizar();
  } catch (err) { alert(err.message || "Erro."); }
  finally { overlay(false); }
});

function renderizarLixeira() {
  const lista = $("lista-lixeira"); if (!lista) return;
  const ordenadas = [...lixeira].sort((a, b) => (b.excluidaEm || "").localeCompare(a.excluidaEm || ""));
  $("lixeira-vazia").hidden = ordenadas.length > 0;
  lista.replaceChildren(...ordenadas.map(d => {
    const li = document.createElement("li"); li.className = "lixeira-item";
    const info = document.createElement("span"); info.className = "lixeira-info";
    const dias = d.excluidaEm
      ? Math.max(0, 30 - Math.floor((Date.now() - new Date(d.excluidaEm).getTime()) / 86400000))
      : 30;
    info.textContent = `${d.motivo || "Despesa"} · ${moeda.format(d.valor)} · ${d.dono} · apaga de vez em ${dias} dia(s)`;
    const btnRestaurar = document.createElement("button");
    btnRestaurar.type = "button"; btnRestaurar.className = "btn-editar";
    btnRestaurar.textContent = "Restaurar";
    btnRestaurar.dataset.restaurar = d.id;
    const btnExcluir = document.createElement("button");
    btnExcluir.type = "button"; btnExcluir.className = "btn-remover";
    btnExcluir.textContent = "Excluir de vez";
    btnExcluir.dataset.excluirDefinitivo = d.id;
    li.append(info, btnRestaurar, btnExcluir);
    return li;
  }));
}
on("lista-lixeira", "click", async (e) => {
  const btnRes = e.target.closest("[data-restaurar]");
  const btnExc = e.target.closest("[data-excluir-definitivo]");
  try {
    if (btnRes) {
      overlay(true, "Restaurando…");
      await apiPOST({ acao: "despesa-restaurar", ids: [btnRes.dataset.restaurar] });
    } else if (btnExc) {
      if (!confirm("Excluir de vez? Não dá para desfazer.")) return;
      overlay(true, "Excluindo…");
      await apiPOST({ acao: "despesa-excluir-definitivo", id: btnExc.dataset.excluirDefinitivo });
    } else return;
    await carregarDados();
    renderizar();
    renderizarLixeira();
  } catch (err) { alert(err.message || "Erro."); }
  finally { overlay(false); }
});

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
  $("modal-cancelar")?.focus();
}
function fecharModal() {
  const m = $("modal-compartilhar"); if (m) m.hidden = true;
  _modalDespesaId = null; _modalSelecionados = new Set();
}
on("modal-cancelar",    "click", fecharModal);
document.addEventListener("keydown", (e) => {
  if (e.key !== "Escape") return;
  if (!$("modal-compartilhar").hidden) fecharModal();
  if (!$("modal-permissoes").hidden) fecharModalPermissoes();
  if (!$("modal-divisao").hidden) fecharModalDivisao();
});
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
        const res = await apiPOST({ acao:"config-salvar", config });
        config = { ...OBRIG_PADRAO, ...res.config, valor:true };
        donosCadastrados = Array.isArray(res.config?.donos) ? res.config.donos : donosCadastrados;
      } catch { cb.checked = !cb.checked; config[campo] = cb.checked; }
      prepararFormulario();
    });
    lbl.append(cb, document.createTextNode(rotulo+(campo==="valor"?" (sempre obrigatório)":"")));
    return lbl;
  }));

  // Donos e categorias cadastrados
  renderizarListaDonos();
  renderizarListaCategorias();
  renderizarConfigNovas();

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
    li.title = eu ? "Você" : "Editar usuário";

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
      const btnEd = document.createElement("button");
      btnEd.type = "button"; btnEd.className = "btn-editar"; btnEd.textContent = "Editar";
      btnEd.addEventListener("click", (e) => { e.stopPropagation(); abrirModalPermissoes(u); });
      acoes.append(btnEd);
      const btnExc = document.createElement("button");
      btnExc.type = "button"; btnExc.className = "btn-remover"; btnExc.textContent = "Excluir";
      btnExc.addEventListener("click", async (e) => {
        e.stopPropagation();
        if (!confirm(`Excluir o usuário "${u.usuario}"?`)) return;
        overlay(true,"Excluindo usuário…");
        try {
          await apiPOST({ acao:"usuario-remover", id:u.id });
          const res = await apiPOST({ acao:"dados" });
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
  $("modal-perm-novo-nome")?.focus();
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
  config.categorias = categoriasCadastradas;
  const res = await apiPOST({ acao:"config-salvar", config });
  config = { ...OBRIG_PADRAO, ...res.config, valor:true };
  donosCadastrados = Array.isArray(res.config?.donos) ? res.config.donos : donosCadastrados;
  categoriasCadastradas = Array.isArray(res.config?.categorias) ? res.config.categorias : categoriasCadastradas;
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
async function salvarCategorias() {
  config.categorias = categoriasCadastradas;
  config.donos = donosCadastrados;
  const res = await apiPOST({ acao:"config-salvar", config });
  config = { ...OBRIG_PADRAO, ...res.config, valor:true };
  categoriasCadastradas = Array.isArray(res.config?.categorias) ? res.config.categorias : categoriasCadastradas;
  donosCadastrados = Array.isArray(res.config?.donos) ? res.config.donos : donosCadastrados;
  prepararFormulario(); renderizarListaCategorias();
}
function renderizarListaCategorias() {
  const lst = $("lista-categorias-config"); if (!lst) return;
  if (!categoriasCadastradas.length) {
    lst.replaceChildren(Object.assign(document.createElement("p"),{className:"dica",textContent:"Nenhuma categoria cadastrada ainda."}));
    return;
  }
  lst.replaceChildren(...categoriasCadastradas.map(nome => {
    const li = document.createElement("li"); li.className="dono-config-item";
    const sp = document.createElement("span"); sp.textContent=nome;
    const bt = document.createElement("button"); bt.type="button"; bt.className="btn-remover-dono"; bt.title=`Remover ${nome}`; bt.textContent="✕";
    bt.addEventListener("click", async () => {
      if (!confirm(`Remover "${nome}" da lista? As despesas com essa categoria continuam como estão.`)) return;
      overlay(true,"Removendo categoria…");
      try { categoriasCadastradas=categoriasCadastradas.filter(c=>c!==nome); await salvarCategorias(); }
      catch (err) { alert(err.message||"Erro ao remover categoria."); }
      finally { overlay(false); }
    });
    li.append(sp,bt); return li;
  }));
}
on("form-categoria","submit", async e => {
  e.preventDefault();
  const nome = $("nova-categoria")?.value.trim(); if (!nome) return;
  const err  = $("categoria-erro"); if (err) err.textContent="";
  if (categoriasCadastradas.some(c=>c.toLowerCase()===nome.toLowerCase())) {
    if (err) err.textContent="Já existe uma categoria com esse nome."; return;
  }
  overlay(true,"Salvando categoria…");
  try {
    categoriasCadastradas=[...categoriasCadastradas,nome].sort((a,b)=>a.localeCompare(b,"pt-BR"));
    await salvarCategorias();
    if ($("nova-categoria")) $("nova-categoria").value="";
  } catch (er) {
    categoriasCadastradas=categoriasCadastradas.filter(c=>c!==nome);
    if (err) err.textContent="Erro ao salvar: "+(er.message||"Tente novamente.");
  } finally { overlay(false); }
});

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
    const res = await apiPOST({ acao:"dados" });
    if (res.usuarios) usuarios=res.usuarios;
    e.target.reset();
    const ui = $("u-adicionar"); if (ui) ui.checked=true;
    renderizarConfig();
  } catch (er) { if (err) err.textContent=er.message||"Erro ao criar usuário."; }
  finally { overlay(false); }
});

// Alterar URL nas configurações
on("btn-alterar-url","click", mostrarTelaUrl);

// ==========================================================================
// GRÁFICOS (SVG próprio, sem biblioteca externa)
// ==========================================================================
function renderizarGraficos(permitidas, porCategoria, totalMes) {
  const caixaMeses = $("grafico-meses");
  if (caixaMeses) {
    const meses = Array.from({ length: 6 }, (_, i) => somarMesesFront(mesResumo, i - 5));
    const dados = meses.map(mes => ({
      mes,
      despesas: permitidas.filter(d => mesDe(d.data) === mes).reduce((s, d) => s + d.valor, 0),
      receitas: receitas.filter(r => mesDe(r.data) === mes).reduce((s, r) => s + r.valor, 0),
    }));
    const maximo = Math.max(1, ...dados.flatMap(d => [d.despesas, d.receitas]));
    const largura = 360, altura = 170, base = 140, topo = 18;
    const grupoLargura = largura / 6;
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.setAttribute("viewBox", `0 0 ${largura} ${altura}`);
    svg.setAttribute("class", "grafico-svg");
    svg.setAttribute("role", "img");
    svg.setAttribute("aria-label", "Gráfico de despesas e receitas dos últimos 6 meses");
    const el = (tag, attrs, texto) => {
      const n = document.createElementNS("http://www.w3.org/2000/svg", tag);
      Object.entries(attrs).forEach(([k, v]) => n.setAttribute(k, v));
      if (texto) n.textContent = texto;
      return n;
    };
    svg.append(el("line", { x1: 0, y1: base, x2: largura, y2: base, class: "grafico-eixo" }));
    dados.forEach((d, i) => {
      const xGrupo = i * grupoLargura;
      const altD = (d.despesas / maximo) * (base - topo);
      const altR = (d.receitas / maximo) * (base - topo);
      const barraD = el("rect", { x: xGrupo + 8, y: base - altD, width: 16, height: altD, class: "grafico-barra-despesa", rx: 3 });
      const titD = el("title", {}, `${d.mes} despesas: ${moeda.format(d.despesas)}`);
      barraD.append(titD);
      const barraR = el("rect", { x: xGrupo + 27, y: base - altR, width: 16, height: altR, class: "grafico-barra-receita", rx: 3 });
      barraR.append(el("title", {}, `${d.mes} receitas: ${moeda.format(d.receitas)}`));
      const [a, m] = d.mes.split("-").map(Number);
      const rotulo = new Date(a, m - 1, 1).toLocaleDateString("pt-BR", { month: "short" }).replace(".", "");
      svg.append(barraD, barraR, el("text", { x: xGrupo + grupoLargura / 2, y: base + 18, class: "grafico-rotulo", "text-anchor": "middle" }, rotulo));
    });
    caixaMeses.replaceChildren(svg);
  }
  const caixaCats = $("grafico-categorias");
  if (caixaCats) {
    const linhas = Object.entries(porCategoria).sort((a, b) => b[1] - a[1]);
    if (!linhas.length || totalMes <= 0) {
      caixaCats.replaceChildren(Object.assign(document.createElement("p"), { className: "dica", textContent: "Sem despesas neste mês." }));
    } else {
      caixaCats.replaceChildren(...linhas.map(([categoria, soma]) => {
        const pct = soma / totalMes * 100;
        const linha = document.createElement("div"); linha.className = "grafico-cat-linha";
        const nm = document.createElement("span"); nm.className = "dono-nome"; nm.textContent = categoria; nm.title = categoria;
        const br = document.createElement("div"); br.className = "barra";
        const sp = document.createElement("span"); sp.style.width = pct + "%"; br.append(sp);
        const vl = document.createElement("span"); vl.className = "dono-valor";
        vl.textContent = `${moeda.format(soma)} (${Math.round(pct)}%)`;
        linha.append(nm, br, vl);
        return linha;
      }));
    }
  }
}

// ==========================================================================
// RECEITAS
// ==========================================================================
function prepararFormularioReceita() {
  const sel = $("r-dono");
  if (sel) {
    const anterior = sel.value;
    sel.replaceChildren(new Option("Selecione o dono", ""));
    donosCadastrados.forEach(n => sel.append(new Option(n, n)));
    if (!pode("ver")) { sel.value = atual.usuario; sel.disabled = true; }
    else { sel.disabled = false; if (donosCadastrados.includes(anterior)) sel.value = anterior; }
  }
  const selCat = $("r-categoria");
  if (selCat) {
    const anterior = selCat.value;
    selCat.replaceChildren(new Option("Sem categoria", ""));
    categoriasCadastradas.forEach(n => selCat.append(new Option(n, n)));
    if (categoriasCadastradas.includes(anterior)) selCat.value = anterior;
  }
  const dat = $("r-data"); if (dat && !dat.value) dat.value = hojeISO();
  const ed = editandoReceitaId !== null;
  $("btn-salvar-receita").textContent = ed ? "Salvar alterações" : "Adicionar receita";
  $("t-nova-receita").textContent = ed ? "Editar receita" : "Nova receita";
  $("btn-cancelar-receita").hidden = !ed;
}
function renderizarReceitas() {
  const corpo = $("corpo-receitas"); if (!corpo) return;
  const ordenadas = [...receitas].sort((a, b) => (b.data || "").localeCompare(a.data || ""));
  $("receitas-vazio").hidden = ordenadas.length > 0;
  const totalMesAtual = receitas.filter(r => mesDe(r.data) === mesDe(hojeISO()))
    .reduce((s, r) => s + r.valor, 0);
  $("receitas-total").textContent = `Receitas deste mês: ${moeda.format(totalMesAtual)}`;
  corpo.replaceChildren(...ordenadas.map(r => {
    const tr = document.createElement("tr");
    tr.append(
      td(formatarData(r.data), "data", "Data"),
      td(r.dono, "", "Dono"),
      td(r.categoria || "—", "", "Categoria"),
      td(r.descricao || "—", "", "Descrição"),
      td(moeda.format(r.valor), "num", "Valor"),
    );
    const ac = document.createElement("td"); ac.className = "acoes-linha";
    if (pode("editar")) {
      const b = document.createElement("button"); b.type = "button"; b.className = "btn-editar";
      b.textContent = "Editar"; b.dataset.editarReceita = r.id; ac.append(b);
    }
    if (pode("remover")) {
      const b = document.createElement("button"); b.type = "button"; b.className = "btn-remover";
      b.textContent = "Remover"; b.dataset.removerReceita = r.id; ac.append(b);
    }
    tr.append(ac);
    return tr;
  }));
}
on("form-receita", "submit", async (e) => {
  e.preventDefault();
  const ed = editandoReceitaId !== null;
  if (ed ? !pode("editar") : !pode("adicionar")) return;
  const valor = parseFloat($("r-valor").value);
  if (!(valor > 0)) { $("receita-erro").textContent = "Informe um valor maior que zero."; return; }
  const dados = {
    valor: Math.round(valor * 100) / 100,
    dono: pode("ver") ? $("r-dono").value.trim() : atual.usuario,
    data: $("r-data").value,
    descricao: $("r-descricao").value.trim(),
    categoria: $("r-categoria").value || "",
  };
  overlay(true, "Salvando receita…");
  try {
    if (ed) await apiPOST({ acao: "receita-editar", id: editandoReceitaId, ...dados });
    else await apiPOST({ acao: "receita-adicionar", ...dados });
    await carregarDados();
    editandoReceitaId = null;
    e.target.reset();
    prepararFormularioReceita();
    renderizarReceitas();
    renderizarResumoMensal();
  } catch (err) {
    $("receita-erro").textContent = err.message || "Erro ao salvar receita.";
  } finally { overlay(false); }
});
on("btn-cancelar-receita", "click", () => {
  editandoReceitaId = null;
  $("form-receita").reset();
  prepararFormularioReceita();
});
on("corpo-receitas", "click", async (e) => {
  const btnEd = e.target.closest("[data-editar-receita]");
  if (btnEd) {
    const r = receitas.find(x => x.id === btnEd.dataset.editarReceita);
    if (!r) return;
    editandoReceitaId = r.id;
    prepararFormularioReceita();
    $("r-valor").value = r.valor;
    $("r-dono").value = r.dono;
    $("r-data").value = r.data || "";
    $("r-descricao").value = r.descricao || "";
    if (r.categoria && !categoriasCadastradas.includes(r.categoria)) {
      $("r-categoria").append(new Option(r.categoria, r.categoria));
    }
    $("r-categoria").value = r.categoria || "";
    return;
  }
  const btnRm = e.target.closest("[data-remover-receita]");
  if (btnRm && pode("remover")) {
    if (!confirm("Remover esta receita?")) return;
    overlay(true, "Removendo…");
    try {
      await apiPOST({ acao: "receita-remover", id: btnRm.dataset.removerReceita });
      await carregarDados();
      renderizarReceitas();
      renderizarResumoMensal();
    } catch (err) { alert(err.message || "Erro ao remover."); }
    finally { overlay(false); }
  }
});

// ==========================================================================
// HISTÓRICO
// ==========================================================================
function renderizarHistorico() {
  const lista = $("lista-historico"); if (!lista) return;
  $("historico-vazio").hidden = historico.length > 0;
  lista.replaceChildren(...historico.map(h => {
    const li = document.createElement("li"); li.className = "historico-item";
    const quando = h.quando ? new Date(h.quando) : null;
    const quandoTxt = quando && !isNaN(quando)
      ? quando.toLocaleString("pt-BR", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" })
      : "";
    const info = document.createElement("span");
    info.textContent = `${h.usuario || "Alguém"} — ${h.resumo}`;
    const meta = document.createElement("span"); meta.className = "dica"; meta.textContent = quandoTxt;
    li.append(info, meta);
    return li;
  }));
}

// ==========================================================================
// MODELOS RÁPIDOS + AUTO-CATEGORIZAÇÃO
// ==========================================================================
function renderizarModelosRapidos() {
  const bloco = $("bloco-modelos");
  const lista = $("lista-modelos");
  if (!bloco || !lista) return;
  bloco.hidden = modelos.length === 0 || editandoId !== null;
  lista.replaceChildren(...modelos.map(m => {
    const b = document.createElement("button");
    b.type = "button"; b.className = "modelo-chip"; b.textContent = m.nome;
    b.dataset.modelo = m.id;
    return b;
  }));
}
on("lista-modelos", "click", (e) => {
  const btn = e.target.closest("[data-modelo]");
  if (!btn) return;
  const m = modelos.find(x => x.id === btn.dataset.modelo);
  if (!m) return;
  if (m.valor) $("d-valor").value = m.valor;
  if (m.dono && pode("ver") && donosCadastrados.includes(m.dono)) $("d-dono").value = m.dono;
  if (m.pagamento) {
    $("d-pagamento").value = m.pagamento;
    $("bloco-parcelas").hidden = m.pagamento !== "credito";
  }
  if (m.categoria && categoriasCadastradas.includes(m.categoria)) {
    $("d-categoria").value = m.categoria;
    categoriaManual = true;
  }
  $("d-motivo").value = m.motivo || m.nome;
  $("d-notas").value = m.notas || "";
  if (!$("d-data").value) $("d-data").value = hojeISO();
  $("d-valor").focus();
});
on("btn-salvar-modelo", "click", async () => {
  const nome = prompt("Nome do modelo rápido (ex.: Mercado):", $("d-motivo").value.trim());
  if (!nome || !nome.trim()) return;
  overlay(true, "Salvando modelo…");
  try {
    await apiPOST({
      acao: "modelo-criar", nome: nome.trim(),
      valor: parseFloat($("d-valor").value) || 0,
      dono: pode("ver") ? $("d-dono").value : atual.usuario,
      categoria: $("d-categoria").value || "",
      pagamento: $("d-pagamento").value || "",
      motivo: $("d-motivo").value.trim(),
      notas: $("d-notas").value.trim(),
    });
    await carregarDados();
    renderizarModelosRapidos();
  } catch (err) { alert(err.message || "Erro ao salvar modelo."); }
  finally { overlay(false); }
});

function normalizarComparacao(v) {
  return String(v || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
}
function categoriaSugerida(motivo) {
  const textoMotivo = normalizarComparacao(motivo);
  if (!textoMotivo) return "";
  const regra = (config.regras || []).find(r =>
    r.palavra && textoMotivo.includes(normalizarComparacao(r.palavra)) &&
    categoriasCadastradas.includes(r.categoria));
  return regra ? regra.categoria : "";
}
on("d-motivo", "input", () => {
  if (categoriaManual) return;
  const sugerida = categoriaSugerida($("d-motivo").value);
  if (sugerida) $("d-categoria").value = sugerida;
});
on("d-categoria", "change", () => { categoriaManual = true; });

// ==========================================================================
// DIVISÃO DA DESPESA (formulário + modal de acompanhamento)
// ==========================================================================
function linhaDivisaoFormulario(parte) {
  parte = parte || { nome: "", valor: "", pago: false };
  const linha = document.createElement("div"); linha.className = "divisao-linha";
  const nome = document.createElement("input");
  nome.type = "text"; nome.placeholder = "Nome"; nome.className = "divisao-nome";
  nome.value = parte.nome || ""; nome.maxLength = 80;
  const valor = document.createElement("input");
  valor.type = "number"; valor.step = "0.01"; valor.min = "0.01"; valor.inputMode = "decimal";
  valor.placeholder = "Valor"; valor.className = "divisao-valor";
  valor.value = parte.valor || "";
  const pagoLbl = document.createElement("label"); pagoLbl.className = "divisao-pago";
  const pago = document.createElement("input");
  pago.type = "checkbox"; pago.className = "divisao-pago-check"; pago.checked = !!parte.pago;
  pagoLbl.append(pago, document.createTextNode("pagou"));
  const remover = document.createElement("button");
  remover.type = "button"; remover.className = "btn-remover-dono"; remover.textContent = "✕";
  remover.title = "Remover pessoa";
  remover.addEventListener("click", () => { linha.remove(); atualizarInfoDivisao(); });
  nome.addEventListener("input", atualizarInfoDivisao);
  valor.addEventListener("input", atualizarInfoDivisao);
  linha.append(nome, valor, pagoLbl, remover);
  return linha;
}
function atualizarInfoDivisao() {
  const info = $("divisao-info"); if (!info) return;
  const partes = [...document.querySelectorAll("#lista-divisao .divisao-linha")];
  const soma = partes.reduce((s, l) => s + (parseFloat(l.querySelector(".divisao-valor").value) || 0), 0);
  const total = parseFloat($("d-valor").value) || 0;
  info.textContent = partes.length
    ? `Soma da divisão: ${moeda.format(soma)} de ${moeda.format(total)}${Math.abs(soma - total) <= 0.01 ? " ✓" : " (precisa fechar o total)"}`
    : "";
}
function limparDivisaoFormulario() {
  const chk = $("d-dividir"); if (chk) chk.checked = false;
  const bloco = $("bloco-divisao"); if (bloco) bloco.hidden = true;
  const lista = $("lista-divisao"); if (lista) lista.replaceChildren();
  const info = $("divisao-info"); if (info) info.textContent = "";
  const comp = $("comprovante-atual"); if (comp) comp.hidden = true;
}
function carregarDivisaoFormulario(partes) {
  limparDivisaoFormulario();
  if (!partes.length) return;
  $("d-dividir").checked = true;
  $("bloco-divisao").hidden = false;
  $("lista-divisao").replaceChildren(...partes.map(linhaDivisaoFormulario));
  atualizarInfoDivisao();
}
function lerDivisaoFormulario() {
  if (!$("d-dividir")?.checked) return { partes: [] };
  const linhas = [...document.querySelectorAll("#lista-divisao .divisao-linha")];
  const partes = linhas.map(l => ({
    nome: l.querySelector(".divisao-nome").value.trim(),
    valor: Math.round((parseFloat(l.querySelector(".divisao-valor").value) || 0) * 100) / 100,
    pago: l.querySelector(".divisao-pago-check").checked,
  })).filter(p => p.nome || p.valor > 0);
  if (!partes.length) return { partes: [] };
  if (partes.some(p => !p.nome || !(p.valor > 0))) {
    return { erro: "Na divisão, informe nome e valor de cada pessoa." };
  }
  const total = Math.round((parseFloat($("d-valor").value) || 0) * 100) / 100;
  const soma = Math.round(partes.reduce((s, p) => s + p.valor, 0) * 100) / 100;
  if (Math.abs(soma - total) > 0.01) {
    return { erro: `A soma da divisão (${moeda.format(soma)}) precisa ser igual ao valor da despesa (${moeda.format(total)}).` };
  }
  return { partes };
}
on("d-dividir", "change", () => {
  const ativo = $("d-dividir").checked;
  $("bloco-divisao").hidden = !ativo;
  if (ativo && !$("lista-divisao").children.length) {
    $("lista-divisao").append(linhaDivisaoFormulario({ nome: atual?.usuario || "" }), linhaDivisaoFormulario());
    dividirIgual();
  }
  atualizarInfoDivisao();
});
on("btn-divisao-adicionar", "click", () => {
  $("lista-divisao").append(linhaDivisaoFormulario());
  atualizarInfoDivisao();
});
function dividirIgual() {
  const linhas = [...document.querySelectorAll("#lista-divisao .divisao-linha")];
  const total = parseFloat($("d-valor").value) || 0;
  if (!linhas.length || total <= 0) return;
  const cada = Math.round(total / linhas.length * 100) / 100;
  linhas.forEach((l, i) => {
    l.querySelector(".divisao-valor").value =
      i === linhas.length - 1 ? Math.round((total - cada * (linhas.length - 1)) * 100) / 100 : cada;
  });
  atualizarInfoDivisao();
}
on("btn-divisao-igual", "click", dividirIgual);
on("d-valor", "input", atualizarInfoDivisao);

let _divisaoDespesaId = null;
function abrirModalDivisao(d) {
  _divisaoDespesaId = d.id;
  $("modal-divisao-info").textContent =
    `${d.motivo || "Despesa"} · ${moeda.format(d.valor)} — marque quem já pagou a parte.`;
  const lista = $("modal-divisao-lista");
  lista.replaceChildren(...(d.divisao || []).map((parte, i) => {
    const li = document.createElement("li");
    li.classList.toggle("selecionado", !!parte.pago);
    const cb = document.createElement("input");
    cb.type = "checkbox"; cb.checked = !!parte.pago; cb.disabled = !pode("editar");
    const nm = document.createElement("span");
    nm.textContent = `${parte.nome} — ${moeda.format(parte.valor)}${parte.pago ? " (pagou)" : ""}`;
    li.append(cb, nm);
    li.addEventListener("click", async () => {
      if (!pode("editar")) return;
      const atualDespesa = despesas.find(x => x.id === _divisaoDespesaId);
      if (!atualDespesa) return;
      const novaDivisao = atualDespesa.divisao.map((p, j) =>
        j === i ? { ...p, pago: !p.pago } : p);
      overlay(true, "Salvando divisão…");
      try {
        await apiPOST({ acao: "despesa-divisao-salvar", id: _divisaoDespesaId, divisao: novaDivisao });
        await carregarDados();
        renderizar();
        const atualizada = despesas.find(x => x.id === _divisaoDespesaId);
        if (atualizada) abrirModalDivisao(atualizada);
      } catch (err) { alert(err.message || "Erro ao salvar divisão."); }
      finally { overlay(false); }
    });
    return li;
  }));
  $("modal-divisao").hidden = false;
  $("modal-divisao-fechar")?.focus();
}
function fecharModalDivisao() {
  $("modal-divisao").hidden = true;
  _divisaoDespesaId = null;
}
on("modal-divisao-fechar", "click", fecharModalDivisao);
on("modal-divisao", "click", e => { if (e.target === $("modal-divisao")) fecharModalDivisao(); });

// ==========================================================================
// COMPROVANTE (upload para o Google Drive via Apps Script)
// ==========================================================================
async function enviarComprovante(despesaId, arquivo) {
  if (arquivo.size > 5 * 1024 * 1024) throw new Error("Comprovante maior que 5 MB.");
  const base64 = await new Promise((resolve, reject) => {
    const leitor = new FileReader();
    leitor.onload = () => resolve(String(leitor.result).split(",")[1] || "");
    leitor.onerror = () => reject(new Error("Não consegui ler o arquivo do comprovante."));
    leitor.readAsDataURL(arquivo);
  });
  await apiPOST({
    acao: "despesa-comprovante", id: despesaId,
    nome: arquivo.name, tipo: arquivo.type || "image/jpeg", base64,
  });
}

// ==========================================================================
// RELATÓRIO MENSAL (CSV + PDF via impressão)
// ==========================================================================
function dadosDoMesRelatorio() {
  const permitidas = despesasPermitidas();
  return {
    despesasMes: permitidas.filter(d => mesDe(d.data) === mesResumo)
      .sort((a, b) => (a.data || "").localeCompare(b.data || "")),
    receitasMes: receitas.filter(r => mesDe(r.data) === mesResumo)
      .sort((a, b) => (a.data || "").localeCompare(b.data || "")),
  };
}
function csvCelula(v) {
  const textoCsv = String(v ?? "");
  return /[";\n]/.test(textoCsv) ? `"${textoCsv.replace(/"/g, '""')}"` : textoCsv;
}
function numeroCSV(v) { return v.toFixed(2).replace(".", ","); }
on("btn-relatorio-csv", "click", () => {
  const { despesasMes, receitasMes } = dadosDoMesRelatorio();
  const linhas = [["Tipo", "Data", "Dono", "Categoria", "Descrição", "Pagamento", "Pago", "Valor"]];
  despesasMes.forEach(d => linhas.push([
    "Despesa", formatarData(d.data), d.dono, d.categoria || "", d.motivo || "",
    PAGAMENTOS[d.pagamento] || "", d.pago ? "Sim" : "Não", numeroCSV(d.valor),
  ]));
  receitasMes.forEach(r => linhas.push([
    "Receita", formatarData(r.data), r.dono, r.categoria || "", r.descricao || "", "", "", numeroCSV(r.valor),
  ]));
  const totalD = despesasMes.reduce((s, d) => s + d.valor, 0);
  const totalR = receitasMes.reduce((s, r) => s + r.valor, 0);
  linhas.push([]);
  linhas.push(["Total despesas", "", "", "", "", "", "", numeroCSV(totalD)]);
  linhas.push(["Total receitas", "", "", "", "", "", "", numeroCSV(totalR)]);
  linhas.push(["Saldo", "", "", "", "", "", "", numeroCSV(totalR - totalD)]);
  const porCategoria = {};
  despesasMes.forEach(d => { const c = d.categoria || "Sem categoria"; porCategoria[c] = (porCategoria[c] || 0) + d.valor; });
  linhas.push([]);
  linhas.push(["Totais por categoria"]);
  Object.entries(porCategoria).sort((a, b) => b[1] - a[1])
    .forEach(([cat, soma]) => linhas.push([cat, "", "", "", "", "", "", numeroCSV(soma)]));
  const conteudo = "\uFEFF" + linhas.map(l => l.map(csvCelula).join(";")).join("\r\n");
  const blob = new Blob([conteudo], { type: "text/csv;charset=utf-8" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `relatorio-${mesResumo}.csv`;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
});
on("btn-relatorio-pdf", "click", () => {
  const { despesasMes, receitasMes } = dadosDoMesRelatorio();
  const [ano, mes] = mesResumo.split("-").map(Number);
  const tituloMes = new Date(ano, mes - 1, 1)
    .toLocaleDateString("pt-BR", { month: "long", year: "numeric" });
  const totalD = despesasMes.reduce((s, d) => s + d.valor, 0);
  const totalR = receitasMes.reduce((s, r) => s + r.valor, 0);
  const porCategoria = {};
  despesasMes.forEach(d => { const c = d.categoria || "Sem categoria"; porCategoria[c] = (porCategoria[c] || 0) + d.valor; });
  const secao = $("relatorio-impressao");
  const esc = (v) => String(v ?? "").replace(/[&<>"']/g, c =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  secao.innerHTML = `
    <h1>Web finance — Relatório de ${esc(tituloMes)}</h1>
    <p>Receitas: <strong>${moeda.format(totalR)}</strong> ·
       Despesas: <strong>${moeda.format(totalD)}</strong> ·
       Saldo: <strong>${moeda.format(totalR - totalD)}</strong></p>
    <h2>Totais por categoria</h2>
    <table><thead><tr><th>Categoria</th><th class="num">Total</th></tr></thead><tbody>
      ${Object.entries(porCategoria).sort((a, b) => b[1] - a[1])
        .map(([cat, soma]) => `<tr><td>${esc(cat)}</td><td class="num">${moeda.format(soma)}</td></tr>`).join("")}
    </tbody></table>
    <h2>Despesas</h2>
    <table><thead><tr><th>Data</th><th>Dono</th><th>Categoria</th><th>Motivo</th><th>Pagamento</th><th class="num">Valor</th></tr></thead><tbody>
      ${despesasMes.map(d => `<tr><td>${formatarData(d.data)}</td><td>${esc(d.dono)}</td><td>${esc(d.categoria || "—")}</td><td>${esc(d.motivo || "—")}</td><td>${esc(PAGAMENTOS[d.pagamento] || "—")}</td><td class="num">${moeda.format(d.valor)}</td></tr>`).join("")}
    </tbody></table>
    <h2>Receitas</h2>
    <table><thead><tr><th>Data</th><th>Dono</th><th>Categoria</th><th>Descrição</th><th class="num">Valor</th></tr></thead><tbody>
      ${receitasMes.map(r => `<tr><td>${formatarData(r.data)}</td><td>${esc(r.dono)}</td><td>${esc(r.categoria || "—")}</td><td>${esc(r.descricao || "—")}</td><td class="num">${moeda.format(r.valor)}</td></tr>`).join("")}
    </tbody></table>`;
  secao.hidden = false;
  window.print();
  setTimeout(() => { secao.hidden = true; }, 500);
});

// ==========================================================================
// IMPORTAR EXTRATO CSV DO BANCO
// ==========================================================================
let extratoItens = [];
function parseValorBR(v) {
  let t = String(v || "").trim().replace(/R\$\s*/gi, "").replace(/\s/g, "");
  if (!t) return NaN;
  const negativo = t.startsWith("-") || /^\(.*\)$/.test(t);
  t = t.replace(/[()]/g, "").replace(/^-/, "").replace(/^\+/, "");
  if (t.includes(",")) t = t.replace(/\./g, "").replace(",", ".");
  const n = parseFloat(t);
  return isNaN(n) ? NaN : (negativo ? -n : n);
}
function parseDataExtrato(v) {
  const t = String(v || "").trim();
  let m = t.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = t.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})/);
  if (m) {
    const ano = m[3].length === 2 ? "20" + m[3] : m[3];
    return `${ano}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  }
  return "";
}
function dividirLinhaCSV(linha, delimitador) {
  const campos = [];
  let atualCampo = "", dentroAspas = false;
  for (let i = 0; i < linha.length; i++) {
    const c = linha[i];
    if (dentroAspas) {
      if (c === '"') {
        if (linha[i + 1] === '"') { atualCampo += '"'; i++; }
        else dentroAspas = false;
      } else atualCampo += c;
    } else if (c === '"') dentroAspas = true;
    else if (c === delimitador) { campos.push(atualCampo); atualCampo = ""; }
    else atualCampo += c;
  }
  campos.push(atualCampo);
  return campos.map(c => c.trim());
}
function analisarExtrato(textoCsv) {
  const linhas = textoCsv.split(/\r?\n/).filter(l => l.trim());
  if (!linhas.length) return [];
  const delimitador = (linhas[0].match(/;/g) || []).length >= (linhas[0].match(/,/g) || []).length ? ";" : ",";
  const cabecalho = dividirLinhaCSV(linhas[0], delimitador).map(c => normalizarComparacao(c));
  const idxData = cabecalho.findIndex(c => c.includes("data") || c.includes("date"));
  const idxDesc = cabecalho.findIndex(c => /descricao|description|historico|lancamento|memo|detalhe|title/.test(c));
  const idxValor = cabecalho.findIndex(c => /valor|montante|amount/.test(c));
  const temCabecalho = idxData >= 0 && idxValor >= 0;
  const itens = [];
  linhas.slice(temCabecalho ? 1 : 0).forEach(linha => {
    const campos = dividirLinhaCSV(linha, delimitador);
    let data = "", descricao = "", valor = NaN;
    if (temCabecalho) {
      data = parseDataExtrato(campos[idxData]);
      descricao = idxDesc >= 0 ? campos[idxDesc] : campos.filter((_, i) => i !== idxData && i !== idxValor).join(" ");
      valor = parseValorBR(campos[idxValor]);
    } else {
      // Sem cabeçalho: procura data e valor em qualquer coluna.
      campos.forEach(campo => {
        if (!data && parseDataExtrato(campo)) data = parseDataExtrato(campo);
        else if (isNaN(valor) && /^-?\(?R?\$?\s*[\d.]+,\d{2}\)?$/.test(campo.trim())) valor = parseValorBR(campo);
        else if (campo.length > descricao.length) descricao = campo;
      });
    }
    if (!data || isNaN(valor) || valor === 0 || !descricao) return;
    itens.push({ data, descricao: descricao.trim(), valor });
  });
  return itens;
}
on("arquivo-extrato", "change", async (e) => {
  const arquivo = e.target.files?.[0];
  if (!arquivo) return;
  const textoCsv = await arquivo.text();
  const brutos = analisarExtrato(textoCsv);
  extratoItens = brutos.map(item => {
    const ehSaida = item.valor < 0;
    const valor = Math.abs(Math.round(item.valor * 100) / 100);
    const duplicada = despesas.some(d =>
      d.valor === valor && d.data === item.data &&
      normalizarComparacao(d.motivo) === normalizarComparacao(item.descricao));
    return {
      ...item, valor, ehSaida, duplicada,
      categoria: categoriaSugerida(item.descricao),
      selecionado: ehSaida && !duplicada,
    };
  });
  const corpo = $("extrato-corpo");
  corpo.replaceChildren(...extratoItens.map((item, i) => {
    const tr = document.createElement("tr");
    const tc = document.createElement("td"); tc.dataset.label = "Importar";
    const cb = document.createElement("input");
    cb.type = "checkbox"; cb.checked = item.selecionado; cb.disabled = !item.ehSaida;
    cb.addEventListener("change", () => { extratoItens[i].selecionado = cb.checked; atualizarInfoExtrato(); });
    tc.append(cb);
    tr.append(tc,
      td(formatarData(item.data), "data", "Data"),
      td(item.descricao, "", "Descrição"),
      td(item.categoria || "—", "", "Categoria sugerida"),
      td(moeda.format(item.valor), "num", "Valor"),
      td(!item.ehSaida ? "entrada (ignorada)" : item.duplicada ? "provável duplicado" : "", "", "Aviso"));
    return tr;
  }));
  $("extrato-previa").hidden = extratoItens.length === 0;
  if (!extratoItens.length) alert("Não encontrei linhas válidas nesse CSV. Confira se é o extrato exportado do banco.");
  atualizarInfoExtrato();
});
function atualizarInfoExtrato() {
  const sel = extratoItens.filter(i => i.selecionado);
  const info = $("extrato-info");
  if (info) info.textContent = `${sel.length} de ${extratoItens.length} linha(s) selecionada(s) · total ${moeda.format(sel.reduce((s, i) => s + i.valor, 0))}`;
}
on("btn-extrato-importar", "click", async () => {
  const sel = extratoItens.filter(i => i.selecionado);
  if (!sel.length) { alert("Selecione ao menos uma linha para importar."); return; }
  if (!confirm(`Importar ${sel.length} despesa(s) do extrato?`)) return;
  overlay(true, "Importando extrato…");
  try {
    const res = await apiPOST({
      acao: "extrato-importar",
      pagamento: $("extrato-pagamento").value,
      dono: pode("ver") ? ($("d-dono").value || atual.usuario) : atual.usuario,
      itens: sel.map(i => ({ data: i.data, descricao: i.descricao, valor: i.valor, categoria: i.categoria })),
    });
    await carregarDados();
    renderizar();
    $("extrato-previa").hidden = true;
    $("arquivo-extrato").value = "";
    extratoItens = [];
    alert(`Importação concluída: ${res.importadas} despesa(s) importada(s), ${res.duplicadas} duplicada(s) ignorada(s).`);
  } catch (err) { alert(err.message || "Erro ao importar extrato."); }
  finally { overlay(false); }
});

// ==========================================================================
// CONFIGURAÇÕES NOVAS (orçamento, regras, cartões, modelos, lembretes)
// ==========================================================================
async function salvarConfigCompleta() {
  const res = await apiPOST({ acao: "config-salvar", config });
  config = { ...OBRIG_PADRAO, ...res.config, valor: true };
  donosCadastrados = Array.isArray(res.config?.donos) ? res.config.donos : donosCadastrados;
  categoriasCadastradas = Array.isArray(res.config?.categorias) ? res.config.categorias : categoriasCadastradas;
  return res;
}
function renderizarConfigNovas() {
  // Orçamentos
  const caixaOrc = $("lista-orcamentos");
  if (caixaOrc) {
    caixaOrc.replaceChildren(...categoriasCadastradas.map(cat => {
      const linha = document.createElement("div"); linha.className = "orcamento-linha";
      const lbl = document.createElement("label"); lbl.textContent = cat;
      const inp = document.createElement("input");
      inp.type = "number"; inp.step = "0.01"; inp.min = "0"; inp.inputMode = "decimal";
      inp.placeholder = "Sem limite"; inp.dataset.orcamentoCategoria = cat;
      const atualLimite = parseFloat((config.orcamentos || {})[cat]);
      if (atualLimite > 0) inp.value = atualLimite;
      linha.append(lbl, inp);
      return linha;
    }));
  }
  // Regras
  const listaRegras = $("lista-regras");
  if (listaRegras) {
    const regras = config.regras || [];
    if (!regras.length) {
      listaRegras.replaceChildren(Object.assign(document.createElement("p"), { className: "dica", textContent: "Nenhuma regra cadastrada." }));
    } else {
      listaRegras.replaceChildren(...regras.map((r, i) => {
        const li = document.createElement("li"); li.className = "dono-config-item";
        const sp = document.createElement("span");
        sp.textContent = `"${r.palavra}" → ${r.categoria}`;
        const bt = document.createElement("button");
        bt.type = "button"; bt.className = "btn-remover-dono"; bt.textContent = "✕";
        bt.title = "Remover regra";
        bt.addEventListener("click", async () => {
          overlay(true, "Removendo regra…");
          try {
            config.regras = (config.regras || []).filter((_, j) => j !== i);
            await salvarConfigCompleta();
            renderizarConfigNovas();
          } catch (err) { alert(err.message || "Erro ao remover regra."); }
          finally { overlay(false); }
        });
        li.append(sp, bt);
        return li;
      }));
    }
  }
  const selRegraCat = $("nova-regra-categoria");
  if (selRegraCat) {
    selRegraCat.replaceChildren(...categoriasCadastradas.map(n => new Option(n, n)));
  }
  // Cartões
  const listaCartoes = $("lista-cartoes-config");
  if (listaCartoes) {
    if (!cartoes.length) {
      listaCartoes.replaceChildren(Object.assign(document.createElement("p"), { className: "dica", textContent: "Nenhum cartão cadastrado ainda." }));
    } else {
      listaCartoes.replaceChildren(...cartoes.map(c => {
        const li = document.createElement("li"); li.className = "dono-config-item";
        const sp = document.createElement("span");
        sp.textContent = `${c.nome} — fecha dia ${c.fechamento}, vence dia ${c.vencimento}`;
        const btEd = document.createElement("button");
        btEd.type = "button"; btEd.className = "btn-editar"; btEd.textContent = "Editar";
        btEd.addEventListener("click", async () => {
          const nome = prompt("Nome do cartão:", c.nome);
          if (!nome) return;
          const fechamento = parseInt(prompt("Dia de fechamento (1 a 31):", c.fechamento), 10);
          const vencimento = parseInt(prompt("Dia de vencimento (1 a 31):", c.vencimento), 10);
          overlay(true, "Salvando cartão…");
          try {
            await apiPOST({ acao: "cartao-editar", id: c.id, nome, fechamento, vencimento });
            await carregarDados();
            renderizarConfigNovas();
            prepararFormulario();
          } catch (err) { alert(err.message || "Erro ao editar cartão."); }
          finally { overlay(false); }
        });
        const bt = document.createElement("button");
        bt.type = "button"; bt.className = "btn-remover-dono"; bt.textContent = "✕";
        bt.title = "Excluir cartão";
        bt.addEventListener("click", async () => {
          if (!confirm(`Excluir o cartão "${c.nome}"? As despesas antigas continuam.`)) return;
          overlay(true, "Excluindo cartão…");
          try {
            await apiPOST({ acao: "cartao-remover", id: c.id });
            await carregarDados();
            renderizarConfigNovas();
            prepararFormulario();
          } catch (err) { alert(err.message || "Erro ao excluir cartão."); }
          finally { overlay(false); }
        });
        li.append(sp, btEd, bt);
        return li;
      }));
    }
  }
  // Modelos
  const listaModelos = $("lista-modelos-config");
  if (listaModelos) {
    if (!modelos.length) {
      listaModelos.replaceChildren(Object.assign(document.createElement("p"), { className: "dica", textContent: "Nenhum modelo salvo ainda. Salve pelo formulário de despesa." }));
    } else {
      listaModelos.replaceChildren(...modelos.map(m => {
        const li = document.createElement("li"); li.className = "dono-config-item";
        const sp = document.createElement("span");
        sp.textContent = m.nome + (m.valor ? ` · ${moeda.format(m.valor)}` : "") + (m.categoria ? ` · ${m.categoria}` : "");
        const bt = document.createElement("button");
        bt.type = "button"; bt.className = "btn-remover-dono"; bt.textContent = "✕";
        bt.title = "Excluir modelo";
        bt.addEventListener("click", async () => {
          if (!confirm(`Excluir o modelo "${m.nome}"?`)) return;
          overlay(true, "Excluindo modelo…");
          try {
            await apiPOST({ acao: "modelo-remover", id: m.id });
            await carregarDados();
            renderizarConfigNovas();
            renderizarModelosRapidos();
          } catch (err) { alert(err.message || "Erro ao excluir modelo."); }
          finally { overlay(false); }
        });
        li.append(sp, bt);
        return li;
      }));
    }
  }
  // Lembretes
  const inpEmail = $("email-lembretes");
  if (inpEmail) inpEmail.value = config.emailLembretes || "";
}
on("btn-salvar-orcamentos", "click", async () => {
  const orcamentos = {};
  document.querySelectorAll("[data-orcamento-categoria]").forEach(inp => {
    const v = parseFloat(inp.value);
    if (v > 0) orcamentos[inp.dataset.orcamentoCategoria] = Math.round(v * 100) / 100;
  });
  overlay(true, "Salvando orçamentos…");
  try {
    config.orcamentos = orcamentos;
    await salvarConfigCompleta();
    renderizarConfigNovas();
    renderizarResumoMensal();
    $("orcamento-erro").textContent = "";
  } catch (err) {
    $("orcamento-erro").textContent = err.message || "Erro ao salvar orçamentos.";
  } finally { overlay(false); }
});
on("form-regra", "submit", async (e) => {
  e.preventDefault();
  const palavra = $("nova-regra-palavra").value.trim().toLowerCase();
  const categoria = $("nova-regra-categoria").value;
  if (!palavra || !categoria) return;
  if ((config.regras || []).some(r => normalizarComparacao(r.palavra) === normalizarComparacao(palavra))) {
    $("regra-erro").textContent = "Já existe uma regra com essa palavra.";
    return;
  }
  overlay(true, "Salvando regra…");
  try {
    config.regras = [...(config.regras || []), { palavra, categoria }];
    await salvarConfigCompleta();
    $("nova-regra-palavra").value = "";
    $("regra-erro").textContent = "";
    renderizarConfigNovas();
  } catch (err) {
    $("regra-erro").textContent = err.message || "Erro ao salvar regra.";
  } finally { overlay(false); }
});
on("form-cartao", "submit", async (e) => {
  e.preventDefault();
  overlay(true, "Salvando cartão…");
  try {
    await apiPOST({
      acao: "cartao-criar",
      nome: $("novo-cartao-nome").value.trim(),
      fechamento: parseInt($("novo-cartao-fechamento").value, 10),
      vencimento: parseInt($("novo-cartao-vencimento").value, 10),
    });
    await carregarDados();
    e.target.reset();
    $("cartao-erro").textContent = "";
    renderizarConfigNovas();
    prepararFormulario();
  } catch (err) {
    $("cartao-erro").textContent = err.message || "Erro ao salvar cartão.";
  } finally { overlay(false); }
});
on("form-lembretes", "submit", async (e) => {
  e.preventDefault();
  overlay(true, "Salvando e-mail…");
  try {
    config.emailLembretes = $("email-lembretes").value.trim();
    await salvarConfigCompleta();
    $("lembretes-info").textContent = "E-mail salvo. Agora clique em \"Ativar lembretes diários\" (uma vez só).";
  } catch (err) {
    $("lembretes-info").textContent = err.message || "Erro ao salvar e-mail.";
  } finally { overlay(false); }
});
on("btn-ativar-lembretes", "click", async () => {
  overlay(true, "Ativando lembretes…");
  try {
    const res = await apiPOST({ acao: "lembretes-ativar" });
    $("lembretes-info").textContent = res.criado
      ? "Lembretes ativados: aviso diário às 8h para o e-mail configurado."
      : "Lembretes já estavam ativados.";
  } catch (err) {
    $("lembretes-info").textContent = err.message || "Erro ao ativar lembretes.";
  } finally { overlay(false); }
});

// ==========================================================================
// BACKUP
// ==========================================================================
on("btn-exportar","click", async () => {
  if (!pode("admin")) return;
  overlay(true,"Exportando backup…");
  try {
    const dados = await apiPOST({ acao:"backup" });
    const blob  = new Blob([JSON.stringify({...dados, versao:dados.versao||2, exportadoEm:new Date().toISOString()},null,2)],{type:"application/json"});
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
    localStorage.removeItem(CHAVE_TOKEN);
    localStorage.removeItem("fin_uid");
    atual = null;
    planilhaTemUsuarios = true;
    overlay(false);
    mostrarLogin(false);
    $("login-dica").textContent="Backup importado. Faça login para continuar.";
  } catch (err) { overlay(false); alert(err.message||"Erro ao importar."); }
});

// ==========================================================================
// INICIALIZAÇÃO
// ==========================================================================
(async function iniciar() {
  localStorage.removeItem("fin_uid"); // chave antiga, substituída pelo token
  if (!SHEETS_URL) { mostrarTelaUrl(); return; }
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
    if (localStorage.getItem(CHAVE_TOKEN) && status.temUsuarios) {
      try {
        const res = await apiPOST({ acao:"dados" });
        aplicarDados(res);
        atual = res.usuario;
        $("tela-login").hidden=true; $("tela-app").hidden=false;
        $("usuario-logado").textContent=atual.usuario;
        atualizarVisibilidadeAbas();
        trocarAba(primeiraAbaPermitida());
        prepararFormulario(); renderizar(); return;
      } catch { localStorage.removeItem(CHAVE_TOKEN); }
    }
    mostrarLogin(!status.temUsuarios);
  } catch (err) {
    planilhaTemUsuarios = false;
    const ab = err?.name === "AbortError";
    if (msgEl) msgEl.textContent = ab ? "⏱ Tempo limite. Verifique sua conexão." : "⚠️ Não foi possível conectar ao Google Sheets. Confira a URL configurada.";
    if (btnEl) btnEl.hidden = false;
    $("tela-carregando").hidden = false;
  }
})();

on("btn-tentar-novamente","click", () => location.reload());

if ("serviceWorker" in navigator && /^https?:$/.test(location.protocol)) {
  navigator.serviceWorker.register("sw.js").catch(() => { /* PWA opcional */ });
}
