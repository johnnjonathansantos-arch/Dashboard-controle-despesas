/* ==========================================================================
   Proteção global contra erros de inicialização
   ========================================================================== */
window.addEventListener("error", (e) => {
  const msgEl = document.getElementById("msg-carregando");
  const btnEl = document.getElementById("btn-tentar-novamente");
  const telaEl = document.getElementById("tela-carregando");
  if (telaEl && !telaEl.hidden) {
    if (msgEl) msgEl.textContent = "⚠️ Erro: " + (e.message || "falha ao carregar o script.");
    if (btnEl) btnEl.hidden = false;
  }
});

"use strict";

/* ==========================================================================
   Controle de Despesas
   Armazena os dados no Google Sheets via Apps Script.
   Enquanto a URL não estiver configurada, usa localStorage como fallback.
   ========================================================================== */

/* ---------- Chaves de armazenamento local ---------- */
const CHAVE_SHEETS_URL = "fin_sheets_url";   // URL do web app do Apps Script
const CHAVE_SESSAO_UID = "fin_uid";          // id do usuário logado (persiste entre recargas)
const CHAVE_USUARIOS   = "fin_usuarios";     // fallback local
const CHAVE_DESPESAS   = "fin_despesas";     // fallback local
const CHAVE_CONFIG     = "fin_config";       // fallback local

/* ---------- URL do Google Sheets atualizado ----------
   A URL abaixo já está configurada. Se precisar trocar a planilha,
   altere este valor ou use o botão "Alterar URL" nas Configurações.
   ----------------------------------------------------------------- */
const SHEETS_URL_PADRAO = "https://script.google.com/macros/s/AKfycbwqJSlUZnqkZAm2Q4I5rYgU8K7QMRirw80OchJoqXqU-jsV4V7XwDLgvOIdsPCuNia8/exec";
let SHEETS_URL = localStorage.getItem(CHAVE_SHEETS_URL) || SHEETS_URL_PADRAO;
const MODO_SHEETS = () => !!SHEETS_URL;

// Garante que a URL padrão fique salva no localStorage
if (!localStorage.getItem(CHAVE_SHEETS_URL)) {
  localStorage.setItem(CHAVE_SHEETS_URL, SHEETS_URL_PADRAO);
}

/* ---------- Constantes ---------- */
const PAGAMENTOS = {
  debito:   "Cartão de débito",
  credito:  "Cartão de crédito",
  pix:      "Pix",
  dinheiro: "Dinheiro",
  depois:   "Pagar depois",
};

const CAMPOS = {
  valor:     "Valor",
  dono:      "Dono da despesa",
  data:      "Data da compra",
  pagamento: "Forma de pagamento",
  motivo:    "Motivo",
  notas:     "Anotações",
};

const OBRIGATORIOS_PADRAO = {
  valor: true, dono: true, data: true, pagamento: true, motivo: true, notas: false,
};

const PERMISSOES = [
  ["ver",         "Ver despesas de todos"],
  ["despesas",    "Aba Despesas"],
  ["pagas",       "Aba Pagas"],
  ["adicionar",   "Adicionar"],
  ["editar",      "Editar"],
  ["remover",     "Remover"],
  ["admin",       "Administrar"],
  // verUsuarios não entra aqui — é gerenciado separadamente na tabela
];

const $ = (id) => document.getElementById(id);

/* ---------- localStorage helpers ---------- */
function ler(chave, padrao) {
  try {
    const v = localStorage.getItem(chave);
    return v ? JSON.parse(v) : padrao;
  } catch { return padrao; }
}
function gravar(chave, valor) {
  try { localStorage.setItem(chave, JSON.stringify(valor)); } catch {}
}

/* Estado: controla se já existe ao menos um usuário na planilha */
let planilhaTemUsuarios = true; // assume true até consultar o servidor
let usuarios   = ler(CHAVE_USUARIOS, []);
let despesas   = ler(CHAVE_DESPESAS, []);
let config     = { ...OBRIGATORIOS_PADRAO, ...ler(CHAVE_CONFIG, {}), valor: true };
/* donos cadastrados — carregados da config */
let donosCadastrados = [];
let atual      = null;
let visao      = "despesas";
let editandoId = null;
let ultimaLista = [];
const selecionadas = new Set();

const moeda = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" });

function novoId() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
}
function hojeISO() {
  const d = new Date();
  d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0, 10);
}
function formatarData(iso) {
  if (!iso || iso === "" || iso === "undefined") return "—";

  // Tenta extrair "AAAA-MM-DD" de qualquer string que contenha uma data
  if (typeof iso === "string") {
    // Formato correto: "2026-12-02"
    const m1 = iso.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m1) return `${m1[3]}/${m1[2]}/${m1[1]}`;

    // Formato do Date.toString(): "Wed Dec 02 2026 00:00:00 GMT..."
    const d = new Date(iso);
    if (!isNaN(d.getTime())) {
      // Usa UTC para evitar deslocamento de fuso
      const dia = String(d.getUTCDate()).padStart(2, "0");
      const mes = String(d.getUTCMonth() + 1).padStart(2, "0");
      const ano = d.getUTCFullYear();
      return `${dia}/${mes}/${ano}`;
    }
  }

  // Se vier como objeto Date diretamente
  if (iso instanceof Date && !isNaN(iso.getTime())) {
    const dia = String(iso.getUTCDate()).padStart(2, "0");
    const mes = String(iso.getUTCMonth() + 1).padStart(2, "0");
    const ano = iso.getUTCFullYear();
    return `${dia}/${mes}/${ano}`;
  }

  return "—";
}

/* ==========================================================================
   Comunicação com Google Sheets (Apps Script)
   ========================================================================== */

async function sheetsGET(params) {
  const url = new URL(SHEETS_URL);
  Object.entries(params).forEach(([k, v]) => url.searchParams.set(k, v));
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 10000);
  try {
    const res  = await fetch(url.toString(), { redirect: "follow", signal: controller.signal });
    const json = await res.json();
    if (json.erro) throw new Error(json.erro);
    return json;
  } finally {
    clearTimeout(timer);
  }
}

async function sheetsPOST(corpo) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 10000);
  try {
    const res  = await fetch(SHEETS_URL, {
      method:   "POST",
      redirect: "follow",
      headers:  { "Content-Type": "text/plain" },
      body:     JSON.stringify(corpo),
      signal:   controller.signal,
    });
    const json = await res.json();
    if (json.erro) throw new Error(json.erro);
    return json;
  } finally {
    clearTimeout(timer);
  }
}

async function carregarDados() {
  if (!MODO_SHEETS()) return;
  const uid = localStorage.getItem(CHAVE_SESSAO_UID) || (atual && atual.id) || "";
  const res = await sheetsGET({ acao: "dados", uid });

  // Normaliza datas e campo compartilhadoCom
  despesas = (res.despesas || []).map((d) => ({
    ...d,
    data:             normalizarDataISO(d.data),
    pagoEm:           normalizarDataISO(d.pagoEm),
    compartilhadoCom: Array.isArray(d.compartilhadoCom) ? d.compartilhadoCom : [],
  }));

  config = { ...OBRIGATORIOS_PADRAO, ...(res.config || {}), valor: true };
  donosCadastrados = Array.isArray(res.config && res.config.donos) ? res.config.donos : [];
  if (res.usuarios) usuarios = res.usuarios;
}

// Converte qualquer formato de data para "AAAA-MM-DD" ou ""
function normalizarDataISO(valor) {
  if (!valor || valor === "undefined" || valor === "") return "";
  if (typeof valor === "string" && /^\d{4}-\d{2}-\d{2}$/.test(valor)) return valor;
  const d = new Date(valor);
  if (isNaN(d.getTime())) return "";
  const ano = d.getUTCFullYear();
  const mes = String(d.getUTCMonth() + 1).padStart(2, "0");
  const dia = String(d.getUTCDate()).padStart(2, "0");
  return `${ano}-${mes}-${dia}`;
}

/* ==========================================================================
   Hash de senha (modo local)
   ========================================================================== */

const K256 = [
  0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,
  0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,
  0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,
  0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,
  0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,
  0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,
  0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,
  0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2,
];
function sha256Puro(texto) {
  const bytes = new TextEncoder().encode(texto);
  const len = bytes.length;
  const total = (((len + 8) >> 6) + 1) << 6;
  const buf = new Uint8Array(total); buf.set(bytes); buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(total - 8, Math.floor((len * 8) / 0x100000000));
  view.setUint32(total - 4, (len * 8) >>> 0);
  const H = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
  const w = new Array(64);
  const rotr = (x, n) => (x >>> n) | (x << (32 - n));
  for (let i = 0; i < total; i += 64) {
    for (let t = 0; t < 16; t++) w[t] = view.getUint32(i + t * 4);
    for (let t = 16; t < 64; t++) {
      const s0 = rotr(w[t-15],7)^rotr(w[t-15],18)^(w[t-15]>>>3);
      const s1 = rotr(w[t-2],17)^rotr(w[t-2],19)^(w[t-2]>>>10);
      w[t] = (w[t-16]+s0+w[t-7]+s1)|0;
    }
    let [a,b,c,d,e,f,g,h] = H;
    for (let t = 0; t < 64; t++) {
      const S1=rotr(e,6)^rotr(e,11)^rotr(e,25), ch=(e&f)^(~e&g);
      const t1=(h+S1+ch+K256[t]+w[t])|0;
      const S0=rotr(a,2)^rotr(a,13)^rotr(a,22), maj=(a&b)^(a&c)^(b&c);
      const t2=(S0+maj)|0;
      h=g;g=f;f=e;e=(d+t1)|0;d=c;c=b;b=a;a=(t1+t2)|0;
    }
    H[0]=(H[0]+a)|0;H[1]=(H[1]+b)|0;H[2]=(H[2]+c)|0;H[3]=(H[3]+d)|0;
    H[4]=(H[4]+e)|0;H[5]=(H[5]+f)|0;H[6]=(H[6]+g)|0;H[7]=(H[7]+h)|0;
  }
  return H.map((x)=>(x>>>0).toString(16).padStart(8,"0")).join("");
}
async function hashSenha(texto) {
  if (window.crypto && crypto.subtle) {
    try {
      const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(texto));
      return Array.from(new Uint8Array(buf)).map((b)=>b.toString(16).padStart(2,"0")).join("");
    } catch {}
  }
  return sha256Puro(texto);
}

/* ==========================================================================
   Tela de configuração da URL
   ========================================================================== */

function mostrarTelaURL(mensagem) {
  $("tela-login").hidden = true;
  $("tela-app").hidden   = true;
  $("tela-url").hidden   = false;
  $("url-atual").value   = SHEETS_URL;
  if (mensagem) $("url-erro").textContent = mensagem;
  else $("url-erro").textContent = "";
}

$("form-url").addEventListener("submit", async (e) => {
  e.preventDefault();
  const url = $("url-atual").value.trim();
  if (!url.startsWith("https://script.google.com/macros/s/")) {
    $("url-erro").textContent = "URL inválida. Deve começar com https://script.google.com/macros/s/";
    return;
  }
  $("url-erro").textContent = "Testando conexão…";
  try {
    SHEETS_URL = url;
    const status = await sheetsGET({ acao: "status" });
    localStorage.setItem(CHAVE_SHEETS_URL, url);
    $("tela-url").hidden = true;
    iniciarApp(status.temUsuarios);
  } catch {
    $("url-erro").textContent = "Não consegui conectar. Verifique a URL e se o script está publicado como 'Qualquer pessoa'.";
  }
});

$("btn-url-pular").addEventListener("click", () => {
  $("tela-url").hidden = true;
  mostrarLogin(usuarios.length === 0);
});

/* ==========================================================================
   Login
   ========================================================================== */

function mostrarLogin(primeiro) {
  atual = null;
  $("tela-app").hidden   = true;
  $("tela-url").hidden   = true;
  $("tela-login").hidden = false;
  $("login-titulo").textContent = primeiro ? "Criar acesso" : "Entrar";
  $("login-botao").textContent  = primeiro ? "Criar acesso" : "Entrar";
  $("login-dica").textContent   = primeiro
    ? "Primeiro acesso: este usuário será o administrador."
    : "";
  $("login-importar").hidden  = !primeiro;
  $("login-erro").textContent = "";
  $("form-login").reset();
  $("login-usuario").focus();
}

async function entrar(usuario) {
  atual = usuario;
  localStorage.setItem(CHAVE_SESSAO_UID, usuario.id);

  if (MODO_SHEETS()) {
    mostrarOverlay(true, "Entrando…");
    try {
      await carregarDados();
    } catch {
      mostrarOverlay(false);
      $("login-erro").textContent = "Não foi possível carregar os dados. Verifique a conexão.";
      return;
    }
    mostrarOverlay(false);
  }

  $("tela-login").hidden = true;
  $("tela-app").hidden   = false;
  $("usuario-logado").textContent = usuario.usuario;
  atualizarVisibilidadeAbas();
  trocarAba(primeiraAbaPermitida());
  prepararFormulario();
  renderizar();
}

$("form-login").addEventListener("submit", async (e) => {
  e.preventDefault();
  const nome  = $("login-usuario").value.trim();
  const senha = $("login-senha").value;
  $("login-erro").textContent = "";

  if (MODO_SHEETS()) {
    try {
      let res;
      if (!planilhaTemUsuarios) {
        res = await sheetsPOST({ acao: "primeiro-acesso", usuario: nome, senha });
        planilhaTemUsuarios = true;
      } else {
        res = await sheetsPOST({ acao: "login", usuario: nome, senha });
      }
      await entrar(res.usuario);
    } catch (err) {
      $("login-erro").textContent = err.message || "Erro ao entrar.";
    }
    return;
  }

  /* Modo local (sem URL configurada) */
  const hash = await hashSenha(senha);
  if (usuarios.length === 0) {
    const admin = {
      id: novoId(), usuario: nome, hash,
      perm: { ver: true, despesas: true, pagas: true, adicionar: true, editar: true, remover: true, admin: true },
    };
    usuarios.push(admin);
    gravar(CHAVE_USUARIOS, usuarios);
    await entrar(admin);
    return;
  }
  const achado = usuarios.find(
    (u) => u.usuario.toLowerCase() === nome.toLowerCase() && u.hash === hash
  );
  if (achado) await entrar(achado);
  else $("login-erro").textContent = "Usuário ou senha incorretos.";
});

$("btn-sair").addEventListener("click", () => {
  localStorage.removeItem(CHAVE_SESSAO_UID);
  atual = null;
  mostrarLogin(usuarios.length === 0);
});

/* Botão "Alterar URL" na aba de configurações */
document.addEventListener("click", (e) => {
  if (e.target && e.target.id === "btn-alterar-url") mostrarTelaURL();
});

/* ============================================================
   Tema escuro
   ============================================================ */
const CHAVE_TEMA = "fin_tema";

function aplicarTema(escuro) {
  document.documentElement.setAttribute("data-tema", escuro ? "escuro" : "claro");
  const btn = $("btn-tema");
  if (btn) btn.textContent = escuro ? "☀️" : "🌙";
  localStorage.setItem(CHAVE_TEMA, escuro ? "escuro" : "claro");
}

// Aplica o tema salvo (ou o preferido pelo sistema) ao carregar
(function() {
  const salvo = localStorage.getItem(CHAVE_TEMA);
  const escuroSistema = window.matchMedia("(prefers-color-scheme: dark)").matches;
  aplicarTema(salvo ? salvo === "escuro" : escuroSistema);
})();

$("btn-tema").addEventListener("click", () => {
  const escuroAtual = document.documentElement.getAttribute("data-tema") === "escuro";
  aplicarTema(!escuroAtual);
});

/* ==========================================================================
   Abas
   ========================================================================== */

function atualizarTextosDaVisao() {
  const pagas = visao === "pagas";
  $("t-resumo").textContent = pagas ? "Total pago" : "Total";
  $("t-lista").textContent  = pagas ? "Despesas pagas" : "Despesas";
  $("th-pago-em").hidden    = !pagas;
  $("btn-pagas").hidden     = pagas;
  $("btn-nao-pagas").hidden = !pagas;
}

function trocarAba(nome) {
  // Redireciona se não tiver permissão
  if (nome === "config"   && !pode("admin"))    nome = primeiraAbaPermitida();
  if (nome === "despesas" && !pode("despesas")) nome = primeiraAbaPermitida();
  if (nome === "pagas"    && !pode("pagas"))    nome = primeiraAbaPermitida();

  const lista = nome === "despesas" || nome === "pagas";
  $("aba-despesas").hidden = !lista;
  $("aba-config").hidden   = nome !== "config";
  document.querySelectorAll(".aba").forEach((b) =>
    b.classList.toggle("ativa", b.dataset.aba === nome)
  );
  if (lista) {
    visao = nome;
    limparFiltros();
    selecionadas.clear();
    editandoId = null;
    $("form-despesa").reset();
    prepararFormulario();
    atualizarTextosDaVisao();
    renderizar();
  }
  if (nome === "config") renderizarConfig();
}

function primeiraAbaPermitida() {
  if (pode("despesas")) return "despesas";
  if (pode("pagas"))    return "pagas";
  if (pode("admin"))    return "config";
  return "despesas"; // fallback
}

function atualizarVisibilidadeAbas() {
  const btnDespesas = document.querySelector(".aba[data-aba='despesas']");
  const btnPagas    = document.querySelector(".aba[data-aba='pagas']");
  if (btnDespesas) btnDespesas.hidden = !pode("despesas");
  if (btnPagas)    btnPagas.hidden    = !pode("pagas");
  $("aba-config-btn").hidden = !pode("admin");
}
document.querySelectorAll(".aba").forEach((b) =>
  b.addEventListener("click", () => trocarAba(b.dataset.aba))
);

/* ==========================================================================
   Formulário de despesa
   ========================================================================== */

const CAMPO_INPUT = {
  valor: "d-valor", dono: "d-dono", data: "d-data",
  pagamento: "d-pagamento", motivo: "d-motivo", notas: "d-notas",
};

function prepararFormulario() {
  Object.entries(CAMPO_INPUT).forEach(([campo, id]) => {
    $(id).required = !!config[campo];
  });
  document.querySelectorAll("label[data-campo]").forEach((l) =>
    l.classList.toggle("obrig", !!config[l.dataset.campo])
  );
  atualizarPainelForm();

  const donoFixo = !pode("ver");
  // Popular select de donos
  const selectDono = $("d-dono");
  const donoAtual  = selectDono.value;
  selectDono.replaceChildren(new Option("Selecione o dono", ""));
  donosCadastrados.forEach((n) => selectDono.append(new Option(n, n)));
  if (donoFixo) {
    selectDono.value    = atual.usuario;
    selectDono.disabled = true;
  } else {
    selectDono.disabled = false;
    if (donoAtual && donosCadastrados.includes(donoAtual)) selectDono.value = donoAtual;
  }
  $("d-data").value    = hojeISO();
  $("despesa-erro").textContent = "";

  const editando = editandoId !== null;
  $("t-nova").textContent         = editando ? "Editar despesa"    : "Nova despesa";
  $("btn-salvar").textContent     = editando ? "Salvar alterações" : "Adicionar despesa";
  $("btn-cancelar-edicao").hidden = !editando;
}

function atualizarPainelForm() {
  const mostrar = editandoId !== null || (visao === "despesas" && pode("adicionar"));
  $("painel-nova").hidden = !mostrar;
  $("colunas").classList.toggle("sem-form", !mostrar);
}

function entrarModoEdicao(d) {
  if (!pode("editar")) return;
  editandoId = d.id;
  prepararFormulario();
  $("d-valor").value     = d.valor;
  $("d-dono").value      = d.dono === "Sem dono" && !config.dono ? "" : d.dono;
  $("d-data").value      = d.data || "";
  $("d-pagamento").value = d.pagamento || "";
  $("d-motivo").value    = d.motivo || "";
  $("d-notas").value     = d.notas  || "";
  const reduzir = window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  $("painel-nova").scrollIntoView({ behavior: reduzir ? "auto" : "smooth", block: "start" });
  $("d-valor").focus({ preventScroll: true });
}

function sairModoEdicao() {
  editandoId = null;
  $("form-despesa").reset();
  prepararFormulario();
}
/* ==========================================================================
   Parcelas (cartão de crédito)
   ========================================================================== */

function atualizarBlocoParcelas() {
  const credito = $("d-pagamento").value === "credito";
  $("bloco-parcelas").hidden = !credito;
  if (credito) atualizarPreviewParcela();
  else $("parcela-preview").textContent = "";
}

function atualizarPreviewParcela() {
  const valor    = parseFloat($("d-valor").value);
  const parcelas = parseInt($("d-parcelas").value, 10);
  if (!valor || !(valor > 0) || parcelas <= 1) {
    $("parcela-preview").textContent = "";
    return;
  }
  const valorParcela = Math.round((valor / parcelas) * 100) / 100;
  $("parcela-preview").textContent =
    `${parcelas}x de ${moeda.format(valorParcela)} · Total: ${moeda.format(valor)}`;
}

$("d-pagamento").addEventListener("change", atualizarBlocoParcelas);
$("d-valor").addEventListener("input", () => { if (!$("bloco-parcelas").hidden) atualizarPreviewParcela(); });
$("d-parcelas").addEventListener("change", atualizarPreviewParcela);

/* Gera array de datas mensais a partir de uma data base */
function gerarDatasParcelas(dataBase, qtd) {
  const datas = [];
  const [ano, mes, dia] = dataBase.split("-").map(Number);
  for (let i = 0; i < qtd; i++) {
    let m = mes - 1 + i;        // mes 0-indexed
    let a = ano + Math.floor(m / 12);
    m = m % 12;
    // Ajusta dia para o último dia do mês se necessário
    const ultimoDia = new Date(a, m + 1, 0).getDate();
    const d = Math.min(dia, ultimoDia);
    datas.push(`${a}-${String(m + 1).padStart(2, "0")}-${String(d).padStart(2, "0")}`);
  }
  return datas;
}

$("btn-cancelar-edicao").addEventListener("click", sairModoEdicao);

$("form-despesa").addEventListener("submit", async (e) => {
  e.preventDefault();
  const editando = editandoId !== null;
  if (editando ? !pode("editar") : !pode("adicionar")) return;

  const valor = parseFloat($("d-valor").value);
  if (!(valor > 0)) {
    $("despesa-erro").textContent = "Informe um valor maior que zero.";
    return;
  }
  const dono = pode("ver") ? $("d-dono").value.trim() : atual.usuario;
  const pagamento = $("d-pagamento").value;
  const parcelas  = pagamento === "credito" ? parseInt($("d-parcelas").value, 10) || 1 : 1;
  const dados = {
    valor:     Math.round(valor * 100) / 100,
    dono:      dono || "Sem dono",
    data:      $("d-data").value,
    pagamento,
    motivo:    $("d-motivo").value.trim(),
    notas:     $("d-notas").value.trim(),
  };

  setBloqueio(true, "Salvando…");
  try {
    if (MODO_SHEETS()) {
      if (editando) {
        await sheetsPOST({ acao: "despesa-editar", id: editandoId, ...dados });
        await carregarDados();
      } else if (parcelas > 1) {
        // Gera múltiplas despesas, uma por parcela
        const valorParcela = Math.round((dados.valor / parcelas) * 100) / 100;
        // Distribui centavos restantes na última parcela
        const somaBase     = valorParcela * (parcelas - 1);
        const ultimaParc   = Math.round((dados.valor - somaBase) * 100) / 100;
        const datas        = gerarDatasParcelas(dados.data, parcelas);
        const motivoBase   = dados.motivo || "Despesa";
        setBloqueio(true, `Salvando parcela 1 de ${parcelas}…`);
        for (let i = 0; i < parcelas; i++) {
          setBloqueio(true, `Salvando parcela ${i + 1} de ${parcelas}…`);
          await sheetsPOST({
            acao:      "despesa-adicionar",
            valor:     i === parcelas - 1 ? ultimaParc : valorParcela,
            dono:      dados.dono,
            data:      datas[i],
            pagamento: dados.pagamento,
            motivo:    `${motivoBase} (${i + 1}/${parcelas})`,
            notas:     dados.notas,
          });
        }
        await carregarDados();
      } else {
        await sheetsPOST({ acao: "despesa-adicionar", ...dados });
        await carregarDados();
      }
    } else {
      if (editando) {
        const ex = despesas.find((x) => x.id === editandoId);
        if (ex) Object.assign(ex, dados);
      } else if (parcelas > 1) {
        const valorParcela = Math.round((dados.valor / parcelas) * 100) / 100;
        const somaBase     = valorParcela * (parcelas - 1);
        const ultimaParc   = Math.round((dados.valor - somaBase) * 100) / 100;
        const datas        = gerarDatasParcelas(dados.data, parcelas);
        const motivoBase   = dados.motivo || "Despesa";
        for (let i = 0; i < parcelas; i++) {
          despesas.push({
            id:        novoId(),
            valor:     i === parcelas - 1 ? ultimaParc : valorParcela,
            dono:      dados.dono,
            data:      datas[i],
            pagamento: dados.pagamento,
            motivo:    `${motivoBase} (${i + 1}/${parcelas})`,
            notas:     dados.notas,
            pago:      false,
            pagoEm:    "",
          });
        }
      } else {
        despesas.push({ id: novoId(), ...dados, pago: false, pagoEm: "" });
      }
      gravar(CHAVE_DESPESAS, despesas);
    }
    editandoId = null;
    e.target.reset();
    atualizarBlocoParcelas();
    prepararFormulario();
    if (!editando) $("d-valor").focus();
    renderizar();
  } catch (err) {
    $("despesa-erro").textContent = err.message || "Erro ao salvar. Tente novamente.";
  } finally {
    setBloqueio(false);
  }
});

$("corpo-tabela").addEventListener("click", async (e) => {
  const btnEditar = e.target.closest("[data-editar]");
  if (btnEditar) {
    const d = despesas.find((x) => x.id === btnEditar.dataset.editar);
    if (d) entrarModoEdicao(d);
    return;
  }
  const btnRemover = e.target.closest("[data-remover]");
  if (btnRemover && pode("remover")) {
    if (!confirm("Remover esta despesa?")) return;
    const id = btnRemover.dataset.remover;
    setBloqueio(true, "Removendo…");
    try {
      if (MODO_SHEETS()) {
        await sheetsPOST({ acao: "despesa-remover", id });
        await carregarDados();
      } else {
        despesas = despesas.filter((d) => d.id !== id);
        gravar(CHAVE_DESPESAS, despesas);
      }
      selecionadas.delete(id);
      if (editandoId === id) sairModoEdicao();
      renderizar();
    } catch (err) {
      alert(err.message || "Erro ao remover.");
    } finally {
      setBloqueio(false);
    }
    return;
  }
  const btnComp = e.target.closest("[data-compartilhar]");
  if (btnComp) {
    const d = despesas.find((x) => x.id === btnComp.dataset.compartilhar);
    if (d) abrirModalCompartilhar(d);
  }
});

/* ---------- Indicador de carregamento ---------- */
function setBloqueio(ativo, texto) {
  mostrarOverlay(ativo, texto);
}

function mostrarOverlay(ativo, texto) {
  const el = $("overlay-carregando");
  if (ativo) {
    el.querySelector("p").textContent = texto || "Carregando…";
    el.hidden = false;
  } else {
    el.hidden = true;
  }
}

/* ==========================================================================
   Modal de compartilhamento
   ========================================================================== */

let _modalDespesaId   = null;
let _modalSelecionados = new Set();

function abrirModalCompartilhar(d) {
  _modalDespesaId    = d.id;
  _modalSelecionados = new Set(Array.isArray(d.compartilhadoCom) ? d.compartilhadoCom : []);

  // Monta lista de usuários excluindo o próprio dono e o usuário logado
  const lista = $("modal-lista-usuarios");
  const outrosUsuarios = usuarios.filter(
    (u) => u.usuario.toLowerCase() !== d.dono.toLowerCase() && u.id !== atual.id
  );

  if (outrosUsuarios.length === 0) {
    lista.innerHTML = "<li style='padding:12px;color:var(--suave)'>Não há outros usuários cadastrados.</li>";
  } else {
    lista.replaceChildren(
      ...outrosUsuarios.map((u) => {
        const li  = document.createElement("li");
        li.classList.toggle("selecionado", _modalSelecionados.has(u.id));
        const cb  = document.createElement("input"); cb.type = "checkbox";
        cb.checked = _modalSelecionados.has(u.id);
        const nome = document.createElement("span"); nome.textContent = u.usuario;
        li.append(cb, nome);
        li.addEventListener("click", () => {
          if (_modalSelecionados.has(u.id)) _modalSelecionados.delete(u.id);
          else _modalSelecionados.add(u.id);
          cb.checked = _modalSelecionados.has(u.id);
          li.classList.toggle("selecionado", cb.checked);
        });
        return li;
      })
    );
  }

  $("modal-compartilhar").hidden = false;
}

function fecharModal() {
  $("modal-compartilhar").hidden = true;
  _modalDespesaId    = null;
  _modalSelecionados = new Set();
}

$("modal-cancelar").addEventListener("click", fecharModal);
$("modal-compartilhar").addEventListener("click", (e) => {
  if (e.target === $("modal-compartilhar")) fecharModal();
});

$("modal-salvar").addEventListener("click", async () => {
  if (!_modalDespesaId) return;
  const ids = [..._modalSelecionados];
  mostrarOverlay(true, "Compartilhando…");
  try {
    if (MODO_SHEETS()) {
      await sheetsPOST({ acao: "despesa-compartilhar", id: _modalDespesaId, compartilhadoCom: ids });
      await carregarDados();
    } else {
      const d = despesas.find((x) => x.id === _modalDespesaId);
      if (d) d.compartilhadoCom = ids;
      gravar(CHAVE_DESPESAS, despesas);
    }
    fecharModal();
    renderizar();
  } catch (err) {
    alert(err.message || "Erro ao compartilhar.");
  } finally {
    mostrarOverlay(false);
  }
});

/* ==========================================================================
   Seleção e Pagas
   ========================================================================== */

$("corpo-tabela").addEventListener("change", (e) => {
  const cb = e.target.closest(".sel-linha");
  if (!cb || !pode("editar")) return;
  if (cb.checked) selecionadas.add(cb.dataset.id);
  else selecionadas.delete(cb.dataset.id);
  cb.closest("tr").classList.toggle("selecionada", cb.checked);
  atualizarBarraSelecao();
});

$("sel-todas").addEventListener("change", (e) => {
  if (!pode("editar")) return;
  selecionadas.clear();
  if (e.target.checked) ultimaLista.forEach((d) => selecionadas.add(d.id));
  renderizar();
});

async function marcarPagas(pagas) {
  if (!pode("editar") || selecionadas.size === 0) return;
  const hoje = hojeISO();

  setBloqueio(true, pagas ? "Marcando como pagas…" : "Desfazendo…");
  try {
    if (MODO_SHEETS()) {
      await sheetsPOST({
        acao:   "despesa-pagar",
        ids:    [...selecionadas],
        pago:   pagas,
        pagoEm: pagas ? hoje : "",
      });
      await carregarDados();
    } else {
      despesas.forEach((d) => {
        if (selecionadas.has(d.id)) { d.pago = pagas; d.pagoEm = pagas ? hoje : ""; }
      });
      gravar(CHAVE_DESPESAS, despesas);
    }
    selecionadas.clear();
    renderizar();
  } catch (err) {
    alert(err.message || "Erro ao atualizar.");
  } finally {
    setBloqueio(false);
  }
}
$("btn-pagas").addEventListener("click",     () => marcarPagas(true));
$("btn-nao-pagas").addEventListener("click", () => marcarPagas(false));

function atualizarBarraSelecao() {
  const podeEditar = pode("editar");
  $("barra-selecao").hidden = !podeEditar;
  $("th-sel").hidden        = !podeEditar;
  const n = selecionadas.size;
  $("contagem-selecao").textContent =
    n === 0 ? "Nenhuma despesa selecionada"
    : n === 1 ? "1 despesa selecionada"
    : `${n} despesas selecionadas`;
  $("btn-pagas").disabled     = n === 0;
  $("btn-nao-pagas").disabled = n === 0;
  const todas = $("sel-todas");
  todas.checked       = ultimaLista.length > 0 && n === ultimaLista.length;
  todas.indeterminate = n > 0 && n < ultimaLista.length;
  todas.disabled      = ultimaLista.length === 0;
}

/* ==========================================================================
   Filtros
   ========================================================================== */

["f-dono","f-pagamento","f-motivo","f-de","f-ate"].forEach((id) =>
  $(id).addEventListener("input", renderizar)
);
function limparFiltros() {
  ["f-dono","f-pagamento","f-motivo","f-de","f-ate"].forEach((id) => { $(id).value = ""; });
}
$("f-limpar").addEventListener("click", () => { limparFiltros(); renderizar(); });

function despesasVisiveis() {
  const pagas = visao === "pagas";
  let base = despesas;

  if (!pode("ver")) {
    const meuId   = atual.id;
    const meuNome = atual.usuario.toLowerCase();
    // IDs de usuários cujas despesas posso ver (configurado pelo admin)
    const verIds  = Array.isArray(atual.perm.verUsuarios) ? atual.perm.verUsuarios : [];

    base = despesas.filter((d) => {
      // É dono
      if (d.dono.toLowerCase() === meuNome) return true;
      // A despesa foi compartilhada comigo
      if (Array.isArray(d.compartilhadoCom) && d.compartilhadoCom.includes(meuId)) return true;
      // Tenho permissão de ver as despesas deste usuário (por ID)
      if (verIds.length > 0) {
        const donoUser = usuarios.find((u) => u.usuario.toLowerCase() === d.dono.toLowerCase());
        if (donoUser && verIds.includes(donoUser.id)) return true;
      }
      return false;
    });
  }

  return base.filter((d) => !!d.pago === pagas);
}

function despesasFiltradas(base) {
  const dono   = $("f-dono").value;
  const pag    = $("f-pagamento").value;
  const motivo = $("f-motivo").value.trim().toLowerCase();
  const de     = $("f-de").value;
  const ate    = $("f-ate").value;
  return base.filter((d) =>
    (!dono   || d.dono === dono) &&
    (!pag    || d.pagamento === pag) &&
    (!motivo || (d.motivo || "").toLowerCase().includes(motivo)) &&
    (!de     || (d.data && d.data >= de)) &&
    (!ate    || (d.data && d.data <= ate))
  );
}

/* ==========================================================================
   Permissões
   ========================================================================== */

function pode(permissao) {
  if (!atual) return false;
  if (atual.perm.admin) return true;
  // Compatibilidade: usuários antigos sem perm.despesas/pagas têm acesso por padrão
  if (permissao === "despesas" && atual.perm.despesas === undefined) return true;
  if (permissao === "pagas"    && atual.perm.pagas    === undefined) return true;
  return !!atual.perm[permissao];
}

/* ==========================================================================
   Renderização
   ========================================================================== */

function celula(texto, classe, rotulo) {
  const td = document.createElement("td");
  if (classe) td.className = classe;
  if (rotulo) td.dataset.label = rotulo;
  td.textContent = texto;
  return td;
}

function atualizarListaDeDonos(base) {
  // Monta lista de donos: cadastrados + donos que já existem nas despesas
  const nomsBase = [...new Set(base.map((d) => d.dono))];
  const todos    = [...new Set([...donosCadastrados, ...nomsBase])].sort((a, b) => a.localeCompare(b, "pt-BR"));

  const select   = $("f-dono");
  const atual    = select.value;
  select.replaceChildren(new Option("Todos", ""));
  todos.forEach((n) => select.append(new Option(n, n)));
  select.value = todos.includes(atual) ? atual : "";
}

function renderizarResumo(lista, totalBase) {
  const total = lista.reduce((s, d) => s + d.valor, 0);
  $("total-geral").textContent = moeda.format(total);
  $("total-info").textContent  =
    lista.length === totalBase
      ? `${lista.length} despesa${lista.length === 1 ? "" : "s"}`
      : `${lista.length} de ${totalBase} despesas (filtro ativo)`;

  const porDono = {};
  lista.forEach((d) => { porDono[d.dono] = (porDono[d.dono] || 0) + d.valor; });
  const linhas = Object.entries(porDono).sort((a, b) => b[1] - a[1]);
  const maior  = linhas.length ? linhas[0][1] : 0;

  $("lista-donos").replaceChildren(
    ...linhas.map(([dono, soma]) => {
      const li = document.createElement("li"); li.className = "dono-linha";
      const nome = document.createElement("span"); nome.className = "dono-nome";
      nome.textContent = dono; nome.title = dono;
      const barra = document.createElement("div"); barra.className = "barra";
      const fill  = document.createElement("span");
      fill.style.width = (maior ? (soma / maior) * 100 : 0) + "%";
      barra.append(fill);
      const val = document.createElement("span"); val.className = "dono-valor";
      val.textContent = moeda.format(soma);
      li.append(nome, barra, val);
      return li;
    })
  );
}

function renderizarTabela(lista, totalBase) {
  const ordenada    = [...lista].sort((a, b) => (b.data || "").localeCompare(a.data || ""));
  const podeRemover = pode("remover");
  const podeEditar  = pode("editar");
  const pagas       = visao === "pagas";

  $("corpo-tabela").replaceChildren(
    ...ordenada.map((d) => {
      const tr = document.createElement("tr");
      tr.classList.toggle("selecionada", selecionadas.has(d.id));

      if (podeEditar) {
        const td = document.createElement("td"); td.className = "col-sel"; td.dataset.label = "Selecionar";
        const cb = document.createElement("input"); cb.type = "checkbox"; cb.className = "sel-linha";
        cb.dataset.id = d.id; cb.checked = selecionadas.has(d.id);
        cb.setAttribute("aria-label", `Selecionar despesa: ${d.motivo || d.dono}`);
        td.append(cb); tr.append(td);
      }

      tr.append(
        celula(formatarData(d.data), "data", "Data"),
        celula(d.dono, "", "Dono"),
        celula(d.motivo || "—", "", "Motivo"),
        celula(PAGAMENTOS[d.pagamento] || "—", "", "Pagamento"),
        celula(d.notas, "notas", "Anotações")
      );
      if (pagas) tr.append(celula(formatarData(d.pagoEm), "data", "Pago em"));
      tr.append(celula(moeda.format(d.valor), "num", "Valor"));

      const acao = document.createElement("td"); acao.className = "acoes-linha";
      if (podeEditar) {
        const btn = document.createElement("button"); btn.type = "button";
        btn.className = "btn-editar"; btn.textContent = "Editar"; btn.dataset.editar = d.id;
        acao.append(btn);
      }
      if (podeRemover) {
        const btn = document.createElement("button"); btn.type = "button";
        btn.className = "btn-remover"; btn.textContent = "Remover"; btn.dataset.remover = d.id;
        acao.append(btn);
      }
      // Botão compartilhar (só para o dono da despesa ou admin)
      const euSouDono = d.dono.toLowerCase() === atual.usuario.toLowerCase();
      if ((euSouDono || pode("admin")) && pode("editar")) {
        const btn = document.createElement("button"); btn.type = "button";
        btn.className = "btn-compartilhar"; btn.textContent = "Compartilhar";
        btn.dataset.compartilhar = d.id;
        // Badge se já compartilhado
        if (Array.isArray(d.compartilhadoCom) && d.compartilhadoCom.length > 0) {
          const badge = document.createElement("span"); badge.className = "badge-comp";
          badge.textContent = `+${d.compartilhadoCom.length}`;
          btn.append(badge);
        }
        acao.append(btn);
      }
      tr.append(acao);
      return tr;
    })
  );

  const vazio = $("vazio");
  if (lista.length === 0) {
    vazio.hidden = false;
    vazio.textContent = totalBase > 0
      ? "Nenhuma despesa corresponde aos filtros."
      : pagas ? "Nenhuma despesa paga ainda." : "Nenhuma despesa em aberto.";
  } else { vazio.hidden = true; }
}

function renderizar() {
  if (!atual) return;
  const base  = despesasVisiveis();
  atualizarListaDeDonos(base);
  const lista = despesasFiltradas(base);
  ultimaLista = lista;
  const idsVisiveis = new Set(lista.map((d) => d.id));
  [...selecionadas].forEach((id) => { if (!idsVisiveis.has(id)) selecionadas.delete(id); });
  renderizarResumo(lista, base.length);
  renderizarTabela(lista, base.length);
  atualizarBarraSelecao();
}

/* ==========================================================================
   Donos cadastrados
   ========================================================================== */

async function salvarDonosCadastrados() {
  config.donos = donosCadastrados;
  if (MODO_SHEETS()) {
    const uid = localStorage.getItem(CHAVE_SESSAO_UID) || (atual && atual.id) || "";
    const res = await sheetsPOST({ acao: "config-salvar", uid, config });
    config = { ...OBRIGATORIOS_PADRAO, ...res.config, valor: true };
    donosCadastrados = Array.isArray(res.config && res.config.donos) ? res.config.donos : donosCadastrados;
  } else {
    gravar(CHAVE_CONFIG, config);
  }
  prepararFormulario();
  renderizarListaDonos();
}

function renderizarListaDonos() {
  const lista = $("lista-donos-config");
  if (!lista) return;
  if (donosCadastrados.length === 0) {
    lista.replaceChildren();
    const aviso = document.createElement("p");
    aviso.className = "dica";
    aviso.textContent = "Nenhum dono cadastrado ainda.";
    lista.append(aviso);
    return;
  }
  lista.replaceChildren(
    ...donosCadastrados.map((nome) => {
      const li  = document.createElement("li");
      li.className = "dono-config-item";
      const span = document.createElement("span");
      span.textContent = nome;
      const btn  = document.createElement("button");
      btn.type = "button";
      btn.className = "btn-remover-dono";
      btn.title = `Remover ${nome}`;
      btn.textContent = "✕";
      btn.addEventListener("click", async () => {
        if (!confirm(`Remover "${nome}" da lista de donos?`)) return;
        mostrarOverlay(true, "Removendo dono…");
        try {
          donosCadastrados = donosCadastrados.filter((d) => d !== nome);
          await salvarDonosCadastrados();
        } catch (err) {
          alert(err.message || "Erro ao remover dono.");
        } finally {
          mostrarOverlay(false);
        }
      });
      li.append(span, btn);
      return li;
    })
  );
}

$("form-dono").addEventListener("submit", async (e) => {
  e.preventDefault();
  const nome = $("novo-dono").value.trim();
  const erro = $("dono-erro");
  erro.textContent = "";
  if (!nome) return;
  if (donosCadastrados.some((d) => d.toLowerCase() === nome.toLowerCase())) {
    erro.textContent = "Já existe um dono com esse nome.";
    return;
  }
  mostrarOverlay(true, "Salvando dono…");
  try {
    donosCadastrados = [...donosCadastrados, nome].sort((a, b) => a.localeCompare(b, "pt-BR"));
    await salvarDonosCadastrados();
    $("novo-dono").value = "";
    $("novo-dono").focus();
  } catch (err) {
    donosCadastrados = donosCadastrados.filter((d) => d !== nome);
    erro.textContent = "Erro ao salvar: " + (err.message || "Tente novamente.");
  } finally {
    mostrarOverlay(false);
  }
});

/* ==========================================================================
   Configurações
   ========================================================================== */

function renderizarConfig() {
  const caixa = $("lista-obrigatorios");
  caixa.replaceChildren(
    ...Object.entries(CAMPOS).map(([campo, rotulo]) => {
      const label = document.createElement("label");
      const cb    = document.createElement("input"); cb.type = "checkbox";
      cb.checked  = !!config[campo];
      if (campo === "valor") cb.disabled = true;
      cb.addEventListener("change", async () => {
        config[campo] = cb.checked;
        try {
          if (MODO_SHEETS()) {
            const uid = localStorage.getItem(CHAVE_SESSAO_UID) || (atual && atual.id) || "";
            const res = await sheetsPOST({ acao: "config-salvar", uid, config });
            config = { ...OBRIGATORIOS_PADRAO, ...res.config, valor: true };
          } else {
            gravar(CHAVE_CONFIG, config);
          }
        } catch {
          cb.checked = !cb.checked; config[campo] = cb.checked;
        }
        prepararFormulario();
      });
      label.append(cb, document.createTextNode(rotulo + (campo === "valor" ? " (sempre obrigatório)" : "")));
      return label;
    })
  );

  // Renderiza lista de donos cadastrados
  renderizarListaDonos();

  $("corpo-usuarios").replaceChildren(
    ...usuarios.map((u) => {
      const tr = document.createElement("tr");
      const eu = u.id === atual.id;

      const nomeTd = document.createElement("td"); nomeTd.dataset.label = "Usuário";
      nomeTd.textContent = u.usuario;
      if (eu) {
        const marca = document.createElement("span"); marca.className = "voce";
        marca.textContent = " (você)"; nomeTd.append(marca);
      }
      tr.append(nomeTd);

      PERMISSOES.forEach(([chave, label]) => {
        const td = document.createElement("td"); td.className = "centro"; td.dataset.label = label;
        const cb = document.createElement("input"); cb.type = "checkbox";
        cb.checked = !!u.perm[chave]; cb.disabled = eu;
        cb.setAttribute("aria-label", `${label} para ${u.usuario}`);
        cb.addEventListener("change", async () => {
          u.perm[chave] = cb.checked;
          mostrarOverlay(true, "Salvando permissão…");
          try {
            if (MODO_SHEETS()) await sheetsPOST({ acao: "usuario-editar", id: u.id, perm: u.perm });
            else gravar(CHAVE_USUARIOS, usuarios);
          } catch {
            cb.checked = !cb.checked; u.perm[chave] = cb.checked;
          } finally {
            mostrarOverlay(false);
          }
        });
        td.append(cb); tr.append(td);
      });

      // Coluna "Ver usuários" — seleção múltipla de usuários cujas despesas este usuário pode ver
      const tdVer = document.createElement("td"); tdVer.dataset.label = "Ver usuários";
      if (eu || u.perm.admin || u.perm.ver) {
        // Admin ou "ver todos" já inclui todos — não precisa de seleção individual
        const aviso = document.createElement("span"); aviso.className = "dica"; aviso.style.fontSize = ".8rem";
        aviso.textContent = u.perm.admin || u.perm.ver ? "Todos" : "—";
        tdVer.append(aviso);
      } else {
        const verAtual = Array.isArray(u.perm.verUsuarios) ? u.perm.verUsuarios : [];
        const outros   = usuarios.filter((x) => x.id !== u.id);
        const wrap     = document.createElement("div"); wrap.style.display = "flex"; wrap.style.flexWrap = "wrap"; wrap.style.gap = "4px";
        outros.forEach((outro) => {
          const pill = document.createElement("label"); pill.style.cursor = "pointer";
          const cbU  = document.createElement("input"); cbU.type = "checkbox";
          cbU.checked = verAtual.includes(outro.id);
          cbU.style.marginRight = "4px";
          cbU.addEventListener("change", async () => {
            if (!Array.isArray(u.perm.verUsuarios)) u.perm.verUsuarios = [];
            if (cbU.checked) { if (!u.perm.verUsuarios.includes(outro.id)) u.perm.verUsuarios.push(outro.id); }
            else { u.perm.verUsuarios = u.perm.verUsuarios.filter((id) => id !== outro.id); }
            mostrarOverlay(true, "Salvando permissão…");
            try {
              if (MODO_SHEETS()) await sheetsPOST({ acao: "usuario-editar", id: u.id, perm: u.perm });
              else gravar(CHAVE_USUARIOS, usuarios);
            } catch {
              cbU.checked = !cbU.checked;
              if (cbU.checked) u.perm.verUsuarios.push(outro.id);
              else u.perm.verUsuarios = u.perm.verUsuarios.filter((id) => id !== outro.id);
            } finally {
              mostrarOverlay(false);
            }
          });
          pill.append(cbU, document.createTextNode(outro.usuario));
          wrap.append(pill);
        });
        tdVer.append(outros.length ? wrap : Object.assign(document.createElement("span"), { textContent: "—", className: "dica" }));
      }
      tr.append(tdVer);

      const acao = document.createElement("td");
      if (!eu) {
        const btn = document.createElement("button"); btn.type = "button";
        btn.className = "btn-remover"; btn.textContent = "Excluir";
        btn.addEventListener("click", async () => {
          if (!confirm(`Excluir o usuário "${u.usuario}"?`)) return;
          mostrarOverlay(true, "Excluindo usuário…");
          try {
            if (MODO_SHEETS()) {
              await sheetsPOST({ acao: "usuario-remover", id: u.id });
              const res = await sheetsGET({ acao: "dados", uid: atual.id });
              if (res.usuarios) usuarios = res.usuarios;
            } else {
              usuarios = usuarios.filter((x) => x.id !== u.id);
              gravar(CHAVE_USUARIOS, usuarios);
            }
            renderizarConfig();
          } catch (err) {
            alert(err.message || "Erro ao excluir.");
          } finally {
            mostrarOverlay(false);
          }
        });
        acao.append(btn);
      }
      tr.append(acao);
      return tr;
    })
  );

  // Exibe ou oculta a seção de alterar URL
  $("secao-alterar-url").hidden = false;
  $("url-configurada").textContent = SHEETS_URL
    ? "✅ Conectado ao Google Sheets"
    : "⚠️ Não conectado (usando armazenamento local)";
}

$("form-usuario").addEventListener("submit", async (e) => {
  e.preventDefault();
  if (!pode("admin")) return;
  const nome  = $("u-nome").value.trim();
  const senha = $("u-senha").value;
  const erro  = $("usuario-erro");
  erro.textContent = "";

  mostrarOverlay(true, "Criando usuário…");
  try {
    if (MODO_SHEETS()) {
      await sheetsPOST({
        acao: "usuario-criar", usuario: nome, senha,
        perm: {
          ver:       $("u-ver").checked,
          despesas:  $("u-despesas").checked,
          pagas:     $("u-pagas").checked,
          adicionar: $("u-adicionar").checked,
          editar:    $("u-editar").checked,
          remover:   $("u-remover").checked,
          admin:     $("u-admin").checked,
        },
      });
      const res = await sheetsGET({ acao: "dados", uid: atual.id });
      if (res.usuarios) usuarios = res.usuarios;
    } else {
      if (usuarios.some((u) => u.usuario.toLowerCase() === nome.toLowerCase())) {
        erro.textContent = "Já existe um usuário com esse nome."; return;
      }
      usuarios.push({
        id: novoId(), usuario: nome, hash: await hashSenha(senha),
        perm: {
          ver:       $("u-ver").checked,
          despesas:  $("u-despesas").checked,
          pagas:     $("u-pagas").checked,
          adicionar: $("u-adicionar").checked,
          editar:    $("u-editar").checked,
          remover:   $("u-remover").checked,
          admin:     $("u-admin").checked,
        },
      });
      gravar(CHAVE_USUARIOS, usuarios);
    }
    e.target.reset(); $("u-adicionar").checked = true;
    renderizarConfig();
  } catch (err) {
    erro.textContent = err.message || "Erro ao criar usuário.";
  } finally {
    mostrarOverlay(false);
  }
});

/* ==========================================================================
   Backup
   ========================================================================== */

async function exportarBackup() {
  if (!pode("admin")) return;
  let dados;
  mostrarOverlay(true, "Exportando backup…");
  if (MODO_SHEETS()) {
    try { dados = await sheetsGET({ acao: "backup" }); }
    catch (err) { mostrarOverlay(false); alert(err.message || "Erro ao exportar."); return; }
  } else {
    dados = { versao: 1, exportadoEm: new Date().toISOString(), usuarios, despesas, config };
  }
  mostrarOverlay(false);
  const blob = new Blob([JSON.stringify(dados, null, 2)], { type: "application/json" });
  const url  = URL.createObjectURL(blob);
  const a    = document.createElement("a");
  a.href = url; a.download = `backup-despesas-${hojeISO()}.json`;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function backupValido(o) {
  return !!o && Array.isArray(o.usuarios) && o.usuarios.length > 0 &&
    o.usuarios.every((u) => u && typeof u.usuario === "string" && typeof u.hash === "string") &&
    o.usuarios.some((u) => u.perm && u.perm.admin) &&
    Array.isArray(o.despesas);
}

$("btn-exportar").addEventListener("click", exportarBackup);

function escolherBackup() { $("arquivo-backup").value = ""; $("arquivo-backup").click(); }
$("btn-importar").addEventListener("click", escolherBackup);
$("btn-importar-login").addEventListener("click", escolherBackup);

$("arquivo-backup").addEventListener("change", async (e) => {
  const arquivo = e.target.files[0]; if (!arquivo) return;
  if (atual ? !pode("admin") : usuarios.length > 0) return;
  let dados;
  try { dados = JSON.parse(await arquivo.text()); } catch { dados = null; }
  if (!backupValido(dados)) { alert("Arquivo de backup inválido."); return; }
  if (!confirm("Importar substitui todos os dados atuais. Continuar?")) return;

  try {
    mostrarOverlay(true, "Importando backup…");
    if (MODO_SHEETS()) {
      await sheetsPOST({ acao: "importar", ...dados });
    } else {
      usuarios = dados.usuarios; despesas = dados.despesas;
      config   = { ...OBRIGATORIOS_PADRAO, ...(dados.config || {}), valor: true };
      gravar(CHAVE_USUARIOS, usuarios); gravar(CHAVE_DESPESAS, despesas); gravar(CHAVE_CONFIG, config);
    }
    mostrarOverlay(false);
    localStorage.removeItem(CHAVE_SESSAO_UID);
    mostrarLogin(false);
    $("login-dica").textContent = "Backup importado. Faça login para continuar.";
  } catch (err) {
    mostrarOverlay(false);
    alert(err.message || "Erro ao importar.");
  }
});

/* ==========================================================================
   Inicialização
   ========================================================================== */

async function iniciarApp(temUsuarios) {
  mostrarLogin(!temUsuarios);
}

(async function iniciar() {
  const msgEl  = $("msg-carregando");
  const btnEl  = $("btn-tentar-novamente");

  $("tela-carregando").hidden = false;
  $("tela-login").hidden      = true;
  $("tela-url").hidden        = true;
  $("tela-app").hidden        = true;
  if (btnEl)  btnEl.hidden = true;
  if (msgEl)  msgEl.textContent = "Conectando ao Google Sheets…";

  try {
    const status = await sheetsGET({ acao: "status" });
    const uid    = localStorage.getItem(CHAVE_SESSAO_UID);

    planilhaTemUsuarios = !!status.temUsuarios;
    $("tela-carregando").hidden = true;

    if (uid && status.temUsuarios) {
      try {
        const res = await sheetsGET({ acao: "dados", uid });
        despesas  = (res.despesas || []).map((d) => ({
          ...d,
          data:             normalizarDataISO(d.data),
          pagoEm:           normalizarDataISO(d.pagoEm),
          compartilhadoCom: Array.isArray(d.compartilhadoCom) ? d.compartilhadoCom : [],
        }));
        config    = { ...OBRIGATORIOS_PADRAO, ...(res.config || {}), valor: true };
        donosCadastrados = Array.isArray(res.config && res.config.donos) ? res.config.donos : [];
        if (res.usuarios) usuarios = res.usuarios;
        atual = res.usuario;
        $("tela-login").hidden = true;
        $("tela-app").hidden   = false;
        $("usuario-logado").textContent = atual.usuario;
        atualizarVisibilidadeAbas();
        trocarAba(primeiraAbaPermitida());
        prepararFormulario();
        renderizar();
        return;
      } catch {
        localStorage.removeItem(CHAVE_SESSAO_UID);
      }
    }
    mostrarLogin(!status.temUsuarios);
  } catch (err) {
    planilhaTemUsuarios = false;
    const abortado = err && err.name === "AbortError";
    const msg = abortado
      ? "⏱ Tempo limite. Verifique sua conexão."
      : "⚠️ Não foi possível conectar ao Google Sheets.";
    if (msgEl)  msgEl.textContent = msg;
    if (btnEl)  btnEl.hidden = false;
  }
})();

$("btn-tentar-novamente").addEventListener("click", () => location.reload());
