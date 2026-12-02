"use strict";

/* ---------- Constantes e armazenamento (localStorage) ---------- */
const CHAVE_USUARIOS = "fin_usuarios";
const CHAVE_CONTA_ANTIGA = "fin_conta";
const CHAVE_DESPESAS = "fin_despesas";
const CHAVE_CONFIG = "fin_config";
const CHAVE_SESSAO = "fin_sessao";

const PAGAMENTOS = {
  debito: "Cartão de débito",
  credito: "Cartão de crédito",
  pix: "Pix",
  dinheiro: "Dinheiro",
  depois: "Pagar depois",
};

const CAMPOS = {
  valor: "Valor",
  dono: "Dono da despesa",
  data: "Data da compra",
  pagamento: "Forma de pagamento",
  motivo: "Motivo",
  notas: "Anotações",
};

const OBRIGATORIOS_PADRAO = { valor: true, dono: true, data: true, pagamento: true, motivo: true, notas: false };

const PERMISSOES = [
  ["ver", "Ver despesas de todos"],
  ["adicionar", "Adicionar"],
  ["editar", "Editar"],
  ["remover", "Remover"],
  ["admin", "Administrar"],
];

const $ = (id) => document.getElementById(id);

function ler(chave, padrao) {
  try {
    const bruto = localStorage.getItem(chave);
    return bruto ? JSON.parse(bruto) : padrao;
  } catch {
    return padrao;
  }
}
function gravar(chave, valor) {
  try { localStorage.setItem(chave, JSON.stringify(valor)); } catch { /* storage indisponível */ }
}

let usuarios = ler(CHAVE_USUARIOS, []);
let despesas = ler(CHAVE_DESPESAS, []);
let config = { ...OBRIGATORIOS_PADRAO, ...ler(CHAVE_CONFIG, {}), valor: true };
let atual = null; // usuário logado
let visao = "despesas"; // "despesas" = não pagas | "pagas"
let editandoId = null;  // id da despesa em edição
let ultimaLista = [];   // despesas exibidas (com filtros) na última renderização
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
  if (!iso) return "—";
  const [a, m, d] = iso.split("-");
  return `${d}/${m}/${a}`;
}

/* Migração da versão anterior (conta única) */
(function migrar() {
  if (usuarios.length === 0) {
    const antiga = ler(CHAVE_CONTA_ANTIGA, null);
    if (antiga && antiga.usuario && antiga.hash) {
      usuarios = [{
        id: novoId(), usuario: antiga.usuario, hash: antiga.hash,
        perm: { ver: true, adicionar: true, remover: true, admin: true },
      }];
      gravar(CHAVE_USUARIOS, usuarios);
    }
  }
})();

/* ---------- Permissões ---------- */
function pode(permissao) {
  return !!atual && (atual.perm.admin || !!atual.perm[permissao]);
}

/* ---------- Login ---------- */
const K256 = [
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
];

/* SHA-256 em JS puro: usado quando o navegador não oferece crypto.subtle
   (acontece ao abrir a página por http:// em rede local, por exemplo no celular). */
function sha256Puro(texto) {
  const bytes = new TextEncoder().encode(texto);
  const len = bytes.length;
  const total = (((len + 8) >> 6) + 1) << 6;
  const buf = new Uint8Array(total);
  buf.set(bytes);
  buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(total - 8, Math.floor((len * 8) / 0x100000000));
  view.setUint32(total - 4, (len * 8) >>> 0);

  const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
  const w = new Array(64);
  const rotr = (x, n) => (x >>> n) | (x << (32 - n));

  for (let i = 0; i < total; i += 64) {
    for (let t = 0; t < 16; t++) w[t] = view.getUint32(i + t * 4);
    for (let t = 16; t < 64; t++) {
      const s0 = rotr(w[t - 15], 7) ^ rotr(w[t - 15], 18) ^ (w[t - 15] >>> 3);
      const s1 = rotr(w[t - 2], 17) ^ rotr(w[t - 2], 19) ^ (w[t - 2] >>> 10);
      w[t] = (w[t - 16] + s0 + w[t - 7] + s1) | 0;
    }
    let [a, b, c, d, e, f, g, h] = H;
    for (let t = 0; t < 64; t++) {
      const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      const ch = (e & f) ^ (~e & g);
      const t1 = (h + S1 + ch + K256[t] + w[t]) | 0;
      const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const t2 = (S0 + maj) | 0;
      h = g; g = f; f = e; e = (d + t1) | 0;
      d = c; c = b; b = a; a = (t1 + t2) | 0;
    }
    H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
    H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
  }
  return H.map((x) => (x >>> 0).toString(16).padStart(8, "0")).join("");
}

async function hashSenha(texto) {
  if (window.crypto && crypto.subtle) {
    try {
      const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(texto));
      return Array.from(new Uint8Array(buf)).map((b) => b.toString(16).padStart(2, "0")).join("");
    } catch { /* cai no cálculo em JS puro */ }
  }
  return sha256Puro(texto);
}

function mostrarLogin() {
  atual = null;
  const primeiro = usuarios.length === 0;
  $("tela-app").hidden = true;
  $("tela-login").hidden = false;
  $("login-titulo").textContent = primeiro ? "Criar acesso" : "Entrar";
  $("login-botao").textContent = primeiro ? "Criar acesso" : "Entrar";
  $("login-dica").textContent = primeiro
    ? "Primeiro acesso: este usuário será o administrador do sistema. Só ele poderá criar os demais."
    : "";
  $("login-importar").hidden = !primeiro;
  $("login-senha").autocomplete = primeiro ? "new-password" : "current-password";
  $("login-erro").textContent = "";
  $("form-login").reset();
  $("login-usuario").focus();
}

function entrar(usuario) {
  atual = usuario;
  sessionStorage.setItem(CHAVE_SESSAO, usuario.id);
  $("tela-login").hidden = true;
  $("tela-app").hidden = false;
  $("usuario-logado").textContent = usuario.usuario;
  $("aba-config-btn").hidden = !pode("admin");
  trocarAba("despesas");
  prepararFormulario();
  renderizar();
}

$("form-login").addEventListener("submit", async (e) => {
  e.preventDefault();
  const nome = $("login-usuario").value.trim();
  const hash = await hashSenha($("login-senha").value);

  if (usuarios.length === 0) {
    const admin = {
      id: novoId(), usuario: nome, hash,
      perm: { ver: true, adicionar: true, remover: true, admin: true },
    };
    usuarios.push(admin);
    gravar(CHAVE_USUARIOS, usuarios);
    entrar(admin);
    return;
  }
  const achado = usuarios.find(
    (u) => u.usuario.toLowerCase() === nome.toLowerCase() && u.hash === hash
  );
  if (achado) entrar(achado);
  else $("login-erro").textContent = "Usuário ou senha incorretos. Confira e tente de novo.";
});

$("btn-sair").addEventListener("click", () => {
  sessionStorage.removeItem(CHAVE_SESSAO);
  mostrarLogin();
});

/* ---------- Abas ---------- */
function atualizarTextosDaVisao() {
  const pagas = visao === "pagas";
  $("t-resumo").textContent = pagas ? "Total pago" : "Total";
  $("t-lista").textContent = pagas ? "Despesas pagas" : "Despesas";
  $("th-pago-em").hidden = !pagas;
  $("btn-pagas").hidden = pagas;
  $("btn-nao-pagas").hidden = !pagas;
}

function trocarAba(nome) {
  if (nome === "config" && !pode("admin")) nome = "despesas";
  const lista = nome === "despesas" || nome === "pagas";
  $("aba-despesas").hidden = !lista;
  $("aba-config").hidden = nome !== "config";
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
document.querySelectorAll(".aba").forEach((b) =>
  b.addEventListener("click", () => trocarAba(b.dataset.aba))
);

/* ---------- Formulário de despesa ---------- */
const CAMPO_INPUT = {
  valor: "d-valor", dono: "d-dono", data: "d-data",
  pagamento: "d-pagamento", motivo: "d-motivo", notas: "d-notas",
};

function prepararFormulario() {
  // Marca campos obrigatórios conforme as configurações
  Object.entries(CAMPO_INPUT).forEach(([campo, id]) => {
    $(id).required = !!config[campo];
  });
  document.querySelectorAll("label[data-campo]").forEach((l) =>
    l.classList.toggle("obrig", !!config[l.dataset.campo])
  );

  atualizarPainelForm();

  // Sem "ver todos", o dono é sempre o próprio usuário
  const donoFixo = !pode("ver");
  $("d-dono").value = donoFixo ? atual.usuario : "";
  $("d-dono").readOnly = donoFixo;

  $("d-data").value = hojeISO();
  $("despesa-erro").textContent = "";

  const editando = editandoId !== null;
  $("t-nova").textContent = editando ? "Editar despesa" : "Nova despesa";
  $("btn-salvar").textContent = editando ? "Salvar alterações" : "Adicionar despesa";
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
  $("d-valor").value = d.valor;
  $("d-dono").value = d.dono === "Sem dono" && config.dono === false ? "" : d.dono;
  $("d-data").value = d.data || "";
  $("d-pagamento").value = d.pagamento || "";
  $("d-motivo").value = d.motivo || "";
  $("d-notas").value = d.notas || "";
  const reduzir = window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  $("painel-nova").scrollIntoView({ behavior: reduzir ? "auto" : "smooth", block: "start" });
  $("d-valor").focus({ preventScroll: true });
}

function sairModoEdicao() {
  editandoId = null;
  $("form-despesa").reset();
  prepararFormulario();
}
$("btn-cancelar-edicao").addEventListener("click", sairModoEdicao);

$("form-despesa").addEventListener("submit", (e) => {
  e.preventDefault();
  const editando = editandoId !== null;
  if (editando ? !pode("editar") : !pode("adicionar")) return;

  const valor = parseFloat($("d-valor").value);
  if (!(valor > 0)) {
    $("despesa-erro").textContent = "Informe um valor maior que zero.";
    return;
  }
  const dono = pode("ver") ? $("d-dono").value.trim() : atual.usuario;
  const dados = {
    valor: Math.round(valor * 100) / 100,
    dono: dono || "Sem dono",
    data: $("d-data").value,
    pagamento: $("d-pagamento").value,
    motivo: $("d-motivo").value.trim(),
    notas: $("d-notas").value.trim(),
  };

  if (editando) {
    const existente = despesas.find((x) => x.id === editandoId);
    if (existente) Object.assign(existente, dados);
  } else {
    despesas.push({ id: novoId(), ...dados, pago: false, pagoEm: "" });
  }
  gravar(CHAVE_DESPESAS, despesas);
  editandoId = null;
  e.target.reset();
  prepararFormulario();
  if (!editando) $("d-valor").focus();
  renderizar();
});

$("corpo-tabela").addEventListener("click", (e) => {
  const btnEditar = e.target.closest("[data-editar]");
  if (btnEditar) {
    const d = despesas.find((x) => x.id === btnEditar.dataset.editar);
    if (d) entrarModoEdicao(d);
    return;
  }
  const btnRemover = e.target.closest("[data-remover]");
  if (!btnRemover || !pode("remover")) return;
  if (!confirm("Remover esta despesa?")) return;
  const id = btnRemover.dataset.remover;
  despesas = despesas.filter((d) => d.id !== id);
  selecionadas.delete(id);
  if (editandoId === id) sairModoEdicao();
  gravar(CHAVE_DESPESAS, despesas);
  renderizar();
});

/* ---------- Seleção e "Pagas" ---------- */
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

function marcarPagas(pagas) {
  if (!pode("editar") || selecionadas.size === 0) return;
  const hoje = hojeISO();
  despesas.forEach((d) => {
    if (selecionadas.has(d.id)) {
      d.pago = pagas;
      d.pagoEm = pagas ? hoje : "";
    }
  });
  gravar(CHAVE_DESPESAS, despesas);
  selecionadas.clear();
  renderizar();
}
$("btn-pagas").addEventListener("click", () => marcarPagas(true));
$("btn-nao-pagas").addEventListener("click", () => marcarPagas(false));

function atualizarBarraSelecao() {
  const podeEditar = pode("editar");
  $("barra-selecao").hidden = !podeEditar;
  $("th-sel").hidden = !podeEditar;
  const n = selecionadas.size;
  $("contagem-selecao").textContent =
    n === 0 ? "Nenhuma despesa selecionada"
    : n === 1 ? "1 despesa selecionada"
    : `${n} despesas selecionadas`;
  $("btn-pagas").disabled = n === 0;
  $("btn-nao-pagas").disabled = n === 0;
  const todas = $("sel-todas");
  todas.checked = ultimaLista.length > 0 && n === ultimaLista.length;
  todas.indeterminate = n > 0 && n < ultimaLista.length;
  todas.disabled = ultimaLista.length === 0;
}

/* ---------- Filtros ---------- */
["f-dono", "f-pagamento", "f-min", "f-max", "f-de", "f-ate"].forEach((id) =>
  $(id).addEventListener("input", renderizar)
);
function limparFiltros() {
  ["f-dono", "f-pagamento", "f-min", "f-max", "f-de", "f-ate"].forEach((id) => { $(id).value = ""; });
}
$("f-limpar").addEventListener("click", () => {
  limparFiltros();
  renderizar();
});

function despesasVisiveis() {
  const pagas = visao === "pagas";
  let base = despesas;
  if (!pode("ver")) {
    const nome = atual.usuario.toLowerCase();
    base = despesas.filter((d) => d.dono.toLowerCase() === nome);
  }
  return base.filter((d) => !!d.pago === pagas);
}

function despesasFiltradas(base) {
  const dono = $("f-dono").value;
  const pag = $("f-pagamento").value;
  const min = $("f-min").value === "" ? null : parseFloat($("f-min").value);
  const max = $("f-max").value === "" ? null : parseFloat($("f-max").value);
  const de = $("f-de").value;
  const ate = $("f-ate").value;
  return base.filter(
    (d) =>
      (!dono || d.dono === dono) &&
      (!pag || d.pagamento === pag) &&
      (min === null || d.valor >= min) &&
      (max === null || d.valor <= max) &&
      (!de || (d.data && d.data >= de)) &&
      (!ate || (d.data && d.data <= ate))
  );
}

/* ---------- Renderização das despesas ---------- */
function celula(texto, classe, rotulo) {
  const td = document.createElement("td");
  if (classe) td.className = classe;
  if (rotulo) td.dataset.label = rotulo;
  td.textContent = texto; // textContent evita injeção de HTML
  return td;
}

function atualizarListaDeDonos(base) {
  const nomes = [...new Set(base.map((d) => d.dono))].sort((a, b) => a.localeCompare(b, "pt-BR"));
  const select = $("f-dono");
  const atualSel = select.value;
  select.replaceChildren(new Option("Todos", ""));
  nomes.forEach((n) => select.append(new Option(n, n)));
  select.value = nomes.includes(atualSel) ? atualSel : "";
  $("donos-existentes").replaceChildren(...nomes.map((n) => new Option(n)));
}

function renderizarResumo(lista, totalBase) {
  const total = lista.reduce((s, d) => s + d.valor, 0);
  $("total-geral").textContent = moeda.format(total);
  $("total-info").textContent =
    lista.length === totalBase
      ? `${lista.length} despesa${lista.length === 1 ? "" : "s"}`
      : `${lista.length} de ${totalBase} despesas (filtro ativo)`;

  const porDono = {};
  lista.forEach((d) => { porDono[d.dono] = (porDono[d.dono] || 0) + d.valor; });
  const linhas = Object.entries(porDono).sort((a, b) => b[1] - a[1]);
  const maior = linhas.length ? linhas[0][1] : 0;

  $("lista-donos").replaceChildren(
    ...linhas.map(([dono, soma]) => {
      const li = document.createElement("li");
      li.className = "dono-linha";

      const nome = document.createElement("span");
      nome.className = "dono-nome";
      nome.textContent = dono;
      nome.title = dono;

      const barra = document.createElement("div");
      barra.className = "barra";
      const preench = document.createElement("span");
      preench.style.width = (maior ? (soma / maior) * 100 : 0) + "%";
      barra.append(preench);

      const valor = document.createElement("span");
      valor.className = "dono-valor";
      valor.textContent = moeda.format(soma);

      li.append(nome, barra, valor);
      return li;
    })
  );
}

function renderizarTabela(lista, totalBase) {
  const ordenada = [...lista].sort((a, b) => (b.data || "").localeCompare(a.data || ""));
  const podeRemover = pode("remover");
  const podeEditar = pode("editar");
  const pagas = visao === "pagas";

  $("corpo-tabela").replaceChildren(
    ...ordenada.map((d) => {
      const tr = document.createElement("tr");
      tr.classList.toggle("selecionada", selecionadas.has(d.id));

      if (podeEditar) {
        const td = document.createElement("td");
        td.className = "col-sel";
        td.dataset.label = "Selecionar";
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.className = "sel-linha";
        cb.dataset.id = d.id;
        cb.checked = selecionadas.has(d.id);
        cb.setAttribute("aria-label", `Selecionar despesa: ${d.motivo || d.dono}`);
        td.append(cb);
        tr.append(td);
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

      const acao = document.createElement("td");
      acao.className = "acoes-linha";
      if (podeEditar) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn-editar";
        btn.textContent = "Editar";
        btn.dataset.editar = d.id;
        acao.append(btn);
      }
      if (podeRemover) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn-remover";
        btn.textContent = "Remover";
        btn.dataset.remover = d.id;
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
      ? "Nenhuma despesa corresponde aos filtros. Ajuste ou limpe os filtros."
      : pagas
        ? "Nenhuma despesa paga ainda. Na aba Despesas, selecione e clique em Pagas."
        : "Nenhuma despesa em aberto.";
  } else {
    vazio.hidden = true;
  }
}

function renderizar() {
  if (!atual) return;
  const base = despesasVisiveis();
  atualizarListaDeDonos(base);
  const lista = despesasFiltradas(base);
  ultimaLista = lista;

  // A seleção só vale para o que está visível: nada some por filtro sem o usuário perceber
  const idsVisiveis = new Set(lista.map((d) => d.id));
  [...selecionadas].forEach((id) => { if (!idsVisiveis.has(id)) selecionadas.delete(id); });

  renderizarResumo(lista, base.length);
  renderizarTabela(lista, base.length);
  atualizarBarraSelecao();
}

/* ---------- Configurações (somente administrador) ---------- */
function renderizarConfig() {
  // Campos obrigatórios
  const caixa = $("lista-obrigatorios");
  caixa.replaceChildren(
    ...Object.entries(CAMPOS).map(([campo, rotulo]) => {
      const label = document.createElement("label");
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = !!config[campo];
      if (campo === "valor") cb.disabled = true; // o valor é sempre obrigatório
      cb.addEventListener("change", () => {
        config[campo] = cb.checked;
        gravar(CHAVE_CONFIG, config);
        prepararFormulario();
      });
      label.append(cb, document.createTextNode(rotulo + (campo === "valor" ? " (sempre obrigatório)" : "")));
      return label;
    })
  );

  // Usuários
  $("corpo-usuarios").replaceChildren(
    ...usuarios.map((u) => {
      const tr = document.createElement("tr");
      const eu = u.id === atual.id;

      const nome = document.createElement("td");
      nome.dataset.label = "Usuário";
      nome.textContent = u.usuario;
      if (eu) {
        const marca = document.createElement("span");
        marca.className = "voce";
        marca.textContent = " (você)";
        nome.append(marca);
      }
      tr.append(nome);

      PERMISSOES.forEach(([chave, rotuloPerm]) => {
        const td = document.createElement("td");
        td.className = "centro";
        td.dataset.label = rotuloPerm;
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.checked = !!u.perm[chave];
        cb.disabled = eu; // evita o administrador se bloquear
        cb.setAttribute("aria-label", `${PERMISSOES.find((p) => p[0] === chave)[1]} para ${u.usuario}`);
        cb.addEventListener("change", () => {
          u.perm[chave] = cb.checked;
          gravar(CHAVE_USUARIOS, usuarios);
        });
        td.append(cb);
        tr.append(td);
      });

      const acao = document.createElement("td");
      if (!eu) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn-remover";
        btn.textContent = "Excluir";
        btn.addEventListener("click", () => {
          if (!confirm(`Excluir o usuário "${u.usuario}"? As despesas dele continuam salvas.`)) return;
          usuarios = usuarios.filter((x) => x.id !== u.id);
          gravar(CHAVE_USUARIOS, usuarios);
          renderizarConfig();
        });
        acao.append(btn);
      }
      tr.append(acao);
      return tr;
    })
  );
}

$("form-usuario").addEventListener("submit", async (e) => {
  e.preventDefault();
  if (!pode("admin")) return;
  const nome = $("u-nome").value.trim();
  const erro = $("usuario-erro");

  if (usuarios.some((u) => u.usuario.toLowerCase() === nome.toLowerCase())) {
    erro.textContent = "Já existe um usuário com esse nome. Escolha outro.";
    return;
  }
  usuarios.push({
    id: novoId(),
    usuario: nome,
    hash: await hashSenha($("u-senha").value),
    perm: {
      ver: $("u-ver").checked,
      adicionar: $("u-adicionar").checked,
      editar: $("u-editar").checked,
      remover: $("u-remover").checked,
      admin: $("u-admin").checked,
    },
  });
  gravar(CHAVE_USUARIOS, usuarios);
  e.target.reset();
  $("u-adicionar").checked = true;
  erro.textContent = "";
  renderizarConfig();
});

/* ---------- Backup: levar os dados para outro aparelho ---------- */
function exportarBackup() {
  if (!pode("admin")) return;
  const dados = { versao: 1, exportadoEm: new Date().toISOString(), usuarios, despesas, config };
  const blob = new Blob([JSON.stringify(dados, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `backup-despesas-${hojeISO()}.json`;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function backupValido(o) {
  return !!o &&
    Array.isArray(o.usuarios) && o.usuarios.length > 0 &&
    o.usuarios.every((u) => u && typeof u.id === "string" && typeof u.usuario === "string" &&
      typeof u.hash === "string" && u.perm && typeof u.perm === "object") &&
    o.usuarios.some((u) => u.perm.admin) &&
    Array.isArray(o.despesas) &&
    o.despesas.every((d) => d && typeof d.id === "string" && typeof d.valor === "number" &&
      typeof d.dono === "string");
}

$("btn-exportar").addEventListener("click", exportarBackup);
function escolherBackup() {
  $("arquivo-backup").value = "";
  $("arquivo-backup").click();
}
$("btn-importar").addEventListener("click", escolherBackup);
$("btn-importar-login").addEventListener("click", escolherBackup);

$("arquivo-backup").addEventListener("change", async (e) => {
  const arquivo = e.target.files[0];
  if (!arquivo) return;
  // Importar só é permitido ao administrador, ou num aparelho ainda sem usuários
  if (atual ? !pode("admin") : usuarios.length > 0) return;

  let dados;
  try {
    dados = JSON.parse(await arquivo.text());
  } catch { dados = null; }
  if (!backupValido(dados)) {
    alert("Esse arquivo não é um backup válido deste sistema.");
    return;
  }
  if (!confirm("Importar este backup substitui todos os dados deste aparelho. Continuar?")) return;

  usuarios = dados.usuarios;
  despesas = dados.despesas;
  config = { ...OBRIGATORIOS_PADRAO, ...(dados.config || {}), valor: true };
  gravar(CHAVE_USUARIOS, usuarios);
  gravar(CHAVE_DESPESAS, despesas);
  gravar(CHAVE_CONFIG, config);
  sessionStorage.removeItem(CHAVE_SESSAO);
  mostrarLogin();
  $("login-dica").textContent = "Backup importado. Entre com um usuário que existia no outro aparelho.";
});

/* ---------- Início ---------- */
const idSessao = sessionStorage.getItem(CHAVE_SESSAO);
const logado = usuarios.find((u) => u.id === idSessao);
if (logado) entrar(logado);
else mostrarLogin();
