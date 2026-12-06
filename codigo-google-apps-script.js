// =============================================================================
// COLE TODO ESTE CÓDIGO no editor do Google Apps Script da sua planilha.
// Veja o passo a passo em COMO-CONFIGURAR.md
//
// Segurança:
// - Toda ação (exceto status, login e primeiro acesso) exige um token de
//   sessão válido, criado no login e com validade de 7 dias.
// - Permissões são conferidas aqui no servidor, não só na tela.
// - Senhas novas usam hash com salt e iterações; hashes antigos (SHA-256
//   puro) continuam aceitos no login e são atualizados automaticamente.
// =============================================================================

const ABA_DESPESAS = "Despesas";
const ABA_USUARIOS = "Usuarios";
const ABA_CONFIG   = "Config";
const ABA_SESSOES  = "Sessoes";
const ABA_RECORRENTES = "Recorrentes";

const CAB_DESPESAS = ["id","valor","dono","data","pagamento","motivo","notas","pago","pagoEm","compartilhadoCom","categoria","vencimento","donoId","grupoId","parcelaAtual","totalParcelas","excluidaEm"];
const CAB_USUARIOS = ["id","usuario","hash","perm_ver","perm_despesas","perm_pagas","perm_adicionar","perm_editar","perm_remover","perm_admin","perm_verUsuarios"];
const CAB_CONFIG   = ["chave","valor"];
const CAB_SESSOES  = ["tokenHash","usuarioId","expiraEm","criadaEm"];
const CAB_RECORRENTES = ["id","valor","dono","donoId","categoria","pagamento","motivo","notas","diaVencimento","ativa","ultimaGeracao","criadaPorId"];
const CATEGORIAS_PADRAO = ["Moradia","Mercado","Transporte","Saúde","Lazer","Educação","Assinaturas","Outros"];
const LIXEIRA_DIAS = 30;

const PAGAMENTOS_VALIDOS = ["debito","credito","pix","dinheiro","depois"];
const SESSAO_DIAS = 7;
const SENHA_MIN = 8;
const HASH_ITERACOES = 5000;
const LOGIN_MAX_FALHAS = 10;
const LOGIN_BLOQUEIO_SEG = 900; // 15 minutos

// ---------- Utilitários de planilha ----------

function abaOuCriar(nome, cabecalho) {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  let aba   = ss.getSheetByName(nome);
  if (!aba) {
    aba = ss.insertSheet(nome);
    if (cabecalho) aba.appendRow(cabecalho);
    return aba;
  }
  if (cabecalho && aba.getLastRow() > 0) {
    const cabAtual = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0].map(String);
    cabecalho.forEach((col) => {
      if (!cabAtual.includes(col)) {
        aba.getRange(1, aba.getLastColumn() + 1).setValue(col);
      }
    });
  }
  return aba;
}

function todasAsLinhas(aba) {
  const dados = aba.getDataRange().getValues();
  if (dados.length <= 1) return [];
  const cab = dados[0];
  return dados.slice(1).map((linha) => {
    const obj = {};
    cab.forEach((col, i) => { obj[col] = linha[i]; });
    return obj;
  });
}

function resposta(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function erro(msg, cod) {
  return resposta({ erro: msg, cod: cod || 400 });
}

function comTrava(fn) {
  const trava = LockService.getScriptLock();
  trava.waitLock(30000);
  try { return fn(); } finally { trava.releaseLock(); }
}

function paraDataISO(valor) {
  if (!valor) return "";
  if (typeof valor === "string" && /^\d{4}-\d{2}-\d{2}$/.test(valor)) return valor;
  const d = (valor instanceof Date) ? valor : new Date(valor);
  if (isNaN(d.getTime())) return "";
  const ano = d.getFullYear();
  const mes = String(d.getMonth() + 1).padStart(2, "0");
  const dia = String(d.getDate()).padStart(2, "0");
  return ano + "-" + mes + "-" + dia;
}

function dataISOValida(v) {
  if (typeof v !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(v)) return false;
  const partes = v.split("-").map(Number);
  const dt = new Date(Date.UTC(partes[0], partes[1] - 1, partes[2]));
  return dt.getUTCFullYear() === partes[0] && dt.getUTCMonth() === partes[1] - 1 && dt.getUTCDate() === partes[2];
}

function texto(v, max) {
  return String(v == null ? "" : v).trim().slice(0, max);
}

function inicializarPlanilha() {
  abaOuCriar(ABA_DESPESAS, CAB_DESPESAS);
  abaOuCriar(ABA_USUARIOS, CAB_USUARIOS);
  abaOuCriar(ABA_CONFIG,   CAB_CONFIG);
  abaOuCriar(ABA_SESSOES,  CAB_SESSOES);
  abaOuCriar(ABA_RECORRENTES, CAB_RECORRENTES);
}

// ---------- Hash de senha ----------

function sha256Hex(valor) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, valor, Utilities.Charset.UTF_8);
  return bytes.map((b) => ("0" + (b & 0xff).toString(16)).slice(-2)).join("");
}

function compararSeguro(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let dif = 0;
  for (let i = 0; i < a.length; i++) dif |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return dif === 0;
}

function novoHashSenha(senha) {
  const salt = Utilities.getUuid().replace(/-/g, "");
  let h = sha256Hex(salt + ":" + senha);
  for (let i = 1; i < HASH_ITERACOES; i++) h = sha256Hex(h + ":" + salt);
  return "v2$" + salt + "$" + HASH_ITERACOES + "$" + h;
}

// Retorna { ok, legado } — legado = hash antigo, deve ser atualizado.
function verificarSenha(senha, armazenado) {
  armazenado = String(armazenado || "");
  if (armazenado.indexOf("v2$") === 0) {
    const partes = armazenado.split("$");
    if (partes.length !== 4) return { ok: false, legado: false };
    const salt = partes[1];
    const iter = Math.min(parseInt(partes[2], 10) || 0, 20000);
    if (!salt || iter < 1) return { ok: false, legado: false };
    let h = sha256Hex(salt + ":" + senha);
    for (let i = 1; i < iter; i++) h = sha256Hex(h + ":" + salt);
    return { ok: compararSeguro(h, partes[3]), legado: false };
  }
  return { ok: compararSeguro(sha256Hex(senha), armazenado), legado: true };
}

function validarSenhaNova(senha) {
  return typeof senha === "string" && senha.length >= SENHA_MIN && senha.length <= 128;
}

// ---------- Usuários ----------

function lerUsuarios() {
  const aba = abaOuCriar(ABA_USUARIOS, CAB_USUARIOS);
  return todasAsLinhas(aba).map((l) => ({
    id:      String(l.id),
    usuario: String(l.usuario),
    hash:    String(l.hash),
    perm: {
      ver:         l.perm_ver       === true || l.perm_ver       === "true",
      despesas:    l.perm_despesas  === undefined || l.perm_despesas  === "" ? true : l.perm_despesas  === true || l.perm_despesas  === "true",
      pagas:       l.perm_pagas     === undefined || l.perm_pagas     === "" ? true : l.perm_pagas     === true || l.perm_pagas     === "true",
      adicionar:   l.perm_adicionar === true || l.perm_adicionar === "true",
      editar:      l.perm_editar    === true || l.perm_editar    === "true",
      remover:     l.perm_remover   === true || l.perm_remover   === "true",
      admin:       l.perm_admin     === true || l.perm_admin     === "true",
      verUsuarios: (function() {
        const v = l.perm_verUsuarios;
        if (!v || v === "" || v === "undefined") return [];
        try { const r = JSON.parse(String(v)); return Array.isArray(r) ? r.map(String) : []; } catch (e) { return []; }
      })(),
    },
  }));
}

function gravarUsuario(u) {
  abaOuCriar(ABA_USUARIOS, CAB_USUARIOS).appendRow([
    u.id, u.usuario, u.hash,
    u.perm.ver, u.perm.despesas, u.perm.pagas,
    u.perm.adicionar, u.perm.editar, u.perm.remover, u.perm.admin,
    JSON.stringify(Array.isArray(u.perm.verUsuarios) ? u.perm.verUsuarios : [])
  ]);
}

function linhaDoUsuario(id) {
  const aba = abaOuCriar(ABA_USUARIOS, CAB_USUARIOS);
  const dados = aba.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === String(id)) return { aba: aba, linha: i + 1 };
  }
  return null;
}

function pode(u, permissao) {
  return !!u && (u.perm.admin === true || u.perm[permissao] === true);
}

function usuarioPublico(u) {
  return { id: u.id, usuario: u.usuario, perm: u.perm };
}

// ---------- Sessões ----------

function limparSessoesExpiradas() {
  const aba = abaOuCriar(ABA_SESSOES, CAB_SESSOES);
  const dados = aba.getDataRange().getValues();
  const agora = Date.now();
  for (let i = dados.length - 1; i >= 1; i--) {
    const exp = new Date(dados[i][2]).getTime();
    if (!exp || exp <= agora) aba.deleteRow(i + 1);
  }
}

function criarSessao(usuarioId) {
  limparSessoesExpiradas();
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "");
  const expiraEm = new Date(Date.now() + SESSAO_DIAS * 24 * 60 * 60 * 1000);
  abaOuCriar(ABA_SESSOES, CAB_SESSOES).appendRow([
    sha256Hex(token), String(usuarioId), expiraEm.toISOString(), new Date().toISOString()
  ]);
  return { token: token, expiraEm: expiraEm.toISOString() };
}

// Retorna o usuário da sessão ou null. O token em si nunca fica na planilha,
// só o hash dele.
function autenticar(corpo) {
  const token = corpo && typeof corpo.token === "string" ? corpo.token : "";
  if (!/^[a-f0-9]{32,128}$/i.test(token)) return null;
  const hash = sha256Hex(token);
  const sessoes = todasAsLinhas(abaOuCriar(ABA_SESSOES, CAB_SESSOES));
  const sessao = sessoes.find((s) => compararSeguro(String(s.tokenHash), hash));
  if (!sessao) return null;
  if (!(new Date(sessao.expiraEm).getTime() > Date.now())) return null;
  return lerUsuarios().find((u) => u.id === String(sessao.usuarioId)) || null;
}

function encerrarSessao(token) {
  if (typeof token !== "string" || !token) return;
  const hash = sha256Hex(token);
  const aba = abaOuCriar(ABA_SESSOES, CAB_SESSOES);
  const dados = aba.getDataRange().getValues();
  for (let i = dados.length - 1; i >= 1; i--) {
    if (compararSeguro(String(dados[i][0]), hash)) aba.deleteRow(i + 1);
  }
}

function encerrarSessoesDoUsuario(usuarioId) {
  const aba = abaOuCriar(ABA_SESSOES, CAB_SESSOES);
  const dados = aba.getDataRange().getValues();
  for (let i = dados.length - 1; i >= 1; i--) {
    if (String(dados[i][1]) === String(usuarioId)) aba.deleteRow(i + 1);
  }
}

// ---------- Despesas ----------

function lerDespesas() {
  const aba = abaOuCriar(ABA_DESPESAS, CAB_DESPESAS);
  return todasAsLinhas(aba).map((l) => ({
    id:               String(l.id),
    valor:            parseFloat(l.valor) || 0,
    dono:             String(l.dono),
    data:             paraDataISO(l.data),
    pagamento:        String(l.pagamento),
    motivo:           String(l.motivo),
    notas:            String(l.notas),
    pago:             l.pago === true || l.pago === "true",
    pagoEm:           paraDataISO(l.pagoEm),
    compartilhadoCom: (function() {
      const v = l.compartilhadoCom;
      if (!v || v === "" || v === "undefined") return [];
      try { const r = JSON.parse(String(v)); return Array.isArray(r) ? r.map(String) : []; } catch (e) { return []; }
    })(),
    categoria:     l.categoria ? String(l.categoria) : "",
    vencimento:    paraDataISO(l.vencimento),
    donoId:        l.donoId ? String(l.donoId) : "",
    grupoId:       l.grupoId ? String(l.grupoId) : "",
    parcelaAtual:  parseInt(l.parcelaAtual, 10) || 0,
    totalParcelas: parseInt(l.totalParcelas, 10) || 0,
    excluidaEm:    l.excluidaEm ? String(l.excluidaEm) : "",
  }));
}

function podeVerDespesa(u, d, usuarios) {
  if (u.perm.admin || u.perm.ver) return true;
  if (d.donoId && d.donoId === u.id) return true;
  if (d.dono.toLowerCase() === u.usuario.toLowerCase()) return true;
  if (d.compartilhadoCom.includes(u.id)) return true;
  if (u.perm.verUsuarios.length > 0) {
    if (d.donoId && u.perm.verUsuarios.includes(d.donoId)) return true;
    const donoUser = usuarios.find((x) => x.usuario.toLowerCase() === d.dono.toLowerCase());
    if (donoUser && u.perm.verUsuarios.includes(donoUser.id)) return true;
  }
  return false;
}

function indiceColuna(aba, nome) {
  const cab = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0].map(String);
  return cab.indexOf(nome) + 1; // 0 se nao existir
}
function gravarCelula(aba, linha, nomeColuna, valor) {
  const col = indiceColuna(aba, nomeColuna);
  if (col > 0) aba.getRange(linha, col).setValue(valor);
}

function linhaDaDespesa(id) {
  const aba = abaOuCriar(ABA_DESPESAS, CAB_DESPESAS);
  const dados = aba.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === String(id)) return { aba: aba, linha: i + 1, valores: dados[i] };
  }
  return null;
}

// Valida e normaliza os campos de uma despesa. Retorna { dados } ou { erro }.
function validarDespesa(corpo, u, usuarios, config, donoAtual, categoriaAtual) {
  const valor = parseFloat(corpo.valor);
  if (!isFinite(valor) || valor <= 0 || valor > 1000000000) {
    return { erro: "Informe um valor maior que zero." };
  }
  const dados = {
    valor:     Math.round(valor * 100) / 100,
    dono:      texto(corpo.dono, 80),
    data:      texto(corpo.data, 10),
    pagamento: texto(corpo.pagamento, 20),
    motivo:    texto(corpo.motivo, 120),
    notas:     texto(corpo.notas, 1000),
    categoria: texto(corpo.categoria, 40),
    vencimento: texto(corpo.vencimento, 10),
  };
  if (dados.data && !dataISOValida(dados.data)) return { erro: "Data inválida." };
  if (dados.pagamento && PAGAMENTOS_VALIDOS.indexOf(dados.pagamento) === -1) {
    return { erro: "Forma de pagamento inválida." };
  }
  if (dados.vencimento && !dataISOValida(dados.vencimento)) return { erro: "Vencimento inválido." };
  if (dados.categoria) {
    const cats = (config.categorias || []).concat(categoriaAtual ? [categoriaAtual] : []);
    if (!cats.some((c) => c.toLowerCase() === dados.categoria.toLowerCase())) {
      return { erro: "Categoria não cadastrada." };
    }
  }
  if (!pode(u, "ver")) {
    // Quem não vê as despesas de todos só registra em nome próprio
    // (ao editar, mantém o dono original da despesa).
    dados.dono = donoAtual || u.usuario;
  } else if (dados.dono) {
    const permitidos = (config.donos || []).concat(usuarios.map((x) => x.usuario));
    if (donoAtual) permitidos.push(donoAtual);
    const ok = permitidos.some((n) => n.toLowerCase() === dados.dono.toLowerCase());
    if (!ok) return { erro: "Dono da despesa não cadastrado." };
  }
  const obrigatorios = { dono: "dono", data: "data", pagamento: "pagamento", motivo: "motivo", notas: "anotações", categoria: "categoria", vencimento: "vencimento" };
  for (const campo in obrigatorios) {
    if (config[campo] && !dados[campo]) {
      return { erro: "Preencha o campo obrigatório: " + obrigatorios[campo] + "." };
    }
  }
  if (!dados.dono) dados.dono = "Sem dono";
  const donoUser = usuarios.find((x) => x.usuario.toLowerCase() === dados.dono.toLowerCase());
  dados.donoId = donoUser ? donoUser.id : "";
  return { dados: dados };
}

// ---------- Configurações ----------

function lerConfig() {
  const aba = abaOuCriar(ABA_CONFIG, CAB_CONFIG);
  const cfg = { valor: true, dono: true, data: true, pagamento: true, motivo: true, notas: false, categoria: false, vencimento: false, donos: [], categorias: CATEGORIAS_PADRAO.slice() };
  todasAsLinhas(aba).forEach((l) => {
    if (l.chave === "categorias") {
      try { const r = (l.valor && l.valor !== "undefined") ? JSON.parse(String(l.valor)) : null;
        if (Array.isArray(r)) cfg.categorias = r.map(String); } catch (e) { /* mantem padrao */ }
      return;
    }
    if (l.chave === "donos") {
      try { cfg.donos = (l.valor && l.valor !== "undefined") ? JSON.parse(String(l.valor)) : []; }
      catch (e) { cfg.donos = []; }
      if (!Array.isArray(cfg.donos)) cfg.donos = [];
      return;
    }
    if (l.chave in cfg && typeof cfg[l.chave] === "boolean") {
      cfg[l.chave] = l.valor === true || l.valor === "true";
    }
  });
  cfg.valor = true;
  return cfg;
}

function gravarConfig(cfg) {
  const aba = abaOuCriar(ABA_CONFIG, CAB_CONFIG);
  if (aba.getLastRow() > 1) aba.getRange(2, 1, aba.getLastRow() - 1, 2).clearContent();
  ["dono", "data", "pagamento", "motivo", "notas", "categoria", "vencimento"].forEach((k) => aba.appendRow([k, !!cfg[k]]));
  aba.appendRow(["donos", JSON.stringify(Array.isArray(cfg.donos) ? cfg.donos : [])]);
  aba.appendRow(["categorias", JSON.stringify(Array.isArray(cfg.categorias) ? cfg.categorias : CATEGORIAS_PADRAO)]);
}

// ---------- Despesas recorrentes ----------

function lerRecorrentes() {
  const aba = abaOuCriar(ABA_RECORRENTES, CAB_RECORRENTES);
  return todasAsLinhas(aba).map((l) => ({
    id:             String(l.id),
    valor:          parseFloat(l.valor) || 0,
    dono:           String(l.dono),
    donoId:         l.donoId ? String(l.donoId) : "",
    categoria:      l.categoria ? String(l.categoria) : "",
    pagamento:      String(l.pagamento),
    motivo:         String(l.motivo),
    notas:          String(l.notas),
    diaVencimento:  Math.min(Math.max(parseInt(l.diaVencimento, 10) || 1, 1), 31),
    ativa:          l.ativa === true || l.ativa === "true",
    ultimaGeracao:  l.ultimaGeracao ? String(l.ultimaGeracao) : "",
    criadaPorId:    l.criadaPorId ? String(l.criadaPorId) : "",
  }));
}

function mesAtualISO() {
  const d = new Date();
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0");
}
function somarMeses(mesISO, n) {
  const partes = mesISO.split("-").map(Number);
  const total = partes[0] * 12 + (partes[1] - 1) + n;
  return Math.floor(total / 12) + "-" + String((total % 12) + 1).padStart(2, "0");
}
function dataNoMes(mesISO, dia) {
  const partes = mesISO.split("-").map(Number);
  const ultimo = new Date(partes[0], partes[1], 0).getDate();
  return mesISO + "-" + String(Math.min(dia, ultimo)).padStart(2, "0");
}

function linhaDespesaCompleta(id, dados, extra) {
  extra = extra || {};
  return [
    id, dados.valor, dados.dono, dados.data, dados.pagamento,
    dados.motivo, dados.notas, false, "", "[]",
    dados.categoria || "", dados.vencimento || "", dados.donoId || "",
    extra.grupoId || "", extra.parcelaAtual || "", extra.totalParcelas || "", ""
  ];
}

// Gera as despesas dos meses que faltam para cada recorrente ativa.
// Roda ao carregar os dados; o grupoId evita duplicar se ja foi gerada
// (inclusive se a despesa gerada estiver na lixeira).
function gerarRecorrentes() {
  const recorrentes = lerRecorrentes().filter((r) => r.ativa);
  if (!recorrentes.length) return;
  const existentes = lerDespesas();
  const abaDespesas = abaOuCriar(ABA_DESPESAS, CAB_DESPESAS);
  const abaRec = abaOuCriar(ABA_RECORRENTES, CAB_RECORRENTES);
  const mesAtual = mesAtualISO();
  recorrentes.forEach((r) => {
    let mes = r.ultimaGeracao ? somarMeses(r.ultimaGeracao, 1) : mesAtual;
    if (mes < somarMeses(mesAtual, -11)) mes = somarMeses(mesAtual, -11);
    let gerouAte = r.ultimaGeracao;
    while (mes <= mesAtual) {
      const jaExiste = existentes.some((d) => d.grupoId === r.id && d.data.slice(0, 7) === mes);
      if (!jaExiste) {
        const data = dataNoMes(mes, r.diaVencimento);
        abaDespesas.appendRow(linhaDespesaCompleta(Utilities.getUuid(), {
          valor: r.valor, dono: r.dono, donoId: r.donoId, data: data,
          pagamento: r.pagamento, motivo: r.motivo, notas: r.notas,
          categoria: r.categoria, vencimento: data,
        }, { grupoId: r.id }));
      }
      gerouAte = mes;
      mes = somarMeses(mes, 1);
    }
    if (gerouAte && gerouAte !== r.ultimaGeracao) {
      const dadosRec = abaRec.getDataRange().getValues();
      for (let i = 1; i < dadosRec.length; i++) {
        if (String(dadosRec[i][0]) === r.id) gravarCelula(abaRec, i + 1, "ultimaGeracao", gerouAte);
      }
    }
  });
}

// Apaga de vez o que passou do prazo na lixeira.
function limparLixeira() {
  const limite = Date.now() - LIXEIRA_DIAS * 24 * 60 * 60 * 1000;
  const aba = abaOuCriar(ABA_DESPESAS, CAB_DESPESAS);
  const colExcluida = indiceColuna(aba, "excluidaEm");
  if (!colExcluida) return;
  const dados = aba.getDataRange().getValues();
  for (let i = dados.length - 1; i >= 1; i--) {
    const quando = dados[i][colExcluida - 1];
    if (quando && new Date(quando).getTime() < limite) aba.deleteRow(i + 1);
  }
}

// ---------- Roteador principal ----------

function doGet(e) {
  try {
    inicializarPlanilha();
    const acao = (e.parameter && e.parameter.acao) || "";
    // Só o status é público. Dados e backup exigem POST com token,
    // para o token não viajar na URL.
    if (acao === "status") return resposta({ temUsuarios: lerUsuarios().length > 0 });
    return erro("Ação desconhecida");
  } catch (ex) {
    return erro("Erro interno: " + ex.message, 500);
  }
}

function doPost(e) {
  try {
    inicializarPlanilha();
    let corpo;
    try { corpo = JSON.parse((e.postData && e.postData.contents) || "{}"); }
    catch (ex) { return erro("Pedido inválido."); }
    const acao = corpo.acao || "";

    if (acao === "login")           return comTrava(() => handleLogin(corpo));
    if (acao === "primeiro-acesso") return comTrava(() => handlePrimeiroAcesso(corpo));
    if (acao === "logout") {
      return comTrava(() => { encerrarSessao(corpo.token); return resposta({ ok: true }); });
    }
    if (acao === "importar") {
      // Sem nenhum usuário, importar é o caminho de restauração inicial.
      // Com usuários, só administrador autenticado importa.
      if (lerUsuarios().length === 0) return comTrava(() => handleImportar(corpo));
      const admin = autenticar(corpo);
      if (!admin) return erro("Sessão inválida. Faça login novamente.", 401);
      if (!admin.perm.admin) return erro("Sem permissão para importar backup.", 403);
      return comTrava(() => handleImportar(corpo));
    }

    const u = autenticar(corpo);
    if (!u) return erro("Sessão inválida. Faça login novamente.", 401);

    switch (acao) {
      case "dados":                 return comTrava(() => handleDados(u));
      case "backup":                return handleBackup(u);
      case "despesa-adicionar":     return comTrava(() => handleDespesaAdicionar(corpo, u));
      case "despesa-adicionar-varias": return comTrava(() => handleDespesaAdicionarVarias(corpo, u));
      case "despesa-restaurar":     return comTrava(() => handleDespesaRestaurar(corpo, u));
      case "despesa-excluir-definitivo": return comTrava(() => handleDespesaExcluirDefinitivo(corpo, u));
      case "recorrente-alternar":   return comTrava(() => handleRecorrenteAlternar(corpo, u));
      case "recorrente-remover":    return comTrava(() => handleRecorrenteRemover(corpo, u));
      case "despesa-editar":        return comTrava(() => handleDespesaEditar(corpo, u));
      case "despesa-remover":       return comTrava(() => handleDespesaRemover(corpo, u));
      case "despesa-remover-varios":return comTrava(() => handleDespesaRemoverVarios(corpo, u));
      case "despesa-pagar":         return comTrava(() => handleDespesaPagar(corpo, u));
      case "despesa-compartilhar":  return comTrava(() => handleDespesaCompartilhar(corpo, u));
      case "usuario-criar":         return comTrava(() => handleUsuarioCriar(corpo, u));
      case "usuario-editar":        return comTrava(() => handleUsuarioEditar(corpo, u));
      case "usuario-remover":       return comTrava(() => handleUsuarioRemover(corpo, u));
      case "config-salvar":         return comTrava(() => handleConfigSalvar(corpo, u));
      default:                      return erro("Ação desconhecida");
    }
  } catch (ex) {
    return erro("Erro interno: " + ex.message, 500);
  }
}

// ---------- Autenticação ----------

function handleLogin(corpo) {
  const nome = texto(corpo.usuario, 40);
  const senha = typeof corpo.senha === "string" ? corpo.senha.slice(0, 128) : "";
  const cache = CacheService.getScriptCache();
  const chave = "login_" + sha256Hex(nome.toLowerCase()).slice(0, 32);
  const falhas = parseInt(cache.get(chave) || "0", 10) || 0;
  if (falhas >= LOGIN_MAX_FALHAS) {
    return erro("Muitas tentativas. Aguarde alguns minutos e tente de novo.", 429);
  }

  const u = lerUsuarios().find((x) => x.usuario.toLowerCase() === nome.toLowerCase());
  const confere = u ? verificarSenha(senha, u.hash) : { ok: false, legado: false };
  if (!u || !confere.ok) {
    cache.put(chave, String(falhas + 1), LOGIN_BLOQUEIO_SEG);
    return erro("Usuário ou senha incorretos. Confira e tente de novo.", 401);
  }
  cache.remove(chave);

  if (confere.legado) {
    // Atualiza o hash antigo para o formato com salt, sem trocar a senha.
    const pos = linhaDoUsuario(u.id);
    if (pos) pos.aba.getRange(pos.linha, 3).setValue(novoHashSenha(senha));
  }

  const sessao = criarSessao(u.id);
  return resposta({ ok: true, usuario: usuarioPublico(u), token: sessao.token, expiraEm: sessao.expiraEm });
}

function handlePrimeiroAcesso(corpo) {
  if (lerUsuarios().length > 0) return erro("O sistema já tem administrador.", 403);
  const nome = texto(corpo.usuario, 40);
  if (nome.length < 2) return erro("Informe um nome de usuário com ao menos 2 caracteres.");
  if (!validarSenhaNova(corpo.senha)) {
    return erro("A senha precisa ter ao menos " + SENHA_MIN + " caracteres.");
  }
  const novo = {
    id: Utilities.getUuid(),
    usuario: nome,
    hash: novoHashSenha(corpo.senha),
    perm: { ver: true, despesas: true, pagas: true, adicionar: true, editar: true, remover: true, admin: true, verUsuarios: [] },
  };
  gravarUsuario(novo);
  const sessao = criarSessao(novo.id);
  return resposta({ ok: true, usuario: usuarioPublico(novo), token: sessao.token, expiraEm: sessao.expiraEm });
}

// ---------- Dados / backup ----------

function handleDados(u) {
  gerarRecorrentes();
  limparLixeira();
  const usuarios = lerUsuarios();
  const visiveis = lerDespesas().filter((d) => podeVerDespesa(u, d, usuarios));
  const despesas = visiveis.filter((d) => !d.excluidaEm);
  const lixeira = pode(u, "remover") ? visiveis.filter((d) => !!d.excluidaEm) : [];
  const recorrentes = lerRecorrentes().filter((r) =>
    u.perm.admin || u.perm.ver || r.criadaPorId === u.id || r.donoId === u.id);
  const result = { usuario: usuarioPublico(u), despesas: despesas, lixeira: lixeira, recorrentes: recorrentes, config: lerConfig() };
  if (u.perm.admin) {
    result.usuarios = usuarios.map(usuarioPublico);
  } else {
    // Lista básica (id e nome) para compartilhar despesas e mapear donos.
    result.usuarios = usuarios.map((x) => ({ id: x.id, usuario: x.usuario, perm: {} }));
  }
  return resposta(result);
}

function handleBackup(u) {
  if (!u.perm.admin) return erro("Sem permissão para exportar backup.", 403);
  return resposta({
    versao: 1,
    exportadoEm: new Date().toISOString(),
    usuarios: lerUsuarios(),
    despesas: lerDespesas(),
    recorrentes: lerRecorrentes(),
    config: lerConfig(),
  });
}

// ---------- Handlers de despesas ----------

function handleDespesaAdicionar(corpo, u) {
  if (!pode(u, "adicionar")) return erro("Sem permissão para adicionar despesas.", 403);
  const usuarios = lerUsuarios();
  const v = validarDespesa(corpo, u, usuarios, lerConfig(), null, null);
  if (v.erro) return erro(v.erro);
  const id = Utilities.getUuid();
  let grupoId = "";
  if (corpo.recorrente === true) {
    grupoId = Utilities.getUuid();
    const base = v.dados.vencimento || v.dados.data || paraDataISO(new Date());
    abaOuCriar(ABA_RECORRENTES, CAB_RECORRENTES).appendRow([
      grupoId, v.dados.valor, v.dados.dono, v.dados.donoId, v.dados.categoria,
      v.dados.pagamento, v.dados.motivo, v.dados.notas,
      parseInt(base.slice(8, 10), 10) || 1, true, base.slice(0, 7), u.id
    ]);
  }
  abaOuCriar(ABA_DESPESAS, CAB_DESPESAS).appendRow(
    linhaDespesaCompleta(id, v.dados, { grupoId: grupoId }));
  return resposta({ ok: true, id: id });
}

// Parcelas de uma compra: valida tudo antes e grava numa chamada so.
function handleDespesaAdicionarVarias(corpo, u) {
  if (!pode(u, "adicionar")) return erro("Sem permissão para adicionar despesas.", 403);
  if (!Array.isArray(corpo.despesas) || corpo.despesas.length === 0 || corpo.despesas.length > 60) {
    return erro("Lista de parcelas inválida.");
  }
  const usuarios = lerUsuarios();
  const config = lerConfig();
  const validadas = [];
  for (const item of corpo.despesas) {
    const v = validarDespesa(item || {}, u, usuarios, config, null, null);
    if (v.erro) return erro(v.erro);
    validadas.push(v.dados);
  }
  const grupoId = Utilities.getUuid();
  const aba = abaOuCriar(ABA_DESPESAS, CAB_DESPESAS);
  const ids = validadas.map((dados, i) => {
    const id = Utilities.getUuid();
    aba.appendRow(linhaDespesaCompleta(id, dados, {
      grupoId: grupoId, parcelaAtual: i + 1, totalParcelas: validadas.length,
    }));
    return id;
  });
  return resposta({ ok: true, ids: ids });
}

function despesaAcessivel(corpo, u, permissao, incluirExcluida) {
  if (!pode(u, permissao)) return { erro: erro("Sem permissão para esta ação.", 403) };
  const usuarios = lerUsuarios();
  const despesa = lerDespesas().find((d) =>
    d.id === String(corpo.id || "") && (incluirExcluida || !d.excluidaEm));
  if (!despesa || !podeVerDespesa(u, despesa, usuarios)) {
    return { erro: erro("Despesa não encontrada.", 404) };
  }
  return { despesa: despesa, usuarios: usuarios };
}

function handleDespesaEditar(corpo, u) {
  const acesso = despesaAcessivel(corpo, u, "editar");
  if (acesso.erro) return acesso.erro;
  const v = validarDespesa(corpo, u, acesso.usuarios, lerConfig(), acesso.despesa.dono, acesso.despesa.categoria);
  if (v.erro) return erro(v.erro);
  const pos = linhaDaDespesa(acesso.despesa.id);
  if (!pos) return erro("Despesa não encontrada.", 404);
  ["valor","dono","data","pagamento","motivo","notas","categoria","vencimento","donoId"]
    .forEach((campo) => gravarCelula(pos.aba, pos.linha, campo, v.dados[campo]));
  return resposta({ ok: true });
}

function handleDespesaRemover(corpo, u) {
  const acesso = despesaAcessivel(corpo, u, "remover");
  if (acesso.erro) return acesso.erro;
  const pos = linhaDaDespesa(acesso.despesa.id);
  if (!pos) return erro("Despesa não encontrada.", 404);
  gravarCelula(pos.aba, pos.linha, "excluidaEm", new Date().toISOString());
  return resposta({ ok: true });
}

function handleDespesaRestaurar(corpo, u) {
  if (!pode(u, "remover")) return erro("Sem permissão para restaurar despesas.", 403);
  const ids = idsValidos(corpo);
  if (!ids) return erro("Nenhuma despesa selecionada.");
  const usuarios = lerUsuarios();
  const porId = {};
  lerDespesas().forEach((d) => { porId[d.id] = d; });
  for (const id of ids) {
    if (!porId[id] || !porId[id].excluidaEm || !podeVerDespesa(u, porId[id], usuarios)) {
      return erro("Despesa não encontrada na lixeira.", 404);
    }
  }
  ids.forEach((id) => {
    const pos = linhaDaDespesa(id);
    if (pos) gravarCelula(pos.aba, pos.linha, "excluidaEm", "");
  });
  return resposta({ ok: true, restauradas: ids.length });
}

function handleDespesaExcluirDefinitivo(corpo, u) {
  const acesso = despesaAcessivel(corpo, u, "remover", true);
  if (acesso.erro) return acesso.erro;
  if (!acesso.despesa.excluidaEm) return erro("A despesa não está na lixeira.", 400);
  const pos = linhaDaDespesa(acesso.despesa.id);
  if (!pos) return erro("Despesa não encontrada.", 404);
  pos.aba.deleteRow(pos.linha);
  return resposta({ ok: true });
}

function idsValidos(corpo) {
  if (!Array.isArray(corpo.ids) || corpo.ids.length === 0 || corpo.ids.length > 1000) return null;
  return corpo.ids.map((id) => texto(id, 100));
}

function handleDespesaRemoverVarios(corpo, u) {
  if (!pode(u, "remover")) return erro("Sem permissão para remover despesas.", 403);
  const ids = idsValidos(corpo);
  if (!ids) return erro("Nenhuma despesa selecionada.");
  const usuarios = lerUsuarios();
  const porId = {};
  lerDespesas().forEach((d) => { porId[d.id] = d; });
  for (const id of ids) {
    if (!porId[id] || porId[id].excluidaEm || !podeVerDespesa(u, porId[id], usuarios)) {
      return erro("Despesa não encontrada.", 404);
    }
  }
  const agora = new Date().toISOString();
  ids.forEach((id) => {
    const pos = linhaDaDespesa(id);
    if (pos) gravarCelula(pos.aba, pos.linha, "excluidaEm", agora);
  });
  return resposta({ ok: true, removidas: ids.length });
}

function handleDespesaPagar(corpo, u) {
  if (!pode(u, "editar")) return erro("Sem permissão para editar despesas.", 403);
  const ids = idsValidos(corpo);
  if (!ids) return erro("Nenhuma despesa selecionada.");
  const pago = corpo.pago === true;
  const pagoEm = pago ? texto(corpo.pagoEm, 10) : "";
  if (pago && pagoEm && !dataISOValida(pagoEm)) return erro("Data de pagamento inválida.");
  const usuarios = lerUsuarios();
  const porId = {};
  lerDespesas().forEach((d) => { porId[d.id] = d; });
  for (const id of ids) {
    if (!porId[id] || porId[id].excluidaEm || !podeVerDespesa(u, porId[id], usuarios)) {
      return erro("Despesa não encontrada.", 404);
    }
  }
  ids.forEach((id) => {
    const pos = linhaDaDespesa(id);
    if (!pos) return;
    gravarCelula(pos.aba, pos.linha, "pago", pago);
    gravarCelula(pos.aba, pos.linha, "pagoEm", pago ? (pagoEm || paraDataISO(new Date())) : "");
  });
  return resposta({ ok: true, alteradas: ids.length });
}

function handleDespesaCompartilhar(corpo, u) {
  const acesso = despesaAcessivel(corpo, u, "editar");
  if (acesso.erro) return acesso.erro;
  const donoDaDespesa = acesso.despesa.dono.toLowerCase() === u.usuario.toLowerCase();
  if (!donoDaDespesa && !u.perm.admin) {
    return erro("Só o dono da despesa ou um administrador pode compartilhá-la.", 403);
  }
  if (!Array.isArray(corpo.compartilhadoCom) || corpo.compartilhadoCom.length > 200) {
    return erro("Lista de compartilhamento inválida.");
  }
  const idsUsuarios = new Set(acesso.usuarios.map((x) => x.id));
  const ids = corpo.compartilhadoCom.map((id) => texto(id, 100)).filter((id) => idsUsuarios.has(id));
  const pos = linhaDaDespesa(acesso.despesa.id);
  if (!pos) return erro("Despesa não encontrada.", 404);
  gravarCelula(pos.aba, pos.linha, "compartilhadoCom", JSON.stringify(ids));
  return resposta({ ok: true });
}

function recorrenteAcessivel(corpo, u) {
  const r = lerRecorrentes().find((x) => x.id === String(corpo.id || ""));
  if (!r) return { erro: erro("Despesa recorrente não encontrada.", 404) };
  if (!u.perm.admin && r.criadaPorId !== u.id && r.donoId !== u.id) {
    return { erro: erro("Sem permissão para esta ação.", 403) };
  }
  const aba = abaOuCriar(ABA_RECORRENTES, CAB_RECORRENTES);
  const dados = aba.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === r.id) return { recorrente: r, aba: aba, linha: i + 1 };
  }
  return { erro: erro("Despesa recorrente não encontrada.", 404) };
}
function handleRecorrenteAlternar(corpo, u) {
  const acesso = recorrenteAcessivel(corpo, u);
  if (acesso.erro) return acesso.erro;
  gravarCelula(acesso.aba, acesso.linha, "ativa", corpo.ativa === true);
  return resposta({ ok: true });
}
function handleRecorrenteRemover(corpo, u) {
  const acesso = recorrenteAcessivel(corpo, u);
  if (acesso.erro) return acesso.erro;
  acesso.aba.deleteRow(acesso.linha);
  return resposta({ ok: true });
}

// ---------- Handlers de usuários (admin) ----------

function normalizarPermissoes(perm, usuarios) {
  perm = perm || {};
  const idsUsuarios = new Set((usuarios || []).map((x) => x.id));
  return {
    ver:       !!perm.ver,
    despesas:  perm.despesas  === undefined ? true : !!perm.despesas,
    pagas:     perm.pagas     === undefined ? true : !!perm.pagas,
    adicionar: !!perm.adicionar,
    editar:    !!perm.editar,
    remover:   !!perm.remover,
    admin:     !!perm.admin,
    verUsuarios: Array.isArray(perm.verUsuarios)
      ? perm.verUsuarios.map((id) => texto(id, 100)).filter((id) => idsUsuarios.has(id))
      : [],
  };
}

function handleUsuarioCriar(corpo, u) {
  if (!u.perm.admin) return erro("Sem permissão para criar usuários.", 403);
  const usuarios = lerUsuarios();
  const nome = texto(corpo.usuario, 40);
  if (nome.length < 2) return erro("Informe um nome de usuário com ao menos 2 caracteres.");
  if (!validarSenhaNova(corpo.senha)) {
    return erro("A senha precisa ter ao menos " + SENHA_MIN + " caracteres.");
  }
  if (usuarios.some((x) => x.usuario.toLowerCase() === nome.toLowerCase())) {
    return erro("Já existe um usuário com esse nome.", 409);
  }
  gravarUsuario({
    id: Utilities.getUuid(),
    usuario: nome,
    hash: novoHashSenha(corpo.senha),
    perm: normalizarPermissoes(corpo.perm, usuarios),
  });
  return resposta({ ok: true });
}

function handleUsuarioEditar(corpo, u) {
  if (!u.perm.admin) return erro("Sem permissão para editar usuários.", 403);
  const usuarios = lerUsuarios();
  const alvo = usuarios.find((x) => x.id === String(corpo.id || ""));
  if (!alvo) return erro("Usuário não encontrado.", 404);

  if (corpo.novoNome) {
    const nome = texto(corpo.novoNome, 40);
    if (nome.length < 2) return erro("Nome de usuário inválido.");
    if (usuarios.some((x) => x.id !== alvo.id && x.usuario.toLowerCase() === nome.toLowerCase())) {
      return erro("Já existe um usuário com esse nome.", 409);
    }
    alvo.usuario = nome;
  }
  if (corpo.novaSenha) {
    if (!validarSenhaNova(corpo.novaSenha)) {
      return erro("A senha precisa ter ao menos " + SENHA_MIN + " caracteres.");
    }
    alvo.hash = novoHashSenha(corpo.novaSenha);
  }
  if (corpo.perm) {
    const novas = normalizarPermissoes(corpo.perm, usuarios);
    if (alvo.perm.admin && !novas.admin) {
      const admins = usuarios.filter((x) => x.perm.admin).length;
      if (alvo.id === u.id) return erro("Você não pode remover o próprio acesso de administrador.", 403);
      if (admins <= 1) return erro("O sistema precisa de ao menos um administrador.", 403);
    }
    alvo.perm = novas;
  }

  const pos = linhaDoUsuario(alvo.id);
  if (!pos) return erro("Usuário não encontrado.", 404);
  pos.aba.getRange(pos.linha, 2, 1, 10).setValues([[
    alvo.usuario, alvo.hash,
    alvo.perm.ver, alvo.perm.despesas, alvo.perm.pagas,
    alvo.perm.adicionar, alvo.perm.editar, alvo.perm.remover, alvo.perm.admin,
    JSON.stringify(alvo.perm.verUsuarios)
  ]]);
  if (corpo.novoNome) {
    lerDespesas().forEach((d) => {
      if (d.donoId === alvo.id) {
        const posD = linhaDaDespesa(d.id);
        if (posD) gravarCelula(posD.aba, posD.linha, "dono", alvo.usuario);
      }
    });
  }
  if (corpo.novaSenha) encerrarSessoesDoUsuario(alvo.id);
  return resposta({ ok: true });
}

function handleUsuarioRemover(corpo, u) {
  if (!u.perm.admin) return erro("Sem permissão para excluir usuários.", 403);
  const usuarios = lerUsuarios();
  const alvo = usuarios.find((x) => x.id === String(corpo.id || ""));
  if (!alvo) return erro("Usuário não encontrado.", 404);
  if (alvo.id === u.id) return erro("Você não pode excluir o próprio usuário.", 403);
  if (alvo.perm.admin && usuarios.filter((x) => x.perm.admin).length <= 1) {
    return erro("O sistema precisa de ao menos um administrador.", 403);
  }
  const pos = linhaDoUsuario(alvo.id);
  if (!pos) return erro("Usuário não encontrado.", 404);
  pos.aba.deleteRow(pos.linha);
  encerrarSessoesDoUsuario(alvo.id);
  return resposta({ ok: true });
}

// ---------- Configurações (admin) ----------

function handleConfigSalvar(corpo, u) {
  if (!u.perm.admin) return erro("Sem permissão para alterar configurações.", 403);
  const cfg = corpo.config || {};
  const donosBrutos = Array.isArray(cfg.donos) ? cfg.donos : [];
  if (donosBrutos.length > 100) return erro("Lista de donos muito grande.");
  const vistos = new Set();
  const donos = [];
  for (const nomeBruto of donosBrutos) {
    const nome = texto(nomeBruto, 80);
    if (!nome || vistos.has(nome.toLowerCase())) continue;
    vistos.add(nome.toLowerCase());
    donos.push(nome);
  }
  const catsBrutas = Array.isArray(cfg.categorias) ? cfg.categorias : lerConfig().categorias;
  if (catsBrutas.length > 50) return erro("Lista de categorias muito grande.");
  const catsVistas = new Set();
  const categorias = [];
  for (const nomeBruto of catsBrutas) {
    const nome = texto(nomeBruto, 40);
    if (!nome || catsVistas.has(nome.toLowerCase())) continue;
    catsVistas.add(nome.toLowerCase());
    categorias.push(nome);
  }
  gravarConfig({
    dono: !!cfg.dono, data: !!cfg.data, pagamento: !!cfg.pagamento,
    motivo: !!cfg.motivo, notas: !!cfg.notas,
    categoria: !!cfg.categoria, vencimento: !!cfg.vencimento,
    donos: donos, categorias: categorias,
  });
  return resposta({ ok: true, config: lerConfig() });
}

// ---------- Importar backup ----------

function hashValido(hash) {
  return typeof hash === "string" &&
    (/^[a-f0-9]{64}$/i.test(hash) || /^v2\$[a-f0-9]+\$\d+\$[a-f0-9]{64}$/i.test(hash));
}

function handleImportar(corpo) {
  const usuariosBrutos = Array.isArray(corpo.usuarios) ? corpo.usuarios : null;
  const despesasBrutas = Array.isArray(corpo.despesas) ? corpo.despesas : null;
  if (!usuariosBrutos || !despesasBrutas) return erro("Arquivo de backup inválido.");
  if (usuariosBrutos.length === 0 || usuariosBrutos.length > 200) return erro("Arquivo de backup inválido.");
  if (despesasBrutas.length > 10000) return erro("Arquivo de backup inválido.");

  const idsUsuarios = new Set();
  const nomes = new Set();
  const usuarios = [];
  for (const bruto of usuariosBrutos) {
    const id = texto(bruto && bruto.id, 100);
    const nome = texto(bruto && bruto.usuario, 40);
    if (!id || nome.length < 2 || !hashValido(bruto.hash)) return erro("Arquivo de backup inválido.");
    if (idsUsuarios.has(id) || nomes.has(nome.toLowerCase())) return erro("Arquivo de backup inválido.");
    idsUsuarios.add(id);
    nomes.add(nome.toLowerCase());
    usuarios.push({ id: id, usuario: nome, hash: bruto.hash, permBruta: bruto.perm || {} });
  }
  usuarios.forEach((x) => { x.perm = normalizarPermissoes(x.permBruta, usuarios); delete x.permBruta; });
  if (!usuarios.some((x) => x.perm.admin)) {
    return erro("O backup precisa ter ao menos um administrador.");
  }

  const idsDespesas = new Set();
  const despesas = [];
  for (const bruto of despesasBrutas) {
    const id = texto(bruto && bruto.id, 100);
    const valor = parseFloat(bruto && bruto.valor);
    const data = texto(bruto && bruto.data, 10);
    const pagoEm = texto(bruto && bruto.pagoEm, 10);
    const pagamento = texto(bruto && bruto.pagamento, 20);
    const vencimento = texto(bruto && bruto.vencimento, 10);
    if (!id || idsDespesas.has(id) || !isFinite(valor) || valor < 0) return erro("Arquivo de backup inválido.");
    if (data && !dataISOValida(data)) return erro("Arquivo de backup inválido.");
    if (pagoEm && !dataISOValida(pagoEm)) return erro("Arquivo de backup inválido.");
    if (vencimento && !dataISOValida(vencimento)) return erro("Arquivo de backup inválido.");
    if (pagamento && PAGAMENTOS_VALIDOS.indexOf(pagamento) === -1) return erro("Arquivo de backup inválido.");
    idsDespesas.add(id);
    despesas.push({
      id: id,
      valor: Math.round(valor * 100) / 100,
      dono: texto(bruto.dono, 80) || "Sem dono",
      data: data,
      pagamento: pagamento,
      motivo: texto(bruto.motivo, 120),
      notas: texto(bruto.notas, 1000),
      pago: bruto.pago === true,
      pagoEm: pagoEm,
      compartilhadoCom: Array.isArray(bruto.compartilhadoCom)
        ? bruto.compartilhadoCom.map((x) => texto(x, 100)).filter((x) => idsUsuarios.has(x))
        : [],
      categoria: texto(bruto.categoria, 40),
      vencimento: vencimento,
      donoId: idsUsuarios.has(texto(bruto.donoId, 100)) ? texto(bruto.donoId, 100) : "",
      grupoId: texto(bruto.grupoId, 100),
      parcelaAtual: parseInt(bruto.parcelaAtual, 10) || 0,
      totalParcelas: parseInt(bruto.totalParcelas, 10) || 0,
      excluidaEm: bruto.excluidaEm && !isNaN(new Date(bruto.excluidaEm).getTime())
        ? String(bruto.excluidaEm) : "",
    });
  }

  const recorrentesBrutas = Array.isArray(corpo.recorrentes) ? corpo.recorrentes : [];
  if (recorrentesBrutas.length > 500) return erro("Arquivo de backup inválido.");
  const recorrentes = [];
  for (const bruto of recorrentesBrutas) {
    const id = texto(bruto && bruto.id, 100);
    const valor = parseFloat(bruto && bruto.valor);
    if (!id || !isFinite(valor) || valor < 0) return erro("Arquivo de backup inválido.");
    recorrentes.push({
      id: id, valor: Math.round(valor * 100) / 100,
      dono: texto(bruto.dono, 80) || "Sem dono",
      donoId: idsUsuarios.has(texto(bruto.donoId, 100)) ? texto(bruto.donoId, 100) : "",
      categoria: texto(bruto.categoria, 40),
      pagamento: PAGAMENTOS_VALIDOS.indexOf(texto(bruto.pagamento, 20)) >= 0 ? texto(bruto.pagamento, 20) : "",
      motivo: texto(bruto.motivo, 120), notas: texto(bruto.notas, 1000),
      diaVencimento: Math.min(Math.max(parseInt(bruto.diaVencimento, 10) || 1, 1), 31),
      ativa: bruto.ativa !== false,
      ultimaGeracao: /^\d{4}-\d{2}$/.test(texto(bruto.ultimaGeracao, 7)) ? texto(bruto.ultimaGeracao, 7) : "",
      criadaPorId: idsUsuarios.has(texto(bruto.criadaPorId, 100)) ? texto(bruto.criadaPorId, 100) : "",
    });
  }

  const abaDespesas = abaOuCriar(ABA_DESPESAS, CAB_DESPESAS);
  const abaUsuarios = abaOuCriar(ABA_USUARIOS, CAB_USUARIOS);
  const abaSessoes  = abaOuCriar(ABA_SESSOES, CAB_SESSOES);
  const abaRecorrentes = abaOuCriar(ABA_RECORRENTES, CAB_RECORRENTES);
  if (abaDespesas.getLastRow() > 1) abaDespesas.getRange(2, 1, abaDespesas.getLastRow() - 1, CAB_DESPESAS.length).clearContent();
  if (abaUsuarios.getLastRow() > 1) abaUsuarios.getRange(2, 1, abaUsuarios.getLastRow() - 1, CAB_USUARIOS.length).clearContent();
  if (abaSessoes.getLastRow() > 1)  abaSessoes.getRange(2, 1, abaSessoes.getLastRow() - 1, CAB_SESSOES.length).clearContent();
  if (abaRecorrentes.getLastRow() > 1) abaRecorrentes.getRange(2, 1, abaRecorrentes.getLastRow() - 1, CAB_RECORRENTES.length).clearContent();

  usuarios.forEach(gravarUsuario);
  despesas.forEach((d) => {
    abaDespesas.appendRow([
      d.id, d.valor, d.dono, d.data, d.pagamento, d.motivo, d.notas,
      d.pago, d.pagoEm, JSON.stringify(d.compartilhadoCom),
      d.categoria, d.vencimento, d.donoId, d.grupoId,
      d.parcelaAtual || "", d.totalParcelas || "", d.excluidaEm
    ]);
  });
  recorrentes.forEach((r) => {
    abaRecorrentes.appendRow([
      r.id, r.valor, r.dono, r.donoId, r.categoria, r.pagamento, r.motivo,
      r.notas, r.diaVencimento, r.ativa, r.ultimaGeracao, r.criadaPorId
    ]);
  });

  if (corpo.config && typeof corpo.config === "object") {
    const cfg = corpo.config;
    const donos = Array.isArray(cfg.donos)
      ? cfg.donos.map((n) => texto(n, 80)).filter(Boolean).slice(0, 100)
      : [];
    gravarConfig({
      dono: cfg.dono !== false, data: cfg.data !== false,
      pagamento: cfg.pagamento !== false, motivo: cfg.motivo !== false,
      notas: !!cfg.notas, categoria: !!cfg.categoria, vencimento: !!cfg.vencimento,
      donos: donos,
      categorias: Array.isArray(cfg.categorias)
        ? cfg.categorias.map((n) => texto(n, 40)).filter(Boolean).slice(0, 50)
        : CATEGORIAS_PADRAO,
    });
  }

  return resposta({ ok: true });
}
