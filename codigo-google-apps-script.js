// =============================================================================
// COLE TODO ESTE CÓDIGO no editor do Google Apps Script da sua planilha.
// Veja o passo a passo em COMO-CONFIGURAR.md
// =============================================================================

const ABA_DESPESAS = "Despesas";
const ABA_USUARIOS = "Usuarios";
const ABA_CONFIG   = "Config";

// ---------- Utilitários de planilha ----------

function abaOuCriar(nome, cabecalho) {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  let aba   = ss.getSheetByName(nome);
  if (!aba) {
    aba = ss.insertSheet(nome);
    if (cabecalho) aba.appendRow(cabecalho);
    return aba;
  }
  // Aba já existe: adiciona colunas novas que ainda não existem no cabeçalho
  if (cabecalho && aba.getLastRow() > 0) {
    const cabAtual = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0].map(String);
    cabecalho.forEach((col) => {
      if (!cabAtual.includes(col)) {
        const novaCol = aba.getLastColumn() + 1;
        aba.getRange(1, novaCol).setValue(col);
      }
    });
  }
  return aba;
}

function todasAsLinhas(aba) {
  const dados = aba.getDataRange().getValues();
  if (dados.length <= 1) return [];           // só o cabeçalho
  const cab = dados[0];
  return dados.slice(1).map((linha) => {
    const obj = {};
    cab.forEach((col, i) => { obj[col] = linha[i]; });
    return obj;
  });
}

function resposta(obj, status) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function erro(msg, cod) {
  return resposta({ erro: msg, cod: cod || 400 });
}

// Converte qualquer valor de data para string "AAAA-MM-DD"
function paraDataISO(valor) {
  if (!valor) return "";
  // Já é string no formato correto
  if (typeof valor === "string" && /^\d{4}-\d{2}-\d{2}$/.test(valor)) return valor;
  // É um objeto Date (como o Sheets retorna)
  const d = (valor instanceof Date) ? valor : new Date(valor);
  if (isNaN(d.getTime())) return "";
  const ano  = d.getFullYear();
  const mes  = String(d.getMonth() + 1).padStart(2, "0");
  const dia  = String(d.getDate()).padStart(2, "0");
  return ano + "-" + mes + "-" + dia;
}

// ---------- Inicialização das abas ----------

function inicializarPlanilha() {
  abaOuCriar(ABA_DESPESAS, ["id","valor","dono","data","pagamento","motivo","notas","pago","pagoEm","compartilhadoCom"]);
  abaOuCriar(ABA_USUARIOS, ["id","usuario","hash","perm_ver","perm_despesas","perm_pagas","perm_adicionar","perm_editar","perm_remover","perm_admin","perm_verUsuarios"]);
  abaOuCriar(ABA_CONFIG,   ["chave","valor"]);
}

// ---------- Roteador principal ----------

function doGet(e) {
  try {
    inicializarPlanilha();
    const acao = (e.parameter && e.parameter.acao) || "";

    if (acao === "status")    return handleStatus();
    if (acao === "dados")     return handleDados(e);
    if (acao === "backup")    return handleBackup();

    return erro("Ação desconhecida");
  } catch (ex) {
    return erro("Erro interno: " + ex.message, 500);
  }
}

function doPost(e) {
  try {
    inicializarPlanilha();
    const corpo = JSON.parse(e.postData.contents || "{}");
    const acao  = corpo.acao || "";

    if (acao === "login")            return handleLogin(corpo);
    if (acao === "primeiro-acesso")  return handlePrimeiroAcesso(corpo);
    if (acao === "logout")           return resposta({ ok: true });

    if (acao === "despesa-adicionar") return handleDespesaAdicionar(corpo);
    if (acao === "despesa-editar")    return handleDespesaEditar(corpo);
    if (acao === "despesa-remover")   return handleDespesaRemover(corpo);
    if (acao === "despesa-remover-varios") return handleDespesaRemoverVarios(corpo);
    if (acao === "despesa-pagar")     return handleDespesaPagar(corpo);
    if (acao === "despesa-compartilhar") return handleDespesaCompartilhar(corpo);

    if (acao === "usuario-criar")    return handleUsuarioCriar(corpo);
    if (acao === "usuario-editar")   return handleUsuarioEditar(corpo);
    if (acao === "usuario-remover")  return handleUsuarioRemover(corpo);

    if (acao === "config-salvar")    return handleConfigSalvar(corpo);
    if (acao === "importar")         return handleImportar(corpo);

    return erro("Ação desconhecida");
  } catch (ex) {
    return erro("Erro interno: " + ex.message, 500);
  }
}

// ---------- Usuários ----------

function lerUsuarios() {
  const aba   = abaOuCriar(ABA_USUARIOS, ["id","usuario","hash","perm_ver","perm_despesas","perm_pagas","perm_adicionar","perm_editar","perm_remover","perm_admin","perm_verUsuarios"]);
  const linhas = todasAsLinhas(aba);
  return linhas.map((l) => ({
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
        var v = l.perm_verUsuarios;
        if (!v || v === "" || v === "undefined") return [];
        try { var r = JSON.parse(String(v)); return Array.isArray(r) ? r : []; } catch { return []; }
      })(),
    },
  }));
}

function gravarUsuario(u) {
  const aba = abaOuCriar(ABA_USUARIOS);
  aba.appendRow([
    u.id, u.usuario, u.hash,
    u.perm.ver, u.perm.despesas, u.perm.pagas,
    u.perm.adicionar, u.perm.editar, u.perm.remover, u.perm.admin,
    JSON.stringify(Array.isArray(u.perm.verUsuarios) ? u.perm.verUsuarios : [])
  ]);
}

function atualizarUsuario(u) {
  const aba    = abaOuCriar(ABA_USUARIOS);
  const dados  = aba.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === String(u.id)) {
      aba.getRange(i + 1, 4, 1, 8).setValues([[
        u.perm.ver, u.perm.despesas, u.perm.pagas,
        u.perm.adicionar, u.perm.editar, u.perm.remover, u.perm.admin,
        JSON.stringify(Array.isArray(u.perm.verUsuarios) ? u.perm.verUsuarios : [])
      ]]);
      return true;
    }
  }
  return false;
}

function removerUsuarioPorId(id) {
  const aba   = abaOuCriar(ABA_USUARIOS);
  const dados = aba.getDataRange().getValues();
  for (let i = dados.length - 1; i >= 1; i--) {
    if (String(dados[i][0]) === String(id)) {
      aba.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

// ---------- Hash de senha (SHA-256 do Apps Script) ----------

function hashSenha(texto) {
  const bytes  = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, texto, Utilities.Charset.UTF_8);
  return bytes.map((b) => ("0" + (b & 0xff).toString(16)).slice(-2)).join("");
}

// ---------- Handlers de autenticação ----------

function handleStatus() {
  const usuarios = lerUsuarios();
  return resposta({ temUsuarios: usuarios.length > 0 });
}

function handleLogin(corpo) {
  const usuarios = lerUsuarios();
  const hash     = hashSenha(corpo.senha || "");
  const u        = usuarios.find(
    (x) => x.usuario.toLowerCase() === (corpo.usuario || "").toLowerCase() && x.hash === hash
  );
  if (!u) return erro("Usuário ou senha incorretos. Confira e tente de novo.", 401);
  return resposta({ ok: true, usuario: { id: u.id, usuario: u.usuario, perm: u.perm } });
}

function handlePrimeiroAcesso(corpo) {
  const usuarios = lerUsuarios();
  if (usuarios.length > 0) return erro("O sistema já tem administrador.", 403);
  const nome = (corpo.usuario || "").trim();
  if (!nome) return erro("Informe um nome de usuário.");
  const hash = hashSenha(corpo.senha || "");
  const novo = {
    id: Utilities.getUuid(),
    usuario: nome,
    hash,
    perm: { ver: true, despesas: true, pagas: true, adicionar: true, editar: true, remover: true, admin: true },
  };
  gravarUsuario(novo);
  return resposta({ ok: true, usuario: { id: novo.id, usuario: novo.usuario, perm: novo.perm } });
}

// ---------- Despesas ----------

function lerDespesas() {
  const aba    = abaOuCriar(ABA_DESPESAS, ["id","valor","dono","data","pagamento","motivo","notas","pago","pagoEm"]);
  const linhas = todasAsLinhas(aba);
  return linhas.map((l) => ({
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
      var v = l.compartilhadoCom;
      if (!v || v === "" || v === "undefined") return [];
      try { var r = JSON.parse(String(v)); return Array.isArray(r) ? r : []; } catch { return []; }
    })(),
  }));
}

function handleDados(e) {
  // Verifica usuário pelo parâmetro id (sessão simples, sem token)
  const uid      = e.parameter && e.parameter.uid;
  const usuarios = lerUsuarios();
  const u        = usuarios.find((x) => x.id === uid);
  if (!u) return erro("Sessão inválida. Faça login novamente.", 401);

  const todasDespesas = lerDespesas();
  const minhasDespesas = u.perm.admin || u.perm.ver
    ? todasDespesas
    : todasDespesas.filter((d) => {
        // É o dono
        if (d.dono.toLowerCase() === u.usuario.toLowerCase()) return true;
        // A despesa foi compartilhada com este usuário
        if (Array.isArray(d.compartilhadoCom) && d.compartilhadoCom.includes(u.id)) return true;
        // Tem permissão de ver as despesas de usuários específicos
        if (Array.isArray(u.perm.verUsuarios) && u.perm.verUsuarios.length > 0) {
          const donoUser = usuarios.find((x) => x.usuario.toLowerCase() === d.dono.toLowerCase());
          if (donoUser && u.perm.verUsuarios.includes(donoUser.id)) return true;
        }
        return false;
      });

  const config = lerConfig();
  const result = { usuario: { id: u.id, usuario: u.usuario, perm: u.perm }, despesas: minhasDespesas, config };
  if (u.perm.admin) {
    result.usuarios = usuarios.map((x) => ({ id: x.id, usuario: x.usuario, perm: x.perm }));
  }
  return resposta(result);
}

function handleDespesaAdicionar(corpo) {
  const aba = abaOuCriar(ABA_DESPESAS);
  const id  = Utilities.getUuid();
  aba.appendRow([
    id,
    parseFloat(corpo.valor) || 0,
    corpo.dono      || "Sem dono",
    corpo.data      || "",
    corpo.pagamento || "",
    corpo.motivo    || "",
    corpo.notas     || "",
    false,
    "",
    "[]"  // compartilhadoCom vazio
  ]);
  return resposta({ ok: true, id });
}

function handleDespesaEditar(corpo) {
  const aba   = abaOuCriar(ABA_DESPESAS);
  const dados = aba.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === String(corpo.id)) {
      aba.getRange(i + 1, 2, 1, 7).setValues([[
        parseFloat(corpo.valor) || 0,
        corpo.dono      || "Sem dono",
        corpo.data      || "",
        corpo.pagamento || "",
        corpo.motivo    || "",
        corpo.notas     || "",
        dados[i][7]     // mantém o status "pago"
      ]]);
      return resposta({ ok: true });
    }
  }
  return erro("Despesa não encontrada.", 404);
}

function handleDespesaRemover(corpo) {
  const aba   = abaOuCriar(ABA_DESPESAS);
  const dados = aba.getDataRange().getValues();
  for (let i = dados.length - 1; i >= 1; i--) {
    if (String(dados[i][0]) === String(corpo.id)) {
      aba.deleteRow(i + 1);
      return resposta({ ok: true });
    }
  }
  return erro("Despesa não encontrada.", 404);
}

function handleDespesaRemoverVarios(corpo) {
  const aba   = abaOuCriar(ABA_DESPESAS);
  const ids   = new Set(Array.isArray(corpo.ids) ? corpo.ids.map(String) : []);
  if (!ids.size) return resposta({ ok: true, removidas: 0 });
  const dados = aba.getDataRange().getValues();
  // Remove de baixo para cima para não deslocar índices
  let removidas = 0;
  for (let i = dados.length - 1; i >= 1; i--) {
    if (ids.has(String(dados[i][0]))) {
      aba.deleteRow(i + 1);
      removidas++;
    }
  }
  return resposta({ ok: true, removidas });
}

function handleDespesaPagar(corpo) {
  const aba   = abaOuCriar(ABA_DESPESAS);
  const dados = aba.getDataRange().getValues();
  const ids   = new Set(corpo.ids || []);
  let alteradas = 0;
  for (let i = 1; i < dados.length; i++) {
    if (ids.has(String(dados[i][0]))) {
      aba.getRange(i + 1, 8, 1, 2).setValues([[
        corpo.pago,
        corpo.pago ? (corpo.pagoEm || new Date().toISOString().slice(0, 10)) : ""
      ]]);
      alteradas++;
    }
  }
  return resposta({ ok: true, alteradas });
}

function handleDespesaCompartilhar(corpo) {
  const aba   = abaOuCriar(ABA_DESPESAS);
  const dados = aba.getDataRange().getValues();
  const ids   = Array.isArray(corpo.compartilhadoCom) ? corpo.compartilhadoCom : [];
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === String(corpo.id)) {
      // coluna 10 (índice 9) = compartilhadoCom
      aba.getRange(i + 1, 10).setValue(JSON.stringify(ids));
      return resposta({ ok: true });
    }
  }
  return erro("Despesa não encontrada.", 404);
}

// ---------- Usuários (admin) ----------

function handleUsuarioCriar(corpo) {
  const usuarios = lerUsuarios();
  const nome     = (corpo.usuario || "").trim();
  if (!nome) return erro("Informe um nome de usuário.");
  if (usuarios.some((u) => u.usuario.toLowerCase() === nome.toLowerCase())) {
    return erro("Já existe um usuário com esse nome.", 409);
  }
  const perm = corpo.perm || {};
  gravarUsuario({
    id:      Utilities.getUuid(),
    usuario: nome,
    hash:    hashSenha(corpo.senha || ""),
    perm: {
      ver:       !!perm.ver,
      despesas:  perm.despesas  === undefined ? true : !!perm.despesas,
      pagas:     perm.pagas     === undefined ? true : !!perm.pagas,
      adicionar: !!perm.adicionar,
      editar:    !!perm.editar,
      remover:   !!perm.remover,
      admin:     !!perm.admin,
    },
  });
  return resposta({ ok: true });
}

function handleUsuarioEditar(corpo) {
  const usuarios = lerUsuarios();
  const u = usuarios.find((x) => x.id === corpo.id);
  if (!u) return erro("Usuário não encontrado.", 404);

  // Atualiza nome se fornecido
  if (corpo.novoNome) {
    const nome = String(corpo.novoNome).trim().slice(0, 40);
    if (!nome) return erro("Nome de usuário inválido.");
    if (usuarios.some((x) => x.id !== u.id && x.usuario.toLowerCase() === nome.toLowerCase())) {
      return erro("Já existe um usuário com esse nome.", 409);
    }
    u.usuario = nome;
  }

  // Atualiza senha se fornecida
  if (corpo.novaSenha) {
    if (typeof corpo.novaSenha !== "string" || corpo.novaSenha.length < 4) {
      return erro("A senha precisa ter ao menos 4 caracteres.");
    }
    u.hash = hashSenha(corpo.novaSenha);
  }

  // Atualiza permissões se fornecidas
  if (corpo.perm) {
    const perm = corpo.perm;
    u.perm = {
      ver:         !!perm.ver,
      despesas:    perm.despesas  === undefined ? true : !!perm.despesas,
      pagas:       perm.pagas     === undefined ? true : !!perm.pagas,
      adicionar:   !!perm.adicionar,
      editar:      !!perm.editar,
      remover:     !!perm.remover,
      admin:       !!perm.admin,
      verUsuarios: Array.isArray(perm.verUsuarios) ? perm.verUsuarios : [],
    };
  }

  // Recria a linha inteira para atualizar nome, hash e permissões
  const aba   = abaOuCriar(ABA_USUARIOS);
  const dados = aba.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === String(u.id)) {
      aba.getRange(i + 1, 2, 1, 10).setValues([[
        u.usuario, u.hash,
        u.perm.ver, u.perm.despesas, u.perm.pagas,
        u.perm.adicionar, u.perm.editar, u.perm.remover, u.perm.admin,
        JSON.stringify(Array.isArray(u.perm.verUsuarios) ? u.perm.verUsuarios : [])
      ]]);
      return resposta({ ok: true });
    }
  }
  return erro("Usuário não encontrado.", 404);
}

function handleUsuarioRemover(corpo) {
  if (!removerUsuarioPorId(corpo.id)) return erro("Usuário não encontrado.", 404);
  return resposta({ ok: true });
}

// ---------- Configurações ----------

function lerConfig() {
  const aba    = abaOuCriar(ABA_CONFIG, ["chave","valor"]);
  const linhas = todasAsLinhas(aba);
  const cfg    = { valor: true, dono: true, data: true, pagamento: true, motivo: true, notas: false, donos: [] };
  linhas.forEach((l) => {
    if (l.chave === "donos") {
      var v = l.valor;
      try { cfg.donos = (v && v !== "" && v !== "undefined") ? JSON.parse(String(v)) : []; } catch { cfg.donos = []; }
      return;
    }
    if (l.chave in cfg && typeof cfg[l.chave] === "boolean") {
      cfg[l.chave] = l.valor === true || l.valor === "true";
    }
  });
  cfg.valor = true;
  return cfg;
}

function handleConfigSalvar(corpo) {
  // Valida que o chamador é um usuário existente
  const uid      = corpo.uid || "";
  const usuarios = lerUsuarios();
  if (uid && !usuarios.find((u) => u.id === uid)) {
    return erro("Sessão inválida. Faça login novamente.", 401);
  }
  const aba    = abaOuCriar(ABA_CONFIG, ["chave","valor"]);
  const cfg    = corpo.config || {};
  const chaves = ["dono","data","pagamento","motivo","notas"];
  if (aba.getLastRow() > 1) aba.getRange(2, 1, aba.getLastRow() - 1, 2).clearContent();
  chaves.forEach((k) => aba.appendRow([k, !!cfg[k]]));
  // Salva lista de donos como JSON
  const donos = Array.isArray(cfg.donos) ? cfg.donos : [];
  aba.appendRow(["donos", JSON.stringify(donos)]);
  return resposta({ ok: true, config: lerConfig() });
}

// ---------- Importar backup ----------

function handleImportar(corpo) {
  // Limpa tudo e regrava
  const abaDespesas = abaOuCriar(ABA_DESPESAS);
  const abaUsuarios = abaOuCriar(ABA_USUARIOS);

  if (abaDespesas.getLastRow() > 1)
    abaDespesas.getRange(2, 1, abaDespesas.getLastRow() - 1, 10).clearContent();
  if (abaUsuarios.getLastRow() > 1)
    abaUsuarios.getRange(2, 1, abaUsuarios.getLastRow() - 1, 11).clearContent();

  (corpo.usuarios || []).forEach((u) => {
    const p = u.perm || {};
    abaUsuarios.appendRow([
      u.id, u.usuario, u.hash,
      !!p.ver, p.despesas === undefined ? true : !!p.despesas,
      p.pagas === undefined ? true : !!p.pagas,
      !!p.adicionar, !!p.editar, !!p.remover, !!p.admin,
      JSON.stringify(Array.isArray(p.verUsuarios) ? p.verUsuarios : [])
    ]);
  });
  (corpo.despesas || []).forEach((d) => {
    abaDespesas.appendRow([
      d.id, d.valor, d.dono, d.data, d.pagamento,
      d.motivo, d.notas, d.pago, d.pagoEm || "",
      JSON.stringify(Array.isArray(d.compartilhadoCom) ? d.compartilhadoCom : [])
    ]);
  });

  return resposta({ ok: true });
}

// ---------- Backup ----------

function handleBackup() {
  return resposta({
    versao: 1,
    exportadoEm: new Date().toISOString(),
    usuarios: lerUsuarios(),
    despesas: lerDespesas(),
    config:   lerConfig(),
  });
}
