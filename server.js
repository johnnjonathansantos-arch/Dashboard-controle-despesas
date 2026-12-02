"use strict";

/*
  Servidor do Controle de Despesas.
  Uso:  node server.js      (Node 18 ou mais novo; não precisa instalar nada)

  Os dados ficam no disco, em dados/dados.json, e continuam lá depois de fechar o
  navegador, sair do sistema ou reiniciar o servidor. Variáveis opcionais:
    PORT      porta do servidor (padrão 3000)
    DATA_DIR  pasta onde os dados são gravados (padrão ./dados)
*/

const http = require("http");
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const os = require("os");

const PORT = parseInt(process.env.PORT, 10) || 3000;
const HOST = process.env.HOST || "0.0.0.0";
const DIR_DADOS = path.resolve(process.env.DATA_DIR || path.join(__dirname, "dados"));
const ARQUIVO = path.join(DIR_DADOS, "dados.json");
const DIR_BACKUPS = path.join(DIR_DADOS, "backups");
const SESSAO_MS = 12 * 60 * 60 * 1000;

const PERMS = ["ver", "adicionar", "editar", "remover", "admin"];
const PAGAMENTOS = ["debito", "credito", "pix", "dinheiro", "depois"];
const ROTULOS = {
  valor: "Valor", dono: "Dono da despesa", data: "Data da compra",
  pagamento: "Forma de pagamento", motivo: "Motivo", notas: "Anotações",
};
const CONFIG_PADRAO = { valor: true, dono: true, data: true, pagamento: true, motivo: true, notas: false };

const ESTATICOS = {
  "/": ["index.html", "text/html; charset=utf-8"],
  "/index.html": ["index.html", "text/html; charset=utf-8"],
  "/style.css": ["style.css", "text/css; charset=utf-8"],
  "/script.js": ["script.js", "text/javascript; charset=utf-8"],
};

/* ---------- Utilitários ---------- */
function falha(status, mensagem) {
  return Object.assign(new Error(mensagem), { status });
}

function texto(v, max) {
  return typeof v === "string" ? v.trim().slice(0, max) : "";
}

function dataValida(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s + "T00:00:00Z");
  return !isNaN(d) && d.toISOString().slice(0, 10) === s;
}

function normalizarPerm(p) {
  const r = {};
  for (const k of PERMS) r[k] = !!(p && p[k]);
  return r;
}

function normalizarConfig(c) {
  const r = { ...CONFIG_PADRAO };
  for (const k of Object.keys(CONFIG_PADRAO)) if (c && typeof c[k] === "boolean") r[k] = c[k];
  r.valor = true;
  return r;
}

/* Valida e normaliza um banco inteiro (arquivo em disco ou backup importado) */
function normalizarBanco(o, estrito) {
  if (!o || !Array.isArray(o.usuarios) || !Array.isArray(o.despesas)) {
    throw falha(400, "Arquivo inválido: não parece um backup deste sistema.");
  }
  const ids = new Set();
  const novoId = (candidato) => {
    let id = typeof candidato === "string" && /^[\w-]{1,64}$/.test(candidato) ? candidato : crypto.randomUUID();
    if (ids.has(id)) id = crypto.randomUUID();
    ids.add(id);
    return id;
  };

  const nomes = new Set();
  const usuarios = o.usuarios.map((u) => {
    if (!u || typeof u.usuario !== "string" || typeof u.hash !== "string" || !/^[a-f0-9]{16,256}$/i.test(u.hash)) {
      throw falha(400, "Backup inválido: há usuário com dados incompletos.");
    }
    if (u.salt !== undefined && !/^[a-f0-9]{32}$/i.test(String(u.salt))) {
      throw falha(400, "Backup inválido: credencial de usuário malformada.");
    }
    const nome = texto(u.usuario, 40);
    if (!nome || nomes.has(nome.toLowerCase())) throw falha(400, "Backup inválido: nomes de usuário vazios ou repetidos.");
    nomes.add(nome.toLowerCase());
    const r = { id: novoId(u.id), usuario: nome, perm: normalizarPerm(u.perm), hash: u.hash.toLowerCase() };
    if (u.salt) r.salt = String(u.salt).toLowerCase();
    return r;
  });
  if (estrito && !usuarios.some((u) => u.perm.admin)) {
    throw falha(400, "Backup inválido: precisa ter ao menos um administrador.");
  }

  const despesas = o.despesas.map((d) => {
    const valor = d && typeof d.valor === "number" ? Math.round(d.valor * 100) / 100 : NaN;
    if (!(valor > 0) || valor > 1e9) throw falha(400, "Backup inválido: há despesa com valor inválido.");
    const data = texto(d.data, 10);
    const pagamento = texto(d.pagamento, 20);
    return {
      id: novoId(d.id),
      valor,
      dono: texto(d.dono, 80) || "Sem dono",
      data: dataValida(data) ? data : "",
      pagamento: PAGAMENTOS.includes(pagamento) ? pagamento : "",
      motivo: texto(d.motivo, 200),
      notas: texto(d.notas, 1000),
      pago: d.pago === true,
      pagoEm: d.pago === true && dataValida(texto(d.pagoEm, 10)) ? d.pagoEm : "",
    };
  });

  return { usuarios, despesas, config: normalizarConfig(o.config) };
}

/* ---------- Banco de dados em arquivo (gravação segura) ---------- */
fs.mkdirSync(DIR_BACKUPS, { recursive: true });

function carregarBanco() {
  const tentar = (arq) => normalizarBanco(JSON.parse(fs.readFileSync(arq, "utf8")), false);
  if (!fs.existsSync(ARQUIVO)) return normalizarBanco({ usuarios: [], despesas: [] }, false);
  try {
    return tentar(ARQUIVO);
  } catch (e) {
    console.error("Não consegui ler dados.json:", e.message);
    try {
      const salvo = tentar(ARQUIVO + ".bak");
      console.error("Usando a cópia dados.json.bak.");
      return salvo;
    } catch {
      console.error("Também não consegui ler dados.json.bak. O servidor não vai iniciar para não sobrescrever seus dados.");
      console.error("Confira o arquivo em: " + ARQUIVO);
      process.exit(1);
    }
  }
}

let db = carregarBanco();

function salvar() {
  const tmp = ARQUIVO + ".tmp";
  fs.writeFileSync(tmp, JSON.stringify(db));
  if (fs.existsSync(ARQUIVO)) fs.copyFileSync(ARQUIVO, ARQUIVO + ".bak");
  fs.renameSync(tmp, ARQUIVO); // troca de arquivo de uma vez: nunca fica pela metade

  // Uma cópia por dia (mantém as últimas 30)
  try {
    const hoje = new Date().toISOString().slice(0, 10);
    fs.copyFileSync(ARQUIVO, path.join(DIR_BACKUPS, `dados-${hoje}.json`));
    const antigos = fs.readdirSync(DIR_BACKUPS).filter((n) => /^dados-\d{4}-\d{2}-\d{2}\.json$/.test(n)).sort();
    antigos.slice(0, Math.max(0, antigos.length - 30)).forEach((n) => fs.unlinkSync(path.join(DIR_BACKUPS, n)));
  } catch (e) {
    console.error("Aviso: não consegui gravar a cópia diária:", e.message);
  }
}

/* ---------- Senhas e sessões ---------- */
function hashSenha(senha, saltHex) {
  return crypto.scryptSync(senha, Buffer.from(saltHex, "hex"), 64).toString("hex");
}
function criarCredencial(senha) {
  const salt = crypto.randomBytes(16).toString("hex");
  return { salt, hash: hashSenha(senha, salt) };
}
function iguais(a, b) {
  const x = Buffer.from(a), y = Buffer.from(b);
  return x.length === y.length && crypto.timingSafeEqual(x, y);
}
function confere(u, senha) {
  if (u.salt) return iguais(hashSenha(senha, u.salt), u.hash);
  // Conta vinda da versão anterior (SHA-256 sem salt): confere e já converte para o formato seguro
  const ok = iguais(crypto.createHash("sha256").update(senha).digest("hex"), u.hash);
  if (ok) {
    Object.assign(u, criarCredencial(senha));
    salvar();
  }
  return ok;
}

const sessoes = new Map(); // token -> { id, exp }
function novaSessao(u) {
  const token = crypto.randomBytes(32).toString("hex");
  sessoes.set(token, { id: u.id, exp: Date.now() + SESSAO_MS });
  return token;
}
function sessaoDaRequisicao(req) {
  const m = /^Bearer ([a-f0-9]{64})$/.exec(req.headers.authorization || "");
  if (!m) return null;
  const s = sessoes.get(m[1]);
  if (!s || s.exp < Date.now()) { sessoes.delete(m[1]); return null; }
  const u = db.usuarios.find((x) => x.id === s.id);
  if (!u) { sessoes.delete(m[1]); return null; }
  return { u, token: m[1] };
}

const falhasLogin = new Map(); // "ip|usuario" -> { n, ate }
function bloqueado(chave) {
  const f = falhasLogin.get(chave);
  return !!f && f.ate > Date.now();
}
function registrarFalha(chave) {
  const f = falhasLogin.get(chave) || { n: 0, ate: 0 };
  f.n += 1;
  if (f.n >= 5) { f.ate = Date.now() + 60 * 1000; f.n = 0; }
  falhasLogin.set(chave, f);
}

/* ---------- Regras de negócio ---------- */
const pode = (u, p) => !!(u.perm && (u.perm.admin || u.perm[p]));
const publico = (u) => ({ id: u.id, usuario: u.usuario, perm: normalizarPerm(u.perm) });

function visiveis(u) {
  if (pode(u, "ver")) return db.despesas;
  const nome = u.usuario.toLowerCase();
  return db.despesas.filter((d) => d.dono.toLowerCase() === nome);
}

function validarDespesa(corpo, u) {
  const valor = Math.round(Number(corpo.valor) * 100) / 100;
  if (!(valor > 0) || valor > 1e9) throw falha(400, "Informe um valor maior que zero.");

  const campos = {
    dono: pode(u, "ver") ? texto(corpo.dono, 80) : u.usuario, // sem "ver todos", o dono é sempre o próprio usuário
    data: texto(corpo.data, 10),
    pagamento: texto(corpo.pagamento, 20),
    motivo: texto(corpo.motivo, 200),
    notas: texto(corpo.notas, 1000),
  };
  if (campos.data && !dataValida(campos.data)) throw falha(400, "Data inválida.");
  if (campos.pagamento && !PAGAMENTOS.includes(campos.pagamento)) throw falha(400, "Forma de pagamento inválida.");
  for (const [k, v] of Object.entries(campos)) {
    if (db.config[k] && !v) throw falha(400, `Preencha o campo obrigatório: ${ROTULOS[k]}.`);
  }
  return { valor, ...campos, dono: campos.dono || "Sem dono" };
}

function validarNovoUsuario(corpo) {
  const nome = texto(corpo.usuario, 40);
  if (nome.length < 2) throw falha(400, "O nome de usuário precisa ter ao menos 2 letras.");
  if (typeof corpo.senha !== "string" || corpo.senha.length < 6 || corpo.senha.length > 200) {
    throw falha(400, "A senha precisa ter ao menos 6 caracteres.");
  }
  if (db.usuarios.some((x) => x.usuario.toLowerCase() === nome.toLowerCase())) {
    throw falha(409, "Já existe um usuário com esse nome. Escolha outro.");
  }
  return nome;
}

/* ---------- HTTP ---------- */
function enviar(res, status, obj) {
  res.writeHead(status, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store",
    "X-Content-Type-Options": "nosniff",
  });
  res.end(JSON.stringify(obj));
}

function lerCorpo(req, limite = 1e6) {
  return new Promise((resolve, reject) => {
    let total = 0;
    const partes = [];
    req.on("data", (c) => {
      total += c.length;
      if (total > limite) { reject(falha(413, "Conteúdo grande demais.")); req.destroy(); return; }
      partes.push(c);
    });
    req.on("end", () => {
      if (!partes.length) return resolve({});
      try { resolve(JSON.parse(Buffer.concat(partes).toString("utf8")) || {}); }
      catch { reject(falha(400, "Pedido inválido.")); }
    });
    req.on("error", reject);
  });
}

async function api(req, res, url) {
  const rota = url.pathname;
  const m = req.method;
  const sessao = sessaoDaRequisicao(req);

  /* --- Rotas públicas --- */
  if (rota === "/api/status" && m === "GET") {
    return enviar(res, 200, { temUsuarios: db.usuarios.length > 0 });
  }

  if (rota === "/api/login" && m === "POST") {
    const corpo = await lerCorpo(req);
    const nome = texto(corpo.usuario, 40);
    const chave = `${req.socket.remoteAddress}|${nome.toLowerCase()}`;
    if (bloqueado(chave)) throw falha(429, "Muitas tentativas. Aguarde um minuto e tente de novo.");
    const u = db.usuarios.find((x) => x.usuario.toLowerCase() === nome.toLowerCase());
    if (!u || typeof corpo.senha !== "string" || !confere(u, corpo.senha)) {
      registrarFalha(chave);
      throw falha(401, "Usuário ou senha incorretos. Confira e tente de novo.");
    }
    falhasLogin.delete(chave);
    return enviar(res, 200, { token: novaSessao(u), usuario: publico(u) });
  }

  if (rota === "/api/primeiro-acesso" && m === "POST") {
    if (db.usuarios.length > 0) throw falha(403, "O sistema já tem administrador. Só ele pode criar novos usuários.");
    const corpo = await lerCorpo(req);
    const nome = validarNovoUsuario(corpo);
    const u = { id: crypto.randomUUID(), usuario: nome, perm: normalizarPerm({ admin: true }), ...criarCredencial(corpo.senha) };
    db.usuarios.push(u);
    salvar();
    return enviar(res, 201, { token: novaSessao(u), usuario: publico(u) });
  }

  if (rota === "/api/importar" && m === "POST") {
    // Só é permitido num sistema vazio ou por um administrador
    if (db.usuarios.length > 0 && !(sessao && pode(sessao.u, "admin"))) {
      throw falha(403, "Só o administrador pode importar um backup.");
    }
    db = normalizarBanco(await lerCorpo(req, 8e6), true);
    sessoes.clear();
    salvar();
    return enviar(res, 200, { ok: true });
  }

  /* --- Daqui para baixo é preciso estar logado --- */
  if (!sessao) throw falha(401, "Sua sessão expirou. Entre novamente.");
  const u = sessao.u;

  if (rota === "/api/logout" && m === "POST") {
    sessoes.delete(sessao.token);
    return enviar(res, 200, { ok: true });
  }

  if (rota === "/api/dados" && m === "GET") {
    const r = { usuario: publico(u), config: db.config, despesas: visiveis(u) };
    if (pode(u, "admin")) r.usuarios = db.usuarios.map(publico);
    return enviar(res, 200, r);
  }

  /* --- Despesas --- */
  if (rota === "/api/despesas" && m === "POST") {
    if (!pode(u, "adicionar")) throw falha(403, "Você não tem permissão para adicionar despesas.");
    const dados = validarDespesa(await lerCorpo(req), u);
    db.despesas.push({ id: crypto.randomUUID(), ...dados, pago: false, pagoEm: "" });
    salvar();
    return enviar(res, 201, { ok: true });
  }

  if (rota === "/api/despesas/pagas" && m === "POST") {
    if (!pode(u, "editar")) throw falha(403, "Você não tem permissão para alterar despesas.");
    const corpo = await lerCorpo(req);
    if (!Array.isArray(corpo.ids) || typeof corpo.pago !== "boolean") throw falha(400, "Pedido inválido.");
    const permitidos = new Set(visiveis(u).map((d) => d.id));
    const alvo = new Set(corpo.ids.filter((id) => permitidos.has(id)));
    const quando = dataValida(texto(corpo.pagoEm, 10)) ? corpo.pagoEm : new Date().toISOString().slice(0, 10);
    db.despesas.forEach((d) => {
      if (alvo.has(d.id)) { d.pago = corpo.pago; d.pagoEm = corpo.pago ? quando : ""; }
    });
    salvar();
    return enviar(res, 200, { ok: true, alteradas: alvo.size });
  }

  const dm = /^\/api\/despesas\/([\w-]+)$/.exec(rota);
  if (dm && (m === "PUT" || m === "DELETE")) {
    const d = visiveis(u).find((x) => x.id === dm[1]);
    if (!d) throw falha(404, "Despesa não encontrada.");
    if (m === "PUT") {
      if (!pode(u, "editar")) throw falha(403, "Você não tem permissão para editar despesas.");
      Object.assign(d, validarDespesa(await lerCorpo(req), u));
    } else {
      if (!pode(u, "remover")) throw falha(403, "Você não tem permissão para remover despesas.");
      db.despesas = db.despesas.filter((x) => x.id !== d.id);
    }
    salvar();
    return enviar(res, 200, { ok: true });
  }

  /* --- Administração --- */
  if (rota.startsWith("/api/usuarios") || rota === "/api/config" || rota === "/api/backup") {
    if (!pode(u, "admin")) throw falha(403, "Só administradores podem fazer isso.");

    if (rota === "/api/backup" && m === "GET") return enviar(res, 200, db);

    if (rota === "/api/config" && m === "PUT") {
      db.config = normalizarConfig(await lerCorpo(req));
      salvar();
      return enviar(res, 200, { config: db.config });
    }

    if (rota === "/api/usuarios" && m === "POST") {
      const corpo = await lerCorpo(req);
      const nome = validarNovoUsuario(corpo);
      db.usuarios.push({ id: crypto.randomUUID(), usuario: nome, perm: normalizarPerm(corpo.perm), ...criarCredencial(corpo.senha) });
      salvar();
      return enviar(res, 201, { ok: true });
    }

    const um = /^\/api\/usuarios\/([\w-]+)$/.exec(rota);
    if (um && (m === "PUT" || m === "DELETE")) {
      const alvo = db.usuarios.find((x) => x.id === um[1]);
      if (!alvo) throw falha(404, "Usuário não encontrado.");
      if (alvo.id === u.id) throw falha(400, "Você não pode alterar nem excluir o seu próprio usuário.");
      if (m === "PUT") {
        alvo.perm = normalizarPerm((await lerCorpo(req)).perm);
      } else {
        db.usuarios = db.usuarios.filter((x) => x.id !== alvo.id);
        for (const [t, s] of sessoes) if (s.id === alvo.id) sessoes.delete(t);
      }
      salvar();
      return enviar(res, 200, { ok: true });
    }
  }

  throw falha(404, "Rota não encontrada.");
}

function estatico(req, res, url) {
  const alvo = ESTATICOS[url.pathname];
  if (!alvo || (req.method !== "GET" && req.method !== "HEAD")) {
    res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    return res.end("Não encontrado");
  }
  fs.readFile(path.join(__dirname, alvo[0]), (err, buf) => {
    if (err) {
      res.writeHead(500, { "Content-Type": "text/plain; charset=utf-8" });
      return res.end("Arquivo do sistema não encontrado: " + alvo[0]);
    }
    res.writeHead(200, {
      "Content-Type": alvo[1],
      "Cache-Control": "no-cache",
      "X-Content-Type-Options": "nosniff",
      "Referrer-Policy": "no-referrer",
      "Content-Security-Policy": "default-src 'self'; base-uri 'none'; form-action 'self'; frame-ancestors 'none'",
    });
    res.end(req.method === "HEAD" ? undefined : buf);
  });
}

const servidor = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, "http://localhost");
    if (url.pathname.startsWith("/api/")) await api(req, res, url);
    else estatico(req, res, url);
  } catch (e) {
    const status = e.status || 500;
    if (status === 500) console.error(e);
    if (!res.headersSent) enviar(res, status, { erro: status === 500 ? "Erro interno do servidor." : e.message });
  }
});

servidor.listen(PORT, HOST, () => {
  console.log(`Controle de Despesas rodando em http://localhost:${PORT}`);
  for (const lista of Object.values(os.networkInterfaces())) {
    for (const i of lista || []) {
      if (i.family === "IPv4" && !i.internal) console.log(`Na mesma rede (celular): http://${i.address}:${PORT}`);
    }
  }
  console.log(`Dados gravados em: ${DIR_DADOS}`);
});
